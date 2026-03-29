# -*- coding: utf-8 -*-
"""
Flask Web 界面 - Excel公式自动评测

启动方式:
    python app.py
    浏览器访问 http://localhost:5000
"""

import json
import os
import re
import sys
import time
import urllib.parse
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from flask import Flask, render_template, request, Response, send_file, jsonify

from config import LLM_CONFIG, DEFAULT_EVAL_EXCEL, DEFAULT_SAMPLES_ZIP, DEFAULT_OUTPUT_DIR
from data_loader import (
    load_eval_data, find_sample_file, read_sample_excel,
    format_context, detect_column_mapping, format_candidates_text,
    _load_shared_strings, _get_cell_value, col_letter_to_index, index_to_col_letter,
)
from llm_client import (
    build_evaluation_prompt, build_multi_eval_prompt,
    call_llm, parse_llm_response, parse_multi_llm_response,
)

UPLOAD_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'uploads')
os.makedirs(UPLOAD_DIR, exist_ok=True)

NS = {'main': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}

app = Flask(__name__)
app.config['TEMPLATES_AUTO_RELOAD'] = True
app.config['MAX_CONTENT_LENGTH'] = 500 * 1024 * 1024  # 500MB


@app.after_request
def add_no_cache(response):
    response.headers['Cache-Control'] = 'no-store, no-cache, must-revalidate, max-age=0'
    return response


def sse_event(data):
    """格式化一条 SSE 事件。"""
    return f"data: {json.dumps(data, ensure_ascii=False)}\n\n"


@app.route('/')
def index():
    return render_template(
        'index.html',
        config=LLM_CONFIG,
        eval_path=DEFAULT_EVAL_EXCEL,
        samples_path=DEFAULT_SAMPLES_ZIP,
    )


@app.route('/api/upload', methods=['POST'])
def upload_file():
    """上传文件（评测Excel或样张zip），保存到uploads目录，返回服务器路径。"""
    if 'file' not in request.files:
        return jsonify({'error': '未选择文件'}), 400
    f = request.files['file']
    if not f.filename:
        return jsonify({'error': '未选择文件'}), 400

    safe_name = f.filename.replace('/', '_').replace('\\', '_')
    save_path = os.path.join(UPLOAD_DIR, safe_name)
    f.save(save_path)

    return jsonify({
        'path': save_path,
        'filename': safe_name,
        'size': os.path.getsize(save_path),
    })


@app.route('/api/preview-excel', methods=['POST'])
def preview_excel():
    """预览评测Excel的前N行，返回表头和数据行。"""
    data = request.json
    filepath = data.get('path', '')
    max_rows = int(data.get('max_rows', 15))

    if not filepath or not os.path.isfile(filepath):
        return jsonify({'error': '文件不存在'}), 400

    ext = os.path.splitext(filepath)[1].lower()
    if ext not in ('.xlsx', '.xlsm', '.xls'):
        return jsonify({'error': f'不支持的格式: {ext}，仅支持 .xlsx/.xlsm/.xls'}), 400

    try:
        rows_out = _read_preview_rows(filepath, max_rows)
        return jsonify({'rows': rows_out, 'total_rows': len(rows_out)})
    except Exception as e:
        return jsonify({'error': f'读取失败: {e}'}), 500


def _read_preview_rows(filepath, max_rows):
    """使用XML解析读取xlsx前N行，返回二维数组。"""
    with zipfile.ZipFile(filepath, 'r') as z:
        shared_strings = _load_shared_strings(z)
        sheet_xml = z.read('xl/worksheets/sheet1.xml')
        sheet_root = ET.fromstring(sheet_xml)
        xml_rows = sheet_root.findall('.//main:row', NS)

        all_cols = set()
        row_cache = []
        for row_elem in xml_rows:
            row_num = int(row_elem.attrib.get('r', '0'))
            if row_num > max_rows:
                break
            cells = row_elem.findall('main:c', NS)
            row_data = {}
            for cell in cells:
                ref = cell.attrib.get('r', '')
                m = re.match(r'([A-Z]+)', ref)
                if not m:
                    continue
                col = m.group(1)
                all_cols.add(col)
                row_data[col] = _get_cell_value(cell, shared_strings)
            row_cache.append((row_num, row_data))

        sorted_cols = sorted(all_cols, key=col_letter_to_index)

        result = []
        # 第一行：列字母标题
        result.append(['行号'] + sorted_cols)
        for row_num, row_data in row_cache:
            row = [str(row_num)]
            for c in sorted_cols:
                val = row_data.get(c, '')
                if len(val) > 60:
                    val = val[:58] + '..'
                row.append(val)
            result.append(row)
        return result


@app.route('/api/detect-columns', methods=['POST'])
def detect_columns():
    """根据评测Excel路径和表头行号，自动检测列映射和推荐结果列。"""
    data = request.json
    eval_path = data.get('eval_path', '')
    header_row = int(data.get('header_row', 3))

    if not eval_path or not os.path.isfile(eval_path):
        return json.dumps({'error': '文件不存在'}, ensure_ascii=False), 400

    try:
        info = detect_column_mapping(eval_path, header_row)
        return json.dumps(info, ensure_ascii=False)
    except Exception as e:
        return json.dumps({'error': str(e)}, ensure_ascii=False), 500


@app.route('/api/evaluate', methods=['POST'])
def evaluate():
    params = request.json

    def generate():
        llm_config = {
            'api_key': params.get('api_key', LLM_CONFIG['api_key']),
            'base_url': params.get('base_url', LLM_CONFIG['base_url']),
            'model': params.get('model', LLM_CONFIG['model']),
            'temperature': LLM_CONFIG.get('temperature', 0.1),
            'max_tokens': LLM_CONFIG.get('max_tokens', 4096),
        }
        column = params.get('column', 'O').upper()
        eval_path = params.get('eval_path', DEFAULT_EVAL_EXCEL)
        samples_path = params.get('samples_path', DEFAULT_SAMPLES_ZIP)
        start_row = params.get('start_row', 4)
        end_row = params.get('end_row')
        field_mapping = params.get('field_mapping')

        rec_cols = [c.strip() for c in column.split(',') if c.strip()]
        multi_mode = len(rec_cols) > 1

        mode_text = '多列模式' if multi_mode else '单列模式'
        yield sse_event({'type': 'log',
                         'message': f'加载评测数据... ({mode_text}, 列={column})'})
        yield sse_event({'type': 'meta', 'multi_mode': multi_mode, 'columns': rec_cols})

        try:
            test_cases = load_eval_data(eval_path, column, start_row, end_row,
                                        field_mapping=field_mapping)
        except Exception as e:
            yield sse_event({'type': 'log', 'message': f'加载失败: {e}', 'cls': 'log-err'})
            yield sse_event({'type': 'complete', 'filename': '', 'total': 0,
                             'correct': 0, 'tunable': 0, 'wrong': 0})
            return

        total = len(test_cases)
        yield sse_event({'type': 'log', 'message': f'已加载 {total} 条测试用例'})

        if total == 0:
            yield sse_event({'type': 'log', 'message': '未找到测试用例，请检查文件和列号',
                             'cls': 'log-warn'})
            yield sse_event({'type': 'complete', 'filename': '', 'total': 0,
                             'correct': 0, 'tunable': 0, 'wrong': 0})
            return

        results = []
        from main import create_output_excel, create_multi_output_excel

        for idx, case in enumerate(test_cases, 1):
            row_num = case.get('row_num', '?')
            sample_name = case.get('测试样张', '')
            active_sheet = case.get('激活工作表', '')
            active_cell = case.get('激活单元格', '')
            expected = case.get('预期公式', '')
            is_cross = case.get('是否跨表', '')
            func_name = case.get('函数名称', '')

            pct = int(idx / total * 100)
            yield sse_event({'type': 'progress', 'pct': pct})
            yield sse_event({'type': 'log',
                             'message': f'[{idx}/{total}] 行{row_num}: {sample_name}'})

            # --- 准备样张上下文 ---
            match_result = find_sample_file(samples_path, sample_name)
            matched_entry = match_result['entry']
            match_type = match_result['match_type']
            candidates = match_result['candidates']
            context = ''

            if matched_entry:
                matched_name = os.path.basename(matched_entry)
                if match_type == 'fuzzy':
                    cand_text = format_candidates_text(candidates)
                    yield sse_event({
                        'type': 'log', 'cls': 'log-warn',
                        'message': f'  -> 样张模糊匹配: {matched_name}\n{cand_text}',
                    })
                else:
                    yield sse_event({'type': 'log',
                                     'message': f'  -> 样张匹配: {matched_name}'})
                try:
                    sample_data = read_sample_excel(samples_path, matched_entry)
                    context, data_truncated = format_context(
                        sample_data, active_sheet, active_cell,
                        expected, sample_name, is_cross)
                except Exception as e:
                    yield sse_event({'type': 'log',
                                     'message': f'  -> 样张读取异常: {e}', 'cls': 'log-warn'})
                    context = f'（样张读取失败: {e}）\n工作表：{active_sheet}，单元格：{active_cell}'
                    data_truncated = False
            else:
                yield sse_event({'type': 'log',
                                 'message': f'  -> 未找到样张文件: {sample_name}',
                                 'cls': 'log-warn'})
                context = f'（未找到样张文件）\n工作表：{active_sheet}，单元格：{active_cell}'
                data_truncated = False

            if multi_mode:
                # === 多公式评测 ===
                rec_formulas = []
                labels = []
                for i, col in enumerate(rec_cols, 1):
                    label = f'推荐{i}'
                    formula = case.get(f'推荐公式{i}', '')
                    rec_formulas.append((label, formula))
                    labels.append(label)

                has_any = any(f for _, f in rec_formulas)
                if not has_any:
                    yield sse_event({'type': 'log',
                                     'message': '  -> 所有推荐公式均为空，跳过',
                                     'cls': 'log-warn'})
                    case['错误简述'] = ''
                    for i in range(len(rec_cols)):
                        case[f'是否准确{i+1}'] = '无推荐结果'
                        case[f'错误类型{i+1}'] = ''
                        case[f'判定理由{i+1}'] = ''
                    results.append(case)
                    yield sse_event({
                        'type': 'result', 'row_num': row_num,
                        'sample': sample_name, 'sheet': active_sheet,
                        'cell': active_cell, 'expected': expected,
                        'multi_mode': True,
                        'formulas': [{'label': f'推荐{i+1}', 'formula': '',
                                      'accuracy': '无推荐结果', 'error_type': ''}
                                     for i in range(len(rec_cols))],
                        'error_brief': '', 'reason': '',
                    })
                    continue

                yield sse_event({'type': 'log', 'message': '  -> 调用LLM评测中（多公式）...'})
                prompt = build_multi_eval_prompt(
                    context, expected, rec_formulas,
                    sample_name, active_sheet, active_cell,
                    is_cross, func_name,
                    data_truncated=data_truncated,
                )
                response = call_llm(prompt, llm_config)
                evaluation = parse_multi_llm_response(response, labels)

                case['错误简述'] = evaluation.get('错误简述', '')
                formula_results = []
                for i, fr in enumerate(evaluation.get('formulas', [])):
                    case[f'是否准确{i+1}'] = fr.get('是否准确', '')
                    case[f'错误类型{i+1}'] = fr.get('错误类型', '')
                    case[f'判定理由{i+1}'] = fr.get('判定理由', '')
                    acc = fr.get('是否准确', '?')
                    cls = ('log-ok' if acc == '推理正确'
                           else 'log-warn' if acc == '微调可用'
                           else 'log-err')
                    yield sse_event({'type': 'log',
                                     'message': f'  -> {fr["label"]}: {acc}',
                                     'cls': cls})

                    formula_results.append({
                        'label': fr['label'],
                        'formula': case.get(f'推荐公式{i+1}', ''),
                        'accuracy': acc,
                        'error_type': fr.get('错误类型', ''),
                    })

                brief = evaluation.get('错误简述', '')
                if brief and brief != '无':
                    yield sse_event({'type': 'log', 'message': f'  -> 简述: {brief}'})

                results.append(case)
                yield sse_event({
                    'type': 'result', 'row_num': row_num,
                    'sample': sample_name, 'sheet': active_sheet,
                    'cell': active_cell, 'expected': expected,
                    'multi_mode': True,
                    'formulas': formula_results,
                    'error_brief': brief,
                    'reason': '; '.join(
                        f"{fr['label']}: {case.get(f'判定理由{i+1}', '')[:150]}"
                        for i, fr in enumerate(evaluation.get('formulas', []))
                    )[:800],
                })

            else:
                # === 单公式评测 ===
                recommended = case.get('推荐公式', '')

                if not recommended:
                    yield sse_event({'type': 'log',
                                     'message': '  -> 无推荐公式，跳过', 'cls': 'log-warn'})
                    case['是否准确'] = '无推荐结果'
                    case['错误类型'] = ''
                    case['判定理由'] = '该行未提供推荐公式结果'
                    results.append(case)
                    yield sse_event({
                        'type': 'result', 'row_num': row_num,
                        'sample': sample_name, 'sheet': active_sheet,
                        'cell': active_cell, 'expected': expected,
                        'recommended': recommended,
                        'accuracy': '无推荐结果', 'error_type': '',
                        'reason': '该行无推荐公式',
                    })
                    continue

                yield sse_event({'type': 'log', 'message': '  -> 调用LLM评测中...'})
                prompt = build_evaluation_prompt(
                    context, expected, recommended,
                    sample_name, active_sheet, active_cell,
                    is_cross, func_name,
                    data_truncated=data_truncated,
                )
                response = call_llm(prompt, llm_config)
                evaluation = parse_llm_response(response)
                case.update(evaluation)
                results.append(case)

                accuracy = evaluation.get('是否准确', '?')
                err_type = evaluation.get('错误类型', '')
                err_brief = evaluation.get('错误简述', '')
                reason = evaluation.get('判定理由', '')

                cls = ('log-ok' if accuracy == '推理正确'
                       else 'log-warn' if accuracy == '微调可用'
                       else 'log-err')
                yield sse_event({'type': 'log',
                                 'message': f'  -> 结果: {accuracy}', 'cls': cls})
                if err_type and err_type != '无':
                    yield sse_event({'type': 'log',
                                     'message': f'  -> 错误类型: {err_type}'})
                if err_brief and err_brief != '无':
                    yield sse_event({'type': 'log',
                                     'message': f'  -> 简述: {err_brief}'})

                yield sse_event({
                    'type': 'result', 'row_num': row_num,
                    'sample': sample_name, 'sheet': active_sheet,
                    'cell': active_cell, 'expected': expected,
                    'recommended': recommended,
                    'accuracy': accuracy, 'error_type': err_type,
                    'error_brief': err_brief, 'reason': reason[:500],
                })

            if idx < total:
                time.sleep(1)

        # 保存结果
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        col_label = column.replace(',', '_')
        filename = f'评测结果_{col_label}列_{timestamp}.xlsx'
        output_path = os.path.join(DEFAULT_OUTPUT_DIR, filename)

        try:
            if multi_mode:
                create_multi_output_excel(results, output_path, rec_cols)
            else:
                create_output_excel(results, output_path)
            yield sse_event({'type': 'log',
                             'message': f'结果已保存: {filename}', 'cls': 'log-ok'})
        except Exception as e:
            yield sse_event({'type': 'log',
                             'message': f'保存失败: {e}', 'cls': 'log-err'})
            filename = ''

        if multi_mode:
            correct = sum(1 for r in results
                          if any(r.get(f'是否准确{i+1}') == '推理正确'
                                 for i in range(len(rec_cols))))
            tunable = sum(1 for r in results
                          if not any(r.get(f'是否准确{i+1}') == '推理正确'
                                     for i in range(len(rec_cols)))
                          and any(r.get(f'是否准确{i+1}') == '微调可用'
                                  for i in range(len(rec_cols))))
            wrong = sum(1 for r in results
                        if all(r.get(f'是否准确{i+1}') in ('推理错误', '无推荐结果', '')
                               for i in range(len(rec_cols))))
        else:
            correct = sum(1 for r in results if r.get('是否准确') == '推理正确')
            tunable = sum(1 for r in results if r.get('是否准确') == '微调可用')
            wrong = sum(1 for r in results if r.get('是否准确') == '推理错误')

        yield sse_event({
            'type': 'complete', 'filename': filename,
            'total': total, 'correct': correct, 'tunable': tunable, 'wrong': wrong,
        })

    resp = Response(generate(), mimetype='text/event-stream')
    resp.headers['Cache-Control'] = 'no-cache'
    resp.headers['X-Accel-Buffering'] = 'no'
    return resp


@app.route('/api/download')
def download():
    filename = request.args.get('file', '')
    if not filename:
        return "Missing filename", 400
    filepath = os.path.join(DEFAULT_OUTPUT_DIR, filename)
    if not os.path.isfile(filepath):
        return "File not found", 404
    resp = send_file(
        filepath,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    encoded = urllib.parse.quote(filename)
    resp.headers['Content-Disposition'] = f"attachment; filename*=UTF-8''{encoded}"
    return resp


if __name__ == '__main__':
    print("\n  Excel 公式自动评测工具")
    print("  启动浏览器访问: http://localhost:5000\n")
    app.run(host='0.0.0.0', port=5000, debug=False, threaded=True)
