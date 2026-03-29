# -*- coding: utf-8 -*-
"""
Excel公式自动评测工具 - 主入口

用法:
    python main.py --column H                          # 评测H列（QINGQIU模型）
    python main.py --column O                          # 评测O列（agent模型-端上）
    python main.py --column V                          # 评测V列（agent模型-demo）
    python main.py --column H --start-row 4 --end-row 10  # 只评测第4~10行
    python main.py --column H --dry-run                # 仅验证数据加载，不调LLM
    python main.py --column H --model qwen-turbo       # 指定模型
"""

import argparse
import io
import os
import sys
import time
from datetime import datetime

if sys.stdout.encoding and sys.stdout.encoding.lower() != 'utf-8':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from config import LLM_CONFIG, DEFAULT_EVAL_EXCEL, DEFAULT_SAMPLES_ZIP, DEFAULT_OUTPUT_DIR
from data_loader import (
    load_eval_data, find_sample_file, read_sample_excel,
    format_context, format_candidates_text,
)
from llm_client import (
    build_evaluation_prompt, build_multi_eval_prompt,
    call_llm, parse_llm_response, parse_multi_llm_response,
)


def create_output_excel(results, output_path):
    """将评测结果写入新的Excel文件。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "评测结果"

    headers = [
        '行号', '函数名称', '测试样张', '激活工作表', '激活单元格',
        '是否跨表', '预期公式', '推荐公式',
        '是否准确', '错误类型', '错误简述', '判定理由',
    ]

    header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    header_font = Font(color='FFFFFF', bold=True, size=11)
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin'),
    )
    accuracy_fills = {
        '推理正确': PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid'),
        '微调可用': PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid'),
        '推理错误': PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid'),
    }

    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = thin_border

    for row_idx, r in enumerate(results, 2):
        row_values = [
            r.get('row_num', ''),
            r.get('函数名称', ''),
            r.get('测试样张', ''),
            r.get('激活工作表', ''),
            r.get('激活单元格', ''),
            r.get('是否跨表', ''),
            r.get('预期公式', ''),
            r.get('推荐公式', ''),
            r.get('是否准确', ''),
            r.get('错误类型', ''),
            r.get('错误简述', ''),
            r.get('判定理由', ''),
        ]

        for col_idx, val in enumerate(row_values, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.border = thin_border
            cell.alignment = Alignment(vertical='top', wrap_text=True)

            if col_idx == 9:  # 是否准确
                fill = accuracy_fills.get(val)
                if fill:
                    cell.fill = fill

    col_widths = [6, 10, 28, 12, 10, 8, 40, 40, 12, 28, 35, 60]
    for i, width in enumerate(col_widths):
        ws.column_dimensions[get_column_letter(i + 1)].width = width

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = 'A2'

    wb.save(output_path)


def create_multi_output_excel(results, output_path, rec_cols):
    """将多列评测结果写入新的Excel文件。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "评测结果"

    n = len(rec_cols)
    base_headers = ['行号', '函数名称', '测试样张', '激活工作表', '激活单元格',
                    '是否跨表', '预期公式']

    for i, col in enumerate(rec_cols, 1):
        base_headers.extend([
            f'推荐公式{i}({col}列)', f'是否准确{i}', f'错误类型{i}',
        ])
    base_headers.extend(['错误简述'])
    for i in range(1, n + 1):
        base_headers.append(f'判定理由{i}')

    headers = base_headers

    header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    header_font = Font(color='FFFFFF', bold=True, size=11)
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin'),
    )
    accuracy_fills = {
        '推理正确': PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid'),
        '微调可用': PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid'),
        '推理错误': PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid'),
    }

    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = thin_border

    for row_idx, r in enumerate(results, 2):
        row_values = [
            r.get('row_num', ''),
            r.get('函数名称', ''),
            r.get('测试样张', ''),
            r.get('激活工作表', ''),
            r.get('激活单元格', ''),
            r.get('是否跨表', ''),
            r.get('预期公式', ''),
        ]
        for i in range(1, n + 1):
            row_values.extend([
                r.get(f'推荐公式{i}', ''),
                r.get(f'是否准确{i}', ''),
                r.get(f'错误类型{i}', ''),
            ])
        row_values.append(r.get('错误简述', ''))
        for i in range(1, n + 1):
            row_values.append(r.get(f'判定理由{i}', ''))

        for col_idx, val in enumerate(row_values, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.border = thin_border
            cell.alignment = Alignment(vertical='top', wrap_text=True)

        for i in range(n):
            acc_col = 7 + 1 + i * 3 + 1  # base(7) + formula_col(1) + i*3 + accuracy offset
            acc_val = row_values[7 + i * 3 + 1] if (7 + i * 3 + 1) < len(row_values) else ''
            fill = accuracy_fills.get(acc_val)
            if fill:
                ws.cell(row=row_idx, column=acc_col).fill = fill

    total_cols = len(headers)
    base_widths = [6, 10, 28, 12, 10, 8, 40]
    per_formula_widths = [40, 12, 28]
    tail_widths = [40] + [50] * n

    all_widths = base_widths[:]
    for _ in range(n):
        all_widths.extend(per_formula_widths)
    all_widths.extend(tail_widths)

    for i, width in enumerate(all_widths[:total_cols]):
        ws.column_dimensions[get_column_letter(i + 1)].width = width

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = 'A2'
    wb.save(output_path)


def print_summary(results, total, elapsed):
    """打印评测汇总。"""
    correct = sum(1 for r in results if r.get('是否准确') == '推理正确')
    tunable = sum(1 for r in results if r.get('是否准确') == '微调可用')
    wrong = sum(1 for r in results if r.get('是否准确') == '推理错误')
    other = total - correct - tunable - wrong

    print(f"\n{'=' * 50}")
    print(f"  评测汇总 (共 {total} 条，耗时 {elapsed:.1f}s)")
    print(f"{'=' * 50}")
    if total > 0:
        print(f"  推理正确: {correct:>3} ({correct / total * 100:5.1f}%)")
        print(f"  微调可用: {tunable:>3} ({tunable / total * 100:5.1f}%)")
        print(f"  推理错误: {wrong:>3} ({wrong / total * 100:5.1f}%)")
        if other:
            print(f"  其他:     {other:>3} ({other / total * 100:5.1f}%)")
    print(f"{'=' * 50}")


def main():
    parser = argparse.ArgumentParser(
        description='Excel公式自动评测工具',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  python main.py --column H                    评测H列
  python main.py --column O --start-row 4 --end-row 10
  python main.py --column V --dry-run          仅验证数据
  python main.py --column H --model qwen-max   使用qwen-max模型
        """,
    )
    parser.add_argument('--column', '-c', required=True,
                        help='推荐公式所在列字母，多列用逗号分隔 (如 H 或 H,O,V)')
    parser.add_argument('--input', '-i', default=DEFAULT_EVAL_EXCEL,
                        help='评测Excel文件路径')
    parser.add_argument('--samples', '-s', default=DEFAULT_SAMPLES_ZIP,
                        help='样张zip文件或文件夹路径')
    parser.add_argument('--output', '-o', default=None,
                        help='输出文件路径 (默认自动生成)')
    parser.add_argument('--start-row', type=int, default=4,
                        help='起始行号 (默认4)')
    parser.add_argument('--end-row', type=int, default=None,
                        help='结束行号 (默认全部)')
    parser.add_argument('--dry-run', action='store_true',
                        help='仅验证数据加载，不调用LLM')
    parser.add_argument('--model', default=None,
                        help='覆盖config.py中的模型设置')
    parser.add_argument('--delay', type=float, default=1.0,
                        help='每次API调用后的等待秒数 (默认1.0)')

    args = parser.parse_args()

    if args.model:
        LLM_CONFIG['model'] = args.model

    if not args.output:
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        args.output = os.path.join(
            DEFAULT_OUTPUT_DIR,
            f'评测结果_{args.column}列_{timestamp}.xlsx',
        )

    print("=" * 55)
    print("       Excel 公式自动评测工具")
    print("=" * 55)
    print(f"  评测文件: {args.input}")
    print(f"  样张文件: {args.samples}")
    print(f"  评测列:   {args.column}")
    print(f"  LLM模型:  {LLM_CONFIG['model']}")
    print(f"  输出文件: {args.output}")
    if args.start_row != 4 or args.end_row:
        print(f"  行范围:   {args.start_row} ~ {args.end_row or '末尾'}")
    if args.dry_run:
        print(f"  模式:     DRY RUN (不调用LLM)")
    print("-" * 55)

    # === Step 1: 加载评测数据 ===
    print("\n[1/3] 加载评测数据...")
    try:
        test_cases = load_eval_data(
            args.input, args.column, args.start_row, args.end_row
        )
    except Exception as e:
        print(f"  加载失败: {e}")
        return

    print(f"  已加载 {len(test_cases)} 条测试用例")
    if not test_cases:
        print("  未找到测试用例，请检查文件路径和列号。")
        return

    rec_cols = [c.strip().upper() for c in args.column.split(',') if c.strip()]
    multi_mode = len(rec_cols) > 1

    # === Step 2: 逐条评测 ===
    results = []
    total = len(test_cases)
    start_time = time.time()

    print(f"\n[2/3] 开始评测 ({total} 条, {'多列模式' if multi_mode else '单列模式'})...\n")

    for idx, case in enumerate(test_cases, 1):
        row_num = case.get('row_num', '?')
        sample_name = case.get('测试样张', '')
        active_sheet = case.get('激活工作表', '')
        active_cell = case.get('激活单元格', '')
        expected_formula = case.get('预期公式', '')
        is_cross_sheet = case.get('是否跨表', '')
        func_name = case.get('函数名称', '')

        elapsed_so_far = time.time() - start_time
        eta = (elapsed_so_far / idx * (total - idx)) if idx > 1 else 0
        print(f"  [{idx}/{total}] 行{row_num}: {sample_name}"
              f"  (已用{elapsed_so_far:.0f}s, 预计还需{eta:.0f}s)")

        # 查找样张
        match_result = find_sample_file(args.samples, sample_name)
        matched_entry = match_result['entry']
        match_type = match_result['match_type']
        candidates = match_result['candidates']
        context = ""

        if matched_entry:
            matched_name = os.path.basename(matched_entry)
            if match_type == 'fuzzy':
                print(f"    -> 样张模糊匹配: {matched_name}（非完全一致）")
                print(f"    -> 候选列表:\n{format_candidates_text(candidates)}")
            else:
                print(f"    -> 样张匹配: {matched_name}")
            try:
                sample_data = read_sample_excel(args.samples, matched_entry)
                context, data_truncated = format_context(
                    sample_data, active_sheet, active_cell,
                    expected_formula, sample_name, is_cross_sheet,
                )
            except Exception as e:
                print(f"    -> 读取样张异常: {e}")
                context = f"（样张读取失败: {e}）\n工作表：{active_sheet}，单元格：{active_cell}"
                data_truncated = False
        else:
            print(f"    -> 未找到对应样张文件: {sample_name}")
            context = f"（未找到样张文件）\n工作表：{active_sheet}，单元格：{active_cell}"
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
                print(f"    -> 所有推荐公式均为空，跳过")
                for i in range(len(rec_cols)):
                    case[f'是否准确{i+1}'] = '无推荐结果'
                    case[f'错误类型{i+1}'] = ''
                    case[f'判定理由{i+1}'] = ''
                case['错误简述'] = ''
                results.append(case)
                continue

            if args.dry_run:
                print(f"    -> [DRY RUN] 预期={expected_formula}")
                for label, f in rec_formulas:
                    print(f"    -> [DRY RUN] {label}={f}")
                for i in range(len(rec_cols)):
                    case[f'是否准确{i+1}'] = '[DRY RUN]'
                    case[f'错误类型{i+1}'] = ''
                    case[f'判定理由{i+1}'] = f"上下文长度: {len(context)} 字符"
                case['错误简述'] = ''
                results.append(case)
                continue

            prompt = build_multi_eval_prompt(
                context, expected_formula, rec_formulas,
                sample_name, active_sheet, active_cell,
                is_cross_sheet, func_name,
                data_truncated=data_truncated,
            )
            response = call_llm(prompt, LLM_CONFIG)
            evaluation = parse_multi_llm_response(response, labels)

            case['错误简述'] = evaluation.get('错误简述', '')
            for i, fr in enumerate(evaluation.get('formulas', [])):
                case[f'是否准确{i+1}'] = fr.get('是否准确', '')
                case[f'错误类型{i+1}'] = fr.get('错误类型', '')
                case[f'判定理由{i+1}'] = fr.get('判定理由', '')
                print(f"    -> {fr['label']}: {fr.get('是否准确', '?')}")

            results.append(case)
        else:
            # === 单公式评测 ===
            recommended_formula = case.get('推荐公式', '')

            if not recommended_formula:
                print(f"    -> 无推荐公式，跳过")
                case['是否准确'] = '无推荐结果'
                case['错误类型'] = ''
                case['判定理由'] = '该行未提供推荐公式结果'
                results.append(case)
                continue

            if args.dry_run:
                print(f"    -> [DRY RUN] 预期={expected_formula}")
                print(f"    -> [DRY RUN] 推荐={recommended_formula}")
                case['是否准确'] = '[DRY RUN]'
                case['错误类型'] = ''
                case['判定理由'] = f"上下文长度: {len(context)} 字符"
                results.append(case)
                continue

            prompt = build_evaluation_prompt(
                context, expected_formula, recommended_formula,
                sample_name, active_sheet, active_cell,
                is_cross_sheet, func_name,
                data_truncated=data_truncated,
            )

            response = call_llm(prompt, LLM_CONFIG)
            evaluation = parse_llm_response(response)
            case.update(evaluation)
            results.append(case)

            accuracy = evaluation.get('是否准确', '?')
            print(f"    -> 结果: {accuracy}")
            if evaluation.get('错误类型') and evaluation['错误类型'] != '无':
                print(f"    -> 错误类型: {evaluation['错误类型']}")

        if args.delay > 0 and idx < total:
            time.sleep(args.delay)

    # === Step 3: 输出结果 ===
    elapsed = time.time() - start_time
    print(f"\n[3/3] 生成结果文件...")

    try:
        if multi_mode:
            create_multi_output_excel(results, args.output, rec_cols)
        else:
            create_output_excel(results, args.output)
        print(f"  结果已保存: {args.output}")
    except Exception as e:
        print(f"  保存失败: {e}")
        fallback = args.output.replace('.xlsx', '.txt')
        print(f"  尝试保存为文本: {fallback}")
        with open(fallback, 'w', encoding='utf-8') as f:
            for r in results:
                f.write(f"行{r.get('row_num', '?')}: "
                        f"{r.get('是否准确', '?')} | "
                        f"{r.get('错误类型', '')} | "
                        f"{r.get('判定理由', '')}\n")

    print_summary(results, total, elapsed)


if __name__ == '__main__':
    main()
