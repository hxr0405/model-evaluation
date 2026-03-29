# -*- coding: utf-8 -*-
"""
数据加载模块
- 读取评测Excel（使用zipfile/XML解析，规避openpyxl兼容性问题）
- 在zip中查找并读取样张Excel
- 提取Excel上下文供LLM分析
"""

import os
import re
import warnings
import zipfile
import xml.etree.ElementTree as ET
from io import BytesIO

warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

from config import (
    MAX_COLS_DISPLAY, MAX_ROWS_REF_SHEET, MAX_CELL_WIDTH,
    MAX_ROWS_ACTIVE_SHEET, MAX_ROWS_CROSS_SHEET,
    CONTEXT_OVERFLOW_THRESHOLD, CONTEXT_MAX_CHARS,
)

NS = {'main': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}


# ===================== 工具函数 =====================

def col_letter_to_index(col):
    """列字母转0-based索引: A->0, B->1, Z->25, AA->26"""
    result = 0
    for c in col.upper():
        result = result * 26 + (ord(c) - ord('A') + 1)
    return result - 1


def index_to_col_letter(idx):
    """0-based索引转列字母: 0->A, 25->Z, 26->AA"""
    result = ""
    idx += 1
    while idx > 0:
        idx, remainder = divmod(idx - 1, 26)
        result = chr(65 + remainder) + result
    return result


def parse_cell_ref(cell_ref):
    """解析单元格引用: 'B5' -> ('B', 5), '$B$5' -> ('B', 5)"""
    if not cell_ref:
        return None, None
    clean = cell_ref.upper().replace('$', '')
    match = re.match(r'([A-Z]+)(\d+)', clean)
    if match:
        return match.group(1), int(match.group(2))
    return None, None


def parse_formula_sheet_refs(formula):
    """从公式中提取引用的工作表名。
    'SUMIF(六年级!$G$3:$G$30,A5,六年级!$E$3:$E$30)' -> ['六年级']
    """
    if not formula:
        return []
    pattern = r"(?:'([^']+)'|([^\s(,!'+\-*/>=<&:]+))!"
    matches = re.findall(pattern, formula)
    sheets = set()
    for quoted, unquoted in matches:
        name = quoted or unquoted
        if name:
            sheets.add(name)
    return list(sheets)


def parse_formula_col_refs(formula, sheet_name):
    """从公式中提取某个工作表被引用的列字母。"""
    if not formula or not sheet_name:
        return []
    cols = set()
    escaped = re.escape(sheet_name)
    pattern = rf"(?:'{escaped}'|{escaped})!\$?([A-Z]+)\$?\d+"
    for match in re.finditer(pattern, formula, re.IGNORECASE):
        cols.add(match.group(1).upper())
    return sorted(cols, key=col_letter_to_index)


# ===================== 评测Excel读取 =====================

def _load_shared_strings(z):
    """从xlsx的zip中加载共享字符串表。"""
    shared_strings = []
    try:
        ss_xml = z.read('xl/sharedStrings.xml')
        ss_root = ET.fromstring(ss_xml)
        for si in ss_root.findall('.//main:si', NS):
            texts = si.findall('.//main:t', NS)
            val = ''.join(t.text or '' for t in texts)
            shared_strings.append(val)
    except (KeyError, ET.ParseError):
        pass
    return shared_strings


def _get_cell_value(cell_elem, shared_strings):
    """从XML单元格元素中提取值。"""
    cell_type = cell_elem.attrib.get('t', '')
    v_elem = cell_elem.find('main:v', NS)
    val = v_elem.text if v_elem is not None else ''

    if cell_type == 's' and val:
        idx = int(val)
        if idx < len(shared_strings):
            val = shared_strings[idx]
    elif cell_type == 'inlineStr':
        is_elem = cell_elem.find('.//main:t', NS)
        val = is_elem.text if is_elem is not None else ''

    return val or ''


def load_eval_data(filepath, recommendation_col, start_row=4, end_row=None,
                   field_mapping=None):
    """读取评测Excel，返回测试用例列表。

    Args:
        filepath: 评测Excel路径
        recommendation_col: 推荐公式所在列 (如 'H', 'O', 'V')，
                            也可以是逗号分隔的多列 (如 'H,O,V')
        start_row: 数据起始行 (默认4)
        end_row: 数据结束行 (None=全部)
        field_mapping: 字段→列字母映射 dict

    Returns:
        list[dict]: 每个dict包含 row_num, 函数名称, 测试样张, 激活工作表,
                    激活单元格, 是否跨表, 预期公式, 推荐公式 (单列) 或 推荐公式列表 (多列)
    """
    rec_cols = [c.strip().upper() for c in recommendation_col.split(',') if c.strip()]
    multi_mode = len(rec_cols) > 1

    if field_mapping:
        target_cols = {v.upper(): k for k, v in field_mapping.items() if v}
    else:
        target_cols = {
            'A': '函数名称',
            'B': '函数组合',
            'C': '测试样张',
            'D': '激活工作表',
            'E': '激活单元格',
            'F': '是否跨表',
            'G': '预期公式',
        }

    if multi_mode:
        for i, col in enumerate(rec_cols, 1):
            target_cols[col] = f'推荐公式{i}'
    else:
        target_cols[rec_cols[0]] = '推荐公式'

    with zipfile.ZipFile(filepath, 'r') as z:
        shared_strings = _load_shared_strings(z)
        sheet_xml = z.read('xl/worksheets/sheet1.xml')
        sheet_root = ET.fromstring(sheet_xml)
        rows = sheet_root.findall('.//main:row', NS)

        results = []
        for row_elem in rows:
            row_num = int(row_elem.attrib.get('r', '0'))
            if row_num < start_row:
                continue
            if end_row and row_num > end_row:
                break

            cells = row_elem.findall('main:c', NS)
            row_data = {'row_num': row_num}

            for cell in cells:
                ref = cell.attrib.get('r', '')
                col_match = re.match(r'([A-Z]+)', ref)
                if not col_match:
                    continue
                col = col_match.group(1)
                if col not in target_cols:
                    continue

                val = _get_cell_value(cell, shared_strings)
                row_data[target_cols[col]] = val

            if row_data.get('测试样张'):
                for key in target_cols.values():
                    row_data.setdefault(key, '')
                if multi_mode:
                    row_data['_multi_mode'] = True
                    row_data['_rec_cols'] = rec_cols
                results.append(row_data)

        return results


# ===================== 评测Excel列检测 =====================

FIELD_KEYWORDS = {
    '函数名称': ['函数名称', '函数名'],
    '测试样张': ['测试样张', '样张名'],
    '激活工作表': ['激活工作表', '工作表名'],
    '激活单元格': ['激活单元格', '单元格'],
    '是否跨表': ['是否跨表', '跨表'],
    '预期公式': ['预期公式', '预期'],
}


def detect_column_mapping(filepath, header_row=3):
    """自动检测评测Excel的列映射和推荐结果列。

    读取指定表头行，通过关键词匹配自动识别各字段所在列，
    并找出所有"推荐结果"列。同时读取上一行作为分组标题行。

    Returns:
        dict: {
            'field_mapping': {'函数名称': 'A', '测试样张': 'C', ...},
            'recommendation_columns': [{'column': 'H', 'group': '...', 'header': '...'}, ...],
            'all_headers': [{'column': 'A', 'header': '函数名称'}, ...],
            'header_row': 3,
        }
    """
    with zipfile.ZipFile(filepath, 'r') as z:
        shared_strings = _load_shared_strings(z)
        sheet_xml = z.read('xl/worksheets/sheet1.xml')
        sheet_root = ET.fromstring(sheet_xml)
        rows = sheet_root.findall('.//main:row', NS)

        group_row_data = {}  # header_row - 1
        header_row_data = {}

        for row_elem in rows:
            row_num = int(row_elem.attrib.get('r', '0'))
            if row_num == header_row - 1:
                for cell in row_elem.findall('main:c', NS):
                    ref = cell.attrib.get('r', '')
                    m = re.match(r'([A-Z]+)', ref)
                    if m:
                        group_row_data[m.group(1)] = _get_cell_value(cell, shared_strings)
            elif row_num == header_row:
                for cell in row_elem.findall('main:c', NS):
                    ref = cell.attrib.get('r', '')
                    m = re.match(r'([A-Z]+)', ref)
                    if m:
                        header_row_data[m.group(1)] = _get_cell_value(cell, shared_strings)
            elif row_num > header_row:
                break

        sorted_cols = sorted(header_row_data.keys(), key=col_letter_to_index)

        # 自动匹配字段列
        field_mapping = {}
        for col in sorted_cols:
            header_text = header_row_data[col]
            for field_name, keywords in FIELD_KEYWORDS.items():
                if field_name in field_mapping:
                    continue
                if any(kw in header_text for kw in keywords):
                    field_mapping[field_name] = col
                    break

        # 检测推荐结果列
        rec_columns = []
        for col in sorted_cols:
            if '推荐结果' in header_row_data.get(col, ''):
                group = _find_group_label(col, group_row_data)
                rec_columns.append({
                    'column': col,
                    'group': group,
                    'header': header_row_data[col],
                })

        all_headers = [
            {'column': c, 'header': header_row_data[c]}
            for c in sorted_cols if header_row_data.get(c)
        ]

        return {
            'field_mapping': field_mapping,
            'recommendation_columns': rec_columns,
            'all_headers': all_headers,
            'header_row': header_row,
        }


def _find_group_label(target_col, group_row_data):
    """向左查找最近的分组标题（处理合并单元格的效果）。"""
    target_idx = col_letter_to_index(target_col)
    best_label = ''
    best_idx = -1
    for col, val in group_row_data.items():
        idx = col_letter_to_index(col)
        if idx <= target_idx and idx > best_idx and val.strip():
            best_idx = idx
            best_label = val.strip()
    return best_label


# ===================== 样张文件查找 =====================

def _clean_sample_name(sample_name):
    """去除emoji前缀和空白。"""
    return sample_name.replace('\U0001f4c4', '').strip()


def _match_name(clean_name, filepath):
    """检查文件路径是否匹配样张名。返回匹配优先级（越小越好），None表示不匹配。"""
    if filepath.endswith('/') or filepath.endswith('\\'):
        return None
    basename = os.path.basename(filepath)
    name_no_ext = os.path.splitext(basename)[0]
    ext = os.path.splitext(basename)[1].lower()
    if ext not in ('.xlsx', '.xls', '.xlsm', '.et', '.csv'):
        return None
    if name_no_ext == clean_name:
        return 0 if ext == '.xlsx' else 1
    if clean_name in name_no_ext or name_no_ext in clean_name:
        return 10 if ext == '.xlsx' else 11
    return None


def find_sample_file(samples_path, sample_name):
    """在zip或文件夹中查找样张文件。

    Args:
        samples_path: zip路径 或 文件夹路径
        sample_name: 样张名称（可能有emoji前缀）

    Returns:
        dict: {
            'entry': 匹配到的文件路径（zip内entry名或绝对路径），未找到则为 None,
            'match_type': 'exact' | 'fuzzy' | None,
            'candidates': [(priority, path), ...] 所有候选列表（按优先级排序），
        }
    """
    clean_name = _clean_sample_name(sample_name)

    if os.path.isdir(samples_path):
        candidates = _collect_from_folder(samples_path, clean_name)
    else:
        candidates = _collect_from_zip(samples_path, clean_name)

    candidates.sort(key=lambda x: x[0])

    if not candidates:
        return {'entry': None, 'match_type': None, 'candidates': []}

    best_priority, best_entry = candidates[0]
    match_type = 'exact' if best_priority < 10 else 'fuzzy'

    return {
        'entry': best_entry,
        'match_type': match_type,
        'candidates': candidates,
    }


def _collect_from_zip(zip_path, clean_name):
    """在zip中收集所有匹配的候选文件。"""
    candidates = []
    with zipfile.ZipFile(zip_path, 'r') as z:
        for entry in z.namelist():
            priority = _match_name(clean_name, entry)
            if priority is not None:
                candidates.append((priority, entry))
    return candidates


def _collect_from_folder(folder_path, clean_name):
    """在文件夹中递归收集所有匹配的候选文件。"""
    candidates = []
    for root, _dirs, files in os.walk(folder_path):
        for fname in files:
            full_path = os.path.join(root, fname)
            priority = _match_name(clean_name, full_path)
            if priority is not None:
                candidates.append((priority, full_path))
    return candidates


def format_candidates_text(candidates, max_show=8):
    """将候选列表格式化为可读文本。"""
    if not candidates:
        return '（无候选文件）'
    labels = {0: '完全匹配/xlsx', 1: '完全匹配/其他', 10: '模糊匹配/xlsx', 11: '模糊匹配/其他'}
    lines = []
    for pri, path in candidates[:max_show]:
        name = os.path.basename(path)
        tag = labels.get(pri, f'优先级{pri}')
        lines.append(f'  [{tag}] {name}')
    if len(candidates) > max_show:
        lines.append(f'  ... 还有 {len(candidates) - max_show} 个')
    return '\n'.join(lines)


# ===================== 样张Excel读取 =====================

def _read_xlsx_openpyxl(data):
    """使用openpyxl读取xlsx/xlsm。"""
    from openpyxl import load_workbook
    wb = load_workbook(BytesIO(data), data_only=True)

    result = {'sheet_names': wb.sheetnames, 'sheets': {}}

    for sname in wb.sheetnames:
        ws = wb[sname]
        sheet_data = {
            'max_row': ws.max_row or 0,
            'max_col': ws.max_column or 0,
            'rows': {},
        }
        row_limit = min(ws.max_row or 0, 200)
        for row in ws.iter_rows(min_row=1, max_row=row_limit):
            row_num = row[0].row
            row_cells = {}
            for cell in row:
                if cell.value is not None:
                    col_letter = index_to_col_letter(cell.column - 1)
                    row_cells[col_letter] = str(cell.value)
            if row_cells:
                sheet_data['rows'][row_num] = row_cells
        result['sheets'][sname] = sheet_data

    wb.close()
    return result


def _read_xlsx_xml(data):
    """使用zipfile/XML读取xlsx（openpyxl的后备方案）。"""
    result = {'sheet_names': [], 'sheets': {}}

    try:
        with zipfile.ZipFile(BytesIO(data), 'r') as z:
            wb_xml = z.read('xl/workbook.xml')
            wb_root = ET.fromstring(wb_xml)
            sheets_elem = wb_root.findall('.//main:sheet', NS)
            sheet_info = [
                (s.attrib.get('name', ''), s.attrib.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id', ''))
                for s in sheets_elem
            ]
            result['sheet_names'] = [name for name, _ in sheet_info]

            shared_strings = _load_shared_strings(z)

            # 建立 rId -> sheet文件 的映射
            rels_map = {}
            try:
                rels_xml = z.read('xl/_rels/workbook.xml.rels')
                rels_root = ET.fromstring(rels_xml)
                for rel in rels_root:
                    rid = rel.attrib.get('Id', '')
                    target = rel.attrib.get('Target', '')
                    if 'worksheet' in target.lower():
                        rels_map[rid] = 'xl/' + target if not target.startswith('/') else target.lstrip('/')
            except (KeyError, ET.ParseError):
                pass

            for sname, rid in sheet_info:
                sheet_file = rels_map.get(rid)
                if not sheet_file:
                    # 尝试按序号
                    idx = result['sheet_names'].index(sname)
                    sheet_file = f'xl/worksheets/sheet{idx + 1}.xml'

                try:
                    sheet_xml = z.read(sheet_file)
                except KeyError:
                    continue

                sheet_root = ET.fromstring(sheet_xml)
                rows = sheet_root.findall('.//main:row', NS)

                sheet_data = {'max_row': 0, 'max_col': 0, 'rows': {}}
                for row_elem in rows:
                    row_num = int(row_elem.attrib.get('r', '0'))
                    if row_num > 200:
                        break
                    sheet_data['max_row'] = max(sheet_data['max_row'], row_num)

                    cells = row_elem.findall('main:c', NS)
                    row_cells = {}
                    for cell in cells:
                        ref = cell.attrib.get('r', '')
                        col_match = re.match(r'([A-Z]+)', ref)
                        if not col_match:
                            continue
                        col = col_match.group(1)
                        col_idx = col_letter_to_index(col)
                        sheet_data['max_col'] = max(sheet_data['max_col'], col_idx + 1)

                        val = _get_cell_value(cell, shared_strings)
                        if val:
                            row_cells[col] = val

                    if row_cells:
                        sheet_data['rows'][row_num] = row_cells

                result['sheets'][sname] = sheet_data
    except zipfile.BadZipFile:
        pass

    return result


def _read_xls_xlrd(data):
    """使用xlrd读取xls。"""
    import xlrd
    wb = xlrd.open_workbook(file_contents=data)

    result = {'sheet_names': wb.sheet_names(), 'sheets': {}}

    for sname in wb.sheet_names():
        ws = wb.sheet_by_name(sname)
        sheet_data = {
            'max_row': ws.nrows,
            'max_col': ws.ncols,
            'rows': {},
        }
        row_limit = min(ws.nrows, 200)
        for row_idx in range(row_limit):
            row_cells = {}
            for col_idx in range(ws.ncols):
                val = ws.cell_value(row_idx, col_idx)
                if val is not None and str(val).strip():
                    col_letter = index_to_col_letter(col_idx)
                    row_cells[col_letter] = str(val)
            if row_cells:
                sheet_data['rows'][row_idx + 1] = row_cells

        result['sheets'][sname] = sheet_data

    return result


def read_sample_excel(samples_path, entry_name):
    """读取样张Excel，自动判断来源是zip还是文件夹。

    Args:
        samples_path: zip路径 或 文件夹路径
        entry_name: zip内entry名 或 文件完整路径
    """
    if os.path.isdir(samples_path):
        with open(entry_name, 'rb') as f:
            data = f.read()
    else:
        with zipfile.ZipFile(samples_path, 'r') as z:
            data = z.read(entry_name)

    ext = os.path.splitext(entry_name)[1].lower()

    if ext == '.xls':
        try:
            return _read_xls_xlrd(data)
        except Exception as e:
            print(f"    xlrd读取失败: {e}，尝试XML解析...")
            return _read_xlsx_xml(data)

    if ext in ('.xlsx', '.xlsm'):
        try:
            return _read_xlsx_openpyxl(data)
        except Exception as e:
            print(f"    openpyxl读取失败: {e}，尝试XML解析...")
            return _read_xlsx_xml(data)

    if ext == '.et':
        try:
            return _read_xlsx_openpyxl(data)
        except Exception:
            try:
                return _read_xlsx_xml(data)
            except Exception:
                return {'sheet_names': [], 'sheets': {}, 'error': f'无法读取.et格式'}

    return {'sheet_names': [], 'sheets': {}, 'error': f'不支持的格式: {ext}'}


# ===================== 上下文格式化 =====================

def _truncate(val, max_width=MAX_CELL_WIDTH):
    """截断过长的单元格值。"""
    if not val:
        return ''
    val = val.replace('\n', ' ').replace('\r', '')
    if len(val) > max_width:
        return val[:max_width - 2] + '..'
    return val


def _format_table(rows_data, columns, row_numbers, target_col=None, target_row=None):
    """将表格数据格式化为markdown表格。"""
    lines = []
    header = "| 行 |" + "|".join(f" {c} " for c in columns) + "|"
    sep = "|--:|" + "|".join("---" for _ in columns) + "|"
    lines.append(header)
    lines.append(sep)

    for r in row_numbers:
        r_data = rows_data.get(r, {})
        parts = []
        for c in columns:
            val = _truncate(r_data.get(c, ''))
            if c == target_col and r == target_row:
                val = f"**[{val}]**"
            parts.append(f" {val} ")
        marker = " <-" if r == target_row else ""
        lines.append(f"| {r}{marker} |" + "|".join(parts) + "|")

    return "\n".join(lines)


def _sheet_display(sheet, rows_data, all_cols, max_rows, target_col=None, target_row=None):
    """格式化一个 sheet 的表格内容，返回 (text_lines, is_truncated)。

    is_truncated 为 True 当：实际行数超过读取上限，或已读取的行数超过显示上限。
    """
    actual_max_row = sheet.get('max_row', 0) or 0
    available = sorted(rows_data.keys())
    show_rows = available[:max_rows]
    is_truncated = (actual_max_row > CONTEXT_OVERFLOW_THRESHOLD
                    or len(available) > max_rows)

    table_lines = []
    if show_rows:
        table_lines.append(_format_table(
            rows_data, all_cols, show_rows,
            target_col=target_col, target_row=target_row
        ))
    if is_truncated:
        table_lines.append(
            f"\n⚠ 数据超出可见范围：本表实际有 {actual_max_row} 行，"
            f"此处仅展示前 {len(show_rows)} 行"
        )
    return table_lines, is_truncated


def format_context(sample_data, active_sheet, active_cell, expected_formula,
                    sample_name, is_cross_sheet=''):
    """将样张Excel的上下文格式化为LLM可理解的文本。

    Returns:
        tuple: (context_text, data_truncated)
            - context_text: 格式化后的上下文字符串
            - data_truncated: 是否有任何 sheet 数据被截断
    """
    lines = []
    any_truncated = False

    lines.append("## 工作簿概览")
    lines.append(f"- 文件：{sample_name}")
    sheet_names = sample_data.get('sheet_names', [])
    lines.append(f"- 工作表列表：{', '.join(sheet_names)}")
    lines.append("")

    target_col, target_row = parse_cell_ref(active_cell)

    # === 当前工作表：发送全量已读取行 ===
    if active_sheet in sample_data.get('sheets', {}):
        sheet = sample_data['sheets'][active_sheet]
        rows_data = sheet.get('rows', {})
        lines.append(f"## 当前工作表「{active_sheet}」")
        lines.append(f"- 数据范围：约 {sheet.get('max_row', '?')} 行 × {sheet.get('max_col', '?')} 列")
        lines.append("")

        if rows_data:
            all_cols = set()
            for r_data in rows_data.values():
                all_cols.update(r_data.keys())
            all_cols = sorted(all_cols, key=col_letter_to_index)
            if len(all_cols) > MAX_COLS_DISPLAY:
                all_cols = all_cols[:MAX_COLS_DISPLAY]

            lines.append("### 全表数据")
            table_lines, truncated = _sheet_display(
                sheet, rows_data, all_cols, MAX_ROWS_ACTIVE_SHEET,
                target_col=target_col, target_row=target_row
            )
            lines.extend(table_lines)
            lines.append("")
            if truncated:
                any_truncated = True
    else:
        lines.append(f"## 当前工作表「{active_sheet}」")
        lines.append("⚠ 未在样张中找到该工作表")
        if sheet_names:
            lines.append(f"  可用工作表：{', '.join(sheet_names)}")
        lines.append("")

    # === 公式引用的其他工作表 ===
    ref_sheets = set(parse_formula_sheet_refs(expected_formula))
    shown_sheets = set()

    for ref_sheet in ref_sheets:
        if ref_sheet == active_sheet:
            continue
        shown_sheets.add(ref_sheet)
        if ref_sheet in sample_data.get('sheets', {}):
            sheet = sample_data['sheets'][ref_sheet]
            rows_data = sheet.get('rows', {})
            lines.append(f"## 预期公式引用的工作表「{ref_sheet}」")
            lines.append(f"- 数据范围：约 {sheet.get('max_row', '?')} 行 × {sheet.get('max_col', '?')} 列")

            if rows_data:
                ref_cols = parse_formula_col_refs(expected_formula, ref_sheet)

                all_cols = set()
                for r_data in rows_data.values():
                    all_cols.update(r_data.keys())
                all_cols = sorted(all_cols, key=col_letter_to_index)

                if ref_cols:
                    display_cols = sorted(
                        set(ref_cols) & set(all_cols),
                        key=col_letter_to_index
                    )
                    extra = [c for c in all_cols if c not in display_cols][:3]
                    display_cols = sorted(display_cols + extra, key=col_letter_to_index)
                else:
                    display_cols = all_cols[:10]

                table_lines, truncated = _sheet_display(
                    sheet, rows_data, display_cols, MAX_ROWS_REF_SHEET
                )
                lines.extend(table_lines)
                lines.append("")
                if truncated:
                    any_truncated = True
        else:
            lines.append(f"## 预期公式引用的工作表「{ref_sheet}」")
            lines.append("⚠ 未在样张中找到该工作表")
            lines.append("")

    # === 跨表场景：附上未被预期公式引用但存在的其他工作表 ===
    cross = str(is_cross_sheet).strip()
    if cross in ('是', '1', 'true', 'True', 'yes'):
        for other_sheet in sheet_names:
            if other_sheet == active_sheet or other_sheet in shown_sheets:
                continue
            if other_sheet not in sample_data.get('sheets', {}):
                continue
            sheet = sample_data['sheets'][other_sheet]
            rows_data = sheet.get('rows', {})
            if not rows_data:
                continue

            lines.append(f"## 其他工作表「{other_sheet}」（跨表参考）")
            lines.append(f"- 数据范围：约 {sheet.get('max_row', '?')} 行 × {sheet.get('max_col', '?')} 列")

            all_cols = set()
            for r_data in rows_data.values():
                all_cols.update(r_data.keys())
            all_cols = sorted(all_cols, key=col_letter_to_index)[:MAX_COLS_DISPLAY]

            table_lines, truncated = _sheet_display(
                sheet, rows_data, all_cols, MAX_ROWS_CROSS_SHEET
            )
            lines.extend(table_lines)
            lines.append("")
            if truncated:
                any_truncated = True

    # === 安全阀：如果上下文过大，对非当前 sheet 降级 ===
    context_text = "\n".join(lines)
    if len(context_text) > CONTEXT_MAX_CHARS:
        print(f"  ⚠ 上下文过大 ({len(context_text)} 字符)，对非当前工作表降级...")
        lines_reduced = []
        in_active_sheet = False
        skip_until_next_h2 = False
        for line in lines:
            if line.startswith("## 当前工作表"):
                in_active_sheet = True
                skip_until_next_h2 = False
            elif line.startswith("## "):
                in_active_sheet = False
                skip_until_next_h2 = False

            if not in_active_sheet and line.startswith("### 全表数据"):
                skip_until_next_h2 = True
                lines_reduced.append(line)
                continue

            if skip_until_next_h2 and not line.startswith("## "):
                continue

            lines_reduced.append(line)

        context_text = "\n".join(lines_reduced)

    return context_text, any_truncated
