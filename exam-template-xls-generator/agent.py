#!/usr/bin/env python3
from __future__ import annotations
import sys
from pathlib import Path
from collections import Counter
import xlrd
from xlutils.copy import copy as xl_copy
import pandas as pd

TEMPLATE_XLS = Path('/Users/edy/Downloads/考试/模板/tpl_import_question.xls')
ALLOWED_ANS_JUDGE = {'正确', '错误'}
SUPPORTED_SUFFIXES = {'.xls', '.xlsx', '.csv'}


def normalize(v):
    if v is None:
        return ''
    s = str(v).strip()
    return '' if s.lower() == 'nan' else s


def build_output_path(src_path: Path) -> Path:
    return src_path.with_name(src_path.stem + '_按内置模板生成.xls')


def load_rows_from_xls(src_path: Path):
    book = xlrd.open_workbook(str(src_path), formatting_info=True)
    sheet = book.sheet_by_index(0)
    rows = []
    for r in range(sheet.nrows):
        row = []
        for c in range(max(13, sheet.ncols)):
            val = sheet.cell_value(r, c) if c < sheet.ncols else ''
            row.append(val)
        rows.append(row)
    return rows


def load_rows_from_xlsx(src_path: Path):
    df = pd.read_excel(src_path, sheet_name=0, header=None, dtype=object)
    df = df.where(pd.notna(df), '')
    rows = df.values.tolist()
    rows = [list(r) + [''] * max(0, 13 - len(r)) for r in rows]
    return rows


def load_rows_from_csv(src_path: Path):
    last_err = None
    for enc in ['utf-8-sig', 'utf-8', 'gb18030', 'gbk']:
        try:
            df = pd.read_csv(src_path, header=None, dtype=object, encoding=enc)
            df = df.where(pd.notna(df), '')
            rows = df.values.tolist()
            rows = [list(r) + [''] * max(0, 13 - len(r)) for r in rows]
            return rows
        except Exception as e:
            last_err = e
    raise last_err


def load_source_rows(src_path: Path):
    suffix = src_path.suffix.lower()
    if suffix == '.xls':
        return load_rows_from_xls(src_path)
    if suffix == '.xlsx':
        return load_rows_from_xlsx(src_path)
    if suffix == '.csv':
        return load_rows_from_csv(src_path)
    raise ValueError(f'不支持的文件格式: {suffix}')


def detect_data_start(rows):
    if len(rows) >= 2:
        row1 = normalize(rows[0][0] if len(rows[0]) > 0 else '')
        row2 = normalize(rows[1][0] if len(rows[1]) > 0 else '')
        if ('如有报错' in row1 or '说明' in row1) and row2 == '试题类型':
            return 2
    return 0


def main():
    if len(sys.argv) < 2:
        print('用法: python3 agent.py <资料文件路径>')
        sys.exit(1)

    src_path = Path(sys.argv[1]).expanduser().resolve()
    if not src_path.exists():
        print(f'❌ 资料文件不存在: {src_path}')
        sys.exit(2)
    if not TEMPLATE_XLS.exists():
        print(f'❌ 内置模板不存在: {TEMPLATE_XLS}')
        sys.exit(3)
    if src_path.suffix.lower() not in SUPPORTED_SUFFIXES:
        print(f'❌ 当前支持格式: {sorted(SUPPORTED_SUFFIXES)}')
        sys.exit(4)

    print(f'📄 正在转换: {src_path.name}')

    # 读取源数据
    rows = load_source_rows(src_path)
    start_row = detect_data_start(rows)
    total_rows = len(rows) - start_row

    # 加载模板
    tpl_book = xlrd.open_workbook(str(TEMPLATE_XLS), formatting_info=True)
    new_book = xl_copy(tpl_book)
    ws = new_book.get_sheet(0)

    fixes = []
    template_style_row = new_book.get_sheet(0)._Worksheet__rows.get(2)

    out_r = 2
    for src_r in range(start_row, len(rows)):
        row = rows[src_r]
        qtype = normalize(row[0] if len(row) > 0 else '')
        if not qtype:
            continue

        for c in range(13):
            val = row[c] if c < len(row) else ''
            sval = normalize(val)

            # 自动修复分值脏值
            if c == 2 and sval == 'd':
                ans = normalize(row[5] if len(row) > 5 else '')
                if qtype == '判断题' and ans in ALLOWED_ANS_JUDGE:
                    val = 1
                    fixes.append(f'行{src_r+1} 分值 d→1')

            ws.write(out_r, c, val)
            if template_style_row and template_style_row._Row__cells.get(c):
                ws._Worksheet__rows[out_r]._Row__cells[c].xf_idx = template_style_row._Row__cells[c].xf_idx
        out_r += 1

    out_path = build_output_path(src_path)
    new_book.save(str(out_path))

    # 统计答案分布
    out_book = xlrd.open_workbook(str(out_path), formatting_info=True)
    out_sheet = out_book.sheet_by_index(0)
    answer_counter = Counter()
    qtype_counter = Counter()
    dup_warns = []

    content_rows = {}
    for r in range(2, out_sheet.nrows):
        qtype = normalize(out_sheet.cell_value(r, 0) if out_sheet.ncols > 0 else '')
        content = normalize(out_sheet.cell_value(r, 1) if out_sheet.ncols > 1 else '')
        ans = normalize(out_sheet.cell_value(r, 5) if out_sheet.ncols > 5 else '')
        if not qtype:
            continue
        qtype_counter[qtype] += 1
        if qtype == '判断题' and ans in ALLOWED_ANS_JUDGE:
            answer_counter[ans] += 1
        content_rows.setdefault(content, []).append(r + 1)

    for text, rs in content_rows.items():
        if text and len(rs) > 1:
            dup_warns.append(f'行{rs}')

    # 输出简洁结果（不生成报告文件）
    print(f'✅ 转换完成')
    print(f'📁 输出: {out_path}')
    print(f'📊 总题数: {total_rows}')
    if qtype_counter:
        print(f'   题型分布: {dict(qtype_counter)}')
    if answer_counter:
        print(f'   判断题答案: 正确{answer_counter.get("正确",0)} / 错误{answer_counter.get("错误",0)}')
    if fixes:
        print(f'🔧 自动修复: {", ".join(fixes)}')
    if dup_warns:
        dup_count = len(dup_warns)
        print(f'⚠️  重复题目: {dup_count}组（{", ".join(dup_warns[:3])}{"..." if dup_count > 3 else ""}）')


if __name__ == '__main__':
    main()