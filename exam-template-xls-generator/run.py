#!/usr/bin/env python3
from __future__ import annotations
import sys
from pathlib import Path
from collections import Counter
import xlrd
from xlutils.copy import copy as xl_copy
import pandas as pd

TEMPLATE_XLS = Path('/Users/edy/Downloads/考试/模板/tpl_import_question.xls')
TEMPLATE_DOCX = Path('/Users/edy/Downloads/考试/模板/tpl_import_question.docx')
ALLOWED_ANS_JUDGE = {'正确', '错误'}
SUPPORTED_SUFFIXES = {'.xls', '.xlsx', '.csv'}


def normalize(v):
    if v is None:
        return ''
    s = str(v).strip()
    return '' if s.lower() == 'nan' else s


def build_output_path(src_path: Path) -> Path:
    return src_path.with_name(src_path.stem + '_按内置模板生成.xls')


def build_report_path(src_path: Path) -> Path:
    return src_path.with_name(src_path.stem + '_按内置模板生成_检查报告.txt')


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
    # 默认第3行开始；若前两行是模板说明+表头，则从第3行读数据
    if len(rows) >= 2:
        row1 = normalize(rows[0][0] if len(rows[0]) > 0 else '')
        row2 = normalize(rows[1][0] if len(rows[1]) > 0 else '')
        if ('如有报错' in row1 or '说明' in row1) and row2 == '试题类型':
            return 2
    return 0


def main():
    if len(sys.argv) < 2:
        print('用法: python3 run.py <资料文件路径>')
        sys.exit(1)

    src_path = Path(sys.argv[1]).expanduser()
    if not src_path.exists():
        print(f'资料文件不存在: {src_path}')
        sys.exit(2)
    if not TEMPLATE_XLS.exists():
        print(f'内置模板不存在: {TEMPLATE_XLS}')
        sys.exit(3)
    if src_path.suffix.lower() not in SUPPORTED_SUFFIXES:
        print(f'当前支持格式: {sorted(SUPPORTED_SUFFIXES)}')
        sys.exit(4)

    rows = load_source_rows(src_path)
    start_row = detect_data_start(rows)

    tpl_book = xlrd.open_workbook(str(TEMPLATE_XLS), formatting_info=True)
    tpl_sheet = tpl_book.sheet_by_index(0)
    new_book = xl_copy(tpl_book)
    ws = new_book.get_sheet(0)

    fixes = []
    issues = []
    warns = []
    content_rows = {}
    answer_counter = Counter()

    template_style_row = 2
    template_row_obj = new_book.get_sheet(0)._Worksheet__rows.get(template_style_row)

    out_r = 2
    for src_r in range(start_row, len(rows)):
        row = rows[src_r]
        qtype = normalize(row[0] if len(row) > 0 else '')
        if not qtype:
            continue

        for c in range(13):
            val = row[c] if c < len(row) else ''
            sval = normalize(val)

            if c == 2 and sval == 'd':
                ans = normalize(row[5] if len(row) > 5 else '')
                if qtype == '判断题' and ans in ALLOWED_ANS_JUDGE:
                    val = 1
                    fixes.append(f'源数据第{src_r+1}行 题目分值 d -> 1')

            ws.write(out_r, c, val)
            if template_row_obj and template_row_obj._Row__cells.get(c):
                ws._Worksheet__rows[out_r]._Row__cells[c].xf_idx = template_row_obj._Row__cells[c].xf_idx
        out_r += 1

    out_path = build_output_path(src_path)
    new_book.save(str(out_path))

    out_book = xlrd.open_workbook(str(out_path), formatting_info=True)
    out_sheet = out_book.sheet_by_index(0)

    if normalize(out_sheet.cell_value(0, 0)) != normalize(tpl_sheet.cell_value(0, 0)):
        issues.append('第一行说明与内置模板不一致')
    for c in range(13):
        if normalize(out_sheet.cell_value(1, c)) != normalize(tpl_sheet.cell_value(1, c)):
            issues.append(f'第2行表头第{c+1}列与内置模板不一致')

    for r in range(2, out_sheet.nrows):
        qtype = normalize(out_sheet.cell_value(r, 0) if out_sheet.ncols > 0 else '')
        content = normalize(out_sheet.cell_value(r, 1) if out_sheet.ncols > 1 else '')
        score = normalize(out_sheet.cell_value(r, 2) if out_sheet.ncols > 2 else '')
        miss = normalize(out_sheet.cell_value(r, 3) if out_sheet.ncols > 3 else '')
        diff = normalize(out_sheet.cell_value(r, 4) if out_sheet.ncols > 4 else '')
        ans = normalize(out_sheet.cell_value(r, 5) if out_sheet.ncols > 5 else '')
        opts = [normalize(out_sheet.cell_value(r, c) if out_sheet.ncols > c else '') for c in range(7, 13)]

        if not qtype:
            continue
        if qtype == '判断题':
            if not content:
                issues.append(f'第{r+1}行题干为空')
            if ans not in ALLOWED_ANS_JUDGE:
                issues.append(f'第{r+1}行判断题答案非法: {ans}')
            if score not in ('1', '1.0'):
                issues.append(f'第{r+1}行判断题分值异常: {score}')
            if any(opts):
                warns.append(f'第{r+1}行判断题存在选项列内容')
            if miss:
                warns.append(f'第{r+1}行判断题漏选分值非空: {miss}')
            if diff:
                warns.append(f'第{r+1}行判断题难度非空: {diff}')

        answer_counter[ans] += 1
        content_rows.setdefault(content, []).append(r + 1)

    for text, rs in content_rows.items():
        if text and len(rs) > 1:
            warns.append(f'重复题目: 行 {rs}')

    report_lines = [
        f'资料文件: {src_path}',
        f'内置Excel模板: {TEMPLATE_XLS}',
        f'内置Word模板: {TEMPLATE_DOCX}',
        f'输出文件: {out_path}',
        f'识别到的源数据起始行: {start_row + 1}',
        f'修复项数量: {len(fixes)}',
        *[f'修复: {x}' for x in fixes],
        f'严重问题数量: {len(issues)}',
        f'警告数量: {len(warns)}',
        f'答案分布: {dict(answer_counter)}',
        '',
        '【严重问题】',
        *(issues or ['无']),
        '',
        '【警告】',
        *(warns or ['无']),
    ]
    report_path = build_report_path(src_path)
    report_path.write_text('\n'.join(report_lines), encoding='utf-8')

    print(f'输出文件: {out_path}')
    print(f'检查报告: {report_path}')
    print(f'识别源数据起始行: {start_row + 1}')
    print(f'修复项: {len(fixes)}')
    print(f'严重问题: {len(issues)}')
    print(f'警告: {len(warns)}')


if __name__ == '__main__':
    main()
