#!/usr/bin/env python3
"""
PPTX 审计脚本：检查 PPT 是否存在空白页或内容不完整的幻灯片
用法：python3 audit_pptx.py <pptx文件路径>
"""
import sys
import os
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

def extract_slide_text(slide_xml_content):
    """提取单页幻灯片的所有文字内容"""
    ns = {
        'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
        'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
        'p': 'http://schemas.openxmlformats.org/presentationml/2006/main'
    }
    root = ET.fromstring(slide_xml_content)
    texts = []
    for elem in root.iter():
        if elem.tag.endswith('}t'):
            if elem.text and elem.text.strip():
                texts.append(elem.text.strip())
    return texts

def count_shapes(slide_xml_content):
    """统计幻灯片中的 shapes 数量（排除背景）"""
    ns = {'p': 'http://schemas.openxmlformats.org/presentationml/2006/main'}
    root = ET.fromstring(slide_xml_content)
    # 计算 sp, pic, grpSp 等形状元素
    count = 0
    for tag in ['{http://schemas.openxmlformats.org/presentationml/2006/main}sp',
                '{http://schemas.openxmlformats.org/presentationml/2006/main}pic',
                '{http://schemas.openxmlformats.org/presentationml/2006/main}grpSp',
                '{http://schemas.openxmlformats.org/presentationml/2006/main}cxnSp']:
        count += len(list(root.iter(tag)))
    return count

def analyze_slide(pptx_path, slide_index):
    """分析单页幻灯片，返回分析结果"""
    with zipfile.ZipFile(pptx_path, 'r') as z:
        slide_name = f'ppt/slides/slide{slide_index}.xml'
        try:
            with z.open(slide_name) as f:
                content = f.read()
        except KeyError:
            return None

    texts = extract_slide_text(content)
    shape_count = count_shapes(content)

    full_text = ' '.join(texts)
    return {
        'slide_index': slide_index,
        'texts': texts,
        'full_text': full_text,
        'text_count': len(full_text),
        'shape_count': shape_count,
        'is_blank': shape_count == 0,
        'is_title_only': (
            shape_count > 0 and
            len(texts) <= 2 and
            len(full_text) < 20
        ),
        'is_low_content': (
            shape_count > 0 and
            len(full_text) < 50
        ),
    }

def audit_pptx(pptx_path):
    """审计整个 PPTX 文件"""
    if not os.path.exists(pptx_path):
        print(f"❌ 文件不存在：{pptx_path}")
        return None

    print(f"\n🔍 开始审计：{pptx_path}")
    print("=" * 60)

    results = []
    slide_index = 1

    with zipfile.ZipFile(pptx_path, 'r') as z:
        while True:
            slide_name = f'ppt/slides/slide{slide_index}.xml'
            try:
                with z.open(slide_name) as f:
                    content = f.read()
            except KeyError:
                break

            result = analyze_slide(pptx_path, slide_index)
            if result:
                results.append(result)
            slide_index += 1

    total = len(results)
    blank = []
    title_only = []
    low_content = []

    for r in results:
        if r['is_blank']:
            blank.append(r['slide_index'])
        elif r['is_title_only']:
            title_only.append(r['slide_index'])
        elif r['is_low_content']:
            low_content.append(r['slide_index'])

    # 打印报告
    print(f"📊 总页数：{total}")
    print()

    if not blank and not title_only and not low_content:
        print("✅ 审计通过！所有页面均有完整内容。")
        print()
        for r in results:
            snippet = r['full_text'][:60].replace('\n', ' ')
            print(f"  第{r['slide_index']:2d}页 | 内容：{snippet}...")
        return results

    if blank:
        print(f"⚠️  空白页（共{len(blank)}页）：{blank}")
    if title_only:
        print(f"⚠️  仅有标题（共{len(title_only)}页）：{title_only}")
    if low_content:
        print(f"⚠️  内容偏少（共{len(low_content)}页）：{low_content}")

    print()
    print("=" * 60)
    print("📋 详细报告：")
    print("=" * 60)

    for r in results:
        status = "✅"
        reason = ""
        if r['is_blank']:
            status = "❌ 空白页"
            reason = "无任何形状元素"
        elif r['is_title_only']:
            status = "⚠️ 仅有标题"
            reason = f"内容极少：{r['full_text'][:30]}..."
        elif r['is_low_content']:
            status = "⚠️ 内容偏少"
            reason = f"约 {r['text_count']} 字"

        print(f"\n  第 {r['slide_index']:2d} 页 | {status} | {reason}")
        if r['texts']:
            for t in r['texts'][:5]:
                print(f"    · {t[:60]}")

    print()
    print("=" * 60)
    problem_count = len(blank) + len(title_only) + len(low_content)
    print(f"📌 问题汇总：空白{len(blank)}页 + 仅标题{len(title_only)}页 + 内容偏少{len(low_content)}页 = 共 {problem_count} 页需关注")
    print()

    return results

if __name__ == '__main__':
    if len(sys.argv) < 2:
        print("用法：python3 audit_pptx.py <pptx文件路径>")
        sys.exit(1)
    audit_pptx(sys.argv[1])
