#!/usr/bin/env python3
"""
PPT 内容完整性检查与自动修复脚本
检查 PPT 每页是否有实质内容，发现空白页后自动填充

用法：
    python3 check_pptx_quality.py <pptx文件路径>           # 仅检查
    python3 check_pptx_quality.py <pptx文件路径> --fix     # 检查+修复
    python3 check_pptx_quality.py <pptx文件路径> --auto    # 自动检查+修复+再检查（无交互）
"""
import sys
import os
import re

def parse_markdown_slides(md_path):
    """解析 markdown 文件，提取各幻灯片内容"""
    if not os.path.exists(md_path):
        return {}
    
    with open(md_path, 'r', encoding='utf-8') as f:
        md_content = f.read()
    
    slides_data = {}
    
    # 按 "## 幻灯片 N：" 分割
    pattern = r'## 幻灯片 (\d+)：(.+?)\n\*\*PPT内容：\*\*(.*?)(?=---\s*\n## 幻灯片|\Z)'
    matches = re.findall(pattern, md_content, re.DOTALL)
    
    for match in matches:
        slide_num = int(match[0])
        slide_title = match[1].strip()
        content_block = match[2].strip()
        
        # 解析内容项
        content_lines = []
        in_table = False
        table_rows = []
        
        for line in content_block.split('\n'):
            line = line.strip()
            if not line or line.startswith('视觉'):
                continue
            
            # 处理表格
            if line.startswith('|'):
                in_table = True
                # 跳过表头分隔线
                if '---' in line:
                    continue
                # 提取表格内容
                cells = [c.strip() for c in line.split('|') if c.strip()]
                if cells and not all(c in ['-', ''] for c in cells):
                    table_rows.append(' | '.join(cells))
                continue
            elif in_table and not line.startswith('|'):
                # 表格结束
                if table_rows:
                    content_lines.append('表格内容：')
                    for row in table_rows[:5]:  # 最多5行
                        content_lines.append(f"  {row}")
                in_table = False
                table_rows = []
            
            # 处理列表项
            if line.startswith('- '):
                line = line[2:]
            
            # 处理引用
            if line.startswith('> '):
                line = '"' + line[2:] + '"'
            
            # 处理带编号的列表
            m = re.match(r'^(\d+)\.\s*(.+)$', line)
            if m:
                line = f"{m.group(1)}. {m.group(2)}"
            
            # 处理标题字段
            m = re.match(r'^标题[：:]\s*(.+)$', line)
            if m:
                # 标题单独处理，不加入内容列表
                continue
            
            # 处理其他字段（去掉"标签：内容"格式中的标签冒号）
            m = re.match(r'^([^：:]+)[：:]\s*(.+)$', line)
            if m and len(m.group(1)) < 10:
                # 字段格式，保留完整内容
                content_lines.append(line)
            elif len(line) > 3:
                content_lines.append(line)
        
        slides_data[slide_num] = {
            'title': slide_title,
            'content_lines': content_lines
        }
    
    return slides_data


def check_slide_content(slide):
    """检查单页幻灯片是否有实质内容"""
    texts = []
    for shape in slide.shapes:
        if shape.has_text_frame:
            for para in shape.text_frame.paragraphs:
                text = para.text.strip()
                if text:
                    texts.append(text)
    
    # 实质内容：长度 > 5，非纯数字，非页码
    content_texts = [
        t for t in texts
        if len(t) > 5
        and not t.isdigit()
        and '页' not in t
        and t not in ['课程大纲', '今日收获', '课程主题', '核心理论']
    ]
    
    return len(content_texts) > 0, texts


def fill_slide_content(slide, content_lines, theme_color='2C5F2D'):
    """向空白幻灯片填充内容"""
    try:
        from pptx import Presentation
        from pptx.util import Inches, Pt
        from pptx.dml.color import RGBColor
    except ImportError:
        return False
    
    # 找到内容区域（通常是较大的文本框）
    target_shape = None
    for shape in slide.shapes:
        if shape.has_text_frame:
            # 跳过标题框（字体较大）
            for para in shape.text_frame.paragraphs:
                if para.runs:
                    try:
                        font_size = para.runs[0].font.size
                        if font_size and font_size.pt >= 28:
                            continue
                    except:
                        pass
            target_shape = shape
            break
    
    if target_shape is None:
        # 创建新的文本框
        left = Inches(0.5)
        top = Inches(1.5)
        width = Inches(9)
        height = Inches(5)
        target_shape = slide.shapes.add_textbox(left, top, width, height)
    
    # 填充内容
    tf = target_shape.text_frame
    tf.word_wrap = True
    tf.clear()
    
    for i, line in enumerate(content_lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        
        p.text = line
        try:
            p.font.size = Pt(16)
            p.font.name = 'Arial'
            
            # 关键内容用主题色
            if any(kw in line for kw in ['❌', '✅', '•', '金句', '核心']):
                p.font.color.rgb = RGBColor(
                    int(theme_color[0:2], 16),
                    int(theme_color[2:4], 16),
                    int(theme_color[4:6], 16)
                )
            elif any(kw in line for kw in ['经理', '职员', '上司', '下属']):
                p.font.bold = True
                p.font.size = Pt(18)
        except:
            pass
    
    return True


def check_and_fix_pptx(pptx_path, md_path=None, auto_mode=False):
    """
    检查 PPT 内容完整性，发现问题后自动修复
    
    auto_mode: True 表示无交互，直接修复后再次检查
    """
    try:
        from pptx import Presentation
    except ImportError:
        print("❌ 缺少 python-pptx，请运行：pip install python-pptx")
        return False
    
    if not os.path.exists(pptx_path):
        print(f"❌ 文件不存在：{pptx_path}")
        return False
    
    # 查找 markdown 源文件
    if md_path is None:
        dir_path = os.path.dirname(pptx_path)
        course_name = os.path.basename(pptx_path).replace('-课件.pptx', '')
        md_path = os.path.join(dir_path, f"{course_name}-ppt.md")
    
    slides_data = parse_markdown_slides(md_path)
    
    prs = Presentation(pptx_path)
    total_slides = len(prs.slides)
    
    print(f"📊 检查中：{pptx_path}")
    print(f"   共 {total_slides} 页")
    
    issues = []
    for idx, slide in enumerate(prs.slides, 1):
        has_content, texts = check_slide_content(slide)
        if not has_content:
            titles = [t for t in texts if len(t) > 3][:3]
            issues.append({
                'page': idx,
                'titles': titles,
                'all_texts': texts
            })
    
    if not issues:
        print(f"\n✅ 所有 {total_slides} 页内容完整，无问题！")
        return True
    
    print(f"\n⚠️ 发现 {len(issues)} 个空白/内容缺失页面：")
    for issue in issues:
        page = issue['page']
        titles = issue.get('titles', [])
        print(f"   第 {page} 页：{titles[0] if titles else '(无标题)'}")
    
    # 自动修复
    print(f"\n🔧 开始自动修复...")
    
    fixed_count = 0
    for issue in issues:
        page = issue['page']
        slide = prs.slides[page - 1]
        
        if page not in slides_data:
            print(f"   ❌ 第 {page} 页：未找到 markdown 内容，跳过")
            continue
        
        content_lines = slides_data[page]['content_lines']
        if not content_lines:
            print(f"   ❌ 第 {page} 页：markdown 中无具体内容，跳过")
            continue
        
        # 填充内容
        if fill_slide_content(slide, content_lines):
            print(f"   ✅ 第 {page} 页：已填充 {len(content_lines)} 条内容")
            fixed_count += 1
        else:
            print(f"   ❌ 第 {page} 页：填充失败")
    
    # 保存修复后的文件
    if fixed_count > 0:
        prs.save(pptx_path)
        print(f"\n💾 已保存修复后的文件")
        print(f"   共修复 {fixed_count} 页")
    
    # 再次检查
    print(f"\n📊 再次检查...")
    prs2 = Presentation(pptx_path)
    remaining_issues = []
    for idx, slide in enumerate(prs2.slides, 1):
        has_content, texts = check_slide_content(slide)
        if not has_content:
            remaining_issues.append(idx)
    
    if not remaining_issues:
        print(f"✅ 所有 {total_slides} 页内容完整，修复成功！")
        return True
    else:
        print(f"⚠️仍有 {len(remaining_issues)} 页未能修复：{remaining_issues}")
        print(f"   请手动打开 PPT 检查这些页面")
        return False


if __name__ == '__main__':
    args = sys.argv[1:]
    auto_mode = '--auto' in args
    fix_mode = '--fix' in args
    args = [a for a in args if a not in ['--auto', '--fix']]
    
    if len(args) < 1:
        print(__doc__)
        sys.exit(1)
    
    pptx_path = args[0]
    
    if auto_mode or fix_mode:
        check_and_fix_pptx(pptx_path, auto_mode=True)
    else:
        # 仅检查
        try:
            from pptx import Presentation
        except ImportError:
            print("❌ 缺少 python-pptx")
            sys.exit(1)
        
        prs = Presentation(pptx_path)
        issues = []
        for idx, slide in enumerate(prs.slides, 1):
            has_content, texts = check_slide_content(slide)
            if not has_content:
                issues.append(idx)
        
        if not issues:
            print(f"✅ 所有 {len(prs.slides)} 页内容完整")
        else:
            print(f"⚠️ 发现 {len(issues)} 个问题页面：{issues}")
            print(f"\n💡 使用 --auto 参数自动修复")