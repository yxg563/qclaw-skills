#!/usr/bin/env python3
"""
课程 PPT 生成器 (python-pptx 版本)
- 支持图片插入：[图片: /path/to/image.png]
- 15页标准课程结构
- 自动配色方案
"""

import os
import re
import sys
from pathlib import Path

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt, Emu
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.oxml.ns import qn
    from pptx.oxml import parse_xml
except ImportError:
    print("❌ 缺少依赖：python-pptx")
    print("请运行：pip3 install python-pptx")
    sys.exit(1)

# ─────────────────────────────────────────────
#  配色方案
# ─────────────────────────────────────────────

COLOR_SCHEMES = {
    '职场成长': {
        'primary': (30, 58, 95),       # #1E3A5F
        'secondary': (232, 244, 248),  # #E8F4F8
        'accent': (245, 158, 11),      # #F59E0B
        'text': (30, 58, 95),
        'textLight': (255, 255, 255),
        'background': (248, 250, 252), # #F8FAFC
        'backgroundDark': (30, 58, 95),
        'gray': (107, 114, 128),
    },
    '创业商业': {
        'primary': (6, 90, 130),       # #065A82
        'secondary': (249, 231, 149),  # #F9E795
        'accent': (199, 80, 0),        # #C75000
        'text': (6, 90, 130),
        'textLight': (255, 255, 255),
        'background': (255, 251, 235), # #FFFBEB
        'backgroundDark': (6, 90, 130),
        'gray': (107, 114, 128),
    },
    '个人成长': {
        'primary': (109, 46, 70),      # #6D2E46
        'secondary': (236, 226, 208),  # #ECE2D0
        'accent': (162, 103, 105),     # #A26769
        'text': (109, 46, 70),
        'textLight': (255, 255, 255),
        'background': (253, 248, 246), # #FDF8F6
        'backgroundDark': (109, 46, 70),
        'gray': (107, 114, 128),
    },
    '知识技能': {
        'primary': (44, 95, 45),       # #2C5F2D
        'secondary': (151, 188, 98),   # #97BC62
        'accent': (245, 245, 245),     # #F5F5F5
        'text': (44, 95, 45),
        'textLight': (255, 255, 255),
        'background': (240, 253, 244), # #F0FDF4
        'backgroundDark': (44, 95, 45),
        'gray': (107, 114, 128),
    },
    '科技互联网': {
        'primary': (15, 23, 42),       # #0F172A
        'secondary': (56, 189, 248),   # #38BDF8
        'accent': (129, 140, 248),     # #818CF8
        'text': (15, 23, 42),
        'textLight': (255, 255, 255),
        'background': (241, 245, 249), # #F1F5F9
        'backgroundDark': (15, 23, 42),
        'gray': (107, 114, 128),
    },
}

DEFAULT_SCHEME = COLOR_SCHEMES['职场成长']

# ─────────────────────────────────────────────
#  工具函数
# ─────────────────────────────────────────────

def rgb(*args):
    """创建 RGBColor"""
    if len(args) == 1 and isinstance(args[0], tuple):
        return RGBColor(*args[0])
    return RGBColor(*args)


def detect_theme(title, theory):
    """根据课程主题检测配色方案"""
    text = (title + ' ' + theory).lower()
    
    if any(k in text for k in ['创业', '商业', '营销', '品牌', '增长', '变现', '赚钱', '投资', '融资', '商业模式']):
        return '创业商业'
    if any(k in text for k in ['心理', '情绪', '成长', '自信', '突破', '改变', '蜕变', '励志', '人生', '幸福']):
        return '个人成长'
    if any(k in text for k in ['技术', '代码', '编程', '数据', 'ai', '人工智能', '互联网', '产品', '设计', '研发']):
        return '科技互联网'
    if any(k in text for k in ['技能', '学习', '方法', '效率', '时间', '阅读', '写作', '沟通', '表达']):
        return '知识技能'
    return '职场成长'


def extract_images(content):
    """提取内容中的图片标记"""
    images = []
    pattern = r'\[图片[：:]\s*([^\]]+)\]'
    for match in re.finditer(pattern, content):
        img_path = match.group(1).strip()
        if os.path.exists(img_path):
            images.append({'path': img_path, 'pos': match.start()})
        # 移除图片标记
        content = content.replace(match.group(0), '')
    return images, content


def parse_ppt_script(markdown):
    """解析 PPT 内容脚本"""
    slides = []
    
    # 匹配幻灯片
    pattern = r'## 幻灯片 (\d+)：(.+?)\n(.*?)(?=## 幻灯片|$)'
    for match in re.finditer(pattern, markdown, re.DOTALL):
        num = int(match.group(1))
        title = match.group(2).strip()
        raw_content = match.group(3).strip()
        
        # 提取图片
        images, content = extract_images(raw_content)
        
        slides.append({
            'num': num,
            'title': title,
            'raw_content': content,
            'images': images,
        })
    
    # 提取课程信息
    course_info = {
        'title': extract_field(markdown, '课程主题') or '课程标题',
        'theory': extract_field(markdown, '核心理论') or '',
        'audience': extract_field(markdown, '目标学员') or '学员',
        'duration': extract_field(markdown, '课程时长') or '20分钟',
    }
    
    return slides, course_info


def extract_field(markdown, field_name):
    """提取字段"""
    pattern = rf'\*\*{field_name}：\*\*\s*(.+)'
    match = re.search(pattern, markdown)
    return match.group(1).strip() if match else None


def parse_key_value(content):
    """解析键值对内容 - 分离文本键值、缩进子项和表格"""
    text_items = {}
    tables = []
    current_key = None
    current_val_lines = []
    current_table = []

    content = re.sub(r'\*\*PPT内容：\*\*\s*\n?', '', content).strip()
    lines = content.split('\n')

    def flush_text():
        nonlocal current_key, current_val_lines
        if current_key:
            val = ' '.join(current_val_lines).strip()
            if val:
                text_items[current_key] = val
        current_key = None
        current_val_lines = []

    def flush_table():
        nonlocal current_table
        if current_table:
            tables.append(('表格', current_table))
        current_table = []

    def is_table_row(l):
        return bool(re.match(r'^\s*\|.*\|\s*$', l))

    def parse_row(l):
        cells = [c.strip() for c in l.split('|')[1:-1]]
        return [c for c in cells if c and not re.match(r'^[-: ]+$', c)]

    def is_sub_item(l, raw):
        """缩进子项: - xxx（没有冒号）"""
        return l.startswith('- ') and '：' not in l and not l.startswith('|')

    for raw_line in lines:
        l = raw_line.strip()
        raw_stripped = raw_line.lstrip()

        if not l or l.startswith('---') or l.startswith('***'):
            continue

        # 表格行
        if is_table_row(l):
            row = parse_row(l)
            if row:
                current_table.append(row)
            continue

        # 遇到非表格行时 flush 表格
        if current_table:
            flush_table()

        # 引用行 → 归入当前文本值
        if l.startswith('>'):
            if current_key:
                if current_val_lines:
                    current_val_lines[-1] += ' ' + l.lstrip('>').strip()
                else:
                    current_val_lines.append(l.lstrip('>').strip())
            continue

        # 缩进子项（无冒号的列表项）→ 归入当前键
        if is_sub_item(l, raw_stripped):
            sub = l[2:].strip()
            if sub:
                if current_val_lines:
                    # 如果当前值末尾是换行风格（包含 - 或 ✅ 或 ❌），直接追加
                    if re.search(r'[-✅❌]$', current_val_lines[-1]):
                        current_val_lines[-1] += ' ' + sub
                    else:
                        current_val_lines[-1] += ' ' + sub
                else:
                    current_val_lines.append(sub)
            continue

        # 缩进续行（非列表，继续行）→ 归入当前键
        if current_key and not raw_stripped.startswith('-'):
            if current_val_lines:
                current_val_lines[-1] += ' ' + l
            else:
                current_val_lines.append(l)
            continue

        # 键值对行
        kv = re.match(r'^- (.+?)：(.*)$', l)
        if kv:
            flush_text()
            current_key = kv.group(1).strip()
            val_part = kv.group(2).strip()
            current_val_lines = [val_part] if val_part else []
            continue

    flush_text()
    flush_table()
    text_items['__tables__'] = tables
    return text_items


# ─────────────────────────────────────────────
#  PPT 生成器
# ─────────────────────────────────────────────

def create_presentation():
    """创建演示文稿"""
    prs = Presentation()
    prs.slide_width = Inches(13.333)  # 16:9
    prs.slide_height = Inches(7.5)
    return prs


def add_text_box(slide, text, x, y, w, h, **kwargs):
    """添加文本框"""
    left = Inches(x)
    top = Inches(y)
    width = Inches(w)
    height = Inches(h)
    
    textbox = slide.shapes.add_textbox(left, top, width, height)
    tf = textbox.text_frame
    tf.word_wrap = kwargs.get('wrap', True)
    
    # 设置段落格式
    p = tf.paragraphs[0]
    p.alignment = kwargs.get('align', PP_ALIGN.LEFT)
    
    # 设置字体
    run = p.add_run()
    run.text = text
    
    font = run.font
    font.size = Pt(kwargs.get('size', 14))
    font.bold = kwargs.get('bold', False)
    font.italic = kwargs.get('italic', False)
    font.name = kwargs.get('font', 'Arial')
    
    if 'color' in kwargs:
        font.color.rgb = rgb(kwargs['color'])
    
    return textbox


def add_shape(slide, shape_type, x, y, w, h, **kwargs):
    """添加形状"""
    left = Inches(x)
    top = Inches(y)
    width = Inches(w)
    height = Inches(h)
    
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    
    # 设置填充色
    if 'fill_color' in kwargs:
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(kwargs['fill_color'])
    else:
        shape.fill.background()
    
    # 设置线条
    if 'line_color' in kwargs:
        shape.line.color.rgb = rgb(kwargs['line_color'])
        shape.line.width = Pt(kwargs.get('line_width', 1))
    else:
        shape.line.fill.background()
    
    return shape


def add_image(slide, image_path, x, y, w, h=None):
    """添加图片"""
    if not os.path.exists(image_path):
        return None
    
    left = Inches(x)
    top = Inches(y)
    width = Inches(w)
    height = Inches(h) if h else None
    
    try:
        if height:
            pic = slide.shapes.add_picture(image_path, left, top, width, height)
        else:
            pic = slide.shapes.add_picture(image_path, left, top, width=width)
        return pic
    except Exception as e:
        print(f"⚠️ 添加图片失败：{image_path} - {e}")
        return None


# ─────────────────────────────────────────────
#  表格渲染函数
# ─────────────────────────────────────────────

def add_table(slide, table_data, x, y, w, h, colors):
    """在幻灯片上添加表格(table_data: [[col1, col2...], ...])
    - 首行视为表头（深色背景）
    - 交替行背景色
    """
    if not table_data or len(table_data) < 2:
        return None

    rows = len(table_data)
    cols = max(len(r) for r in table_data)
    # 限制最大尺寸
    rows = min(rows, 12)
    cols = min(cols, 6)

    tbl = slide.shapes.add_table(rows, cols, Inches(x), Inches(y),
                                  Inches(w), Inches(h)).table

    # 设置列宽
    col_w = Inches(w / cols)
    for c in range(cols):
        tbl.columns[c].width = col_w

    # 填充单元格
    for r in range(rows):
        for c in range(cols):
            cell_text = table_data[r][c] if c < len(table_data[r]) else ''
            cell = tbl.cell(r, c)
            cell.text = cell_text

            para = cell.text_frame.paragraphs[0]
            para.alignment = PP_ALIGN.CENTER
            run = para.runs[0] if para.runs else para.add_run()
            run.text = cell_text
            run.font.size = Pt(12)
            run.font.name = 'Arial'

            # 表头行
            if r == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(colors['primary'])
                run.font.color.rgb = rgb(colors['textLight'])
                run.font.bold = True
            else:
                # 交替背景
                if r % 2 == 0:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = rgb(colors.get('backgroundLight', (245, 245, 245)))
                else:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = rgb(colors.get('background', (255, 255, 255)))
                run.font.color.rgb = rgb(colors['text'])

    return tbl


# ─────────────────────────────────────────────
#  幻灯片生成函数
# ─────────────────────────────────────────────

def generate_cover_slide(prs, content, colors, course_info):
    """封面页"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # 空白布局
    
    # 背景
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 13.333, 7.5, fill_color=colors['backgroundDark'])
    
    # 主标题
    title = content.get('主标题') or course_info['title']
    add_text_box(slide, title, 0.5, 2.2, 12.333, 1.2,
                 size=44, bold=True, color=colors['textLight'],
                 font='Georgia', align=PP_ALIGN.CENTER)
    
    # 副标题
    if content.get('副标题'):
        add_text_box(slide, content['副标题'], 0.5, 3.5, 12.333, 0.6,
                     size=20, color=colors['accent'], align=PP_ALIGN.CENTER)
    
    # 底部信息
    info = f"{content.get('讲师', '资深课程导师')}  |  {course_info['duration']}"
    add_text_box(slide, info, 0.5, 5.0, 12.333, 0.4,
                 size=14, color=(150, 150, 150), align=PP_ALIGN.CENTER)
    
    # 添加图片（如果有）
    if content.get('图片'):
        add_image(slide, content['图片'], 5.5, 0.5, 2.5, 1.5)


def smart_get(content, *keys, default=None):
    """智能获取内容 - 尝试多个可能的键名"""
    for key in keys:
        val = content.get(key)
        if isinstance(val, str) and val.strip():
            return val.strip()
    return default or ''


def _format_line(key, value, max_len=100):
    """格式化键值对 - 智能处理"""
    if not isinstance(value, str):
        return ''
    # 去掉编号前缀（只匹配明确的编号字符）
    display_key = re.sub(r'^[①②③④⑤⑥一二三四五六][.、 ]', '', key)
    # 空键名忽略
    if not display_key or display_key in ['PPT内容']:
        display_key = None
    # 短键 + 短值 → 只显示值（不重复键名）
    if len(value) < 15 and (not display_key or len(display_key) <= 2):
        return value
    # 组装
    prefix = f"{display_key}：" if display_key else ''
    suffix = '...' if len(value) > max_len else ''
    return f"{prefix}{value[:max_len]}{suffix}"


def _content_lines(content, skip_keys=None):
    """获取要显示的文本内容行（不含表格）"""
    skip = set(['视觉', '图片', '__tables__'])
    if skip_keys:
        skip.update(skip_keys)
    return [(k, v) for k, v in content.items()
            if isinstance(v, str) and v.strip() and k not in skip]


def _render_tables(content, slide, colors, max_tables=1, x=0.5, y=1.6, w=12.333, h=4.5):
    """渲染内容中的表格（最多max_tables个）"""
    tables = content.get('__tables__', [])
    if not tables:
        return
    # 最多渲染max_tables个表格
    table_data = tables[0][1]  # [(caption, [[rows...]])]
    if len(table_data) >= 2:
        # 根据表格大小调整高度
        row_h = min(0.5, h / len(table_data))
        add_table(slide, table_data, x, y, w, h, colors)


def _render_lines(slide, lines, colors, start_y=1.3, max_lines=6, font_size=15):
    """渲染文本行列表"""
    y = start_y
    for k, v in lines[:max_lines]:
        line_text = _format_line(k, v)
        if len(v) > 100:
            add_text_box(slide, line_text, 0.5, y, 12.333, 0.7,
                         size=font_size - 1, color=colors['text'])
        else:
            add_text_box(slide, line_text, 0.5, y, 12.333, 0.6,
                         size=font_size, color=colors['text'])
        y += 0.7


def generate_outline_slide(prs, content, colors):
    """大纲页 - 智能匹配任意章节键"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 13.333, 7.5, fill_color=colors['background'])
    
    add_text_box(slide, '课程大纲', 0.5, 0.3, 12.333, 0.8,
                 size=32, bold=True, color=colors['primary'], font='Arial Black')
    
    num_prefixes = ['①', '②', '③', '④', '⑤', '⑥']
    chapters = []
    
    for prefix in num_prefixes:
        for k in content:
            if k.startswith(prefix):
                v = content[k].strip()
                if v and v not in [c[1] for c in chapters]:
                    chapters.append((prefix, v))
    
    for i, (prefix, chapter) in enumerate(chapters[:6]):
        y = 1.3 + i * 0.9
        add_shape(slide, MSO_SHAPE.OVAL, 0.8, y, 0.5, 0.5, fill_color=colors['primary'])
        add_text_box(slide, prefix, 0.8, y, 0.5, 0.5,
                     size=16, bold=True, color=colors['textLight'], align=PP_ALIGN.CENTER)
        add_text_box(slide, chapter, 1.5, y, 10, 0.5, size=18, color=colors['text'])
    
    if content.get('图片'):
        add_image(slide, content['图片'], 10, 1.5, 2.8, 3)


def generate_pain_point_slide(prs, content, colors):
    """痛点引入页"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 13.333, 7.5, fill_color=colors['primary'])
    
    title = smart_get(content, '标题', '主标题', '核心问题', '故事开场', '场景描述')
    if title:
        add_text_box(slide, title, 0.5, 1.0, 12.333, 1.5,
                     size=40, bold=True, color=colors['textLight'],
                     font='Georgia', align=PP_ALIGN.CENTER)
    
    lines = _content_lines(content)
    if content.get('__tables__'):
        _render_tables(content, slide, colors, x=1, y=3, w=11.333, h=3.5)
    else:
        for k, v in lines[:4]:
            add_text_box(slide, _format_line(k, v), 1, 3.0, 11.333, 0.7,
                         size=16, color=colors['secondary'], align=PP_ALIGN.CENTER)
            break
    
    q = smart_get(content, '提问', '核心问题')
    if q:
        add_text_box(slide, f"❓ {q}", 1, 5.5, 11.333, 0.8,
                     size=18, italic=True, color=colors['accent'], align=PP_ALIGN.CENTER)


def generate_theory_slide(prs, content, colors):
    """核心理论页"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 13.333, 7.5, fill_color=colors['background'])
    
    title = smart_get(content, '标题', '理论名称', '方法名称', '核心观点', '主标题') or '核心理论'
    add_text_box(slide, title, 0.5, 0.4, 12.333, 0.9,
                 size=34, bold=True, color=colors['primary'])
    
    lines = _content_lines(content)
    
    # 如果有表格，先渲染表格
    if content.get('__tables__'):
        _render_tables(content, slide, colors, x=0.5, y=1.5, w=7.5, h=4.5)
        # 文本内容放右侧
        text_lines = [(k, v) for k, v in lines if v.strip()]
        y = 1.5
        for k, v in text_lines[:5]:
            add_text_box(slide, _format_line(k, v), 8.2, y, 4.8, 0.6, size=14, color=colors['text'])
            y += 0.7
    else:
        _render_lines(slide, lines, colors, start_y=1.5, max_lines=6, font_size=15)
    
    if content.get('图片'):
        add_image(slide, content['图片'], 9.5, 1.5, 3.3, 4)


def generate_fail_case_slide(prs, content, colors, is_first=True):
    """失败案例页"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 13.333, 7.5, fill_color=colors['background'])
    
    title = smart_get(content, '标题', '案例标题', '主标题', '问题剖析') or '失败案例'
    add_text_box(slide, f"❌ {title}", 0.5, 0.3, 12.333, 0.8,
                 size=28, bold=True, color=(220, 38, 38))
    
    lines = _content_lines(content)
    
    if content.get('__tables__'):
        _render_tables(content, slide, colors, x=0.5, y=1.4, w=8, h=4.5)
        text_lines = [(k, v) for k, v in lines if v.strip()]
        y = 1.4
        for k, v in text_lines[:4]:
            color = (220, 38, 38) if any(x in v for x in ['❌', '不对', '问题', '矛盾', '没说']) else colors['gray']
            prefix = '⚠️' if color == (220, 38, 38) else '•'
            add_text_box(slide, _format_line(k, v), 8.7, y, 4.3, 0.6, size=14, color=color)
            y += 0.7
    else:
        y = 1.2
        for k, v in lines[:6]:
            color = (220, 38, 38) if any(x in v for x in ['❌', '不对', '问题', '矛盾']) else colors['gray']
            prefix = '⚠️' if color == (220, 38, 38) else '•'
            add_text_box(slide, _format_line(k, v), 0.5, y, 12.333, 0.6, size=15, color=color)
            y += 0.7
    
    if content.get('图片'):
        add_image(slide, content['图片'], 9.5, 1.5, 3.3, 4)


def generate_turning_point_slide(prs, content, colors):
    """转折点页"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 13.333, 7.5, fill_color=colors['secondary'])
    
    title = smart_get(content, '标题', '主标题') or '✨ 转折点'
    add_text_box(slide, title, 0.5, 0.3, 12.333, 0.8,
                 size=28, bold=True, color=colors['primary'], align=PP_ALIGN.CENTER)
    
    content_lines = [(k, v) for k, v in content.items()
                     if isinstance(v, str) and v.strip() and k not in ['视觉', '图片', '__tables__']]
    
    if content.get('__tables__'):
        _render_tables(content, slide, colors, x=0.5, y=1.4, w=7, h=4.5)
        y = 1.4
        for k, v in content_lines[:4]:
            add_text_box(slide, _format_line(k, v), 7.7, y, 5.3, 0.6, size=14, color=colors['text'])
            y += 0.7
    else:
        y = 1.5
        for k, v in content_lines[:5]:
            add_text_box(slide, _format_line(k, v), 0.5, y, 12.333, 0.6, size=16, color=colors['text'])
            y += 0.7
    
    q = smart_get(content, '提问', '核心问题')
    if q:
        add_text_box(slide, f"❓ {q}", 1, 5.5, 11.333, 0.6,
                     size=16, italic=True, color=colors['primary'], align=PP_ALIGN.CENTER)


def generate_success_case_slide(prs, content, colors, is_first=True):
    """成功案例页"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 13.333, 7.5, fill_color=colors['background'])
    
    title = smart_get(content, '标题', '核心方法', '成功示范', '成功案例', '主标题') or '成功案例'
    add_text_box(slide, f"✅ {title}", 0.5, 0.3, 12.333, 0.8,
                 size=28, bold=True, color=colors['primary'])
    
    content_lines = [(k, v) for k, v in content.items()
                     if isinstance(v, str) and v.strip() and k not in ['视觉', '图片', '__tables__']]
    
    if content.get('__tables__'):
        # 表格占左侧，文本占右侧
        _render_tables(content, slide, colors, x=0.5, y=1.3, w=7, h=5)
        y = 1.3
        for k, v in content_lines[:4]:
            color = colors['accent'] if '金句' in k else colors['text']
            add_text_box(slide, _format_line(k, v), 7.7, y, 5.3, 0.6, size=14, color=color)
            y += 0.7
    else:
        y = 1.3
        for k, v in content_lines[:5]:
            color = colors['accent'] if '金句' in k else colors['text']
            add_text_box(slide, _format_line(k, v), 0.5, y, 12.333, 0.6,
                         size=15, color=color)
            y += 0.7
    
    if content.get('图片'):
        add_image(slide, content['图片'], 9.5, 1.5, 3.3, 4)


def generate_method_framework_slide(prs, content, colors):
    """方法框架页"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 13.333, 7.5, fill_color=colors['background'])
    
    title = smart_get(content, '标题', '方法名称', '方法名', '框架名称', '主标题') or '方法框架'
    add_text_box(slide, title, 0.5, 0.3, 12.333, 0.8,
                 size=28, bold=True, color=colors['primary'])
    
    content_lines = [(k, v) for k, v in content.items()
                     if isinstance(v, str) and v.strip() and k not in ['视觉', '图片', '__tables__']]
    
    # 显示内容
    y = 1.3
    for k, v in content_lines[:5]:
        display_key = re.sub(r'^.{0,2}\s*', '', k)
        if len(v) > 100:
            add_text_box(slide, f"• {display_key}：{v[:100]}...", 0.5, y, 12.333, 0.7,
                         size=14, color=colors['text'])
        else:
            add_text_box(slide, f"• {display_key}：{v}", 0.5, y, 12.333, 0.6,
                         size=15, color=colors['text'])
        y += 0.7
    
    if content.get('图片'):
        add_image(slide, content['图片'], 9.5, 1.5, 3.3, 4)


def generate_method_detail_slide(prs, content, colors, is_first=True):
    """方法详解页"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 13.333, 7.5, fill_color=colors['background'])
    
    title = smart_get(content, '标题', '步骤标题', '方法名', '主标题') or (f"步骤{'一' if is_first else '二'}")
    add_text_box(slide, f"📌 {title}", 0.5, 0.3, 12.333, 0.8,
                 size=28, bold=True, color=colors['primary'])
    
    content_lines = [(k, v) for k, v in content.items()
                     if isinstance(v, str) and v.strip() and k not in ['视觉', '图片', '__tables__']]
    
    y = 1.3
    for k, v in content_lines[:6]:
        display_key = re.sub(r'^.{0,2}\s*', '', k)
        if len(v) > 100:
            add_text_box(slide, f"• {display_key}：{v[:100]}...", 0.5, y, 12.333, 0.7,
                         size=14, color=colors['text'])
        else:
            add_text_box(slide, f"• {display_key}：{v}", 0.5, y, 12.333, 0.6,
                         size=15, color=colors['text'])
        y += 0.7
    
    if content.get('图片'):
        add_image(slide, content['图片'], 9, 1.5, 3.8, 4)


def generate_action_plan_slide(prs, content, colors):
    """行动方案页"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 13.333, 7.5, fill_color=colors['background'])
    
    title = smart_get(content, '标题', '主标题') or '📋 行动方案'
    add_text_box(slide, title, 0.5, 0.3, 12.333, 0.8,
                 size=28, bold=True, color=colors['primary'])
    
    content_lines = [(k, v) for k, v in content.items()
                     if isinstance(v, str) and v.strip() and k not in ['视觉', '图片', '__tables__']]
    
    y = 1.3
    for k, v in content_lines[:6]:
        display_key = re.sub(r'^.{0,2}\s*', '', k)
        prefix = '•'
        color = colors['text']
        if '❌' in v or '误区' in v:
            color = (220, 38, 38)
        if len(v) > 100:
            add_text_box(slide, f"{prefix} {display_key}：{v[:100]}...", 0.5, y, 12.333, 0.7,
                         size=14, color=color)
        else:
            add_text_box(slide, f"{prefix} {display_key}：{v}", 0.5, y, 12.333, 0.6,
                         size=15, color=color)
        y += 0.7
    
    if content.get('图片'):
        add_image(slide, content['图片'], 9, 1.5, 3.8, 4)


def generate_memory_point_slide(prs, content, colors):
    """记忆点页"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 13.333, 7.5, fill_color=colors['backgroundDark'])
    
    add_text_box(slide, '🧠 核心记忆点', 0.5, 0.3, 12.333, 0.8,
                 size=28, bold=True, color=colors['accent'], align=PP_ALIGN.CENTER)
    
    # 金句
    if content.get('核心金句') or content.get('金句'):
        golden = content.get('核心金句') or content.get('金句')
        add_text_box(slide, f'"{golden}"', 1, 1.5, 11.333, 1.2,
                     size=24, bold=True, color=colors['textLight'],
                     font='Georgia', align=PP_ALIGN.CENTER)
    
    # 口诀
    if content.get('记忆口诀') or content.get('口诀'):
        rhyme = content.get('记忆口诀') or content.get('口诀')
        add_text_box(slide, f"📝 口诀：{rhyme}", 2, 3, 9.333, 0.8,
                     size=20, color=colors['accent'], align=PP_ALIGN.CENTER)
    
    # 方法名
    methods = []
    for key in ['方法一', '方法二', '方法名']:
        if content.get(key):
            methods.append(content[key])
    
    if methods:
        add_text_box(slide, '方法：' + ' | '.join(methods), 2, 4.2, 9.333, 0.6,
                     size=16, color=colors['secondary'], align=PP_ALIGN.CENTER)
    
    # 升华语
    if content.get('升华语') or content.get('总结语'):
        shenghua = content.get('升华语') or content.get('总结语')
        add_text_box(slide, f"✨ {shenghua}", 1, 5.5, 11.333, 0.8,
                     size=18, color=colors['textLight'], align=PP_ALIGN.CENTER)


def generate_closing_slide(prs, content, colors, course_info):
    """结尾页"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 13.333, 7.5, fill_color=colors['primary'])
    
    add_text_box(slide, '🎯 今日收获', 0.5, 0.5, 12.333, 0.8,
                 size=28, bold=True, color=colors['accent'], align=PP_ALIGN.CENTER)
    
    # 收获列表
    gains = []
    for key in ['收获1', '收获2', '收获3', '收获4', '今日收获']:
        if content.get(key):
            gains.append(f"✓ {content[key]}")
    
    for i, gain in enumerate(gains[:4]):
        y = 1.8 + i * 0.8
        add_text_box(slide, gain, 2, y, 9.333, 0.6,
                     size=18, color=colors['textLight'])
    
    # 课后行动
    if content.get('课后行动') or content.get('行动'):
        action = content.get('课后行动') or content.get('行动')
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 1.5, 5, 10.333, 1,
                   fill_color=colors['accent'])
        add_text_box(slide, f"🚀 {action}", 1.7, 5.1, 10, 0.8,
                     size=16, bold=True, color=colors['textLight'], align=PP_ALIGN.CENTER)
    
    # 感谢语
    add_text_box(slide, '感谢聆听！', 0.5, 6.3, 12.333, 0.5,
                 size=20, color=colors['secondary'], align=PP_ALIGN.CENTER)


def generate_default_slide(prs, title, content, colors):
    """默认页"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 13.333, 7.5, fill_color=colors['background'])
    
    add_text_box(slide, title, 0.5, 0.5, 12.333, 1,
                 size=28, bold=True, color=colors['primary'])
    add_text_box(slide, content, 0.5, 1.5, 12.333, 4,
                 size=16, color=colors['text'])


# ─────────────────────────────────────────────
#  主函数
# ─────────────────────────────────────────────

def generate_ppt(input_path, output_path, scheme=None):
    """生成 PPT"""
    print(f"📖 读取输入文件：{input_path}")
    
    with open(input_path, 'r', encoding='utf-8') as f:
        markdown = f.read()
    
    slides, course_info = parse_ppt_script(markdown)
    print(f"✅ 解析完成：{len(slides)} 页幻灯片")
    
    # 检测配色方案
    theme = scheme or detect_theme(course_info['title'], course_info['theory'])
    colors = COLOR_SCHEMES.get(theme, DEFAULT_SCHEME)
    print(f"🎨 配色方案：{theme}（主色：rgb{colors['primary']}）")
    
    # 创建演示文稿
    prs = create_presentation()
    
    # 生成幻灯片
    for slide_data in slides:
        num = slide_data['num']
        content = parse_key_value(slide_data['raw_content'])
        
        # 添加图片到内容
        for img in slide_data.get('images', []):
            if not content.get('图片'):
                content['图片'] = img['path']
        
        # 根据页码生成不同类型的幻灯片
        if num == 1:
            generate_cover_slide(prs, content, colors, course_info)
        elif num == 2:
            generate_outline_slide(prs, content, colors)
        elif num == 3:
            generate_pain_point_slide(prs, content, colors)
        elif num == 4:
            generate_theory_slide(prs, content, colors)
        elif num == 5:
            generate_fail_case_slide(prs, content, colors, True)
        elif num == 6:
            generate_fail_case_slide(prs, content, colors, False)
        elif num == 7:
            generate_turning_point_slide(prs, content, colors)
        elif num == 8:
            generate_success_case_slide(prs, content, colors, True)
        elif num == 9:
            generate_success_case_slide(prs, content, colors, False)
        elif num == 10:
            generate_method_framework_slide(prs, content, colors)
        elif num == 11:
            generate_method_detail_slide(prs, content, colors, True)
        elif num == 12:
            generate_method_detail_slide(prs, content, colors, False)
        elif num == 13:
            generate_action_plan_slide(prs, content, colors)
        elif num == 14:
            generate_memory_point_slide(prs, content, colors)
        elif num == 15:
            generate_closing_slide(prs, content, colors, course_info)
        else:
            generate_default_slide(prs, slide_data['title'], slide_data['raw_content'], colors)
    
    # 保存
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    prs.save(output_path)
    print(f"✅ PPT 生成完成：{output_path}")
    
    return output_path


if __name__ == '__main__':
    import argparse
    
    parser = argparse.ArgumentParser(description='课程 PPT 生成器 (python-pptx)')
    parser.add_argument('--input', '-i', required=True, help='输入的 PPT 脚本路径')
    parser.add_argument('--output', '-o', required=True, help='输出的 PPT 文件路径')
    parser.add_argument('--scheme', '-s', help='配色方案（可选）')
    
    args = parser.parse_args()
    generate_ppt(args.input, args.output, args.scheme)
