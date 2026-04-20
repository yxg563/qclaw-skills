---
name: pptx-audit
description: PPTX 审计与内容完整性检查。生成 PPT 后自动触发，检查所有幻灯片是否内容完整、无空白页、标题页无内容流失。触发场景：生成PPT后检查、修复PPT空白页、PPT质检。
---

# PPTX 审计技能

## 技能概述

检查 PPTX 文件中所有幻灯片的内容完整性，自动识别：
- ❌ **空白页**：无任何形状元素的空幻灯片
- ⚠️ **仅有标题**：标题存在但无实质性内容
- ⚠️ **内容偏少**：内容字数低于合理阈值

## 触发场景

> 生成PPT后检查 / PPT空白页 / PPT质检 / 检查PPT内容 / 审计PPT

## 工作流程

### 第一步：执行审计脚本

```bash
python3 ~/.qclaw/skills/pptx-audit/scripts/audit_pptx.py <pptx文件路径>
```

### 第二步：解读结果

| 状态 | 含义 | 处理建议 |
|------|------|---------|
| ✅ 正常 | 内容完整 | 无需处理 |
| ❌ 空白页 | 无形状元素 | 删除或重建该页 |
| ⚠️ 仅标题 | 无正文内容 | 填充详细内容 |
| ⚠️ 内容偏少 | 字数 < 50 | 补充内容 |

### 第三步：修复问题页

使用 python-pptx 修复：
```python
from pptx import Presentation
from pptx.util import Pt, Inches
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

prs = Presentation('file.pptx')
# 操作 prs.slides[i] 添加内容
prs.save('file.pptx')
```

### 第四步：复审

修复后再次运行审计脚本，确认所有页面达标。

## 审计标准

| 检查维度 | 阈值 | 说明 |
|---------|------|------|
| 形状数量 | ≥ 1 | 至少有一个形状元素 |
| 文字字数 | ≥ 30 字 | 包含标题+正文合计 |
| 文本条数 | ≥ 2 条 | 至少2个独立文本段落 |

## 注意事项

- 封面页（第1页）允许以标题为主，但应有副标题或装饰元素
- 转折页（第6-7页）可用短语+视觉元素，内容精炼即可
- 对比页、列表页应包含具体文字描述，不能只显示标签
