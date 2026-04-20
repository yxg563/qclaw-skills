---
name: course-video-pipeline
description: 课程视频全链路生产线：从内容原料一键生成 PPT、口播稿、并合成最终视频。触发场景：(1) 用户说"生成课程PPT"或"制作课程视频"；(2) 用户提供了课程内容/讲稿/大纲，要求生成对应PPT；(3) 用户要求生成口播稿/配音稿；(4) 用户要求把PPT和音频合成为视频；(5) 用户说"帮我做一门课的视频"。关键词：课程视频, PPT生成, 口播稿, 讲稿生成, 课件事, 教学视频, 录制脚本, 视频合成, PPT+口播, 教学设计.
---

# course-video-pipeline

## 技能概述

将**课程内容原料**一键转化为**可录制视频**的完整流水线：
- 📝 生成 PPT（逐页内容脚本 + 设计建议）
- 🎙️ 生成口播稿（五段式教学讲稿）
- 🎬 合成视频（PPT截图 + 配音 → MP4）

**输出文件：**
- `output/[课程名]/ppt/[课程名]-ppt.md` — PPT 分页内容脚本
- `output/[课程名]/script/[课程名]-口播稿.md` — 口播讲稿
- `output/[课程名]/video/[课程名].mp4` — 最终视频文件

---

## 核心流程（5步）

### 第1步：收集课程信息

向用户收集以下信息：

| 字段 | 说明 | 示例 |
|------|------|------|
| 课程名称 | 总课程名称 | 《顶尖职场心态修炼》 |
| 本节标题 | 本节课标题 | 模块一 L2: 为什么努力≠价值？ |
| 目标学员 | 学员画像+痛点 | 0-3年职场新人，做事凭感觉 |
| KSD目标 | 学完能 Know/Do 什么 | 能分辨任务思维与结果思维 |
| 原始资料 | 讲稿/大纲/知识点 | 任务≠结果、职责≠结果等 |
| PPT文件（可选） | 如已有PPT，上传路径 | ~/Desktop/课件.pptx |

### 第2步：生成 PPT 内容脚本

根据 [references/ppt-template.md](references/ppt-template.md) 的格式要求，生成**逐页 PPT 内容脚本**：

```
幻灯片 1：[封面页]
PPT内容：
* 主标题：xxx
* 副标题：xxx
* 教师信息：[讲师姓名]

幻灯片 2：[本节目标]
PPT内容：
* [目标1]
* [目标2]
...
```

**通用页数结构：**
- 幻灯片 1：封面页
- 幻灯片 2：本节目标
- 幻灯片 3-N-2：知识点页（每个知识点1-2页）
- 幻灯片 N-1：总结/课后任务
- 幻灯片 N：Q&A / 结束页

### 第3步：生成口播稿

根据 [references/script-template.md](references/script-template.md) 的**五段式结构**，生成完整口播稿：

1. **开场钩子** (Hook, ~1-2分钟)
2. **核心讲解** (Concept, ~10-15分钟)
3. **实操演示** (Demo, ~5-8分钟)
4. **本节小结** (CCA: Check + Call-to-Action)
5. **下节预告** (Next, ~30秒)

**口播稿中必须包含：**
- `[PPT重点：xxx]` — 对应哪页PPT
- `[口播停顿：留白X秒]`
- `[屏幕动画：xxx描述]`

### 第4步：制作 PPT 文件

**方法A（有现成PPT）：**
```bash
# 提取PPT内容
python -m markitdown 课件.pptx > ppt_content.md
# 对照口播稿，修改对应页面内容
```

**方法B（无PPT，需生成）：**
使用 pptxgenjs 从头生成 PPT，参考 [references/ppt-template.md](references/ppt-template.md)：

```bash
# 安装依赖
npm install -g pptxgenjs

# 生成PPT（需先准备 slide_data.js 数据）
node scripts/ppt_generator.js
```

### 第5步：合成视频

将 PPT + 口播音频合成为 MP4，参考 [references/video-production.md](references/video-production.md)：

**步骤：**
```bash
# 1. PPT导出为PDF
python /Applications/LibreOffice.app/Contents/MacOS/soffice \
  --headless --convert-to pdf output.pptx

# 2. PDF转图片序列
pdftoppm -jpeg -r 150 output.pdf slide

# 3. 获取音频时长
ffprobe -i audio.mp3 -show_entries format=duration -v quiet -of csv="p=0"

# 4. 按音频时长导出对应数量图片
# 5. 用FFmpeg合成视频
ffmpeg -framerate 1 -i slide-%03d.jpg -i audio.mp3 \
  -c:v libx264 -pix_fmt yuv420p -shortest output.mp4
```

详细命令见 [references/video-production.md](references/video-production.md)。

---

## 依赖环境

```bash
# Node.js（生成PPT）
npm install -g pptxgenjs

# FFmpeg（合成视频）
# macOS: brew install ffmpeg

# LibreOffice（PPT转PDF）
# macOS: brew install --cask libreoffice

# Python（辅助处理）
pip install markitdown Pillow
```

---

## 注意事项

1. **PPT内容必须简洁**：只保留关键词/短句，严禁大段文字
2. **口播稿必须口语化**：用短句，避免书面语
3. **制作提示不能少**：每份口播稿至少3处 `[PPT重点/停顿/动画]` 标注
4. **视频分辨率**：统一使用 1080x1920（竖屏9:16）或 1920x1080（横屏16:9）
5. **先内容后设计**：先生成脚本确认无误，再制作PPT和视频
