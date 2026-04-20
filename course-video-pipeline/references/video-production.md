# 视频合成制作指南

## 工具链

| 步骤 | 工具 | 说明 |
|------|------|------|
| PPT → PDF | LibreOffice | 跨平台，无需安装MS Office |
| PDF → 图片 | pdftoppm（poppler） | 按页拆分图片 |
| 音频生成 | inference.sh TTS（`infsh`） | 文字转语音 |
| 图片 + 音频 → 视频 | FFmpeg | 最终合成 |

---

## 完整合成流程

### Step 1：准备 PPT

将 PPT 文件转换为 PDF：
```bash
# 方法A：使用 LibreOffice（自动处理中文）
python3 /Applications/LibreOffice.app/Contents/MacOS/soffice \
  --headless --convert-to pdf --outdir ./output ./input.pptx

# 方法B：如果 soffice 不在默认路径，查找它
find /Applications/LibreOffice*.app -name soffice 2>/dev/null
```

### Step 2：PDF 转换为图片序列

```bash
# 每页一张图，JPEG 格式，150 DPI
pdftoppm -jpeg -r 150 input.pdf slide

# 或 PNG 格式
pdftoppm -png -r 150 input.pdf slide

# 结果生成：slide-001.jpg, slide-002.jpg, ...
```

### Step 3：生成口播音频（用 infsh TTS）

```bash
# 登录后使用（确保已 infsh login）
infsh app run falai/kokoro-tts --input '{
  "text": "学员好，欢迎来到今天的课程...",
  "voice": "af_bella"
}'
```

或使用其他 TTS 服务（ElevenLabs、Azure TTS 等），将口播稿转为 MP3 文件。

### Step 4：获取音频时长

```bash
ffprobe -i audio.mp3 -show_entries format=duration \
  -v quiet -of csv="p=0"
```

### Step 5：计算图片切换节奏

| 口播总时长 | 建议每张图片停留 | 说明 |
|-----------|----------------|------|
| 3-5分钟 | 15-20秒/张 | 标准课程 |
| 5-10分钟 | 20-30秒/张 | 深度讲解 |
| 10-20分钟 | 30-45秒/张 | 长视频 |

**自动计算脚本：**
```bash
# 计算图片数量（每张停留15秒）
AUDIO_DURATION=$(ffprobe -i audio.mp3 -show_entries format=duration \
  -v quiet -of csv="p=0")
NUM_SLIDES=$(python3 -c "print(int($AUDIO_DURATION / 15) + 1)")
echo "建议幻灯片数：$NUM_SLIDES"
```

### Step 6：合成视频

**标准合成（MP4）：**
```bash
ffmpeg -y \
  -framerate 1/15 \          # 每张图15秒（1/15 fps）
  -i slide-%03d.jpg \        # 图片序列
  -i audio.mp3 \             # 音频
  -c:v libx264 \             # H.264 编码
  -pix_fmt yuv420p \         # 兼容性
  -vf "scale=1920:1080" \   # 输出分辨率（横屏）
  -shortest \               # 以短者为准
  output.mp4
```

**竖屏 9:16（短视频）：**
```bash
ffmpeg -y \
  -framerate 1/15 \
  -i slide-%03d.jpg \
  -i audio.mp3 \
  -c:v libx264 \
  -pix_fmt yuv420p \
  -vf "scale=1080:1920" \    # 竖屏分辨率
  -shortest \
  output_vertical.mp4
```

**高质量输出：**
```bash
ffmpeg -y \
  -framerate 1/15 \
  -i slide-%03d.jpg \
  -i audio.mp3 \
  -c:v libx264 -crf 18 -preset slow \
  -pix_fmt yuv420p \
  -vf "scale=1920:1080:force_original_aspect_ratio=decrease,pad=1920:1080:(ow-iw)/2:(oh-ih)/2" \
  -shortest \
  output_hq.mp4
```

---

## 一键合成脚本

将以下内容保存为 `scripts/video_merge.sh`：

```bash
#!/bin/bash
# video_merge.sh — PPT图片 + 音频 → 视频

AUDIO_FILE="${1:-audio.mp3}"
IMAGE_PATTERN="${2:-slide-%03d.jpg}"
DURATION="${3:-15}"
OUTPUT="${4:-output.mp4}"

ffmpeg -y \
  -framerate 1/"$DURATION" \
  -i "$IMAGE_PATTERN" \
  -i "$AUDIO_FILE" \
  -c:v libx264 -pix_fmt yuv420p \
  -shortest \
  "$OUTPUT"

echo "✅ 视频已生成：$OUTPUT"
```

使用方法：
```bash
chmod +x scripts/video_merge.sh
./scripts/video_merge.sh audio.mp3 slide-%03d.jpg 15 course.mp4
```

---

## 常见问题

| 问题 | 解决 |
|------|------|
| 图片数量 > 音频需要 | 在图片序列末尾添加重复最后一帧 |
| 图片数量 < 音频需要 | 复制图片填补，或减少每张停留时间 |
| 中文乱码 | 使用 `LANG=zh_CN.UTF-8` 运行 LibreOffice |
| 视频过大 | 添加 `-crf 23 -preset fast` 压缩 |
| 音频比图片短 | 用 `-loop 1` 循环图片，或截断音频 |
