#!/bin/bash
# ============================================================================
# 课程视频一键生成脚本  v2.0
# 
# 用法：
#   ./generate_video.sh <课程名称> [选项]
#
# 示例：
#   ./generate_video.sh "奖罚必须以业绩考评为依据"
#   ./generate_video.sh "奖罚必须以业绩考评为依据" --voice zh-CN-YunyangNeural
#
# 关键改进 v2.0：
#   1. 逐页生成音频 → 精确对齐
#   2. 清理 markdown 格式符号 → TTS 不读出"**"等符号
#   3. 支持音色选择 → 6种中文音色可选
# ============================================================================

set -e

RED='\033[0;31m'
GREEN='\033[0;32m'
YELLOW='\033[1;33m'
BLUE='\033[0;34m'
CYAN='\033[0;36m'
NC='\033[0m'

COURSE_NAME="${1:-课程}"
VOICE="${2#--voice }"
[[ "$VOICE" == "$1" ]] && VOICE="zh-CN-XiaoxiaoNeural"
[[ "$VOICE" == "--voice" ]] && VOICE="zh-CN-XiaoxiaoNeural"

WORKSPACE="$HOME/.qclaw/workspace"
OUTPUT_DIR="$WORKSPACE/output/$COURSE_NAME"
VIDEO_DIR="$OUTPUT_DIR/video"
mkdir -p "$VIDEO_DIR"

# 音色名称映射
declare -A VOICE_NAMES
VOICE_NAMES=(
  ["zh-CN-XiaoxiaoNeural"]="晓晓（女声）"
  ["zh-CN-XiaoyiNeural"]="晓伊（女声）"
  ["zh-CN-YunjianNeural"]="云健（男声）"
  ["zh-CN-YunxiNeural"]="云希（男声）"
  ["zh-CN-YunxiaNeural"]="云夏（男声）"
  ["zh-CN-YunyangNeural"]="云扬（男声）"
)

VOICE_NAME="${VOICE_NAMES[$VOICE]:-$VOICE}"

echo -e "${BLUE}═══════════════════════════════════════════════${NC}"
echo -e "${BLUE}🎬  课程视频生成器 v2.0${NC}"
echo -e "${BLUE}═══════════════════════════════════════════════${NC}"
echo -e "  课程：${YELLOW}$COURSE_NAME${NC}"
echo -e "  音色：${CYAN}$VOICE_NAME${NC}"
echo ""

# ─────────────────────────────────────────────
#  Step 0: 检查依赖
# ─────────────────────────────────────────────
echo -e "${BLUE}📋 检查依赖环境...${NC}"

check_cmd() { command -v $1 &>/dev/null; }

DEPS_OK=true
check_cmd node       || { echo -e "${RED}❌ 缺少 Node.js${NC}"; DEPS_OK=false; }
check_cmd ffmpeg     || { echo -e "${RED}❌ 缺少 FFmpeg${NC}"; DEPS_OK=false; }
check_cmd pdftoppm   || { echo -e "${RED}❌ 缺少 poppler (pdftoppm)${NC}"; DEPS_OK=false; }

if [[ ! -f "/Applications/LibreOffice.app/Contents/MacOS/soffice" ]]; then
  echo -e "${RED}❌ 缺少 LibreOffice${NC}"; DEPS_OK=false
fi

python3 -c "import edge_tts" 2>/dev/null || {
  echo -e "${RED}❌ 缺少 edge-tts${NC}"; DEPS_OK=false
}

[[ "$DEPS_OK" == "false" ]] && exit 1
echo -e "${GREEN}✅ 依赖检查通过${NC}"
echo ""

# ─────────────────────────────────────────────
#  Step 1: 找输入文件
# ─────────────────────────────────────────────
echo -e "${BLUE}📂 查找课程内容文件...${NC}"

PPT_FILE="$OUTPUT_DIR/ppt/$COURSE_NAME-课件.pptx"
SCRIPT_FILE="$OUTPUT_DIR/script/$COURSE_NAME-口播稿.md"

# 如果 PPT 还没生成，先生成
if [[ ! -f "$PPT_FILE" ]]; then
  PPT_SCRIPT="$OUTPUT_DIR/ppt/$COURSE_NAME-ppt.md"
  if [[ -f "$PPT_SCRIPT" ]]; then
    echo -e "${YELLOW}⚠️  课件未生成，正在生成 PPT...${NC}"
    cd ~/.qclaw/skills/ppt-course/scripts
    node generate_pptx.js --input "$PPT_SCRIPT" --output "$PPT_FILE"
    echo -e "${GREEN}✅ PPT 课件生成完成${NC}"
  else
    echo -e "${RED}❌ 找不到 PPT 文件，请先运行 course-maker${NC}"
    exit 1
  fi
fi

if [[ ! -f "$SCRIPT_FILE" ]]; then
  echo -e "${RED}❌ 找不到口播稿：$SCRIPT_FILE${NC}"
  exit 1
fi

echo -e "${GREEN}✅ 文件就绪${NC}"
echo ""

# ─────────────────────────────────────────────
#  Step 2: PPT → PDF → 图片序列
# ─────────────────────────────────────────────
echo -e "${BLUE}🖼️  PPT → 图片序列...${NC}"

export LANG=zh_CN.UTF-8
export LC_ALL=zh_CN.UTF-8

/Applications/LibreOffice.app/Contents/MacOS/soffice \
  --headless --convert-to pdf \
  --outdir "$VIDEO_DIR" "$PPT_FILE" 2>/dev/null

PDF_FILE="$VIDEO_DIR/$COURSE_NAME-课件.pdf"
if [[ ! -f "$PDF_FILE" ]]; then
  echo -e "${RED}❌ PDF 转换失败${NC}"; exit 1
fi

# PDF → 图片（两位数编号：slide-01.jpg, slide-02.jpg...）
rm -f "$VIDEO_DIR/slide-"*.jpg
pdftoppm -jpeg -r 150 "$PDF_FILE" "$VIDEO_DIR/slide"
mv "$VIDEO_DIR/slide-1.jpg" "$VIDEO_DIR/slide-01.jpg" 2>/dev/null || true

IMG_COUNT=$(ls "$VIDEO_DIR/slide-"*.jpg 2>/dev/null | wc -l | tr -d ' ')
echo -e "${GREEN}✅ 已生成 $IMG_COUNT 张幻灯片图片${NC}"
echo ""

# ─────────────────────────────────────────────
#  Step 3: 解析口播稿 → 逐页清理文本
# ─────────────────────────────────────────────
echo -e "${BLUE}📝 解析口播稿 → 逐页清理...${NC}"

SCRIPT_DIR="$OUTPUT_DIR/script"
rm -f "$SCRIPT_DIR/page_*.txt"

# 读取原始口播稿
RAW=$(cat "$SCRIPT_FILE")

# 清理所有 markdown 格式符号
# 1. 移除 **加粗** 中的星号，保留文字
CLEANED=$(echo "$RAW" | sed 's/\*\*(.*?)\*\*/\1/g')
# 2. 移除标题标记
CLEANED=$(echo "$CLEANED" | sed 's/^#{1,6}\s*//g')
# 3. 移除引用标记
CLEANED=$(echo "$CLEANED" | sed 's/^>\s*//g')
# 4. 移除分隔线
CLEANED=$(echo "$CLEANED" | sed 's/^-\{3,\}$//g' | sed 's/^\*\{3,\}$//g')
# 5. 移除列表标记
CLEANED=$(echo "$CLEANED" | sed 's/^[\*\-\+]\s*//g')
# 6. 移除标注标签
CLEANED=$(echo "$CLEANED" | sed 's/\[PPT重点[^\]]*\]//g' | sed 's/\[口播停顿[^\]]*\]//g' | sed 's/\[屏幕动画[^\]]*\]//g')

# 按 ## 第X页 切分
echo "$CLEANED" | awk '
  BEGIN { page = 0; buffer = "" }
  /^第[0-9]+页/ {
    if (page > 0 && buffer != "") {
      gsub(/^[ \t]+/, "", buffer)
      gsub(/[ \t]+$/, "", buffer)
      gsub(/\n{3,}/, "\n\n", buffer)
      if (buffer != "") {
        fname = sprintf("%s/page_%02d.txt", dir, page)
        print buffer > fname
        close(fname)
      }
    }
    match($0, /第([0-9]+)页/, arr)
    page = arr[1] + 0
    buffer = ""
    sub(/^[^：]+：.+\n?/, "", buffer)
    next
  }
  page > 0 { buffer = buffer "\n" $0 }
  END {
    if (page > 0 && buffer != "") {
      gsub(/^[ \t\n]+/, "", buffer)
      gsub(/[ \t\n]+$/, "", buffer)
      gsub(/\n{3,}/, "\n\n", buffer)
      if (buffer != "") {
        fname = sprintf("%s/page_%02d.txt", dir, page)
        print buffer > fname
      }
    }
  }
' dir="$SCRIPT_DIR"

# 另一种更可靠的切分方式：用 Python
python3 << 'PYEOF'
import re, os

script_dir = os.environ.get('SCRIPT_DIR', '/tmp')
script_file = os.environ.get('SCRIPT_FILE', '')

with open(script_file, 'r', encoding='utf-8') as f:
    raw = f.read()

# 清理 markdown 符号
cleaned = re.sub(r'\*\*(.*?)\*\*', r'\1', raw)
cleaned = re.sub(r'^#{1,6}\s*', '', cleaned, flags=re.MULTILINE)
cleaned = re.sub(r'^>\s*', '', cleaned, flags=re.MULTILINE)
cleaned = re.sub(r'^(-{3,}|\*{3,})$', '', cleaned, flags=re.MULTILINE)
cleaned = re.sub(r'^[\*\-\+]\s+', '', cleaned, flags=re.MULTILINE)
cleaned = re.sub(r'\[PPT重点[^\]]*\]', '', cleaned)
cleaned = re.sub(r'\[口播停顿[^\]]*\]', '', cleaned)
cleaned = re.sub(r'\[屏幕动画[^\]]*\]', '', cleaned)

# 按 ## 第X页 切分
parts = re.split(r'##\s*第(\d+)页', cleaned)
# parts[0] = 标题/前言, parts[1]=页码, parts[2]=内容, ...

# 清理每页的页码标注（如"（封面）""（课程大纲）"）
for i in range(1, len(parts)):
    page_num = parts[i]  # 奇数索引是页码
    if i + 1 < len(parts):
        content = parts[i + 1].strip()
        if not content:
            continue
        # 移除页码提示（如"（核心理论）""（课程大纲）"）
        content = re.sub(r'（[^）]{0,30}）', '', content)
        content = re.sub(r'\n{3,}', '\n\n', content)
        content = content.strip()
        
        if not content:
            continue
        
        out_file = f"{script_dir}/page_{int(page_num):02d}.txt"
        with open(out_file, 'w', encoding='utf-8') as f:
            f.write(content)

PYEOF

PAGE_COUNT=$(ls "$SCRIPT_DIR"/page_*.txt 2>/dev/null | wc -l | tr -d ' ')
echo -e "${GREEN}✅ 口播稿已切分为 $PAGE_COUNT 页并清理完成${NC}"
echo ""

# ─────────────────────────────────────────────
#  Step 4: 逐页生成音频（edge-tts）
# ─────────────────────────────────────────────
echo -e "${BLUE}🎙️  生成逐页音频（$VOICE_NAME）...${NC}"

python3 << PYEOF
import asyncio, edge_tts, subprocess, os

script_dir = os.environ.get('SCRIPT_DIR', '/tmp')
video_dir = os.environ.get('VIDEO_DIR', '/tmp')
voice = os.environ.get('VOICE', 'zh-CN-XiaoxiaoNeural')

async def main():
    import glob
    pages = sorted(glob.glob(f"{script_dir}/page_*.txt"))
    for i, pfile in enumerate(pages, 1):
        with open(pfile, 'r', encoding='utf-8') as f:
            text = f.read().strip()
        if not text:
            continue
        mp3_file = f"{video_dir}/audio_page_{i:02d}.mp3"
        print(f"  第{i:2d}页: {len(text)}字...")
        communicate = edge_tts.Communicate(text, voice, rate="-5%")
        await communicate.save(mp3_file)
        result = subprocess.run(['ffmpeg', '-i', mp3_file, '-hide_banner'],
                                capture_output=True, text=True)
        dur = next((l.split('Duration: ')[1].split(',')[0]
                     for l in result.stderr.split('\n') if 'Duration' in l), '?')
        print(f"         → {dur}")

asyncio.run(main())
print("\n✅ 音频生成完成")
PYEOF

AUDIO_COUNT=$(ls "$VIDEO_DIR"/audio_page_*.mp3 2>/dev/null | wc -l | tr -d ' ')
echo -e "${GREEN}✅ 生成了 $AUDIO_COUNT 个音频文件${NC}"
echo ""

# ─────────────────────────────────────────────
#  Step 5: 逐页生成视频片段 → 合并
# ─────────────────────────────────────────────
echo -e "${BLUE}🎬 逐页生成视频片段...${NC}"

cd "$VIDEO_DIR"
for i in $(seq -w 1 15); do
    AUDIO="audio_page_$i.mp3"
    IMG="slide-$i.jpg"
    SEG="segment_$i.mp4"
    
    if [[ -f "$AUDIO" && -f "$IMG" ]]; then
        echo -n "  第$i页... "
        ffmpeg -y -loglevel error \
          -loop 1 -i "$IMG" \
          -i "$AUDIO" \
          -vf "scale=1920:1080,format=yuv420p" \
          -c:v libx264 -tune stillimage \
          -c:a aac -b:a 128k \
          -shortest "$SEG" 2>/dev/null
        echo "✅"
    else
        echo -e "  ${YELLOW}第$i页：缺少文件（跳过）${NC}"
    fi
done

echo ""
echo -e "${BLUE}📦 合并所有片段...${NC}"

# 创建合并列表
rm -f merge_list.txt
for i in $(seq -w 1 15); do
    if [[ -f "segment_$i.mp4" ]]; then
        echo "file 'segment_$i.mp4'"
    fi
done > merge_list.txt

SEG_COUNT=$(grep -c "file" merge_list.txt)
echo -e "  共 $SEG_COUNT 个片段待合并"

ffmpeg -y -f concat -safe 0 -i merge_list.txt \
  -c copy "$COURSE_NAME-正式版.mp4" 2>/dev/null

# ─────────────────────────────────────────────
#  Step 6: 完成
# ─────────────────────────────────────────────
if [[ -f "$COURSE_NAME-正式版.mp4" ]]; then
    VIDEO_FILE="$VIDEO_DIR/$COURSE_NAME-正式版.mp4"
    DURATION=$(ffprobe -i "$VIDEO_FILE" -show_entries format=duration \
                -v quiet -of csv="p=0")
    SECS=${DURATION%.*}
    MINUTES=$((SECS / 60))
    SECS=$((SECS % 60))
    SIZE=$(du -h "$VIDEO_FILE" | cut -f1)
    
    echo ""
    echo -e "${GREEN}═══════════════════════════════════════════════${NC}"
    echo -e "${GREEN}✅ 课程视频生成完成！${NC}"
    echo -e "${GREEN}═══════════════════════════════════════════════${NC}"
    echo ""
    echo -e "  📁 文件：${YELLOW}$VIDEO_FILE${NC}"
    echo -e "  ⏱️  时长：${YELLOW}${MINUTES}分${SECS}秒${NC}"
    echo -e "  📦 大小：${YELLOW}$SIZE${NC}"
    echo -e "  🎙️  音色：${CYAN}$VOICE_NAME${NC}"
    echo ""
    echo -e "${BLUE}💡 可用以下命令打开：${NC}"
    echo -e "   open \"$VIDEO_FILE\""
else
    echo -e "${RED}❌ 视频生成失败${NC}"
    exit 1
fi
