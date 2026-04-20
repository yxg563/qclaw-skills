#!/usr/bin/env python3
"""
从视频/音频文件提取文字
使用 OpenAI Whisper AI 自动语音识别

用法：
    python3 extract_text.py "<文件路径>" [--model <模型>] [--output <输出路径>]
    python3 extract_text.py "~/Downloads/录音.mp3"
    python3 extract_text.py "~/Desktop/视频.mp4" --model small
    python3 extract_text.py "~/视频.mp4" --model medium --list-voices

可用模型：tiny / base / small / medium / large-v3
"""
import sys
import os
import re
import argparse

def get_audio_from_video(video_path, audio_out_path=None):
    """从视频提取音频（保存为临时 mp3）"""
    import subprocess

    if audio_out_path is None:
        audio_out_path = video_path + '.audio.mp3'

    print(f"🎬 从视频提取音频 → {audio_out_path}")
    result = subprocess.run([
        'ffmpeg', '-y', '-i', video_path,
        '-vn', '-acodec', 'libmp3lame', '-q:a', '2',
        '-ar', '16000', '-ac', '1',
        audio_out_path
    ], capture_output=True, text=True)

    if result.returncode != 0:
        print(f"⚠️  ffmpeg 提取音频失败: {result.stderr[:200]}")
        # 尝试其他格式
        alt_path = video_path + '.audio.m4a'
        result2 = subprocess.run([
            'ffmpeg', '-y', '-i', video_path,
            '-vn', '-acodec', 'aac', '-b:a', '128k',
            '-ar', '16000', '-ac', '1',
            alt_path
        ], capture_output=True, text=True)
        if result2.returncode == 0:
            return alt_path
        raise RuntimeError(f"无法从视频提取音频: {result.stderr[:300]}")

    return audio_out_path


def get_duration(file_path):
    """获取媒体文件时长（秒）"""
    import subprocess, re
    # 优先用 ffprobe（完整路径）
    for exe in ['/usr/local/bin/ffprobe', 'ffprobe']:
        try:
            result = subprocess.run([exe, '-v', 'error',
                '-show_entries', 'format=duration',
                '-of', 'default=noprint_wrappers=1:nokey=1',
                file_path], capture_output=True, text=True, timeout=10)
            if result.returncode == 0 and result.stdout.strip():
                return float(result.stdout.strip())
        except Exception:
            pass
    # 备用：解析 ffmpeg -i 输出
    try:
        result = subprocess.run(['/usr/local/bin/ffmpeg' if os.path.exists('/usr/local/bin/ffmpeg') else 'ffmpeg',
            '-i', file_path], capture_output=True, text=True, timeout=10)
        m = re.search(r'Duration: (\d{2}):(\d{2}):(\d{2})\.(\d{2})', result.stderr)
        if m:
            h, mi, s, cs = map(int, m.groups())
            return h*3600 + mi*60 + s + cs/100
    except Exception:
        pass
    return 0


def format_duration(seconds):
    """格式化时长为 mm:ss"""
    m = int(seconds // 60)
    s = int(seconds % 60)
    return f"{m}分{s}秒"


def extract_text(file_path, model_name='base', output_path=None):
    """
    使用 Whisper 从媒体文件提取文字
    """
    import whisper
    import torch

    file_path = os.path.expanduser(file_path)

    if not os.path.exists(file_path):
        raise FileNotFoundError(f"文件不存在：{file_path}")

    # 文件大小检查
    size_mb = os.path.getsize(file_path) / (1024 * 1024)
    print(f"📁 文件：{file_path}")
    print(f"📦 大小：{size_mb:.1f} MB")

    # 获取时长
    duration = get_duration(file_path)
    if duration:
        print(f"⏱️  时长：{format_duration(duration)}")
    print()

    # ── 音频提取（如果是视频）───────────────────────────────────
    ext = os.path.splitext(file_path)[1].lower()
    audio_file = None

    if ext in ['.mp4', '.mov', '.avi', '.mkv', '.webm']:
        try:
            audio_file = get_audio_from_video(file_path)
            audio_path = audio_file
        except Exception as e:
            print(f"⚠️  视频转音频失败: {e}")
            print(f"   尝试直接使用原文件...")
            audio_path = file_path
    else:
        audio_path = file_path

    # ── 加载模型 ────────────────────────────────────────────────
    print(f"🤖 加载 Whisper 模型（{model_name}）...")

    # GPU 优先
    device = 'cuda' if torch.cuda.is_available() else 'cpu'
    if device == 'cuda':
        print(f"🚀 使用 GPU 加速")
    else:
        print(f"💻 使用 CPU 推理")

    model = whisper.load_model(model_name, device=device)
    print(f"✅ 模型加载完成\n")

    # ── 提取文字 ────────────────────────────────────────────────
    print(f"🔍 正在提取文字...")

    result = model.transcribe(
        audio_path,
        language='zh',
        task='transcribe',
        verbose=True,
        fp16=(device == 'cuda'),
    )

    full_text = result['text'].strip()

    # ── 整理输出 ────────────────────────────────────────────────
    if output_path is None:
        base_name = os.path.splitext(os.path.basename(file_path))[0]
        skill_dir = os.path.dirname(os.path.abspath(__file__))
        output_dir = os.path.join(skill_dir, 'output')
        os.makedirs(output_dir, exist_ok=True)
        output_path = os.path.join(output_dir, f"{base_name}-文字记录.txt")

    output_path = os.path.expanduser(output_path)

    # 写入结果
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(f"# 原始素材文字记录\n")
        f.write(f"# 来源文件：{os.path.basename(file_path)}\n")
        f.write(f"# 提取时间：\n")
        f.write(f"# 使用模型：Whisper {model_name}\n")
        f.write(f"# 时长：{format_duration(duration)}\n")
        f.write(f"---\n\n")
        f.write(full_text)

    # ── 打印摘要 ────────────────────────────────────────────────
    char_count = len(full_text)
    word_count = len(full_text.replace(' ', ''))
    print(f"\n✅ 文字提取完成！")
    print(f"   📝 字数：约 {word_count:,} 字")
    if duration:
        wpm = word_count / (duration / 60)
        print(f"   📊 语速：约 {wpm:.0f} 字/分钟")
    print(f"   💾 保存至：{output_path}")

    # ── 清理临时音频 ────────────────────────────────────────────
    if audio_file and audio_file != file_path and os.path.exists(audio_file):
        try:
            os.remove(audio_file)
        except:
            pass

    return output_path, full_text, word_count


def list_available_voices():
    """列出 edge-tts 可用音色（用于预览提示）"""
    try:
        import subprocess
        result = subprocess.run(['edge-tts', '--list-voices'],
                                capture_output=True, text=True, timeout=30)
        voices = [l for l in result.stdout.split('\n') if 'zh-CN' in l]
        print("🎙️  可用中文音色（edge-tts）：")
        for v in voices[:12]:
            print(f"   {v}")
    except Exception as e:
        print(f"⚠️  无法获取音色列表: {e}")


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description='从视频/音频提取文字（Whisper AI）')
    parser.add_argument('file', help='视频或音频文件路径')
    parser.add_argument('--model', '-m', default='base',
                        choices=['tiny', 'base', 'small', 'medium', 'large', 'large-v3'],
                        help='Whisper 模型（默认: base）')
    parser.add_argument('--output', '-o', help='输出 .txt 文件路径')
    parser.add_argument('--list-voices', action='store_true',
                        help='列出可用音色并退出')

    args = parser.parse_args()

    if args.list_voices:
        list_available_voices()
        sys.exit(0)

    try:
        path, text, count = extract_text(args.file, model_name=args.model,
                                         output_path=args.output)
        print(f"\n📄 提取内容预览（前500字）：")
        print("─" * 40)
        preview = text[:500]
        if len(text) > 500:
            preview += "..."
        print(preview)
        print("─" * 40)
    except Exception as e:
        print(f"❌ 提取失败: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)
