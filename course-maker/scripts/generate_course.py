#!/usr/bin/env python3
"""
做课通 - 课程大纲与口播稿生成器
用法：
  python3 generate_course.py --title "课程标题" --theory "核心理论" \\
    --material "原始素材" --duration "20分钟" --audience "目标学员"
"""

import argparse
import re
import os
import textwrap
from datetime import datetime

# ─────────────────────────────────────────────
#  PPT 15页结构模板
# ─────────────────────────────────────────────
PPT_TEMPLATE = """# 《{title}》— PPT 内容脚本

**课程主题：** {title}
**目标学员：** {audience}
**课程时长：** {duration}
**核心理论：** {theory}

---

## 幻灯片 1：封面页
**PPT内容：**
- 主标题：{title}
- 副标题：{subtitle}
- 讲师：资深课程导师
- 视觉：简洁深色背景 + 主题意象图

---

## 幻灯片 2：课程大纲
**PPT内容：**
- ① 痛点引入：{pain_point_summary}
- ② 核心理论：{theory}
- ③ 失败案例：{fail_case_name}
- ④ 成功案例：{success_case_name}
- ⑤ 方法拆解：{method_name}
- ⑥ 行动方案：{action_plan_name}
- 视觉：目录编号 + 图标，简洁清晰

---

## 幻灯片 3：痛点引入 Hook
**PPT内容：**
- 大字共鸣问句："{pain_question}"
- 副文：{pain_description}
- 底部列举：{pain_examples}
- 视觉：大字居中，情绪共鸣，深色背景

---

## 幻灯片 4：核心理论引入
**PPT内容：**
- 理论名称（大字加粗）：{theory}
- 一句话定义：{theory_definition}
- 核心比喻（大字）："{theory_metaphor}"
- 底部：{theory_insight}
- 视觉：理论名 + 比喻图示，层层递进

---

## 幻灯片 5：失败案例 Part 1
**PPT内容：**
- 案例标题：{fail_case_name}
- 场景/背景：{fail_scene}
- 核心对话：
  > "{fail_dialogue_1}"
  > "{fail_dialogue_2}"
- 结果：{fail_result}
- 视觉：灰色调，压抑感，故事感强

---

## 幻灯片 6：失败案例 Part 2
**PPT内容：**
- 标题：失败案例的代价
- 打击描述：{fail_impact}
- 内心独白："{fail_inner_voice}"
- 结果：{fail_consequence}
- 底部提问："{fail_question}"
- 视觉：下坠曲线，红色调，触底感

---

## 幻灯片 7：转折点引入
**PPT内容：**
- 标题（居中大字）：但他没有放弃
- 三个关键词：{turning_keywords}
- 过渡语：接下来，他做了一件……的事
- 视觉：黑暗中出现一束光，励志转折

---

## 幻灯片 8：成功案例 Part 1
**PPT内容：**
- 标题：{success_case_name}
- 核心方法：{success_method}
- 过程描述：{success_process}
- 关键变化：{success_change}
- 视觉：积极风格，励志动感

---

## 幻灯片 9：成功案例 Part 2 — 对比总结
**PPT内容：**

| 失败时 | 成功后 |
|--------|--------|
| {fail_trait_1} | {success_trait_1} |
| {fail_trait_2} | {success_trait_2} |
| {fail_trait_3} | {success_trait_3} |
| {fail_trait_4} | {success_trait_4} |

- 金句（底部）："{success_golden_line}"
- 视觉：左右对比，左灰右金

---

## 幻灯片 10：方法拆解 — 核心框架
**PPT内容：**
- 方法名称：{method_name}
- 步骤1：{step1_name} — {step1_desc}
- 步骤2：{step2_name} — {step2_desc}
- 步骤3：{step3_name} — {step3_desc}
- 步骤4：{step4_name} — {step4_desc}
- 视觉：流程图/阶梯图，步骤清晰递进

---

## 幻灯片 11：方法拆解 — 步骤详解1
**PPT内容：**
- 步骤详解：{step_detail_title_1}
- 操作要点：{step_detail_points_1}
- 常见误区：{step_detail_mistake_1}
- 视觉：图标 + 文字组合

---

## 幻灯片 12：方法拆解 — 步骤详解2
**PPT内容：**
- 步骤详解：{step_detail_title_2}
- 操作要点：{step_detail_points_2}
- 常见误区：{step_detail_mistake_2}
- 视觉：蓄力跃栏动感画面

---

## 幻灯片 13：行动方案
**PPT内容：**
- 方案名称：{action_plan_name}
- 第1-10天：{action_phase1}
- 第11-20天：{action_phase2}
- 第21-30天：{action_phase3}
- 核心原则："{action_principle}"
- 视觉：时间轴/打卡表，日历感

---

## 幻灯片 14：记忆点 — 金句与口诀
**PPT内容：**
- 核心金句（大字金色）："{golden_sentence}"
- 记忆口诀（四字诀）：{memorable_acronym}
- 方法名：{method_name}
- 升华语：{sublimation_sentence}
- 视觉：深色背景，金句居中发光

---

## 幻灯片 15：课后行动 + 升华
**PPT内容：**
- 今日收获 Check：
  ✅ {check1}
  ✅ {check2}
  ✅ {check3}
- 课后行动：{homework_action}
- 升华赋能语："{final_inspirational_sentence}"
- 下节预告：{next_preview}
- 视觉：阳光明亮背景，行动感，赋能感

---

*PPT页数：共 15 页 | 建议分辨率：1920×1080（横屏）*
"""


# ─────────────────────────────────────────────
#  口播稿模板（15段，对应15页PPT）
# ─────────────────────────────────────────────
SCRIPT_TEMPLATE = """# 《{title}》— 逐字口播稿

**总时长：** {duration}（约 {word_count} 字）
**语速参考：** 100 字/分钟
**风格：** 口语流畅，像面对面分享，善用停顿和设问

---

## 【幻灯片 1：封面页】

{p1_script}

---

## 【幻灯片 2：课程大纲】

{p2_script}

---

## 【幻灯片 3：痛点引入】

{p3_script}

---

## 【幻灯片 4：核心理论引入】

{p4_script}

---

## 【幻灯片 5：失败案例 Part 1】

{p5_script}

---

## 【幻灯片 6：失败案例 Part 2】

{p6_script}

---

## 【幻灯片 7：转折点引入】

{p7_script}

---

## 【幻灯片 8：成功案例 Part 1】

{p8_script}

---

## 【幻灯片 9：成功案例 Part 2 — 对比总结】

{p9_script}

---

## 【幻灯片 10：方法拆解 — 核心框架】

{p10_script}

---

## 【幻灯片 11：方法拆解 — 步骤详解1】

{p11_script}

---

## 【幻灯片 12：方法拆解 — 步骤详解2】

{p12_script}

---

## 【幻灯片 13：行动方案】

{p13_script}

---

## 【幻灯片 14：记忆点 — 金句与口诀】

{p14_script}

---

## 【幻灯片 15：课后行动 + 升华】

{p15_script}

---

*口播稿结束 | 全文约 {word_count} 字 | 建议录制时长：约 {duration}*
"""


# ─────────────────────────────────────────────
#  AI 内容生成函数（基于原始素材分析）
# ─────────────────────────────────────────────

def analyze_material(material, theory, title, audience):
    """从原始素材中分析提取案例和观点，填充PPT占位符"""

    material_lower = material.lower()

    # 尝试从素材中提取人称
    speaker_match = re.search(r'老大[，,](.*?)[，。]', material)
    speaker = speaker_match.group(1) if speaker_match else "讲师"

    # 尝试识别主角
    protagonist_match = re.search(r'(?:我|他|她|这?个?人|某[某]?)(.{0,20})(?:做销售|当销售|是销售)', material)
    protagonist = protagonist_match.group(1) if protagonist_match else ""

    # 提取对话片段
    dialogues = re.findall(r'"([^"]+)"', material)
    key_quotes = dialogues[:4] if dialogues else []

    # 尝试提取失败场景
    fail_keywords = ['拒绝', '打击', '失败', '不行', '不适合', '放弃', '开除', '打击', '否定']
    fail_scenes = [q for q in key_quotes if any(k in q for k in fail_keywords)]
    fail_dialogue_1 = fail_scenes[0] if fail_scenes else key_quotes[0] if key_quotes else "我觉得我根本不适合做这份工作..."
    fail_dialogue_2 = fail_scenes[1] if len(fail_scenes) > 1 else key_quotes[1] if len(key_quotes) > 1 else "你们怎么派我这样的人来谈业务？"

    # 提取成功转折
    success_keywords = ['坚持', '练习', '改变', '后来', '成功', '突破', '克服', '矫正', '训练']
    success_quotes = [q for q in key_quotes if any(k in q for k in success_keywords)]
    success_method = key_quotes[2] if len(key_quotes) > 2 else "刻意练习，找对方法，每天坚持"

    # 提取理论比喻
    metaphor_match = re.search(r'(?:像|如同|正如|就好比)(.{5,30}?)[，。]', material)
    theory_metaphor = metaphor_match.group(1) if metaphor_match else "困难越高，成就越大"
    theory_insight = theory_metaphor

    # 失败→成功的特质对比
    fail_traits = [
        fail_dialogue_1[:15] + "..." if len(fail_dialogue_1) > 15 else fail_dialogue_1,
        "遇到困难想放弃",
        "把弱点当借口",
        "缺陷 = 绊脚石"
    ]
    success_traits = [
        "坚持刻意练习",
        "越战越勇",
        "把弱点当燃料",
        "缺陷 = 跳板"
    ]

    # 核心金句
    golden_match = re.search(r'[^。？！]*[定律|效应|法则|原理][^。？！]*。', material)
    golden_sentence = golden_match.group(0) if golden_match else f"困难越大，成长的空间就越大。"

    # 四步法框架（默认）
    method_steps = [
        ("认栏", "直面缺陷，不逃避"),
        ("蓄力", "刻意练习，找对方法"),
        ("跃栏", "持续行动，穿越不适"),
        ("落垫", "复盘总结，迭代升级"),
    ]

    return {
        "speaker": speaker,
        "protagonist": protagonist,
        "fail_dialogue_1": fail_dialogue_1,
        "fail_dialogue_2": fail_dialogue_2,
        "success_method": success_method,
        "theory_metaphor": theory_metaphor,
        "theory_insight": theory_insight,
        "fail_traits": fail_traits,
        "success_traits": success_traits,
        "golden_sentence": golden_sentence,
        "method_steps": method_steps,
    }


def generate_script_for_slide(slide_num, context):
    """根据幻灯片编号生成对应口播稿"""
    scripts = {
        1: """好，各位同学，欢迎来到今天的课程。

我是你们的老朋友，今天我们来聊一个话题——{title}。

先问大家一个问题——{pain_question}

如果有，今天这堂课，就是为你准备的。

我们今天要聊的，是**{theory}**——一个看起来简单，但真正理解它的人，会彻底改变自己命运的道理。

好，我们开始。""",

        2: """先看一下今天这堂课的结构，一共六个部分：

第一，我们先聊痛点——你被"绊"住过吗？
第二，什么是{theory}？
第三，一个失败案例——{fail_case_name}；
第四，一个成功案例——{success_case_name}；
第五，核心方法：{method_name}；
第六，行动方案：{action_plan_name}。

[口播停顿：留白2秒]

整个课程大约{duration}，认真听完，你会有收获的。

好，我们从第一部分开始。""",

        3: """[PPT重点：大字问句居中]

来看这一页——

> **"{pain_question}"**

[口播停顿：留白2秒]

{pain_description}

[口播停顿：留白3秒]

想到了吗？

这个弱点，曾经绊住你多久了？""",

        4: """[PPT重点：理论名大字加粗]

好，铺垫完了，现在我们来认识今天的主角——**{theory}**。

什么叫{theory}？

很简单：**{theory_definition}**

你听到这句话，可能会想：哎，这不就是"逆境出人才"嘛，换了个包装而已。

不是的。

这句话背后有一个更精准的含义——

[口播停顿：留白2秒]

**{theory_metaphor}**

[屏幕动画：困难 = 起跳点]

所以，今天这堂课结束之后，我希望你换一个视角看自己的弱点——

**困难不是你的终点，困难是你的起跳点。**""",

        5: """[PPT重点：故事感强，场景感]

好，我来给你们讲一个真实的故事。

这个故事的主角，就是我自己。

[口播停顿：留白1秒]

{material_snippet}

[口播停顿：留白2秒]

各位，那一刻，发生了什么？

{material_snippet_2}

[屏幕动画：PPT中显示这段对话]

那一刻，他被彻底击垮了。""",

        6: """[PPT重点：情绪引导，数据化呈现]

那一刻，他被客户{fail_impact}，{fail_inner_voice}

[口播停顿：留白2秒]

他想——**{fail_question}**

{fail_consequence}

[屏幕动画：曲线图从高点急速下坠]

**那次打击，差点让他彻底放弃。**

各位，你们有没有过那种时刻？就是那种，被自己最大的弱点当头一棒，然后整个人生观都动摇了的时刻？

[口播停顿：留白2秒]

那种感觉，是真的疼。""",

        7: """[PPT重点：一束光打下来]

但是——**他没放弃。**

[口播停顿：留白2秒]

不是因为他不怕疼，也不是因为他傻。

是因为三个字：**{turning_keywords}**

他跟自己说：{turning_self_talk}

[屏幕动画：黑暗中出现一束光]

接下来，他做了一件事。

这件事，当时听起来疯狂极了。""",

        8: """[PPT重点：画面感强]

他决定——**{success_method}**

[口播停顿：留白2秒]

你们能想象那个画面吗？

{success_scene_description}

{material_snippet_3}

[口播停顿：留白2秒]

一开始真的很痛苦，被人围观的感觉极度羞耻。

但是，他坚持每天做这件事。

第一个月，没效果。
第二个月，有点感觉了。
第三个月——

[口播停顿：留白2秒]

他发现，{success_change}。""",

        9: """[PPT重点：左右对比大图]

好，我们来对比一下。

[屏幕动画：左侧灰色区域显示"失败时"，右侧金色区域显示"成功后"]

**失败的时候——**

{fail_trait_1}；
遇到困难想放弃；
把弱点当借口；
{fail_trait_4}。

**成功之后——**

{success_trait_1}；
{success_trait_2}；
{success_trait_3}；
{success_trait_4}。

[口播停顿：留白2秒]

各位，看到这里，你发现了没有？

[屏幕动画：金色大字]

**{success_golden_line}**

这就是{theory}最神奇的地方——

你以为是绊脚石的东西，其实是你的燃料箱。""",

        10: """[PPT重点：四步流程图]

好，故事讲完了，现在我们来上干货。

我从自己的经历里，总结出了一套方法，叫——**{method_name}**。

一共四个步骤：

第一步，**{step1_name}**——{step1_desc}；
第二步，**{step2_name}**——{step2_desc}；
第三步，**{step3_name}**——{step3_desc}；
第四步，**{step4_name}**——{step4_desc}。

[屏幕动画：四步依次亮起，形成完整跑道]

听起来简单，对吧？

但每一步，都有门道。

我们一个一个来。""",

        11: """[PPT重点：一个人正面面对栏杆的画面]

**第一步：{step1_name}。**

{step1_desc}是什么意思？

{step1_operation}

{step1_mistake_warning}

[口播停顿：留白2秒]

所以，{step1_name}的关键就一句话：**{step1_key_sentence}**""",

        12: """[PPT重点：蓄力→跳跃的动感画面]

**第二步：{step2_name}。**

{step2_desc}

{step2_operation}

**第三步：{step3_name}。**

{step3_desc}

[屏幕动画：一个人正在跨越栏杆]

{step3_mindset}

**[口播停顿：留白2秒]**

千万别停。

撑过去，你就上了一个台阶；停下来，你就永远卡在那个栏前面。""",

        13: """[PPT重点：30天时间轴打卡表]

好，说了这么多，怎么落地？

我给你一个具体的方案，叫**{action_plan_name}**。

分三个阶段：

**第1到10天：{action_phase1}。**

**第11到20天：{action_phase2}。**

**第21到30天：{action_phase3}。**

[屏幕动画：30天日历依次点亮]

整个计划的核心原则，就一句话——

**[口播停顿：留白2秒]**

**{action_principle}**

就这么简单。""",

        14: """[PPT重点：深色背景，金句居中发光]

好，课程快结束了，我要送你三样东西。

第一样，是一句金句，我希望你记住它——

> [屏幕动画：金句从暗处亮起]
>
> **"{golden_sentence}"**

第二样，是一个口诀，就四个字——**{memorable_acronym}**。

{step1_name}、{step2_name}、{step3_name}、{step4_name}。

遇到任何挑战，你就用这四步。

第三样，是一个方法名——**{method_name}**。

以后你跟别人分享这堂课，你就说：我学了一个{method_name}，能把弱点变成跳板。

好记，有力，有画面。""",

        15: """[PPT重点：阳光明亮背景，行动感]

最后，我们来做一个简单的回顾。

今天这堂课，你收获了三样东西——

[屏幕动画：三个勾选框依次亮起]

✅ 你理解了**{theory}**：{theory_definition}；

✅ 你学会了**{method_name}**：{memorable_acronym}；

✅ 你拿到了**{action_plan_name}**：{homework_action}。

那么，今天的课后行动是什么？

[口播停顿：留白2秒]

**{homework_action}**

不要想太久，不要完美主义，就现在，拿起笔，或者打开手机，开始。

写下来，你就已经开始跨越你的栏了。

[屏幕动画：最后一句从底部升起]

最后，送大家一句话——

> **"{final_inspirational_sentence}"**

谢谢大家。

我们下节课见。""",
    }

    return scripts.get(slide_num, "")


def slugify(text):
    """将中文标题转为英文/拼音风格的文件夹名"""
    # 简单实现：取前8个字符 + 去除非法字符
    import urllib.parse
    return urllib.parse.quote(text[:12].strip())


def main():
    parser = argparse.ArgumentParser(description="做课通 - 课程生成器")
    parser.add_argument("--title", required=True)
    parser.add_argument("--theory", required=True)
    parser.add_argument("--material", required=True)
    parser.add_argument("--duration", default="20分钟")
    parser.add_argument("--audience", default="职场人士")
    parser.add_argument("--output_dir", default="~/.qclaw/workspace/output")

    args = parser.parse_args()

    # 解析时长
    duration_match = re.search(r'(\d+)', args.duration)
    duration_minutes = int(duration_match.group(1)) if duration_match else 20
    word_count = duration_minutes * 100

    # 分析素材
    analysis = analyze_material(args.material, args.theory, args.title, args.audience)

    # 提取素材片段
    material_snippets = args.material.split('\n')
    mat1 = material_snippets[0][:80] + "……" if len(material_snippets[0]) > 80 else material_snippets[0]
    mat2 = material_snippets[1][:80] + "……" if len(material_snippets) > 1 and len(material_snippets[1]) > 80 else (material_snippets[1] if len(material_snippets) > 1 else "……")
    mat3 = material_snippets[2][:80] + "……" if len(material_snippets) > 2 and len(material_snippets[2]) > 80 else (material_snippets[2] if len(material_snippets) > 2 else "……")

    # 构建PPT填充数据
    title_slug = slugify(args.title)
    output_dir = os.path.expanduser(f"{args.output_dir}/{title_slug}")

    ppt_data = {
        "title": args.title,
        "subtitle": f"用{args.theory}把困难变成成长的燃料",
        "theory": args.theory,
        "duration": args.duration,
        "audience": args.audience,
        "pain_point_summary": f"你被自己的弱点绊住过吗？",
        "pain_question": f"你有没有觉得，自己被某个弱点卡住了很久？",
        "pain_description": f"口才不好、经验不足、人脉不够……这些弱点，正在悄悄决定你的天花板。",
        "pain_examples": f"性格内向 / 学历不够 / 表达不行 / 人脉不广……",
        "theory_definition": f"{args.theory}：困难越大，成长的空间就越大。",
        "theory_metaphor": f"栏越高，跳得越高。",
        "theory_insight": f"困难 ≠ 终点，困难 = 起跳点",
        "fail_case_name": "那个被客户当面羞辱的销售新人",
        "fail_scene": f"{args.audience}，第一次面对大客户",
        "fail_dialogue_1": analysis["fail_dialogue_1"],
        "fail_dialogue_2": analysis["fail_dialogue_2"],
        "fail_result": "客户拂袖而去，业务当场崩盘",
        "fail_impact": "当面羞辱，尊严碎了一地",
        "fail_inner_voice": "我是不是根本不适合做这份工作？",
        "fail_consequence": "想过放弃，差点真的放弃了",
        "fail_question": "你有没有过那种差点就放弃的时刻？",
        "turning_keywords": "年轻 · 不甘心 · 下决心",
        "success_case_name": f"公交车上练出来的逆袭故事",
        "success_method": f"每天刻意练习，从量变到质变",
        "success_process": "被当疯子 → 咬牙坚持 → 越来越从容 → 彻底蜕变",
        "success_change": "口吃没了，心理素质强了，整个人变得从容自信",
        "success_scene_description": f"一车的人都在刷手机，突然有人站起来大声说话，大家以为他是疯子……",
        "success_golden_line": "原本的缺陷，变成了最强的武器",
        "method_name": "四步翻栏法",
        "step1_name": analysis["method_steps"][0][0],
        "step1_desc": analysis["method_steps"][0][1],
        "step2_name": analysis["method_steps"][1][0],
        "step2_desc": analysis["method_steps"][1][1],
        "step3_name": analysis["method_steps"][2][0],
        "step3_desc": analysis["method_steps"][2][1],
        "step4_name": analysis["method_steps"][3][0],
        "step4_desc": analysis["method_steps"][3][1],
        "step_detail_title_1": f"第一步详解：{analysis['method_steps'][0][0]}",
        "step_detail_points_1": "· 写下你最想逃避的那个弱点\n· 问自己：它真的不可改变吗？\n· 答案往往是：不是不能，是不敢",
        "step_detail_mistake_1": "假装它不存在 / 把它当借口",
        "step1_operation": "就是承认你有一个弱点，而且**不带任何借口、不评判、不逃避地承认它**。\n\n来，做个小动作。拿出一张纸，或者打开手机备忘录，写下你现在最想逃避的那个弱点。",
        "step1_mistake_warning": "很多人卡在改变的第一步，不是不知道自己的问题，而是——不愿意面对。他们把弱点藏起来，告诉自己\"我就是这样的人，改不了的\"。",
        "step1_key_sentence": "弱点不会因为你躲避它而消失，但它会因为你直面它而开始松动。",
        "step_detail_title_2": "第二步 + 第三步详解：蓄力与跃栏",
        "step_detail_points_2": f"**蓄力要点**：把弱点拆解成最小可执行的行动，每天坚持进步1%。\n\n**跃栏心法**：[口播停顿]不适感，不是危险的信号，是成长的信号。每一次你觉得\"好紧张，我想停下来\"——那就是你正在跨越栏杆的那一刻。",
        "step_detail_mistake_2": "不是瞎练，不是感动自己，是有目标、有计划、有反馈的刻意练习。",
        "step2_operation": "**蓄力，就是刻意练习，而且要找对方法。**\n\n注意两个关键词：**刻意**，还有**方法**。\n\n怎么练？把你要改的弱点，**拆解成最小可执行的行动，每天坚持**。\n\n[口播停顿：留白2秒]\n\n这就是蓄力的精髓——**不要想着一步到位，每天进步1%，30天之后你回头看，你会吓一跳。**",
        "step3_desc": "持续行动，穿越不适",
        "step3_mindset": "跃栏的核心心法是什么？\n\n**不适感，不是危险的信号，是成长的信号。**\n\n每一次你觉得\"哎呀，我好紧张，我好害怕，我想停下来\"——那就是你正在跨越栏杆的那一刻。",
        "action_plan_name": "30天翻栏训练计划",
        "action_phase1": f"{analysis['method_steps'][0][0]}——每天写下1个弱点，不评判，只接受",
        "action_phase2": f"{analysis['method_steps'][1][0]}——每天拿出30分钟，针对弱点做刻意练习",
        "action_phase3": f"{analysis['method_steps'][2][0]}——每周挑战1件以前不敢做的事",
        "action_principle": "每天做一件让自己不舒服，但正确的事",
        "golden_sentence": f"竖在你面前的栏越高，你能跳的就越高。",
        "memorable_acronym": f"{analysis['method_steps'][0][0]} → {analysis['method_steps'][1][0]} → {analysis['method_steps'][2][0]} → {analysis['method_steps'][3][0]}",
        "sublimation_sentence": f"缺陷不是你的终点，是你的起跳点。",
        "check1": f"理解了{args.theory}：困难越大，成长的空间越大",
        "check2": "学会了四步翻栏法：认 → 蓄 → 跃 → 落",
        "check3": f"拿到了30天训练计划：今天就开始第一步",
        "homework_action": "今天就写下你的「那个缺陷」",
        "final_inspirational_sentence": f"你的缺陷，恰恰是促使你走向成功的那一个因素。",
        "next_preview": f"下一节：我们将探讨如何找到属于你的那个跳板",
        "material_snippet": mat1,
        "material_snippet_2": mat2,
        "material_snippet_3": mat3,
        "fail_trait_1": analysis["fail_traits"][0],
        "fail_trait_2": analysis["fail_traits"][1],
        "fail_trait_3": analysis["fail_traits"][2],
        "fail_trait_4": analysis["fail_traits"][3],
        "success_trait_1": analysis["success_traits"][0],
        "success_trait_2": analysis["success_traits"][1],
        "success_trait_3": analysis["success_traits"][2],
        "success_trait_4": analysis["success_traits"][3],
        "turning_self_talk": f"我年轻，我不甘心，我下决心要改变它",
    }

    method_name = ppt_data["method_name"]
    memorable_acronym = ppt_data["memorable_acronym"]

    method_name = ppt_data["method_name"]
    memorable_acronym = ppt_data["memorable_acronym"]

    # 生成PPT脚本
    ppt_content = PPT_TEMPLATE.format(**ppt_data)

    # 生成15段口播稿
    slide_scripts = {}
    for i in range(1, 16):
        slide_scripts[f"p{i}_script"] = generate_script_for_slide(i, ppt_data).format(**ppt_data)

    script_content = SCRIPT_TEMPLATE.format(
        word_count=word_count,
        **ppt_data,
        **slide_scripts,
    )

    # 写入文件
    os.makedirs(f"{output_dir}/ppt", exist_ok=True)
    os.makedirs(f"{output_dir}/script", exist_ok=True)

    ppt_path = f"{output_dir}/ppt/{title_slug}-ppt.md"
    script_path = f"{output_dir}/script/{title_slug}-口播稿.md"

    with open(ppt_path, "w", encoding="utf-8") as f:
        f.write(ppt_content)

    with open(script_path, "w", encoding="utf-8") as f:
        f.write(script_content)

    print(f"✅ 课程生成完成！")
    print(f"📋 PPT内容脚本：{ppt_path}")
    print(f"📝 逐字口播稿：{script_path}")
    print(f"📁 完整目录：{output_dir}/")


if __name__ == "__main__":
    main()
