# QClaw Skills 合集

我的 OpenClaw 自建技能包，包含课程制作、提示词工程、角色生成等实用工具。

## Skills 列表

### 🎓 课程制作系列

| Skill | 说明 |
|-------|------|
| [course-maker](./course-maker) | 做课通 - 课程大纲生成器，自动生成6章节课程大纲+逐字口播稿 |
| [course-to-video](./course-to-video) | 课程视频一键生成器，PPT+配音+视频合成全流程 |
| [course-video-pipeline](./course-video-pipeline) | 课程视频全链路生产线 |
| [ppt-course](./ppt-course) | 课程PPT生成器，使用 python-pptx 生成精美课件 |
| [pptx-audit](./pptx-audit) | PPTX审计与内容完整性检查 |
| [media-to-course](./media-to-course) | 视频/音频转课程，提取文字生成课程规划 |

### 🧠 提示词工程系列

| Skill | 说明 |
|-------|------|
| [prompt-engineer](./prompt-engineer) | AI陪练提示词工程，整合5大模块生成系统提示词 |
| [prompt-optimizer](./prompt-optimizer) | 提示词微调与优化专家，带修改标注输出 |

### 👤 角色生成系列

| Skill | 说明 |
|-------|------|
| [role-generator](./role-generator) | 高拟真人类陪练角色生成，填充7大模块框架 |
| [role-profiler](./role-profiler) | AI陪练角色画像生成，MBTI+冰山理论+决策树 |
| [script-architect](./script-architect) | AI陪练交互剧本架构，SOP转化为行为指南 |

### 📝 内容创作系列

| Skill | 说明 |
|-------|------|
| [knowledge-architect](./knowledge-architect) | 知识库架构师，文档提取映射到6大板块 |
| [toutiao-rewrite](./toutiao-rewrite) | 今日头条微头条改写，去AI化质检 |
| [video-script-gen](./video-script-gen) | 视频脚本一键生成，提升完播率 |

## 安装方法

### 方式 1：克隆整个仓库

```bash
git clone https://github.com/你的用户名/qclaw-skills.git
cd qclaw-skills

# 复制所有 skills 到 QClaw
cp -r */ ~/.qclaw/skills/
```

### 方式 2：只安装单个 skill

```bash
# 克隆仓库
git clone https://github.com/你的用户名/qclaw-skills.git

# 复制单个 skill
cp -r qclaw-skills/course-maker ~/.qclaw/skills/
```

### 方式 3：直接下载单个 skill

在 GitHub 上进入对应 skill 目录，点击 "Code" → "Download ZIP"，解压到 `~/.qclaw/skills/`

## Skill 目录结构

每个 skill 包含：

```
skill-name/
├── SKILL.md          # 技能说明和使用指南
├── skill/            # 核心实现
│   ├── SKILL.md      # 详细说明
│   └── scripts/      # 脚本文件
└── references/       # 参考文档（可选）
```

## 使用方法

安装后，在 QClaw 中直接对话即可触发对应 skill：

- "帮我做一门课" → 触发 course-maker
- "生成陪练角色" → 触发 role-generator
- "优化提示词" → 触发 prompt-optimizer
- "改写头条文章" → 触发 toutiao-rewrite

## 更新

```bash
cd qclaw-skills
git pull
cp -r */ ~/.qclaw/skills/
```

## 作者

- QClaw Skills 作者：edy
- 创建时间：2026-04

## License

MIT License - 自由使用、修改、分享
