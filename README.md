# 逐梦交大人 · 口播双稿 Skill

将《逐梦交大人》系列视频的剪映原始口播文本，结合采访提纲、人物简介、公众号文章等素材，整理为两份 Word：

- `{姓名}口播文本(正式稿).docx`：供用户、老师或审稿人审核
- `{姓名}原始口播对照稿(剪辑稿).docx`：从原始口播出发，标明保留/删除/修正/移动，便于对照剪辑

## 默认设置

- 时长约 5 分钟，按每分钟约 380 字估算，可随时调整
- 主题 3–4 个，标题为 14 或 16 字对仗句（英文按单字符计）
- 默认不设“片尾 · 130 周年祝福”段
- 三步确认：主题 → 片头导语（2–3 个候选，含 1 个主推）→ 选段与时长；每步都可回复“按你的推荐来”
- 结构与时长基准：`E:\欧阳永金\欧阳永金口播文本(剪辑稿_5分钟版).docx`
- 同名文件被 Word 占用时不强行覆盖，自动改存 `_新`

## 目录

```text
SKILL.md                       Skill 主说明与工作流
references/
  workflow.md                  流程与 plan.json 说明
  style-guide.md               两个 Word 的版式与颜色规范
  checklist.md                 交付前检查清单
scripts/koubo.py               parse / build / verify 三个命令
assets/plan.example.json       计划模板
```

## 命令

```bash
python scripts/koubo.py parse --raw "<原始口播.txt>" --out parsed.json
python scripts/koubo.py build --plan plan.json
python scripts/koubo.py verify --plan plan.json
```

## 安装

将本目录放到 `~/.claude/skills/zhumeng-jiaodaren-koubo/`（Windows：`C:\Users\<用户名>\.claude\skills\zhumeng-jiaodaren-koubo\`）。
