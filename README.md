# resume-automation-skill

从邮箱拉取简历 PDF、解析字段并追加 **Excel 招聘台账** 的 Claude / OpenClaw 技能。

详细依赖、环境变量与用法见 **[SKILL.md](./SKILL.md)**。

快速安装 Python 依赖：

```bash
python3 -m pip install --user imap-tools pdfplumber openpyxl
```

运行前请配置 `IMAP_USER`、`IMAP_PASS` 等（见 SKILL.md）。
