# AGENTS.md

本仓库包含一个可直接通过 Vercel Skills CLI 安装的 Skill。

## Skill 列表

### engineering-lab-report

- **目录**: `Nuist-engineering-lab-report/`
- **描述**: 根据实验指导书、截图、图表、波形、笔记或学校 Word 模板，生成证据驱动的中文工科实验报告并导出 DOCX 文件
- **触发词**: 南信大、工科实验报告、实验结果与分析分开、按条件分组对比、图片嵌入正文、模板匹配 Word 输出

## 安装方式

```bash
# 从 GitHub 安装
npx skills add https://github.com/Adaoer/Nuist-engineering-lab-report/tree/main/Nuist-engineering-lab-report

# 从本地路径安装
npx skills add ./Nuist-engineering-lab-report
```

## 目录结构

```
Nuist-engineering-lab-report/
├── SKILL.md                    # Skill 定义（核心指令）
├── references/
│   └── docx-output.md          # DOCX 输出参考
├── scripts/
│   └── generate_lab_report_docx.py  # Markdown → DOCX 生成器
├── assets/
│   └── 校徽.png                # 默认校徽
└── templates/
    └── 实验模板.docx           # 默认 Word 模板
```

## 开发指引

- `SKILL.md` 是 agent 读取的核心指令，改为中文以匹配实验报告场景
- 字体通过 `scripts/generate_lab_report_docx.py` 顶部的 `FONT_MAP` 字典统一管理
- 图片自动居中并限制高度 ≤ 50% 页面
- 生成后自动校验字体一致性