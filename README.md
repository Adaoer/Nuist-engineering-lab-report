# Nuist Engineering Lab Report

写工科实验报告是一件重复且繁琐的事——截图要贴、数据要排、格式要调、结果和分析要分开写。这个项目就是来解决这个问题的：你只需要提供实验材料（指导书、截图、波形、笔记），AI 就能自动生成一份结构完整、图文对应的中文实验报告，并导出为 Word 文档直接提交。

## 安装

```bash
# 从 GitHub 安装
npx skills add https://github.com/Mieluoxxx/Nuist-engineering-lab-report/tree/main/Nuist-engineering-lab-report

# 或从本地路径安装
npx skills add ./Nuist-engineering-lab-report
```

DOCX 导出依赖 `python-docx`：

```bash
pip install python-docx
```

## 输出目录

生成的产物按阶段存放：

| 产物 | 路径 |
|---|---|
| Markdown 草稿（中间产物） | `outputs/temp/` |
| 最终 DOCX 文件 | `outputs/` |

`outputs/temp/` 中的草稿可在确认前修改；确认后将 Markdown 转为 DOCX 输出到 `outputs/`。

## 工作流程

生成 DOCX 后，agent 会询问是否需要修改。你可以：

1. 审阅 Markdown 正文
2. 提出修改意见
3. agent 修改 `outputs/temp/` 中的 Markdown 文件
4. agent 重新生成 DOCX 到 `outputs/`
5. 重复直到满意

## 使用示例

```text
使用 engineering-lab-report，根据这份实验指导书和截图写一份实验报告，
结果与分析分开，最后输出 Word 文件。
```

你也可以按下面的模板提供材料（直接将内容粘贴在消息中即可）：

- 实验指导书（步骤、电路图、要求）
- 结果截图或波形图
- 你的笔记或草稿
- 学校 Word 模板（可选，用于封面和格式继承）

Agent 会先起草 Markdown 正文供你确认，再转为 DOCX 文件。
