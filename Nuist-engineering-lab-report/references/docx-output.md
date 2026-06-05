# DOCX 输出

仅在用户要求 Word 输出、最终提交文件或提供了学校模板时，阅读本参考文档。

## 工作流程

1. 先完成或更新 Markdown 正文。
2. 优先使用用户提供的真实模板，不要仿制。
3. 如果没有模板，使用 `templates/实验模板.docx`。
4. 运行 `scripts` 包（`python -m scripts report.md`）。
5. 打开或通过其他方式验证生成的 `.docx` 文件，再返回给用户。

## 模板选择

优先在报告文件所在目录附近寻找同级模板：

- `templates/实验模板.docx`

如果不存在，使用：

- `templates/实验模板.docx`

封面未知字段保持空白，除非用户提供了以下信息：

- 姓名
- 学号
- 班级
- 学院
- 指导老师

## 生成器

直接运行脚本，不要手动重写 DOCX 转换逻辑。

```bash
# macOS / Linux - 推荐方式（包模式）
python -m scripts report.md

# 兼容方式（旧单文件调用仍然可用）
python scripts/generate_lab_report_docx.py report.md
python scripts/generate_lab_report_docx.py report.md --output report.docx
python scripts/generate_lab_report_docx.py report.md --template 实验模板.docx
python scripts/generate_lab_report_docx.py report.md --title "实验五：电流镜"
python scripts/generate_lab_report_docx.py report.md --conflict replace
python scripts/generate_lab_report_docx.py report.md --conflict rename
```

```powershell
# Windows
python -m scripts report.md
python scripts/generate_lab_report_docx.py report.md
python scripts/generate_lab_report_docx.py report.md --output report.docx
python scripts/generate_lab_report_docx.py report.md --template 实验模板.docx
python scripts/generate_lab_report_docx.py report.md --title "实验五：电流镜"
python scripts/generate_lab_report_docx.py report.md --conflict replace
python scripts/generate_lab_report_docx.py report.md --conflict rename
```

使用用户当前虚拟环境中的 Python 解释器。除非用户明确要求，否则不要全局安装依赖。

### CLI 参数

| 参数 | 说明 |
|------|------|
| `markdown_path` | 输入 .md 文件路径（必填） |
| `--output` | 输出 .docx 路径（默认与 .md 同名） |
| `--template` | 指定 Word 模板（默认用 `templates/实验模板.docx`） |
| `--title` | 实验标题（默认从 .md 的 `# ` 行提取） |
| `--conflict` | 输出文件已存在时的处理方式：`error`（默认，报错退出）、`replace`（覆盖）、`rename`（自动追加 _1/_2） |

### 字体映射表 (FONT_MAP)

字体统一通过一张 `FONT_MAP` 字典管理，以角色名（而非字体名）组织：

| 角色 | 中文字体 | 西文字体 | 字号 | 加粗 |
|------|---------|---------|------|------|
| `cover_title` | 黑体 | Times New Roman | 18pt | 是 |
| `cover_subtitle` | 宋体 | Times New Roman | 18pt | 是 |
| `cover_date` | 宋体 | Times New Roman | 18pt | 否 |
| `cover_fillin` | 宋体 | Times New Roman | 16pt | 否 |
| `body` | 宋体 | Times New Roman | 10.5pt | 否 |
| `heading_h2` | 黑体 | Times New Roman | 14pt | 是 |
| `heading_h3+` | 黑体 | Times New Roman | 10.5pt | 是 |
| `list_item` | 宋体 | Times New Roman | 10.5pt | 否 |
| `caption` | 宋体 | Times New Roman | 9pt | 否 |
| `inline_code` | Consolas | Consolas | 9pt | 否 |
| `code` | Consolas | Consolas | 9pt | 否 |

整个文档只使用 **四种字体**：**黑体**、**宋体**、**Times New Roman**、**Consolas**。要统一调整风格，只需修改 `scripts/config.py` 中的 `FONT_MAP` 字典。

### 图片处理

生成后自动执行：
- **居中** —— 所有图片段落设为居中对齐
- **等比缩放** —— 图片高度超过页面高度 50% 时自动缩小

### 字体转后校验

生成完毕后自动运行 `validate_fonts()`，遍历文档所有样式，检查西文字体是否与 `FONT_MAP` 预期一致。不一致时仅打印警告到 stderr，不影响输出。

### 输出冲突处理

`--conflict` 参数控制当输出文件已存在时的行为：
- `error`（默认）：报错退出，提示用户指定策略
- `replace`：直接覆盖已有文件
- `rename`：追加 `_1`、`_2` 等序号自动重命名

## 版式要求

对于自带默认模板和构建本 skill 时使用的学校样例，保持：

- A4 页面大小
- 上下页边距约 `2.54 cm`
- 左右页边距约 `3.17 cm`
- 正文行距约 `1.25`
- 正文使用 `宋体`
- 一级标题使用 `黑体`
- 图注居中显示在图片下方

## 依赖

生成器需要 Python 3 和当前虚拟环境中的 `python-docx`。

如果缺少 `python-docx`，停止并告知用户在当前虚拟环境中安装：

```bash
# macOS / Linux
python -m pip install python-docx
```

```powershell
# Windows
python -m pip install python-docx
```

不要因为缺少此包而悄悄省略 DOCX 输出。备用方案是返回 Markdown 正文和安装指令。

### 可选依赖

安装 `latex2mathml` 可启用 **LaTeX → OMML（Word 公式对象）** 转换，使数学公式在 DOCX 中显示为可编辑的专业排版公式（分数竖排、积分号、求和符号等），而非纯文本：

```bash
python -m pip install latex2mathml
```

未安装时，生成器自动降级为纯 Unicode 文本渲染（`\frac{a}{b}` → `a / b`），不影响其他功能。