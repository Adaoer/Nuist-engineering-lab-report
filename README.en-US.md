

# Engineering Lab Report Skill

A Codex Skill for generating Chinese engineering lab reports. Designed for experiment instructions, screenshots, result curves, waveforms, student notes, and school Word templates, it helps Codex generate lab reports that closely resemble actual submitted drafts.

The core principles of this project are: only write what the materials support, do not fabricate experimental data, keep experimental results and result analysis separate, and place images where they directly support the corresponding text.

## Features

- Organize Chinese engineering lab reports based on experiment instructions, screenshots, charts, waveforms, and notes.
- Supports both Markdown report body and submission-ready `.docx` outputs.
- Inherits the school template cover and basic page formatting in Word outputs.
- Automatically converts main section headings to `一、实验目的`, `二、实验过程`, `三、实验结果`, `四、实验结果分析`.
- Inserts experiment result screenshots, schematics, and waveforms near the relevant paragraphs in the body.
- Organizes results by clear experimental conditions, such as resistance values, device dimensions, structure types, etc.
- Strictly separates `Experiment Results` and `Experiment Result Analysis`.
- Maintains a conservative stance on missing information, avoiding fabrication of steps, parameters, instrument models, data, and personal information.

## Use Cases

Suitable for:
- Generating lab reports from experiment instructions and result screenshots.
- Organizing scattered experiment records into submission-ready Chinese reports.
- Exporting existing Markdown reports to Word files with school template covers.
- Organizing engineering experiment results (e.g., circuits, electronics, communications, automation) by different parameter conditions.
- Embedding experiment images at corresponding positions in the text and automatically adding captions.

Not suitable for:
- Generating complete reports out of thin air without any experiment materials.
- Fabricating experiment data, conclusions, or personal identification information.
- Replacing manual verification of key parameters, experimental facts, and final submission formats.

## Directory Structure

```text
engineering-lab-report/
├── SKILL.md
├── agents/
│   └── openai.yaml
├── assets/
│   └── default-template/
│       ├── 实验模板.docx
│       └── 校徽.png
└── scripts/
    └── generate_lab_report_docx.py
```

## Main Files

| File | Description |
| --- | --- |
| `SKILL.md` | The core workflow and writing constraints read by Codex after triggering the Skill |
| `agents/openai.yaml` | Display name, description, and default prompt for the Codex UI |
| `assets/default-template/实验模板.docx` | Default Word template used when no user template is provided |
| `scripts/generate_lab_report_docx.py` | Script to convert the Markdown report body into a `.docx` file |

## Installation

Copy the entire directory to the Codex skills directory:

```powershell
Copy-Item -Recurse engineering-lab-report "$env:USERPROFILE\.codex\skills\engineering-lab-report"
```

After installation, restart Codex or reload skills so that `engineering-lab-report` appears in the available Skills list.

## Usage

Instruct Codex to use the Skill and provide the experiment materials.

English example:

```text
Use $engineering-lab-report to generate a Chinese engineering lab report from this experiment instruction, screenshots, result charts, and notes. Keep it evidence-based, place figures near the text they support, and output a DOCX file using the provided template.
```

Chinese example:

```text
Use $engineering-lab-report to write a Chinese lab report based on this experiment instruction, screenshots, and result curves. Do not fabricate data, keep results and analysis separate, and place images near the corresponding paragraphs. If possible, output a Word file.
```

## Input Materials

You can provide one or more of the following materials:
- Experiment instructions, procedure documents, or requirement files.
- Experiment screenshots, result curves, waveforms, or simulation plots.
- Students' supplementary notes.
- Existing lab report drafts.
- School covers, format samples, or Word templates.
- Folders containing report images and materials.

The more complete the materials, the closer the output will be to a submission-ready draft. Missing information will not be automatically fabricated.

## Output Modes

### Markdown Body

When users only need the report text, a lightweight draft, or a `.md` file, the Skill prioritizes outputting the Markdown body. The default structure is:

```markdown
## 实验目的
1. ...
2. ...

## 实验过程
...

## 实验结果
...

## 实验结果分析
...
```

### Word Document

When users request a Word file, a submission-ready report, or provide a school template, the Skill enters DOCX mode. DOCX output will:
- Use the user-provided template; if none is provided, it uses `assets/default-template/实验模板.docx`.
- Preserve the cover and basic layout.
- Set A4 page size, margins, body line spacing, SimSun (宋体) body font, and SimHei (黑体) headings.
- Insert images at corresponding positions in the body.
- Generate centered captions below images.
- Write the generation date to the template's date field.
- Leave fields like name, student ID, class, department, and advisor blank if not provided.

## Manually Generate DOCX

If you already have an organized Markdown report body, you can run the script directly to generate the Word file:

```powershell
python scripts/generate_lab_report_docx.py report.md
```

Specify output path:

```powershell
python scripts/generate_lab_report_docx.py report.md --output report.docx
```

Specify school template:

```powershell
python scripts/generate_lab_report_docx.py report.md --template 实验模板.docx
```

Specify experiment title:

```powershell
python scripts/generate_lab_report_docx.py report.md --title "实验五：电流镜"
```

## Dependencies

The DOCX generation script requires Python 3 and `python-docx`:

```powershell
pip install python-docx
```

If you only use the Skill's writing workflow and do not manually run the DOCX script, no separate dependencies need to be installed.

## Writing Constraints

This Skill particularly emphasizes evidence boundaries:
- `Experiment Results` should only include facts visible in the figures or explicitly stated in the materials.
- `Experiment Result Analysis` is where explanations, causes, deviations, and theoretical comparisons are written.
- Do not generate experiment steps, parameters, values, instrument models, or conclusions not present in the materials.
- Do not fabricate names, student IDs, classes, departments, or advisors on the cover.
- When the correspondence between screenshots and conditions is unclear, prioritize judging based on filenames and user instructions; if still unclear, ask the user.

## Image Placement Rules

Images are used as evidence within the body by default, rather than being grouped at the end of the document.

Recommended structure:

```markdown
### R0 = 30 kΩ，NM0 与 NM1 宽度均为 440 nm

From the figure, it can be seen that the output curve remains within a relatively stable range overall, showing corresponding changes with variations in input conditions.

![R0 = 30 kΩ 的输出曲线](images/r0-30k-output.png)
```

Result figures under the same set of parameters should be placed after the description of that group's results. Schematics should be placed after the paragraph describing the completion of circuit construction.

## Pre-Open Source Checklist

If you plan to release this Skill to a public repository, it is recommended to check the following before committing:
- Whether the default template and school emblem are permitted for public distribution.
- Whether sample reports contain real names, student IDs, internal school information, or unauthorized screenshots.
- Whether `assets/default-template/实验模板.docx` needs to be replaced with an anonymized template.
- Whether an appropriate `LICENSE` has been added to the repository root.
- Whether the installation path in the README matches the Codex version used by target users.

## License

Please add a license file, such as `LICENSE`, before open-sourcing. If a license has not been determined yet, it is recommended not to specify a particular licensing type in the README.
