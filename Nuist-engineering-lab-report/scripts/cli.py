from __future__ import annotations

import argparse
from pathlib import Path

from .config import (
    DEFAULT_EXPERIMENT_TITLE,
    Document,
    require_python_docx,
)
from .builder import build_body
from .document import (
    center_and_resize_images,
    configure_document,
    prepare_cover_from_template,
    validate_fonts,
)


def resolve_output_path(markdown_path: Path, custom_output: str | None, conflict: str) -> Path | None:
    base = Path(custom_output) if custom_output else markdown_path.with_suffix(".docx")
    if not base.exists() or conflict == "replace":
        return base
    if conflict == "error":
        raise FileExistsError(
            f"输出文件已存在: {base}  (使用 --conflict replace 覆盖，或 --conflict rename 自动重命名)"
        )
    if conflict == "skip":
        print(f"跳过已存在的文件: {base}")
        return None
    counter = 1
    while True:
        new = base.parent / f"{base.stem}_{counter}{base.suffix}"
        if not new.exists():
            return new
        counter += 1


def guess_experiment_title(markdown_text: str, markdown_path: Path) -> str:
    for line in markdown_text.splitlines():
        text = line.strip()
        if text.startswith("# ") and text[2:].strip():
            return text[2:].strip()
    stem = markdown_path.parent.name.strip()
    return stem if stem else DEFAULT_EXPERIMENT_TITLE


def resolve_template(markdown_path: Path, template_arg: str | None) -> Path:
    if template_arg:
        return Path(template_arg)
    sibling_template = (
        markdown_path.parent
        / "实验模板"
        / "实验模板.docx"
    )
    if sibling_template.exists():
        return sibling_template
    return Path(__file__).resolve().parent.parent / "templates" / "实验模板.docx"


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("markdown_path")
    parser.add_argument("--output")
    parser.add_argument("--template")
    parser.add_argument("--title")
    parser.add_argument(
        "--conflict",
        choices=["error", "replace", "rename"],
        default="error",
        help="输出已存在时的处理方式 (默认: error)",
    )
    args = parser.parse_args()
    require_python_docx()

    markdown_path = Path(args.markdown_path)
    markdown_text = markdown_path.read_text(encoding="utf-8")
    output_path = resolve_output_path(markdown_path, args.output, args.conflict)
    if output_path is None:
        return
    template_path = resolve_template(markdown_path, args.template)
    experiment_title = args.title or guess_experiment_title(markdown_text, markdown_path)

    document = Document(str(template_path))
    configure_document(document)
    prepare_cover_from_template(document, experiment_title)
    build_body(document, markdown_text, markdown_path.parent)
    center_and_resize_images(document)
    document.save(str(output_path))
    validate_fonts(output_path)
    print(output_path)