import json
from pathlib import Path
from typing import Any, Dict, List, Optional

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Inches, Pt


INPUT_JSON = Path("D:\projects\word_pdf_2_ppt\output\stage3_output.json")
OUTPUT_PPTX = Path("D:\projects\word_pdf_2_ppt\output\presentation.pptx")


def load_json(path: Path) -> Dict[str, Any]:
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def get_title_text(slide_data: Dict[str, Any]) -> str:
    title = slide_data.get("title") or slide_data.get("section_title") or "Untitled"
    return str(title)


def add_title(slide, title_text: str) -> None:
    if slide.shapes.title is not None:
        slide.shapes.title.text = title_text
        return

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.6))
    tf = title_box.text_frame
    tf.text = title_text
    tf.paragraphs[0].font.size = Pt(24)
    tf.paragraphs[0].font.bold = True


def add_textbox(slide, text: str, left: float, top: float, width: float, height: float, font_size: int = 18) -> None:
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    tf.text = text or ""
    if tf.paragraphs:
        tf.paragraphs[0].font.size = Pt(font_size)


def add_text_slide(prs: Presentation, slide_data: Dict[str, Any]) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    add_title(slide, get_title_text(slide_data))

    content = slide_data.get("content", {})
    text = content.get("text", "") or ""
    add_textbox(slide, text, 0.7, 1.5, 8.5, 4.8, font_size=20)


def add_bullet_slide(prs: Presentation, slide_data: Dict[str, Any]) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    add_title(slide, get_title_text(slide_data))

    content = slide_data.get("content", {})
    bullets = content.get("bullets", []) or []

    box = slide.shapes.add_textbox(Inches(0.7), Inches(1.5), Inches(8.5), Inches(4.8))
    tf = box.text_frame
    tf.word_wrap = True

    if not bullets:
        tf.text = ""
        return

    first = True
    for bullet in bullets:
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        p.text = str(bullet)
        p.level = 0
        p.font.size = Pt(20)


def add_image_slide(prs: Presentation, slide_data: Dict[str, Any], base_dir: Path) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_title(slide, get_title_text(slide_data))

    content = slide_data.get("content", {})
    image = content.get("image") or {}
    image_path = image.get("path")
    caption = image.get("caption", "") or ""

    if image_path:
        resolved_path = (base_dir / image_path).resolve()
        if resolved_path.exists():
            slide.shapes.add_picture(str(resolved_path), Inches(0.8), Inches(1.2), width=Inches(8.0))
        else:
            add_textbox(
                slide,
                f"Image not found:\n{resolved_path}",
                0.8,
                1.8,
                8.0,
                1.5,
                font_size=18,
            )
    else:
        add_textbox(slide, "Image path is missing.", 0.8, 1.8, 8.0, 1.0, font_size=18)

    if caption:
        add_textbox(slide, caption, 0.8, 6.3, 8.0, 0.6, font_size=14)


def normalize_table_data(table_obj: Dict[str, Any]) -> Dict[str, Any]:
    headers = table_obj.get("headers") or []
    rows = table_obj.get("rows") or []

    # fallback for schemas that store the table again inside table_data
    if (not headers or not rows) and isinstance(table_obj.get("table_data"), dict):
        nested = table_obj["table_data"]
        headers = headers or nested.get("headers") or []
        rows = rows or nested.get("rows") or []

    return {
        "caption": table_obj.get("caption", "") or "",
        "headers": headers,
        "rows": rows,
    }


def add_table_slide(prs: Presentation, slide_data: Dict[str, Any]) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_title(slide, get_title_text(slide_data))

    content = slide_data.get("content", {})
    table_obj = normalize_table_data(content.get("table") or {})
    headers = table_obj["headers"]
    rows = table_obj["rows"]
    caption = table_obj["caption"]

    if not headers and not rows:
        add_textbox(slide, "Table data is empty.", 0.8, 1.8, 8.0, 1.0, font_size=18)
        return

    n_rows = len(rows) + (1 if headers else 0)
    n_cols = len(headers) if headers else max((len(row) for row in rows), default=1)

    shape = slide.shapes.add_table(
        n_rows,
        n_cols,
        Inches(0.5),
        Inches(1.3),
        Inches(9.0),
        Inches(4.8),
    )
    ppt_table = shape.table

    # Set column widths evenly for now.
    col_width = Inches(9.0 / max(n_cols, 1))
    for i in range(n_cols):
        ppt_table.columns[i].width = col_width

    current_row = 0

    if headers:
        for col_idx, value in enumerate(headers):
            cell = ppt_table.cell(0, col_idx)
            cell.text = str(value)
            for p in cell.text_frame.paragraphs:
                p.font.bold = True
                p.font.size = Pt(12)
        current_row = 1

    for row_idx, row in enumerate(rows):
        for col_idx in range(n_cols):
            value = row[col_idx] if col_idx < len(row) else ""
            cell = ppt_table.cell(current_row + row_idx, col_idx)
            cell.text = str(value)
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(11)

    if caption:
        add_textbox(slide, caption, 0.6, 6.3, 8.8, 0.5, font_size=12)


def add_fallback_slide(prs: Presentation, slide_data: Dict[str, Any]) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    add_title(slide, get_title_text(slide_data))

    content = slide_data.get("content", {})
    text = content.get("text", "") or f"Unsupported slide_type: {slide_data.get('slide_type')}"
    add_textbox(slide, text, 0.7, 1.5, 8.5, 4.8, font_size=20)


def render_presentation(stage3_data: Dict[str, Any], output_path: Path, base_dir: Path) -> None:
    prs = Presentation()

    presentation_meta = stage3_data.get("presentation", {})
    title = presentation_meta.get("presentation_title")
    if title:
        prs.core_properties.title = str(title)

    slides = stage3_data.get("slides", []) or []

    for slide_data in slides:
        slide_type = slide_data.get("slide_type")

        if slide_type == "text":
            add_text_slide(prs, slide_data)
        elif slide_type == "bullet":
            add_bullet_slide(prs, slide_data)
        elif slide_type == "image":
            add_image_slide(prs, slide_data, base_dir)
        elif slide_type == "table":
            add_table_slide(prs, slide_data)
        else:
            add_fallback_slide(prs, slide_data)

    prs.save(str(output_path))


def main() -> None:
    stage3_data = load_json(INPUT_JSON)
    base_dir = INPUT_JSON.parent.resolve()
    render_presentation(stage3_data, OUTPUT_PPTX, base_dir)
    print(f"Saved PowerPoint to {OUTPUT_PPTX}")


if __name__ == "__main__":
    main()
