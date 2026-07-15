import json
from pathlib import Path
from typing import Any, Dict, List, Optional


INPUT_PATH = Path("D:\projects\word_pdf_2_ppt\output\stage2_output.json")
OUTPUT_PATH = Path("D:\projects\word_pdf_2_ppt\output\stage3_output.json")


def load_json(path: Path) -> Dict[str, Any]:
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def save_json(data: Dict[str, Any], path: Path) -> None:
    with path.open("w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def make_slide_id(index: int) -> str:
    return f"slide_{index:04d}"


def build_slide_from_item(section: Dict[str, Any], item: Dict[str, Any], slide_index: int) -> Dict[str, Any]:
    item_type = item.get("item_type")
    metadata = item.get("metadata", {}) or {}

    slide = {
        "slide_id": make_slide_id(slide_index),
        "section_id": section.get("section_id"),
        "section_title": section.get("title"),
        "section_level": section.get("level"),
        "slide_type": item_type,
        "title": section.get("title"),
        "content": {
            "text": "",
            "bullets": [],
            "image": None,
            "table": None
        },
        "source_ref": {
            "canonical_source": section.get("canonical_source", "normalized_items"),
            "order_index": item.get("order_index"),
            "paragraph_index": item.get("paragraph_index"),
            "block_index": metadata.get("block_index"),
            "item_type": item_type
        }
    }

    if item_type in ("text", "bullet"):
        text = item.get("text", "") or ""
        if item_type == "text":
            slide["content"]["text"] = text
        else:
            slide["content"]["bullets"] = [text] if text else []

    elif item_type == "image":
        slide["content"]["image"] = {
            "image_id": metadata.get("image_id"),
            "filename": metadata.get("filename"),
            "path": metadata.get("path"),
            "content_type": metadata.get("content_type"),
            "caption": metadata.get("caption", "")
        }

    elif item_type == "table":
        slide["content"]["table"] = {
            "caption": metadata.get("caption", ""),
            "headers": metadata.get("headers", []),
            "rows": metadata.get("rows", []),
            "row_count": metadata.get("row_count"),
            "column_count": metadata.get("column_count"),
            "header_count": metadata.get("header_count"),
            "total_row_count": metadata.get("total_row_count"),
            "table_data": metadata.get("table_data", {})
        }

    else:
        # fallback: هر نوع ناشناخته را به متن تبدیل می‌کنیم
        slide["content"]["text"] = item.get("text", "") or ""

    return slide


def transform_stage2_to_stage3(stage2_data: Dict[str, Any]) -> Dict[str, Any]:
    presentation = stage2_data.get("presentation", {})
    sections = stage2_data.get("sections", [])

    slides: List[Dict[str, Any]] = []
    slide_index = 1

    for section in sections:
        normalized_items = section.get("normalized_items", []) or []

        for item in normalized_items:
            slide = build_slide_from_item(section, item, slide_index)
            slides.append(slide)
            slide_index += 1

    stage3_data = {
        "presentation": {
            "presentation_title": presentation.get("presentation_title", "Document"),
            "presentation_level": presentation.get("presentation_level", 0),
            "root_type": presentation.get("root_type", "section")
        },
        "slides": slides,
        "meta": {
            "source_file": str(INPUT_PATH.name),
            "generated_by": "rule_based_stage3_transformer",
            "slide_count": len(slides)
        }
    }

    return stage3_data


def main():
    stage2_data = load_json(INPUT_PATH)
    stage3_data = transform_stage2_to_stage3(stage2_data)
    save_json(stage3_data, OUTPUT_PATH)
    print(f"Saved {len(stage3_data['slides'])} slides to {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
