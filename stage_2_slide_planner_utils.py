import json
import mimetypes
import uuid
from typing import Any, Dict, List, Optional


class SectionTransformer:
    def __init__(self):
        self.processed_sections: List[Dict[str, Any]] = []
        self.presentation_metadata: Dict[str, Any] = {}

    def load_document_structure(self, file_path: str) -> Optional[Dict[str, Any]]:
        try:
            with open(file_path, "r", encoding="utf-8") as f:
                data = json.load(f)

            if "document" in data and isinstance(data["document"], list) and data["document"]:
                return data["document"][0]

            print("Warning: 'document' key not found or is empty in the JSON.")
            return None

        except FileNotFoundError:
            print(f"Error: File not found at {file_path}")
            return None
        except json.JSONDecodeError:
            print(f"Error: Could not decode JSON from {file_path}")
            return None

    def _traverse_sections_recursive(
        self,
        section_node: Dict[str, Any],
        parent_id: Optional[str] = None,
        current_path: Optional[List[str]] = None,
    ) -> None:
        if current_path is None:
            current_path = []

        if not isinstance(section_node, dict):
            print(f"Warning: Skipping invalid section node (not a dict): {section_node}")
            return

        if "title" not in section_node:
            print(f"Warning: Skipping invalid section node without title: {section_node}")
            return

        section_title = section_node.get("title", "Untitled Section")
        section_level = section_node.get("level", 0)
        new_path = current_path + [section_title]

        section_id = section_node.get("section_id")
        if not section_id:
            section_id = str(uuid.uuid4())

        processed_section = {
            "section_id": section_id,
            "title": section_title,
            "level": section_level,
            "parent_id": parent_id,
            "path": new_path,
            "source_items": section_node.get("items", []),
            "legacy_content": section_node.get("content", []),
            "legacy_bullets": section_node.get("bullets", []),
            "legacy_images": section_node.get("images", []),
            "legacy_tables": section_node.get("tables", []),
            "subsections_data": [],
            "normalized_items": [],
            "canonical_source": "normalized_items",
        }

        self.processed_sections.append(processed_section)

        subsections = section_node.get("subsections", [])
        if isinstance(subsections, list):
            for sub_section_node in subsections:
                if isinstance(sub_section_node, dict) and "section_id" not in sub_section_node:
                    sub_section_node["section_id"] = str(uuid.uuid4())

                self._traverse_sections_recursive(
                    sub_section_node,
                    parent_id=section_id,
                    current_path=new_path,
                )

    def flatten_sections(self, document_root: Dict[str, Any]) -> List[Dict[str, Any]]:
        self.processed_sections = []

        if document_root and isinstance(document_root, dict):
            self.presentation_metadata = {
                "presentation_title": document_root.get("title", "Untitled Document"),
                "presentation_level": document_root.get("level", 0),
                "root_type": document_root.get("type"),
            }

            self._traverse_sections_recursive(
                document_root,
                parent_id=None,
                current_path=[],
            )
        else:
            print("Error: Invalid document root provided for flattening.")

        return self.processed_sections

    def _normalize_text_item(self, item: Dict[str, Any]) -> Dict[str, Any]:
        return {
            "item_type": "text",
            "text": item.get("value", ""),
            "order_index": item.get("block_index"),
            "paragraph_index": item.get("paragraph_index"),
            "metadata": {
                "block_index": item.get("block_index"),
            },
        }

    def _normalize_bullet_item(self, item: Dict[str, Any]) -> Dict[str, Any]:
        return {
            "item_type": "bullet",
            "text": item.get("value", ""),
            "order_index": item.get("block_index"),
            "paragraph_index": item.get("paragraph_index"),
            "metadata": {
                "block_index": item.get("block_index"),
            },
        }

    def _safe_int(self, value: Any) -> Optional[int]:
        try:
            if value is None:
                return None
            return int(value)
        except (TypeError, ValueError):
            return None

    def _guess_content_type_from_filename(self, filename: Optional[str]) -> Optional[str]:
        if not filename:
            return None

        guessed_type, _ = mimetypes.guess_type(filename)
        return guessed_type

    def _build_image_lookup(self, section: Dict[str, Any]) -> Dict[str, Dict[str, Any]]:
        lookup: Dict[str, Dict[str, Any]] = {}

        for image in section.get("legacy_images", []):
            if not isinstance(image, dict):
                continue

            keys = [
                image.get("id"),
                image.get("filename"),
            ]

            location = image.get("location", {})
            if isinstance(location, dict):
                para_idx = location.get("paragraph_index")
                block_idx = location.get("block_index")
                if para_idx is not None:
                    keys.append(f"paragraph:{para_idx}")
                if block_idx is not None:
                    keys.append(f"block:{block_idx}")

            for key in keys:
                if key:
                    lookup[str(key)] = image

        return lookup

    def _resolve_image_source_data(
        self,
        item: Dict[str, Any],
        image_lookup: Dict[str, Dict[str, Any]],
    ) -> Dict[str, Any]:
        candidates = [
            item.get("id"),
            item.get("filename"),
            f"paragraph:{item.get('paragraph_index')}" if item.get("paragraph_index") is not None else None,
            f"block:{item.get('block_index')}" if item.get("block_index") is not None else None,
        ]

        legacy_image: Dict[str, Any] = {}
        for candidate in candidates:
            if candidate is not None and str(candidate) in image_lookup:
                legacy_image = image_lookup[str(candidate)]
                break

        image_id = item.get("id") or legacy_image.get("id")
        filename = item.get("filename") or legacy_image.get("filename")
        caption = item.get("caption")
        if caption is None:
            caption = legacy_image.get("caption", "")

        path = item.get("path")
        if path is None:
            path = legacy_image.get("path")

        content_type = item.get("content_type")
        if content_type is None:
            content_type = legacy_image.get("content_type")

        # Fallbacks when parser did not persist these fields in source JSON.
        if content_type is None:
            content_type = self._guess_content_type_from_filename(filename)

        if path is None and filename:
            # Keep a portable relative asset path when only filename is available.
            path = f"assets/images/{filename}"

        return {
            "id": image_id,
            "filename": filename,
            "caption": caption or "",
            "path": path,
            "content_type": content_type,
        }

    def _normalize_image_item(
        self,
        item: Dict[str, Any],
        image_lookup: Dict[str, Dict[str, Any]],
    ) -> Dict[str, Any]:
        image_data = self._resolve_image_source_data(item, image_lookup)

        # Backfill source item so stage2 source_items is also complete.
        item["id"] = image_data["id"]
        item["filename"] = image_data["filename"]
        item["caption"] = image_data["caption"]
        item["path"] = image_data["path"]
        item["content_type"] = image_data["content_type"]

        return {
            "item_type": "image",
            "text": "",
            "order_index": item.get("block_index"),
            "paragraph_index": item.get("paragraph_index"),
            "metadata": {
                "block_index": item.get("block_index"),
                "image_id": image_data["id"],
                "filename": image_data["filename"],
                "path": image_data["path"],
                "content_type": image_data["content_type"],
                "caption": image_data["caption"],
            },
        }

    def _extract_table_rows(self, table_value: Any) -> List[Any]:
        if isinstance(table_value, dict):
            rows = table_value.get("rows", [])
            if isinstance(rows, list):
                return rows
            return []

        if isinstance(table_value, list):
            return table_value

        return []

    def _extract_table_headers(self, table_value: Any) -> List[Any]:
        if isinstance(table_value, dict):
            headers = table_value.get("headers", [])
            if isinstance(headers, list):
                return headers
            return []

        return []

    def _compute_column_count(self, headers: List[Any], rows: List[Any]) -> int:
        if headers:
            return len(headers)

        max_columns = 0
        for row in rows:
            if isinstance(row, list):
                max_columns = max(max_columns, len(row))
        return max_columns

    def _build_table_lookup(self, section: Dict[str, Any]) -> Dict[str, Dict[str, Any]]:
        lookup: Dict[str, Dict[str, Any]] = {}

        for table in section.get("legacy_tables", []):
            if not isinstance(table, dict):
                continue

            keys = [table.get("id")]

            location = table.get("location", {})
            if isinstance(location, dict):
                block_idx = location.get("block_index")
                if block_idx is not None:
                    keys.append(f"block:{block_idx}")

            caption = table.get("caption")
            if caption:
                keys.append(f"caption:{caption}")

            for key in keys:
                if key:
                    lookup[str(key)] = table

        return lookup

    def _resolve_table_source_data(
        self,
        item: Dict[str, Any],
        table_lookup: Dict[str, Dict[str, Any]],
    ) -> Dict[str, Any]:
        table_value = item.get("value", {})

        headers: List[Any] = []
        rows: List[Any] = []
        caption = item.get("caption", "")

        if isinstance(item.get("headers"), list):
            headers = item.get("headers", [])

        if isinstance(item.get("rows"), list):
            rows = item.get("rows", [])

        if isinstance(table_value, dict):
            if not headers and isinstance(table_value.get("headers"), list):
                headers = table_value.get("headers", [])
            if not rows and isinstance(table_value.get("rows"), list):
                rows = table_value.get("rows", [])
            if not caption and isinstance(table_value.get("caption"), str):
                caption = table_value.get("caption", "")

        if not rows and isinstance(table_value, list):
            rows = table_value

        candidates = [
            item.get("id"),
            f"block:{item.get('block_index')}" if item.get("block_index") is not None else None,
            f"caption:{caption}" if caption else None,
        ]

        legacy_table: Dict[str, Any] = {}
        for candidate in candidates:
            if candidate is not None and str(candidate) in table_lookup:
                legacy_table = table_lookup[str(candidate)]
                break

        if not headers and isinstance(legacy_table.get("headers"), list):
            headers = legacy_table.get("headers", [])

        if not rows and isinstance(legacy_table.get("rows"), list):
            rows = legacy_table.get("rows", [])

        if not caption:
            caption = legacy_table.get("caption", "")

        data_row_count = len(rows) if isinstance(rows, list) else 0
        column_count = self._compute_column_count(headers, rows)
        header_count = 1 if headers else 0

        total_row_count = self._safe_int(item.get("total_row_count"))
        if total_row_count is None:
            total_row_count = self._safe_int(item.get("n_rows"))
        if total_row_count is None:
            total_row_count = self._safe_int(legacy_table.get("n_rows"))
        if total_row_count is None:
            total_row_count = data_row_count + header_count

        if column_count == 0:
            legacy_n_cols = self._safe_int(item.get("n_cols"))
            if legacy_n_cols is None:
                legacy_n_cols = self._safe_int(legacy_table.get("n_cols"))
            if legacy_n_cols is not None:
                column_count = legacy_n_cols

        table_data = {
            "headers": headers,
            "rows": rows,
            "caption": caption,
            "data_row_count": data_row_count,
            "header_count": header_count,
            "total_row_count": total_row_count,
            "column_count": column_count,
        }

        return {
            "headers": headers,
            "rows": rows,
            "caption": caption,
            "data_row_count": data_row_count,
            "header_count": header_count,
            "total_row_count": total_row_count,
            "column_count": column_count,
            "table_data": table_data,
        }

    def _normalize_table_item(
        self,
        item: Dict[str, Any],
        table_lookup: Dict[str, Dict[str, Any]],
    ) -> Dict[str, Any]:
        table_data = self._resolve_table_source_data(item, table_lookup)

        # Backfill source item so source_items is internally consistent too.
        item["headers"] = table_data["headers"]
        item["rows"] = table_data["rows"]
        item["caption"] = table_data["caption"]
        item["row_count"] = table_data["data_row_count"]
        item["column_count"] = table_data["column_count"]
        item["header_count"] = table_data["header_count"]
        item["total_row_count"] = table_data["total_row_count"]

        return {
            "item_type": "table",
            "text": "",
            "order_index": item.get("block_index"),
            "paragraph_index": item.get("paragraph_index"),
            "metadata": {
                "block_index": item.get("block_index"),
                "caption": table_data["caption"],
                "headers": table_data["headers"],
                "rows": table_data["rows"],
                "row_count": table_data["data_row_count"],
                "column_count": table_data["column_count"],
                "header_count": table_data["header_count"],
                "total_row_count": table_data["total_row_count"],
                "table_data": table_data["table_data"],
            },
        }

    def _normalize_unknown_item(self, item: Dict[str, Any]) -> Dict[str, Any]:
        return {
            "item_type": "unknown",
            "text": str(item.get("value", "")),
            "order_index": item.get("block_index"),
            "paragraph_index": item.get("paragraph_index"),
            "metadata": {
                "block_index": item.get("block_index"),
                "original_type": item.get("type"),
                "raw_item": item,
            },
        }

    def normalize_section_items(self, section: Dict[str, Any]) -> Dict[str, Any]:
        source_items = section.get("source_items", [])
        normalized_items: List[Dict[str, Any]] = []

        if not isinstance(source_items, list):
            source_items = []

        image_lookup = self._build_image_lookup(section)
        table_lookup = self._build_table_lookup(section)

        for item in source_items:
            if not isinstance(item, dict):
                continue

            item_type = item.get("type")

            if item_type == "text":
                normalized_items.append(self._normalize_text_item(item))
            elif item_type == "bullet":
                normalized_items.append(self._normalize_bullet_item(item))
            elif item_type == "image":
                normalized_items.append(self._normalize_image_item(item, image_lookup))
            elif item_type == "table":
                normalized_items.append(self._normalize_table_item(item, table_lookup))
            else:
                normalized_items.append(self._normalize_unknown_item(item))

        section["source_items"] = source_items
        section["normalized_items"] = normalized_items
        section["canonical_source"] = "normalized_items"
        return section

    def normalize_all_sections(self) -> List[Dict[str, Any]]:
        for section in self.processed_sections:
            self.normalize_section_items(section)
        return self.processed_sections


def main_stage2(
    input_json_path: str,
    output_json_path: Optional[str] = None,
) -> Optional[Dict[str, Any]]:
    transformer = SectionTransformer()
    document_root = transformer.load_document_structure(input_json_path)

    if not document_root:
        print("Failed to load or process document structure.")
        return None

    transformer.flatten_sections(document_root)
    transformer.normalize_all_sections()

    output_data = {
        "presentation": transformer.presentation_metadata,
        "sections": transformer.processed_sections,
    }

    if output_json_path:
        try:
            with open(output_json_path, "w", encoding="utf-8") as f:
                json.dump(output_data, f, ensure_ascii=False, indent=2)
            print(f"Stage 2 output saved to {output_json_path}")
        except IOError:
            print(f"Error: Could not write output to {output_json_path}")
            return None
    else:
        print(json.dumps(output_data, ensure_ascii=False, indent=2))

    return output_data


if __name__ == "__main__":
    input_file = r"D:\projects\word_pdf_2_ppt\output\document_structure.json"
    output_file = r"D:\projects\word_pdf_2_ppt\output\stage2_output.json"
    main_stage2(input_file, output_file)
