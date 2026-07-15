import os
import re
import json
from docx import Document
from docx.oxml.ns import qn
from docx.document import Document as DocObject
from docx.table import Table
from docx.text.paragraph import Paragraph

import os
import re
import json
from docx import Document
from docx.enum.section import WD_SECTION
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.document import Document as DocumentType


class DocxMediaParser:
    def __init__(self):
        self._title_found = False
        self.assets_registry = {
            "images": [],
            "tables": []
        }

    def detect_heading_by_style(self, paragraph):
        """تشخیص عنوان/هدینگ بر اساس استایل‌های استاندارد ورد"""
        if not paragraph.style or not paragraph.style.name:
            return None, None

        # نرمال‌سازی نام استایل
        style_name = paragraph.style.name.strip().lower()

        # تشخیص Title
        if style_name in ["title", "عنوان"]:
            if not self._title_found:
                self._title_found = True
                return "Title", 0

            return "Heading 1", 1

        # تشخیص Heading 1-4 (انگلیسی و فارسی)
        # الگوهایی مثل Heading 1 یا Heading1 یا عنوان 1 یا تیتر 1
        patterns = [
            (r"heading\s*([1-4])$", "Heading"),
            (r"عنوان\s*([1-4])$", "Heading"),
            (r"تیتر\s*([1-4])$", "Heading")
        ]

        for pattern, label in patterns:
            match = re.search(pattern, style_name)
            if match:
                level = int(match.group(1))
                return f"{label} {level}", level

        return None, None

    def classify_paragraph(self, paragraph, index, total_paragraphs):
        """
        اولویت‌بندی تشخیص:
        1. ابتدا بررسی استایل رسمی Word
        2. در صورت عدم نتیجه، fallback به heuristic
        """
        h_type, level = self.detect_heading_by_style(paragraph)
        if h_type is not None:
            return h_type, level

        text = paragraph.text.strip()
        if not text:
            return None, None

        return self.is_heading_heuristic(paragraph, index, total_paragraphs)

    
    def is_bold(self, run):
        """بررسی دقیق بولد بودن از طریق ویژگی run و XML"""
        if run.bold:
            return True
        if run._element.xml.find('<w:b') != -1:
            return True
        return False

    
    def is_heading_heuristic(self, paragraph, index, total_paragraphs):
        """
        Fallback detection when Word styles are unavailable.
        Returns:
            ("Title", 0)
            ("Heading N", N)
            (None, None)
        """

        text = paragraph.text.strip()

        if not text:
            return None, None

        # محاسبه نسبت بولد
        runs = [r for r in paragraph.runs if r.text]

        total_chars = sum(len(r.text) for r in runs)

        if total_chars > 0:
            bold_chars = sum(
                len(r.text)
                for r in runs
                if self.is_bold(r)
            )
            bold_ratio = bold_chars / total_chars
        else:
            bold_ratio = 0

        # تشخیص Title
        if (
            not self._title_found
            and index < max(3, total_paragraphs * 0.1)
            and bold_ratio > 0.6
            and not re.match(r'^\d+(\.\d+)*', text)
            and 10 < len(text) < 120
        ):
            self._title_found = True
            return "Title", 0

        # Heading شماره‌دار
        match = re.match(r'^(\d+(?:\.\d+)*)\s+', text)

        if match:
            level = min(len(match.group(1).split('.')), 4)
            return f"Heading {level}", level

        # Heading بولد بدون شماره
        if bold_ratio > 0.8 and len(text) < 100:
            return "Heading 1", 1

        return None, None


    def _iter_block_items(self, parent):
        """
        پیمایش عناصر بدنه سند به ترتیب واقعی:
        paragraph / table
        """
        parent_elm = parent.element.body
        for child in parent_elm.iterchildren():
            if child.tag.endswith('}p'):
                yield Paragraph(child, parent)
            elif child.tag.endswith('}tbl'):
                yield Table(child, parent)


    def _is_table_caption_paragraph(self, paragraph):
        """
        تشخیص اینکه پاراگراف به احتمال زیاد کپشن جدول است.
        """
        text = paragraph.text.strip()
        if not text:
            return False

        style_name = ""
        if paragraph.style is not None and paragraph.style.name:
            style_name = paragraph.style.name.strip().lower()

        if style_name == "caption":
            return True

        patterns = [
            r"^جدول\s*\d+",
            r"^جدول\s*شماره\s*\d+",
            r"^table\s*\d+",
            r"^tbl\s*\d+",
        ]

        text_lower = text.lower()
        return any(re.match(pattern, text_lower) for pattern in patterns)


    def _find_table_caption_from_blocks(self, blocks, table_index, window=3):
        """
        در اسناد فارسی معمولاً کپشن جدول بالای جدول می‌آید.
        اولویت با پاراگراف‌های قبل از جدول است.
        """
        for offset in range(1, window + 1):
            idx = table_index - offset
            if idx < 0:
                break

            block = blocks[idx]
            if not isinstance(block, Paragraph):
                continue

            text = block.text.strip()
            if not text:
                continue

            if self._is_table_caption_paragraph(block):
                return text

            # اگر به یک پاراگراف معمولی رسیدیم، بیشتر دور نشویم
            break

        # fallback: گاهی کپشن زیر جدول می‌آید
        for offset in range(1, window + 1):
            idx = table_index + offset
            if idx >= len(blocks):
                break

            block = blocks[idx]
            if not isinstance(block, Paragraph):
                continue

            text = block.text.strip()
            if not text:
                continue

            if self._is_table_caption_paragraph(block):
                return text

            break

        return ""

    def extract_tables(self, doc):
        """استخراج تمام جدول‌های مستند همراه با caption احتمالی"""
        tables_data = []
        blocks = list(self._iter_block_items(doc))
        table_counter = 0

        for block_idx, block in enumerate(blocks):
            if not isinstance(block, Table):
                continue

            table_counter += 1
            table = block
            caption = self._find_table_caption_from_blocks(blocks, block_idx)

            table_data = {
                "id": f"table_{table_counter}",
                "headers": [],
                "rows": [],
                "caption": caption,
                "n_rows": len(table.rows),
                "n_cols": len(table.columns),
                "location": {
                    "type": "inline",
                    "block_index": block_idx
                }
            }

            for row_idx, row in enumerate(table.rows):
                row_data = [cell.text.strip() for cell in row.cells]
                if row_idx == 0:
                    table_data["headers"] = row_data
                else:
                    table_data["rows"].append(row_data)

            tables_data.append(table_data)
            self.assets_registry["tables"].append(table_data)

        return tables_data


    def _get_image_rids_from_paragraph(self, paragraph):
        """همه rIdهای تصاویر داخل یک پاراگراف را برمی‌گرداند."""
        rids = []
        blips = paragraph._element.xpath('.//*[local-name()="blip"]')
        for blip in blips:
            rid = blip.get(qn('r:embed'))
            if rid:
                rids.append(rid)
        return rids


    def _is_caption_paragraph(self, paragraph):
        """تشخیص اینکه یک پاراگراف به احتمال زیاد کپشن تصویر است."""
        text = paragraph.text.strip()
        if not text:
            return False

        style_name = ""
        if paragraph.style is not None and paragraph.style.name:
            style_name = paragraph.style.name.strip().lower()

        if style_name == "caption":
            return True

        caption_patterns = [
            r'^(figure|fig\.?)\s*\d+',
            r'^(image|photo|pic)\s*\d+',
            r'^(شکل|تصویر|نمودار)\s*\d+',
        ]

        text_lower = text.lower()
        return any(re.match(pattern, text_lower) for pattern in caption_patterns)


    def _find_image_caption(self, paragraphs, image_paragraph_index, window=3):
        """
        کپشن را از پاراگراف‌های اطراف تصویر پیدا می‌کند.
        اولویت با پاراگراف‌های بعدی است، سپس قبلی‌ها.
        """
        # اول: چند پاراگراف بعدی
        for offset in range(1, window + 1):
            idx = image_paragraph_index + offset
            if idx >= len(paragraphs):
                break

            p = paragraphs[idx]
            text = p.text.strip()
            if not text:
                continue

            if self._is_caption_paragraph(p):
                return text

            # اگر به متن عادی رسیدیم، زیاد دور نشویم
            break

        # دوم: چند پاراگراف قبلی
        for offset in range(1, window + 1):
            idx = image_paragraph_index - offset
            if idx < 0:
                break

            p = paragraphs[idx]
            text = p.text.strip()
            if not text:
                continue

            if self._is_caption_paragraph(p):
                return text

            break

        return ""


    def extract_images(self, doc):
        """استخراج تصاویر embedded از مستند همراه با caption احتمالی"""
        image_dir = r"D:\projects\word_pdf_2_ppt\output\assets\images"
        os.makedirs(image_dir, exist_ok=True)

        images_data = []
        seen_rids = set()
        paragraphs = list(doc.paragraphs)

        for para_idx, paragraph in enumerate(paragraphs):
            image_rids = self._get_image_rids_from_paragraph(paragraph)
            if not image_rids:
                continue

            caption = self._find_image_caption(paragraphs, para_idx)

            for image_id in image_rids:
                if image_id in seen_rids:
                    continue
                seen_rids.add(image_id)

                rel = doc.part.rels.get(image_id)
                if rel is None:
                    continue

                if "image" not in rel.target_ref:
                    continue

                image_blob = rel.target_part.blob
                ext = rel.target_part.content_type.split("/")[-1]
                filename = f"{image_id}.{ext}"
                output_path = os.path.join(image_dir, filename)

                with open(output_path, "wb") as f:
                    f.write(image_blob)

                image_data = {
                    "id": image_id,
                    "filename": filename,
                    "caption": caption,
                    "location": {
                        "type": "inline",
                        "paragraph_index": para_idx
                    }
                }

                images_data.append(image_data)
                self.assets_registry["images"].append(image_data)

        return images_data

    def parse_document(self, doc_path):
        """پارس کردن کل مستند با حفظ ترتیب عناصر"""
        doc = Document(doc_path)
        all_items = []

        for element in doc.element.body.iterchildren():
            if element.tag.endswith('p'):
                all_items.append(Paragraph(element, doc))
            elif element.tag.endswith('tbl'):
                all_items.append(Table(element, doc))

        return all_items


    def build_json_structure(self, doc_path):
        """
        ساخت ساختار JSON از سند.

        ویژگی‌ها:
        1. اتصال تصاویر به سکشن مربوطه
        2. اتصال جداول به سکشن مربوطه
        3. حفظ ساختار قدیمی:
        content, bullets, images, tables
        4. ایجاد items برای حفظ ترتیب متن، بولت، تصویر و جدول
        5. جلوگیری از ثبت تکراری کپشن در content و items
        """

        # ---------------------------------------------
        # 1. Reset کردن وضعیت parser
        # ---------------------------------------------
        self._title_found = False

        self.assets_registry = {
            "images": [],
            "tables": []
        }

        doc = Document(doc_path)

        # ---------------------------------------------
        # 2. استخراج assetها قبل از ساخت سکشن‌ها
        # ---------------------------------------------
        # registry تصاویر باید قبل از attach شدن تصاویر پر شده باشد.
        self.extract_images(doc)

        # extract_tables ممکن است علاوه بر return کردن جدول‌ها،
        # assets_registry["tables"] را نیز پر کند.
        tables = self.extract_tables(doc)

        # تمام پاراگراف‌ها و جداول با ترتیب واقعی سند
        all_items = self.parse_document(doc_path)

        total_paragraphs = len(doc.paragraphs)

        # ---------------------------------------------
        # 3. ساخت سکشن ریشه
        # ---------------------------------------------
        root_section = {
            "type": "section",
            "title": "Document",
            "level": 0,

            # ساختار قدیمی؛ برای backward compatibility
            "content": [],
            "bullets": [],
            "tables": [],
            "images": [],

            # ساختار جدید برای حفظ ترتیب عناصر
            "items": [],

            "subsections": []
        }

        structure = [root_section]
        section_stack = [root_section]

        table_counter = 0
        paragraph_index = 0

        # ---------------------------------------------
        # 4. آماده‌سازی کپشن‌ها برای جلوگیری از تکرار
        # ---------------------------------------------
        def normalize_text(value):
            """
            نرمال‌سازی ساده متن برای مقایسه کپشن‌ها.
            فاصله‌های اضافی و فاصله مجازی را مدیریت می‌کند.
            """
            if not value:
                return ""

            value = str(value).replace("\u200c", " ")
            value = re.sub(r"\s+", " ", value)

            return value.strip()

        image_caption_texts = {
            normalize_text(image.get("caption"))
            for image in self.assets_registry.get("images", [])
            if image.get("caption")
        }

        table_caption_texts = {
            normalize_text(table.get("caption"))
            for table in tables
            if table.get("caption")
        }

        all_caption_texts = image_caption_texts | table_caption_texts

        # ---------------------------------------------
        # 5. پیمایش عناصر سند
        # ---------------------------------------------
        for block_index, item in enumerate(all_items):

            # =====================================================
            # Paragraph
            # =====================================================
            if isinstance(item, Paragraph):

                text = item.text.strip()

                # index پاراگراف را حتی برای پاراگراف خالی افزایش می‌دهیم،
                # چون پاراگراف خالی ممکن است حاوی تصویر باشد.
                current_paragraph_index = paragraph_index
                paragraph_index += 1

                # فقط پاراگراف دارای متن را classify می‌کنیم.
                if text:
                    h_type, level = self.classify_paragraph(
                        item,
                        current_paragraph_index,
                        total_paragraphs
                    )
                else:
                    h_type, level = None, None

                # -------------------------------------------------
                # 5.1. تعیین سکشن مقصد
                # -------------------------------------------------
                if text and h_type == "Title":

                    root_section["title"] = text
                    root_section["type"] = "title"

                    target_section = root_section

                elif (
                    text
                    and h_type
                    and h_type.startswith("Heading")
                ):

                    new_section = {
                        "type": h_type,
                        "title": text,
                        "level": level,

                        # ساختار قدیمی
                        "content": [],
                        "bullets": [],
                        "tables": [],
                        "images": [],

                        # ساختار ترتیبی جدید
                        "items": [],

                        "subsections": []
                    }

                    # پیدا کردن parent مناسب بر اساس سطح heading
                    while (
                        len(section_stack) > 1
                        and section_stack[-1]["level"] >= level
                    ):
                        section_stack.pop()

                    section_stack[-1]["subsections"].append(new_section)
                    section_stack.append(new_section)

                    # بسیار مهم:
                    # تصویر داخل پاراگراف heading باید به سکشن جدید وصل شود.
                    target_section = new_section

                else:
                    target_section = section_stack[-1]

                # -------------------------------------------------
                # 5.2. استخراج و اتصال تصاویر همین پاراگراف
                # -------------------------------------------------
                image_rids = self._get_image_rids_from_paragraph(item)

                for rid in image_rids:

                    image_data = next(
                        (
                            image
                            for image in self.assets_registry.get("images", [])
                            if image.get("id") == rid
                        ),
                        None
                    )

                    if not image_data:
                        continue

                    # اضافه کردن تصویر به ساختار قدیمی images
                    image_already_exists = any(
                        image.get("id") == rid
                        for image in target_section["images"]
                    )

                    if not image_already_exists:
                        target_section["images"].append(image_data)

                    # اضافه کردن تصویر به جریان ترتیبی items
                    item_image_already_exists = any(
                        stream_item.get("type") == "image"
                        and stream_item.get("id") == rid
                        and stream_item.get("block_index") == block_index
                        for stream_item in target_section["items"]
                    )

                    if not item_image_already_exists:
                        target_section["items"].append({
                            "type": "image",
                            "id": image_data.get("id"),
                            "filename": image_data.get("filename"),
                            "path": image_data.get("path"),
                            "caption": image_data.get("caption", ""),
                            "content_type": image_data.get("content_type"),
                            "block_index": block_index,
                            "paragraph_index": current_paragraph_index
                        })

                # پاراگراف خالی ممکن است فقط حاوی تصویر باشد.
                # در این حالت تصویر ثبت شده و دیگر متنی برای پردازش نیست.
                if not text:
                    continue

                # Title و Heading فقط ساختار سکشن را ایجاد می‌کنند و
                # نباید دوباره وارد content یا items شوند.
                if (
                    h_type == "Title"
                    or (
                        h_type
                        and h_type.startswith("Heading")
                    )
                ):
                    continue

                # -------------------------------------------------
                # 5.3. جلوگیری از تکرار کپشن
                # -------------------------------------------------
                normalized_paragraph_text = normalize_text(text)

                is_asset_caption = (
                    normalized_paragraph_text in all_caption_texts
                )

                if is_asset_caption:
                    # کپشن قبلاً داخل image.caption یا table.caption
                    # ذخیره شده است؛ بنابراین دوباره به‌عنوان متن اضافه نمی‌شود.
                    continue

                # -------------------------------------------------
                # 5.4. ثبت Bullet
                # -------------------------------------------------
                if self.is_bullet(item):

                    # ساختار قدیمی
                    target_section["bullets"].append(text)

                    # ساختار ترتیبی جدید
                    target_section["items"].append({
                        "type": "bullet",
                        "value": text,
                        "block_index": block_index,
                        "paragraph_index": current_paragraph_index
                    })

                # -------------------------------------------------
                # 5.5. ثبت متن عادی
                # -------------------------------------------------
                else:

                    # ساختار قدیمی
                    target_section["content"].append(text)

                    # ساختار ترتیبی جدید
                    target_section["items"].append({
                        "type": "text",
                        "value": text,
                        "block_index": block_index,
                        "paragraph_index": current_paragraph_index
                    })

            # =====================================================
            # Table
            # =====================================================
            elif isinstance(item, Table):

                target_section = section_stack[-1]

                table_id = f"table_{table_counter + 1}"

                table_data = next(
                    (
                        table
                        for table in tables
                        if table.get("id") == table_id
                    ),
                    None
                )

                if table_data:

                    # اضافه کردن جدول به ساختار قدیمی tables
                    table_already_exists = any(
                        table.get("id") == table_id
                        for table in target_section["tables"]
                    )

                    if not table_already_exists:
                        target_section["tables"].append(table_data)

                    # اضافه کردن جدول به جریان ترتیبی items
                    table_item_already_exists = any(
                        stream_item.get("type") == "table"
                        and stream_item.get("id") == table_id
                        and stream_item.get("block_index") == block_index
                        for stream_item in target_section["items"]
                    )

                    if not table_item_already_exists:
                        target_section["items"].append({
                            "type": "table",
                            "id": table_data.get("id"),
                            "caption": table_data.get("caption", ""),
                            "headers": table_data.get("headers", []),
                            "rows": table_data.get("rows", []),
                            "row_count": table_data.get("row_count"),
                            "column_count": table_data.get("column_count"),
                            "block_index": block_index
                        })

                table_counter += 1

        # ---------------------------------------------
        # 6. خروجی نهایی
        # ---------------------------------------------
        return {
            "document": structure,
            "assets": self.assets_registry
        }



    def is_bullet(self, paragraph):
        """تشخیص bullet با استفاده از استایل و محتوا"""
        style_name = paragraph.style.name if paragraph.style else ""

        if style_name in ["List Bullet", "List", "List Paragraph"]:
            return True

        if '<w:numPr' in paragraph._element.xml:
            return True

        if re.match(r'^[\•\-\u25E6\u2022]', paragraph.text.strip()):
            return True

        return False

def main():
    parser = DocxMediaParser()
    input_file = "D:\projects\word_pdf_2_ppt\پروپوزال.docx"
    output_json = "D:\projects\word_pdf_2_ppt\output\document_structure.json"
    
    os.makedirs("D:\projects\word_pdf_2_ppt\output", exist_ok=True)
    os.makedirs("D:\projects\word_pdf_2_ppt\output/assets\images", exist_ok=True)
    
    try:
        result = parser.build_json_structure(input_file)
        
        # ذخیره نتیجه در فایل JSON
        with open(output_json, 'w', encoding='utf-8') as f:
            json.dump(result, f, ensure_ascii=False, indent=4)
        
        print(f"✅ تحلیل با موفقیت انجام شد. خروجی در {output_json} ذخیره شد.")
    except Exception as e:
        print(f"❌ خطایی رخ داد: {str(e)}")

if __name__ == "__main__":
    main()
