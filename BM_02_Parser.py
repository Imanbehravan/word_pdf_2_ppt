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
        self.assets_registry = {"images": [], "tables": []}
        self.image_dir = "assets/images"
        os.makedirs(self.image_dir, exist_ok=True)

    def is_bold(self, run):
        return run.bold or (run.style and 'bold' in run.style.name.lower())

    def _get_image_rids_from_paragraph(self, paragraph):
        """استخراج RID تصاویر موجود در یک پاراگراف"""
        rids = []
        p_element = paragraph._element
        # جستجو برای blip (شناسه تصویر در XML ورد)
        for blip in p_element.xpath('.//a:blip'):
            rids.append(blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed'))
        return rids

    def _is_caption(self, text):
        """تشخیص اینکه آیا پاراگراف یک کپشن است یا خیر"""
        prefixes = ["شکل", "جدول", "تصویر", "Figure", "Table", "Img"]
        return any(text.strip().startswith(p) for p in prefixes)

    def is_bullet(self, paragraph):
        p_xml = paragraph._element.xml
        return 'w:numPr' in p_xml or paragraph.text.strip().startswith(('•', '-', '*', '1.', '2.'))

    def classify_paragraph(self, paragraph, index, total):
        # 1. Style-based detection
        style = paragraph.style.name.lower() if paragraph.style else ""
        if 'title' in style or 'عنوان' in style:
            if not self._title_found:
                self._title_found = True
                return "Title", 0
            return "Heading 1", 1
        
        heading_match = re.match(r'heading (\d+)', style)
        if heading_match:
            return f"Heading {heading_match.group(1)}", int(heading_match.group(1))

        # 2. Heuristic-based detection (Fallback)
        text = paragraph.text.strip()
        if not text: return None, None
        
        runs = [r for r in paragraph.runs if r.text.strip()]
        total_chars = sum(len(r.text) for r in runs)
        bold_ratio = sum(len(r.text) for r in runs if self.is_bold(r)) / total_chars if total_chars > 0 else 0

        # Title Detection
        if not self._title_found and index < 5 and bold_ratio > 0.8:
            self._title_found = True
            return "Title", 0
            
        # Numbered Heading Detection (e.g., 1-2. Title)
        if re.match(r'^(\d+(?:[\-\.]\d+)*)\.?\s+', text) and bold_ratio > 0.5:
            level = min(len(re.findall(r'\d+', text.split()[0])), 4)
            return f"Heading {level}", level

        return None, None

    def extract_assets(self, doc):
        """استخراج اولیه تصاویر و جداول برای رجیستری"""
        # استخراج تصاویر
        for rel in doc.part.rels.values():
            if "image" in rel.target_ref:
                img_id = rel.rId
                filename = f"{img_id}.png"
                filepath = os.path.join(self.image_dir, filename)
                with open(filepath, "wb") as f:
                    f.write(rel.target_part.blob)
                self.assets_registry["images"].append({
                    "id": img_id,
                    "filename": filename,
                    "caption": "" # بعداً پر می‌شود
                })

    def _iter_block_items(self, parent):
        if isinstance(parent, DocumentType):
            parent_elm = parent.element.body
        else:
            parent_elm = parent._element
        for child in parent_elm.iterchildren():
            if child.tag.endswith('p'):
                yield Paragraph(child, parent)
            elif child.tag.endswith('tbl'):
                yield Table(child, parent)

    def parse(self, doc_path):
        doc = Document(doc_path)
        self.extract_assets(doc)
        
        root = {
            "type": "section", "title": "Root", "level": 0,
            "content_stream": [], "subsections": [], "images": [], "tables": []
        }
        section_stack = [root]
        
        all_blocks = list(self._iter_block_items(doc))
        total_paras = len([b for b in all_blocks if isinstance(b, Paragraph)])
        para_idx = 0

        for block in all_blocks:
            current_section = section_stack[-1]

            if isinstance(block, Paragraph):
                text = block.text.strip()
                if not text and not self._get_image_rids_from_paragraph(block):
                    continue

                h_type, level = self.classify_paragraph(block, para_idx, total_paras)
                para_idx += 1

                if h_type:
                    new_section = {
                        "type": h_type, "title": text, "level": level,
                        "content_stream": [], "subsections": [], "images": [], "tables": []
                    }
                    # مدیریت سلسله مراتب
                    while len(section_stack) > 1 and section_stack[-1]["level"] >= level:
                        section_stack.pop()
                    section_stack[-1]["subsections"].append(new_section)
                    section_stack.append(new_section)
                else:
                    # بررسی تصویر در پاراگراف
                    img_rids = self._get_image_rids_from_paragraph(block)
                    if img_rids:
                        for rid in img_rids:
                            img_data = next((i for i in self.assets_registry["images"] if i["id"] == rid), None)
                            if img_data:
                                # تلاش برای پیدا کردن کپشن در متن همین پاراگراف یا پاراگراف قبلی/بعدی
                                img_data["caption"] = text if self._is_caption(text) else img_data["caption"]
                                current_section["images"].append(img_data)
                                current_section["content_stream"].append({"type": "image", "id": rid, "data": img_data})
                    
                    # بررسی متن/بولت (اگر کپشن نباشد)
                    elif text:
                        if self._is_caption(text):
                            # بروزرسانی کپشن آخرین تصویر یا جدول اگر کپشن تنها در یک پاراگراف جداست
                            continue 
                        
                        item_type = "bullet" if self.is_bullet(block) else "text"
                        current_section["content_stream"].append({"type": item_type, "value": text})

            elif isinstance(block, Table):
                table_id = f"table_{len(self.assets_registry['tables']) + 1}"
                table_data = {
                    "id": table_id,
                    "rows": [[cell.text.strip() for cell in row.cells] for row in block.rows],
                    "caption": ""
                }
                self.assets_registry["tables"].append(table_data)
                current_section["tables"].append(table_data)
                current_section["content_stream"].append({"type": "table", "id": table_id, "data": table_data})

        return {"document": root["subsections"], "assets": self.assets_registry}

# اجرای پارسر
parser = DocxMediaParser()
final_json = parser.parse("D:\projects\word_pdf_2_ppt\پروپوزال.docx")

with open("refined_document_structure.json", "w", encoding="utf-8") as f:
    json.dump(final_json, f, ensure_ascii=False, indent=2)

print("✅ فیلتر کپشن، اتصال تصاویر و حفظ ترتیب محتوا انجام شد.")
