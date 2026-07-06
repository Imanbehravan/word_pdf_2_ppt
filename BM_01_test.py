import docx
from docx.oxml.ns import qn
import json
import re

def is_bold(run):
    """بررسی بولد بودن ران متنی (با در نظر گرفتن استایل‌های ارث‌بری شده)"""
    if run.bold:
        return True
    rPr = run._r.get_or_add_rPr()
    b_el = rPr.find(qn('w:b'))
    if b_el is not None and b_el.get(qn('w:val')) != 'false':
        return True
    return False


def is_heading_heuristic(paragraph, index=0, total_paragraphs=100):
    """
    Heuristic برای تشخیص Title / Heading / متن عادی
    فقط همین تابع را جایگزین کنید.
    خروجی:
        ('Title', 0)
        ('Heading 1', 1)
        ('Heading 2', 2)
        ('Heading 3', 3)
        ('Heading 4', 4)
        (None, -1)
    """

    text = paragraph.text.strip()
    if not text:
        return None, -1

    runs = [r for r in paragraph.runs if r.text and r.text.strip()]
    if not runs:
        return None, -1

    # -------------------------------------------------
    # state: فقط یک Title در کل سند مجاز است
    # -------------------------------------------------
    if not hasattr(is_heading_heuristic, "_title_found"):
        is_heading_heuristic._title_found = False

    # -------------------------------------------------
    # helpers
    # -------------------------------------------------
    def get_run_font_size_pt(run):
        try:
            if run.font.size:
                return run.font.size.pt
        except:
            pass
        return None

    def get_paragraph_font_size_pt(paragraph_obj):
        sizes = []
        for r in paragraph_obj.runs:
            s = get_run_font_size_pt(r)
            if s is not None:
                sizes.append(s)
        if sizes:
            return max(sizes)
        try:
            if paragraph_obj.style and paragraph_obj.style.font and paragraph_obj.style.font.size:
                return paragraph_obj.style.font.size.pt
        except:
            pass
        return None

    def is_mostly_bold(paragraph_obj):
        text_runs = [r for r in paragraph_obj.runs if r.text and r.text.strip()]
        if not text_runs:
            return False
        bold_chars = 0
        total_chars = 0
        for r in text_runs:
            t = r.text.strip()
            total_chars += len(t)
            if is_bold(r):
                bold_chars += len(t)
        if total_chars == 0:
            return False
        return (bold_chars / total_chars) >= 0.6

    def extract_number_parts(s):
        s = s.strip()
        m = re.match(r'^([\d\u06F0-\u06F9]+(?:[\.\-][\d\u06F0-\u06F9]+)*)', s)
        if not m:
            return []
        raw = m.group(1)
        trans = str.maketrans('۰۱۲۳۴۵۶۷۸۹', '0123456789')
        raw = raw.translate(trans)
        parts = re.split(r'[\.\-]', raw)
        out = []
        for p in parts:
            p = p.strip()
            if p.isdigit():
                out.append(int(p))
        return out

    def looks_like_title(s):
        """
        Title باید:
        - اوایل سند باشد
        - بولد باشد
        - شماره‌گذاری نداشته باشد
        - خیلی شبیه heading‌های بخش‌بندی نباشد
        """
        char_count = len(s)
        word_count = len(s.split())

        if not (12 <= char_count <= 120):
            return False
        if not (2 <= word_count <= 20):
            return False
        if s.endswith('.'):
            return False
        return True

    # -------------------------------------------------
    # features
    # -------------------------------------------------
    mostly_bold = is_mostly_bold(paragraph)
    number_parts = extract_number_parts(text)
    has_numbering = len(number_parts) > 0

    char_count = len(text)
    word_count = len(text.split())

    # -------------------------------------------------
    # Title detection
    # فقط اگر هنوز Title پیدا نشده باشد
    # -------------------------------------------------
    is_early = index <= max(2, int(total_paragraphs * 0.08))

    if (
        not is_heading_heuristic._title_found
        and is_early
        and mostly_bold
        and not has_numbering
        and looks_like_title(text)
        and (char_count >= 20 or word_count >= 4)
    ):
        is_heading_heuristic._title_found = True
        return 'Title', 0

    # -------------------------------------------------
    # Heading detection
    # -------------------------------------------------
    if has_numbering:
        level = min(max(len(number_parts), 1), 4)
        return f'Heading {level}', level

    if mostly_bold:
        # بعد از Title، هر متن بولدِ ساختاری باید heading شود
        if char_count <= 35:
            return 'Heading 1', 1
        elif char_count <= 70:
            return 'Heading 2', 2
        elif char_count <= 110:
            return 'Heading 3', 3
        else:
            return 'Heading 4', 4

    return None, -1

def extract_document_structure(file_path):
    doc = docx.Document(file_path)
    structure = []
    
    current_title = None
    current_h1 = None
    current_h2 = None
    current_h3 = None
    current_h4 = None
    
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
            
        style_name = para.style.name
        h_type = None
        level = -1
        
        # ۱. تشخیص استایل‌های استاندارد (شامل Title و Heading 1 تا 4)
        if 'Title' in style_name:
            h_type, level = 'Title', 0
        elif 'Heading 1' in style_name:
            h_type, level = 'Heading 1', 1
        elif 'Heading 2' in style_name:
            h_type, level = 'Heading 2', 2
        elif 'Heading 3' in style_name:
            h_type, level = 'Heading 3', 3
        elif 'Heading 4' in style_name:
            h_type, level = 'Heading 4', 4
        else:
            # ۲. روش هیوریستیک در صورت عدم وجود استایل‌های پیش‌فرض ورد
            h_type, level = is_heading_heuristic(para)
            
        # بررسی اینکه آیا پاراگراف یک لیست نشانه‌دار (بولت) است
        is_bullet = (
            'List Bullet' in style_name or 
            'List' in style_name or 
            text.startswith(('•', '-', '*', '⁃')) or
            para._p.get_or_add_pPr().find(qn('w:numPr')) is not None
        )
        
        clean_text = text.lstrip('•-*⁃ ').strip()
        
        if h_type:
            # ایجاد نود جدید برای بخش‌بندی ساختار درخت
            header_node = {
                "text": clean_text,
                "level": level,
                "type": h_type,
                "subsections": [],
                "bullets": []
            }
            
            if level == 0:
                structure.append(header_node)
                current_title = header_node
                current_h1 = None
                current_h2 = None
                current_h3 = None
                current_h4 = None
            elif level == 1:
                if current_title:
                    current_title["subsections"].append(header_node)
                else:
                    structure.append(header_node)
                current_h1 = header_node
                current_h2 = None
                current_h3 = None
                current_h4 = None
            elif level == 2:
                if current_h1:
                    current_h1["subsections"].append(header_node)
                else:
                    structure.append(header_node)
                current_h2 = header_node
                current_h3 = None
                current_h4 = None
            elif level == 3:
                if current_h2:
                    current_h2["subsections"].append(header_node)
                elif current_h1:
                    current_h1["subsections"].append(header_node)
                else:
                    structure.append(header_node)
                current_h3 = header_node
                current_h4 = None
            elif level == 4:
                if current_h3:
                    current_h3["subsections"].append(header_node)
                elif current_h2:
                    current_h2["subsections"].append(header_node)
                else:
                    structure.append(header_node)
                current_h4 = header_node
                
        else:
            # تخصیص متن بدنه به نزدیک‌ترین و عمیق‌ترین هدر یا عنوان فعال
            active_node = current_h4 or current_h3 or current_h2 or current_h1 or current_title
            
            content_item = {
                "text": clean_text,
                "is_bullet": is_bullet
            }
            
            if active_node:
                active_node["bullets"].append(content_item)
            else:
                # متون ابتدای سند قبل از هرگونه عنوان یا هدر
                if not structure or structure[0].get("type") != "Introduction":
                    structure.insert(0, {
                        "text": "مقدمه / آغازین",
                        "level": -1,
                        "type": "Introduction",
                        "subsections": [],
                        "bullets": []
                    })
                structure[0]["bullets"].append(content_item)
                
    return structure

# --- نحوه استفاده و ذخیره خروجی ---
if __name__ == "__main__":
    file_path = "D:\python_projects\git_repos\word_pdf_2_ppt\docs\‌BM_01_v_1.docx"  # مسیر فایل ورودی
    doc_structure = extract_document_structure(file_path)
    
    with open("D:\python_projects\git_repos\word_pdf_2_ppt\extracted_presentation_structure.json", "w", encoding="utf-8") as f:
        json.dump(doc_structure, f, ensure_ascii=False, indent=4)
        
    print("استخراج ساختار درختی (شامل Title و Heading 1-4) با موفقیت انجام شد.")
