import json
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor


outline_json = """
{
  "title": "RFP - سامانه هوشمند تولید اسلاید تعاملی فارسی و دوزبانه",
  "sections": [
    {
      "heading": "عنوان پروژه",
      "level": 1,
      "content": [
        {
          "type": "paragraph",
          "text": "طراحی و توسعه سامانه هوشمند تولید، طراحی و ویرایش اسلایدهای تعاملی فارسی و دوزبانه با خروجی استاندارد Microsoft PowerPoint (PPTX) و قابلیت اجرا به‌صورت آفلاین."
        }
      ],
      "subsections": []
    },
    {
      "heading": "هدف نهایی پروژه",
      "level": 1,
      "content": [
        {
          "type": "paragraph",
          "text": "توسعه سامانه‌ای مشابه Gamma و Tome با تمرکز بر زبان فارسی که بتواند از ورودی‌های مختلف شامل Word، PDF، PowerPoint و متن خام، اسلایدهای حرفه‌ای، قابل ویرایش و تعاملی تولید نماید."
        }
      ],
      "subsections": []
    },
    {
      "heading": "محصول نهایی",
      "level": 1,
      "content": [
        {
          "type": "bullet",
          "text": "خروجی استاندارد PPTX تولید کند."
        },
        {
          "type": "bullet",
          "text": "تمامی اجزای اسلاید قابل ویرایش باشند."
        },
        {
          "type": "bullet",
          "text": "از زبان فارسی، انگلیسی و محتوای ترکیبی فارسی-انگلیسی پشتیبانی کامل نماید."
        },
        {
          "type": "bullet",
          "text": "قابلیت استفاده از مدل‌های ابری و مدل‌های محلی Local Models را داشته باشد."
        }
      ],
      "subsections": []
    },
    {
      "heading": "ویژگی‌های اصلی سیستم",
      "level": 1,
      "content": [
        {
          "type": "paragraph",
          "text": "سامانه باید بتواند ساختار محتوای ورودی را تشخیص دهد و آن را به ساختار مناسب برای ارائه تبدیل کند."
        }
      ],
      "subsections": [
        {
          "heading": "پردازش فایل Word",
          "level": 2,
          "content": [
            {
              "type": "bullet",
              "text": "تشخیص عنوان اصلی سند"
            },
            {
              "type": "bullet",
              "text": "تشخیص تیترها و زیرتیترها"
            },
            {
              "type": "bullet",
              "text": "استخراج پاراگراف‌ها"
            },
            {
              "type": "bullet",
              "text": "استخراج بولت‌ها و شماره‌گذاری‌ها"
            },
            {
              "type": "bullet",
              "text": "تولید ساختار سلسله‌مراتبی مناسب برای اسلاید"
            }
          ],
          "subsections": []
        },
        {
          "heading": "خروجی پاورپوینت",
          "level": 2,
          "content": [
            {
              "type": "bullet",
              "text": "تولید فایل PPTX استاندارد"
            },
            {
              "type": "bullet",
              "text": "امکان ویرایش کامل متن‌ها، شکل‌ها و اجزای اسلاید"
            },
            {
              "type": "bullet",
              "text": "پشتیبانی از چیدمان راست‌به‌چپ برای فارسی"
            }
          ],
          "subsections": []
        }
      ]
    }
  ]
}
"""


def content_to_bullets(content):
    """
    تبدیل content شامل paragraph و bullet به لیست متن قابل نمایش در اسلاید
    """
    bullets = []

    for item in content:
        text = item.get("text", "").strip()
        if not text:
            continue

        bullets.append(text)

    return bullets


def build_slides_plan(outline):
    """
    تبدیل JSON ساختاری به لیست اسلایدها
    """
    slides = []

    # اسلاید کاور
    slides.append({
        "type": "cover",
        "title": outline.get("title", "Presentation"),
        "subtitle": "Generated from structured document outline"
    })

    for section in outline.get("sections", []):
        section_heading = section.get("heading", "")
        section_content = content_to_bullets(section.get("content", []))
        subsections = section.get("subsections", [])

        # اگر خود section محتوا دارد، برایش اسلاید بساز
        if section_content:
            slides.append({
                "type": "content",
                "title": section_heading,
                "bullets": section_content
            })

        # هر subsection را به عنوان اسلاید جدا اضافه کن
        for subsection in subsections:
            subsection_heading = subsection.get("heading", "")
            subsection_content = content_to_bullets(subsection.get("content", []))

            slides.append({
                "type": "content",
                "title": subsection_heading,
                "bullets": subsection_content
            })

    return slides


def set_text_style(text_frame, font_name="Tahoma", font_size=22, color=(40, 40, 40)):
    """
    اعمال فونت و استایل روی تمام پاراگراف‌های یک text_frame
    """
    for paragraph in text_frame.paragraphs:
        paragraph.alignment = PP_ALIGN.RIGHT

        for run in paragraph.runs:
            run.font.name = font_name
            run.font.size = Pt(font_size)
            run.font.color.rgb = RGBColor(*color)


def add_cover_slide(prs, title, subtitle=""):
    slide_layout = prs.slide_layouts[6]  # Blank
    slide = prs.slides.add_slide(slide_layout)

    # عنوان
    title_box = slide.shapes.add_textbox(
        Inches(0.7), Inches(1.8), Inches(12), Inches(1.2)
    )
    title_tf = title_box.text_frame
    title_tf.clear()

    p = title_tf.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    run = p.add_run()
    run.text = title
    run.font.name = "Tahoma"
    run.font.size = Pt(34)
    run.font.bold = True
    run.font.color.rgb = RGBColor(20, 40, 80)

    # زیرعنوان
    subtitle_box = slide.shapes.add_textbox(
        Inches(0.7), Inches(3.2), Inches(12), Inches(0.8)
    )
    subtitle_tf = subtitle_box.text_frame
    subtitle_tf.clear()

    p = subtitle_tf.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    run = p.add_run()
    run.text = subtitle
    run.font.name = "Tahoma"
    run.font.size = Pt(20)
    run.font.color.rgb = RGBColor(90, 90, 90)


def add_content_slide(prs, title, bullets):
    slide_layout = prs.slide_layouts[6]  # Blank
    slide = prs.slides.add_slide(slide_layout)

    # عنوان اسلاید
    title_box = slide.shapes.add_textbox(
        Inches(0.7), Inches(0.4), Inches(12), Inches(0.8)
    )
    title_tf = title_box.text_frame
    title_tf.clear()

    p = title_tf.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    run = p.add_run()
    run.text = title
    run.font.name = "Tahoma"
    run.font.size = Pt(30)
    run.font.bold = True
    run.font.color.rgb = RGBColor(20, 60, 120)

    # محتوای اسلاید
    body_box = slide.shapes.add_textbox(
        Inches(1.0), Inches(1.5), Inches(11.5), Inches(5.5)
    )
    body_tf = body_box.text_frame
    body_tf.clear()
    body_tf.word_wrap = True

    for i, bullet in enumerate(bullets):
        if i == 0:
            p = body_tf.paragraphs[0]
        else:
            p = body_tf.add_paragraph()

        p.alignment = PP_ALIGN.RIGHT
        p.level = 0

        run = p.add_run()
        run.text = f"• {bullet}"
        run.font.name = "Tahoma"
        run.font.size = Pt(22)
        run.font.color.rgb = RGBColor(50, 50, 50)


def create_pptx(outline, output_path="generated_presentation.pptx"):
    prs = Presentation()

    # نسبت وایداسکرین 16:9
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    slides_plan = build_slides_plan(outline)

    for slide_data in slides_plan:
        if slide_data["type"] == "cover":
            add_cover_slide(
                prs,
                title=slide_data["title"],
                subtitle=slide_data.get("subtitle", "")
            )
        else:
            add_content_slide(
                prs,
                title=slide_data["title"],
                bullets=slide_data.get("bullets", [])
            )

    prs.save(output_path)
    print(f"PPTX created: {output_path}")


if __name__ == "__main__":
    outline = json.loads(outline_json)
    create_pptx(outline)
