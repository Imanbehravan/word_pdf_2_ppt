from pathlib import Path

sample_markdown = """
# RFP - سامانه هوشمند تولید اسلاید تعاملی فارسی و دوزبانه

## عنوان پروژه
طراحی و توسعه سامانه هوشمند تولید، طراحی و ویرایش اسلایدهای تعاملی فارسی و دوزبانه با خروجی استاندارد Microsoft PowerPoint (PPTX) و قابلیت اجرا به‌صورت آفلاین.

## هدف نهایی پروژه
توسعه سامانه‌ای مشابه Gamma و Tome با تمرکز بر زبان فارسی که بتواند از ورودی‌های مختلف شامل Word، PDF، PowerPoint و متن خام، اسلایدهای حرفه‌ای، قابل ویرایش و تعاملی تولید نماید.

## محصول نهایی باید:
- خروجی استاندارد PPTX تولید کند.
- تمامی اجزای اسلاید قابل ویرایش باشند.
- از زبان فارسی، انگلیسی و محتوای ترکیبی فارسی-انگلیسی پشتیبانی کامل نماید.
- قابلیت استفاده از مدل‌های ابری و مدل‌های محلی Local Models را داشته باشد.

## ویژگی‌های اصلی سیستم
سامانه باید بتواند ساختار محتوای ورودی را تشخیص دهد و آن را به ساختار مناسب برای ارائه تبدیل کند.

### پردازش فایل Word
- تشخیص عنوان اصلی سند
- تشخیص تیترها و زیرتیترها
- استخراج پاراگراف‌ها
- استخراج بولت‌ها و شماره‌گذاری‌ها
- تولید ساختار سلسله‌مراتبی مناسب برای اسلاید

### خروجی پاورپوینت
- تولید فایل PPTX استاندارد
- امکان ویرایش کامل متن‌ها، شکل‌ها و اجزای اسلاید
- پشتیبانی از چیدمان راست‌به‌چپ برای فارسی
""".strip()


prompt = f"""
You are an expert document structure analyzer.

Your task is to convert the provided Markdown-like document content into a clean hierarchical JSON structure for generating a PowerPoint presentation.

IMPORTANT:
Return ONLY valid JSON.
Do NOT add explanations.
Do NOT add markdown code fences.
Do NOT write anything before or after the JSON.
The output must be directly parseable by JSON.parse or json.loads.

Your goal:
Analyze the document semantically, not just by formatting.
Detect the main title, sections, subsections, paragraphs, bullet points, and logical hierarchy.

Rules:
1. The first major heading or the most general heading should become the root "title".
2. Use Markdown headings as structural hints:
   - # means main document title
   - ## means level 1 section
   - ### means level 2 subsection
   - #### means level 3 subsection
3. If a line looks like a heading but is not marked with #, infer whether it should be a section heading.
4. Bullet items starting with "-", "*", or numbers should become content items with type "bullet".
5. Normal explanatory text should become content items with type "paragraph".
6. Keep Persian, English, and mixed-language text exactly as written.
7. Do not summarize aggressively. Preserve the important meaning of the original text.
8. Do not invent content that does not exist in the input.
9. If a section has nested subsections, put them inside "subsections".
10. Every section object must include:
   - heading
   - level
   - content
   - subsections
11. "content" must always be an array.
12. "subsections" must always be an array.
13. If a section has no content, use an empty array.
14. If a section has no subsections, use an empty array.

Required JSON schema:
{{
  "title": "string",
  "sections": [
{{
"heading": "string",
"level": 1,
"content": [
{{
"type": "paragraph",
"text": "string"
}},
{{
"type": "bullet",
"text": "string"
}}
],
"subsections": [
{{
"heading": "string",
"level": 2,
"content": [],
"subsections": []
}}
]
}}
  ]
}}

Input Markdown-like document:
---
{sample_markdown}
---

Now return only the final valid JSON.
""".strip()


Path("D:\projects\word_pdf_2_ppt\prompt.txt").write_text(prompt, encoding="utf-8")

print(prompt)
print("\n\nSaved to prompt.txt")