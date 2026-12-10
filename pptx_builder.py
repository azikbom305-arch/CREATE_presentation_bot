import os
import io
import uuid
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

THEMES = {
    "modern_dark": {
        "bg": RGBColor(18, 22, 33),
        "card": RGBColor(28, 34, 50),
        "accent": RGBColor(56, 189, 248),
        "title": RGBColor(255, 255, 255),
        "text": RGBColor(226, 232, 240),
        "muted": RGBColor(148, 163, 184),
    },
    "clean_light": {
        "bg": RGBColor(248, 250, 252),
        "card": RGBColor(255, 255, 255),
        "accent": RGBColor(37, 99, 235),
        "title": RGBColor(15, 23, 42),
        "text": RGBColor(51, 65, 85),
        "muted": RGBColor(100, 116, 139),
    },
    "corporate_blue": {
        "bg": RGBColor(240, 244, 248),
        "card": RGBColor(255, 255, 255),
        "accent": RGBColor(14, 116, 144),
        "title": RGBColor(12, 74, 110),
        "text": RGBColor(30, 41, 59),
        "muted": RGBColor(71, 85, 105),
    },
    "academic_green": {
        "bg": RGBColor(244, 247, 245),
        "card": RGBColor(255, 255, 255),
        "accent": RGBColor(21, 128, 61),
        "title": RGBColor(20, 83, 45),
        "text": RGBColor(31, 41, 55),
        "muted": RGBColor(75, 85, 99),
    },
}


def _set_bg(slide, color: RGBColor):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def _add_accent_bar(slide, left, top, width, height, color: RGBColor):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape


def _insert_picture(slide, img_source, left, top, width):
    if not img_source:
        return
    try:
        if isinstance(img_source, (bytes, bytearray)):
            slide.shapes.add_picture(io.BytesIO(img_source), left, top, width=width)
        elif hasattr(img_source, "read"):
            img_source.seek(0)
            slide.shapes.add_picture(img_source, left, top, width=width)
        elif isinstance(img_source, str) and os.path.exists(img_source):
            slide.shapes.add_picture(img_source, left, top, width=width)
    except Exception:
        pass


def build_pptx_file(
    content_data,
    slide_images=None,
    theme_name: str = "modern_dark",
    author: str = "",
    output_dir: str = "generated_pptx",
    **kwargs,
) -> str:
    os.makedirs(output_dir, exist_ok=True)
    theme_key = kwargs.get("theme", theme_name)
    theme = THEMES.get(theme_key, THEMES["modern_dark"])
    author_name = kwargs.get("author_name", author)

    if not isinstance(slide_images, list):
        slide_images = []

    # content_data dict bo'lsa (main_title, subtitle, slides), uni to'g'ri ajratib olamiz
    if isinstance(content_data, dict):
        main_title = str(content_data.get("main_title") or content_data.get("title") or "Taqdimot").strip()
        main_subtitle = str(content_data.get("subtitle", "")).strip()
        raw_slides = content_data.get("slides") or []
        slides_list = [{"title": main_title, "subtitle": main_subtitle, "bullet_points": []}] + list(raw_slides)
    elif isinstance(content_data, list):
        slides_list = content_data
    else:
        slides_list = [{"title": str(content_data), "bullet_points": []}]

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    for idx, item in enumerate(slides_list):
        if isinstance(item, str):
            item = {"title": item, "bullet_points": [item]}
        elif not isinstance(item, dict):
            continue

        slide = prs.slides.add_slide(blank_layout)
        _set_bg(slide, theme["bg"])

        title_text = str(item.get("title") or item.get("heading") or f"{idx + 1}-slayd").strip()
        subtitle_text = str(item.get("subtitle", "")).strip()
        bullets = (
            item.get("bullet_points")
            or item.get("bullets")
            or item.get("points")
            or item.get("content")
            or item.get("text")
            or []
        )
        if isinstance(bullets, str):
            bullets = [line.strip("-• ") for line in bullets.splitlines() if line.strip()]

        # Rasmni item ichidan yoki slide_images ro'yxatidan olamiz
        img_source = item.get("image_path") or item.get("image")
        if not img_source and idx > 0 and (idx - 1) < len(slide_images):
            img_source = slide_images[idx - 1]
        elif not img_source and idx == 0 and len(slide_images) > len(slides_list) - 1:
            img_source = slide_images[0]

        has_image = bool(img_source)

        # 1-slayd: Muqova
        if idx == 0:
            _add_accent_bar(slide, Inches(0.8), Inches(1.4), Inches(0.14), Inches(4.7), theme["accent"])

            title_width = Inches(7.2) if has_image else Inches(11.2)
            tb = slide.shapes.add_textbox(Inches(1.2), Inches(1.6), title_width, Inches(2.6))
            tf = tb.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = title_text
            p.font.size = Pt(40)
            p.font.bold = True
            p.font.color.rgb = theme["title"]

            sub = subtitle_text or (bullets[0] if bullets else "")
            if sub:
                p_sub = tf.add_paragraph()
                p_sub.text = sub
                p_sub.space_before = Pt(18)
                p_sub.font.size = Pt(20)
                p_sub.font.color.rgb = theme["muted"]

            if author_name:
                p_auth = tf.add_paragraph()
                p_auth.text = f"Tayyorladi: {author_name}"
                p_auth.space_before = Pt(28)
                p_auth.font.size = Pt(16)
                p_auth.font.bold = True
                p_auth.font.color.rgb = theme["accent"]

            if has_image:
                _insert_picture(slide, img_source, Inches(8.7), Inches(1.4), Inches(3.9))
            continue

        # Qolgan slaydlar
        _add_accent_bar(slide, Inches(0.7), Inches(0.55), Inches(0.12), Inches(0.65), theme["accent"])

        header_box = slide.shapes.add_textbox(Inches(0.95), Inches(0.45), Inches(11.5), Inches(0.85))
        htf = header_box.text_frame
        htf.word_wrap = True
        hp = htf.paragraphs[0]
        hp.text = title_text
        hp.font.size = Pt(28)
        hp.font.bold = True
        hp.font.color.rgb = theme["title"]

        card_width = Inches(7.3) if has_image else Inches(11.9)
        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(0.7),
            Inches(1.5),
            card_width,
            Inches(5.3),
        )
        card.fill.solid()
        card.fill.fore_color.rgb = theme["card"]
        card.line.fill.background()

        content_box = slide.shapes.add_textbox(
            Inches(1.05),
            Inches(1.8),
            card_width - Inches(0.7),
            Inches(4.7),
        )
        ctf = content_box.text_frame
        ctf.word_wrap = True
        ctf.vertical_anchor = MSO_ANCHOR.TOP

        if not bullets and subtitle_text:
            bullets = [subtitle_text]

        for b_idx, point in enumerate(bullets[:6]):
            p = ctf.paragraphs[0] if b_idx == 0 else ctf.add_paragraph()
            p.text = f"•  {str(point).strip()}"
            p.font.size = Pt(19) if len(bullets) <= 4 else Pt(16)
            p.font.color.rgb = theme["text"]
            p.space_after = Pt(14)

        if has_image:
            _insert_picture(slide, img_source, Inches(8.35), Inches(1.5), Inches(4.25))

        num_box = slide.shapes.add_textbox(Inches(11.8), Inches(6.95), Inches(0.9), Inches(0.35))
        ntf = num_box.text_frame
        np = ntf.paragraphs[0]
        np.alignment = PP_ALIGN.RIGHT
        np.text = f"{idx + 1} / {len(slides_list)}"
        np.font.size = Pt(12)
        np.font.color.rgb = theme["muted"]

    file_path = os.path.join(output_dir, f"presentation_{uuid.uuid4().hex[:8]}.pptx")
    prs.save(file_path)
    return file_path

    file_path = os.path.join(output_dir, f"presentation_{uuid.uuid4().hex[:8]}.pptx")
    prs.save(file_path)
    return file_path
