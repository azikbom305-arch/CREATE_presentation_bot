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
        "bg": RGBColor(15, 23, 42),
        "card": RGBColor(30, 41, 59),
        "card_alt": RGBColor(23, 33, 50),
        "accent": RGBColor(56, 189, 248),
        "accent_soft": RGBColor(14, 116, 144),
        "title": RGBColor(255, 255, 255),
        "text": RGBColor(226, 232, 240),
        "muted": RGBColor(148, 163, 184),
    },
    "clean_light": {
        "bg": RGBColor(248, 250, 252),
        "card": RGBColor(255, 255, 255),
        "card_alt": RGBColor(241, 245, 249),
        "accent": RGBColor(37, 99, 235),
        "accent_soft": RGBColor(219, 234, 254),
        "title": RGBColor(15, 23, 42),
        "text": RGBColor(51, 65, 85),
        "muted": RGBColor(100, 116, 139),
    },
    "corporate_blue": {
        "bg": RGBColor(240, 244, 248),
        "card": RGBColor(255, 255, 255),
        "card_alt": RGBColor(226, 232, 240),
        "accent": RGBColor(14, 116, 144),
        "accent_soft": RGBColor(207, 250, 254),
        "title": RGBColor(12, 74, 110),
        "text": RGBColor(30, 41, 59),
        "muted": RGBColor(71, 85, 105),
    },
    "academic_green": {
        "bg": RGBColor(244, 247, 245),
        "card": RGBColor(255, 255, 255),
        "card_alt": RGBColor(220, 252, 231),
        "accent": RGBColor(21, 128, 61),
        "accent_soft": RGBColor(187, 247, 208),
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


def _add_rect(slide, shape_type, left, top, width, height, fill_color: RGBColor, border_color: RGBColor = None):
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(1.2)
    else:
        shape.line.fill.background()
    return shape


def _extract_image_stream(img_obj):
    if not img_obj:
        return None, ""
    source_caption = ""
    raw = img_obj

    if isinstance(img_obj, dict):
        source_caption = str(img_obj.get("source_text", "")).strip()
        raw = img_obj.get("image_bytes") or img_obj.get("image_path") or img_obj.get("image")

    if not raw:
        return None, source_caption

    if isinstance(raw, (bytes, bytearray)):
        return io.BytesIO(raw), source_caption
    if hasattr(raw, "read"):
        try:
            raw.seek(0)
            return io.BytesIO(raw.read()), source_caption
        except Exception:
            return None, source_caption
    if isinstance(raw, str) and os.path.exists(raw):
        return raw, source_caption

    return None, source_caption


def _place_picture_box(slide, stream, left, top, box_w, box_h, theme):
    if not stream:
        return False
    try:
        _add_rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, left, top, box_w, box_h, theme["card"], theme["accent"])
        pad = Inches(0.12)
        pic = slide.shapes.add_picture(stream, left + pad, top + pad, width=box_w - pad * 2)
        max_h = box_h - pad * 2
        if pic.height > max_h:
            ratio = max_h / pic.height
            pic.height = int(max_h)
            pic.width = int(pic.width * ratio)
            pic.left = int(left + (box_w - pic.width) / 2)
        else:
            pic.top = int(top + (box_h - pic.height) / 2)
        return True
    except Exception:
        return False


def _add_footer(slide, idx: int, total: int, text_source: str, img_source: str, theme):
    parts = []
    if text_source:
        parts.append(f"Manba: {text_source[:65]}")
    if img_source:
        parts.append(img_source[:55])
    footer_str = "  |  ".join(parts)

    if footer_str:
        fbox = slide.shapes.add_textbox(Inches(0.7), Inches(6.95), Inches(10.8), Inches(0.35))
        ftf = fbox.text_frame
        fp = ftf.paragraphs[0]
        fp.text = footer_str
        fp.font.size = Pt(10)
        fp.font.color.rgb = theme["muted"]

    num_box = slide.shapes.add_textbox(Inches(11.7), Inches(6.95), Inches(0.95), Inches(0.35))
    ntf = num_box.text_frame
    np = ntf.paragraphs[0]
    np.alignment = PP_ALIGN.RIGHT
    np.text = f"{idx + 1} / {total}"
    np.font.size = Pt(11)
    np.font.bold = True
    np.font.color.rgb = theme["accent"]


def _detect_language_texts(main_title: str, raw_slides: list) -> dict:
    """Taqdimot tiliga mos 'Foydalanilgan adabiyotlar' va 'E'tiboringiz uchun rahmat!' matnlarini tanlaydi."""
    sample = (main_title + " " + " ".join(str(s.get("title", "")) for s in raw_slides if isinstance(s, dict))).lower()
    # Kirill harflari ko'p bo'lsa — Rus tili
    cyrillic_count = sum(1 for ch in sample if "\u0400" <= ch <= "\u04ff")
    if cyrillic_count > 10:
        return {
            "refs_title": "Использованная литература и источники",
            "thanks_title": "Спасибо за внимание!",
            "thanks_sub": "Буду рад ответить на ваши вопросы.",
        }
    # O'zbek tiliga xos belgi yoki so'zlar
    uz_markers = ["o'", "g'", "va ", "uchun", "bilan", "qanday", "asosiy", "rivojlanish", "tizim", "haqida"]
    if any(m in sample for m in uz_markers):
        return {
            "refs_title": "Foydalanilgan adabiyotlar va manbalar",
            "thanks_title": "E'tiboringiz uchun rahmat!",
            "thanks_sub": "Savol va takliflaringiz bo'lsa, marhamat.",
        }
    # Aks holda — Ingliz tili
    return {
        "refs_title": "References and Sources",
        "thanks_title": "Thank you for your attention!",
        "thanks_sub": "Questions and feedback are welcome.",
    }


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

    if isinstance(content_data, dict):
        main_title = str(content_data.get("main_title") or content_data.get("title") or "Taqdimot").strip()
        main_subtitle = str(content_data.get("subtitle", "")).strip()
        raw_slides = [s for s in (content_data.get("slides") or []) if isinstance(s, dict)]
    elif isinstance(content_data, list):
        main_title = "Taqdimot"
        main_subtitle = ""
        raw_slides = [s for s in content_data if isinstance(s, dict)]
    else:
        main_title = str(content_data)
        main_subtitle = ""
        raw_slides = []

    lang_labels = _detect_language_texts(main_title, raw_slides)

    # Barcha slaydlar va rasmlardan takrorlanmas manbalar ro'yxatini yig'amiz
    references = []
    seen_refs = set()
    for s in raw_slides:
        src = str(s.get("source", "")).strip()
        if src and src.lower() not in seen_refs and len(src) > 3:
            seen_refs.add(src.lower())
            references.append(src)

    for img_obj in slide_images:
        if isinstance(img_obj, dict):
            img_src = str(img_obj.get("source_text", "")).strip()
            img_url = str(img_obj.get("source_url", "")).strip()
            entry = f"{img_src} — {img_url}" if (img_src and img_url and img_url != "AI Generated") else img_src
            if entry and entry.lower() not in seen_refs:
                seen_refs.add(entry.lower())
                references.append(entry)

    if not references:
        references = [
            f"{main_title} — ilmiy-ommabop va ochiq internet ma'lumotlar bazalari",
            "Ochiq litsenziyali raqamli kutubxonalar va tahliliy maqolalar",
        ]

    # Slaydlar ro'yxatini tuzamiz: Muqova + Ichki slaydlar + Adabiyotlar + Rahmat
    slides_list = [{"_type": "cover", "title": main_title, "subtitle": main_subtitle}]
    for s in raw_slides:
        item = dict(s)
        item["_type"] = "content"
        slides_list.append(item)
    slides_list.append({"_type": "references", "title": lang_labels["refs_title"], "refs": references})
    slides_list.append({"_type": "thanks", "title": lang_labels["thanks_title"], "subtitle": lang_labels["thanks_sub"]})

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]
    total_slides = len(slides_list)

    for idx, item in enumerate(slides_list):
        slide = prs.slides.add_slide(blank_layout)
        _set_bg(slide, theme["bg"])
        slide_type = item.get("_type", "content")

        # ==================== 1-SLAYD: MUQOVA ====================
        if slide_type == "cover":
            _add_rect(slide, MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.3), Inches(0.15), Inches(4.9), theme["accent"])

            raw_img = slide_images[0] if len(slide_images) >= len(raw_slides) else None
            img_stream, img_caption = _extract_image_stream(raw_img)
            has_cover_img = bool(img_stream)
            title_w = Inches(7.1) if has_cover_img else Inches(11.3)

            tb = slide.shapes.add_textbox(Inches(1.2), Inches(1.5), title_w, Inches(4.5))
            tf = tb.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = item["title"]
            p.font.size = Pt(38)
            p.font.bold = True
            p.font.color.rgb = theme["title"]

            if item.get("subtitle"):
                p_sub = tf.add_paragraph()
                p_sub.text = item["subtitle"]
                p_sub.space_before = Pt(20)
                p_sub.font.size = Pt(19)
                p_sub.font.color.rgb = theme["muted"]

            if author_name:
                p_auth = tf.add_paragraph()
                p_auth.text = f"Tayyorladi: {author_name}"
                p_auth.space_before = Pt(28)
                p_auth.font.size = Pt(16)
                p_auth.font.bold = True
                p_auth.font.color.rgb = theme["accent"]

            if has_cover_img:
                _place_picture_box(slide, img_stream, Inches(8.6), Inches(1.5), Inches(4.0), Inches(4.4), theme)

            _add_footer(slide, idx, total_slides, "", img_caption, theme)
            continue

        # ==================== OXIRIDAN OLDINGI SLAYD: ADABIYOTLAR ====================
        if slide_type == "references":
            _add_rect(slide, MSO_SHAPE.RECTANGLE, Inches(0.7), Inches(0.52), Inches(0.12), Inches(0.68), theme["accent"])
            header_box = slide.shapes.add_textbox(Inches(0.95), Inches(0.42), Inches(11.6), Inches(0.88))
            htf = header_box.text_frame
            htf.word_wrap = True
            hp = htf.paragraphs[0]
            hp.text = item["title"]
            hp.font.size = Pt(26)
            hp.font.bold = True
            hp.font.color.rgb = theme["title"]

            _add_rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(1.48), Inches(11.9), Inches(5.25), theme["card"])

            ref_box = slide.shapes.add_textbox(Inches(1.05), Inches(1.72), Inches(11.2), Inches(4.8))
            rtf = ref_box.text_frame
            rtf.word_wrap = True
            rtf.vertical_anchor = MSO_ANCHOR.TOP

            refs_to_show = item["refs"][:10]
            for r_idx, ref_text in enumerate(refs_to_show):
                rp = rtf.paragraphs[0] if r_idx == 0 else rtf.add_paragraph()
                rp.text = f"{r_idx + 1}.  {ref_text}"
                rp.font.size = Pt(15) if len(refs_to_show) <= 6 else Pt(13)
                rp.font.color.rgb = theme["text"]
                rp.space_after = Pt(10)

            _add_footer(slide, idx, total_slides, "", "", theme)
            continue

        # ==================== ENG OXIRGI SLAYD: E'TIBORINGIZ UCHUN RAHMAT ====================
        if slide_type == "thanks":
            # Markaziy chiroyli karta
            _add_rect(
                slide,
                MSO_SHAPE.ROUNDED_RECTANGLE,
                Inches(1.6),
                Inches(1.7),
                Inches(10.13),
                Inches(4.1),
                theme["card"],
                theme["accent"],
            )
            # Yuqori aksent chiziq
            _add_rect(slide, MSO_SHAPE.RECTANGLE, Inches(5.4), Inches(2.15), Inches(2.53), Inches(0.1), theme["accent"])

            tbox = slide.shapes.add_textbox(Inches(2.0), Inches(2.5), Inches(9.33), Inches(2.8))
            ttf = tbox.text_frame
            ttf.word_wrap = True

            tp = ttf.paragraphs[0]
            tp.alignment = PP_ALIGN.CENTER
            tp.text = item["title"]
            tp.font.size = Pt(42)
            tp.font.bold = True
            tp.font.color.rgb = theme["title"]

            sp = ttf.add_paragraph()
            sp.alignment = PP_ALIGN.CENTER
            sp.text = item["subtitle"]
            sp.space_before = Pt(18)
            sp.font.size = Pt(19)
            sp.font.color.rgb = theme["muted"]

            mp = ttf.add_paragraph()
            mp.alignment = PP_ALIGN.CENTER
            mp.text = main_title
            mp.space_before = Pt(22)
            mp.font.size = Pt(15)
            mp.font.bold = True
            mp.font.color.rgb = theme["accent"]

            _add_footer(slide, idx, total_slides, "", "", theme)
            continue

        # ==================== ICHKI KONTENT SLAYDLARI ====================
        title_text = str(item.get("title") or f"{idx + 1}-slayd").strip()
        subtitle_text = str(item.get("subtitle", "")).strip()
        text_source = str(item.get("source", "")).strip()
        bullets = (
            item.get("bullet_points")
            or item.get("bullets")
            or item.get("points")
            or item.get("content")
            or []
        )
        if isinstance(bullets, str):
            bullets = [line.strip("-• ") for line in bullets.splitlines() if line.strip()]
        if not bullets and subtitle_text:
            bullets = [subtitle_text]

        content_idx = idx - 1
        raw_img = item.get("image_path") or item.get("image")
        if not raw_img and 0 <= content_idx < len(slide_images):
            raw_img = slide_images[content_idx]

        img_stream, img_caption = _extract_image_stream(raw_img)

        _add_rect(slide, MSO_SHAPE.RECTANGLE, Inches(0.7), Inches(0.52), Inches(0.12), Inches(0.68), theme["accent"])
        header_box = slide.shapes.add_textbox(Inches(0.95), Inches(0.42), Inches(11.6), Inches(0.88))
        htf = header_box.text_frame
        htf.word_wrap = True
        hp = htf.paragraphs[0]
        hp.text = title_text
        hp.font.size = Pt(26)
        hp.font.bold = True
        hp.font.color.rgb = theme["title"]

        layout_mode = content_idx % 3

        if layout_mode == 2:
            area_w = Inches(7.4) if img_stream else Inches(11.9)
            visible_bullets = bullets[:4]
            count = max(1, len(visible_bullets))
            gap = Inches(0.18)
            total_h = Inches(5.25)
            item_h = (total_h - gap * (count - 1)) / count

            for b_idx, point in enumerate(visible_bullets):
                top_pos = Inches(1.48) + b_idx * (item_h + gap)
                _add_rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), top_pos, area_w, item_h, theme["card"])

                badge = _add_rect(
                    slide,
                    MSO_SHAPE.ROUNDED_RECTANGLE,
                    Inches(0.9),
                    top_pos + (item_h - Inches(0.55)) / 2,
                    Inches(0.65),
                    Inches(0.55),
                    theme["accent"],
                )
                btf = badge.text_frame
                bp = btf.paragraphs[0]
                bp.alignment = PP_ALIGN.CENTER
                bp.text = f"0{b_idx + 1}"
                bp.font.size = Pt(15)
                bp.font.bold = True
                bp.font.color.rgb = theme["bg"]

                tbox = slide.shapes.add_textbox(
                    Inches(1.75),
                    top_pos + Inches(0.1),
                    area_w - Inches(1.25),
                    item_h - Inches(0.2),
                )
                ttf = tbox.text_frame
                ttf.word_wrap = True
                ttf.vertical_anchor = MSO_ANCHOR.MIDDLE
                tp = ttf.paragraphs[0]
                tp.text = str(point).strip()
                tp.font.size = Pt(16) if count >= 4 else Pt(18)
                tp.font.color.rgb = theme["text"]

            if img_stream:
                _place_picture_box(slide, img_stream, Inches(8.35), Inches(1.48), Inches(4.28), Inches(5.25), theme)
        else:
            image_on_left = (layout_mode == 1) and bool(img_stream)

            if img_stream:
                if image_on_left:
                    img_left = Inches(0.7)
                    card_left = Inches(5.25)
                else:
                    card_left = Inches(0.7)
                    img_left = Inches(8.35)
                card_w = Inches(7.38)
                _place_picture_box(slide, img_stream, img_left, Inches(1.48), Inches(4.28), Inches(5.25), theme)
            else:
                card_left = Inches(0.7)
                card_w = Inches(11.9)

            _add_rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, card_left, Inches(1.48), card_w, Inches(5.25), theme["card"])

            content_box = slide.shapes.add_textbox(
                card_left + Inches(0.35),
                Inches(1.75),
                card_w - Inches(0.7),
                Inches(4.75),
            )
            ctf = content_box.text_frame
            ctf.word_wrap = True
            ctf.vertical_anchor = MSO_ANCHOR.TOP

            for b_idx, point in enumerate(bullets[:5]):
                p = ctf.paragraphs[0] if b_idx == 0 else ctf.add_paragraph()
                p.text = f"•  {str(point).strip()}"
                p.font.size = Pt(18) if len(bullets) <= 4 else Pt(16)
                p.font.color.rgb = theme["text"]
                p.space_after = Pt(15)

        _add_footer(slide, idx, total_slides, text_source, img_caption, theme)

    file_path = os.path.join(output_dir, f"presentation_{uuid.uuid4().hex[:8]}.pptx")
    prs.save(file_path)
    return file_path
