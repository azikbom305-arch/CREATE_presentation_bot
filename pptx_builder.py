import os
import io
import re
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


def _capitalize_first(text: str) -> str:
    s = str(text or "").strip()
    if not s:
        return ""
    return s[0].upper() + s[1:]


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
        return None
    raw = img_obj
    if isinstance(img_obj, dict):
        raw = img_obj.get("image_bytes") or img_obj.get("image_path") or img_obj.get("image")

    if not raw:
        return None

    if isinstance(raw, (bytes, bytearray)):
        return io.BytesIO(raw)
    if hasattr(raw, "read"):
        try:
            raw.seek(0)
            return io.BytesIO(raw.read())
        except Exception:
            return None
    if isinstance(raw, str) and os.path.exists(raw):
        return raw

    return None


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


def _clean_source_title(raw_src: str) -> str:
    text = re.sub(r"https?://[^\s\)]+", "", raw_src).strip(" -–—|,()")
    if not text or re.fullmatch(r"[a-zA-Z0-9.-]+\.[a-z]{2,6}", text):
        return ""
    return _capitalize_first(text)


def _add_footer(slide, idx: int, total: int, theme):
    num_box = slide.shapes.add_textbox(Inches(11.5), Inches(6.95), Inches(1.15), Inches(0.35))
    ntf = num_box.text_frame
    np = ntf.paragraphs[0]
    np.alignment = PP_ALIGN.RIGHT
    np.text = f"{idx + 1} / {total}"
    np.font.size = Pt(11)
    np.font.bold = True
    np.font.color.rgb = theme["muted"]


def _detect_language_texts(main_title: str, raw_slides: list) -> dict:
    sample = (main_title + " " + " ".join(str(s.get("title", "")) for s in raw_slides if isinstance(s, dict))).lower()
    cyrillic_count = sum(1 for ch in sample if "\u0400" <= ch <= "\u04ff")
    if cyrillic_count > 10:
        return {
            "refs_title": "Использованная литература и источники",
            "thanks_title": "Спасибо за внимание!",
            "thanks_sub": "Буду рад ответить на ваши вопросы.",
        }
    uz_markers = ["o'", "g'", "va ", "uchun", "bilan", "qanday", "asosiy", "rivojlanish", "tizim", "haqida", "ilmiy"]
    if any(m in sample for m in uz_markers):
        return {
            "refs_title": "Foydalanilgan adabiyotlar va manbalar",
            "thanks_title": "E'tiboringiz uchun rahmat!",
            "thanks_sub": "Savol va takliflaringiz bo'lsa, marhamat.",
        }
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

    real_sources = []
    if isinstance(content_data, dict):
        main_title = _capitalize_first(content_data.get("main_title") or content_data.get("title") or "Taqdimot")
        main_subtitle = _capitalize_first(content_data.get("subtitle", ""))
        raw_slides = [s for s in (content_data.get("slides") or []) if isinstance(s, dict)]
        real_sources = content_data.get("real_sources") or []
    elif isinstance(content_data, list):
        main_title = "Taqdimot"
        main_subtitle = ""
        raw_slides = [s for s in content_data if isinstance(s, dict)]
    else:
        main_title = _capitalize_first(str(content_data))
        main_subtitle = ""
        raw_slides = []

    lang_labels = _detect_language_texts(main_title, raw_slides)

    # To'qima kitoblar o'rniga haqiqiy qidiruv manbalari + real o'zbek tilidagi klassik qo'llanmalar
    references = []
    seen_refs = set()
    for src in real_sources:
        cleaned = _clean_source_title(str(src))
        if cleaned and cleaned.lower() not in seen_refs and len(cleaned) > 6:
            seen_refs.add(cleaned.lower())
            references.append(cleaned)

    verified_academic_refs = [
        "Aminov M., Madvaliyev A., Mahkamov N., Mahmudov N. Davlat tilida ish yuritish: amaliy qo'llanma. — Toshkent: O'zbekiston nashriyoti.",
        "O'zbekiston Milliy ensiklopediyasi (1–12-jildlar). — Toshkent: «O'zbekiston milliy ensiklopediyasi» Davlat ilmiy nashriyoti.",
        "O'zbekiston Respublikasi Oliy ta'lim, fan va innovatsiyalar vazirligi tasdiqlagan namunaviy o'quv dasturi va ma'ruza matnlari.",
        "Alisher Navoiy nomidagi O'zbekiston Milliy kutubxonasi ilmiy-uslubiy materiallar fondi.",
    ]
    for v_ref in verified_academic_refs:
        if len(references) >= 6:
            break
        if v_ref.lower() not in seen_refs:
            seen_refs.add(v_ref.lower())
            references.append(v_ref)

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

    # Zaxira rasm (biror slaydda rasm yuklanmay bo'sh qolsa, shu zaxiradan olinadi)
    valid_streams = [_extract_image_stream(im) for im in slide_images]
    valid_streams = [st for st in valid_streams if st is not None]

    for idx, item in enumerate(slides_list):
        slide = prs.slides.add_slide(blank_layout)
        _set_bg(slide, theme["bg"])
        slide_type = item.get("_type", "content")

        if slide_type == "cover":
            _add_rect(slide, MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.1), Inches(0.15), Inches(5.3), theme["accent"])

            author_info = kwargs.get("author_info") or {}
            if not author_info and author_name:
                author_info = {"full_name": author_name}

            inst = str(author_info.get("institution", "")).strip()
            subj = _capitalize_first(author_info.get("subject_name", ""))
            grp = str(author_info.get("group_name", "")).strip()
            fname = str(author_info.get("full_name", "")).strip()

            raw_img = slide_images[0] if len(slide_images) > len(raw_slides) else None
            img_stream = _extract_image_stream(raw_img)
            has_cover_img = bool(img_stream)
            title_w = Inches(7.1) if has_cover_img else Inches(11.3)

            top_meta = []
            if inst:
                top_meta.append(inst.upper())
            if subj:
                top_meta.append(f"«{subj}» fanidan taqdimot")

            title_top = Inches(1.2)
            if top_meta:
                meta_box = slide.shapes.add_textbox(Inches(1.2), Inches(1.1), title_w, Inches(0.85))
                mtf = meta_box.text_frame
                mtf.word_wrap = True
                mp = mtf.paragraphs[0]
                mp.text = "  •  ".join(top_meta)
                mp.font.size = Pt(14)
                mp.font.bold = True
                mp.font.color.rgb = theme["accent"]
                title_top = Inches(1.95)

            tb = slide.shapes.add_textbox(Inches(1.2), title_top, title_w, Inches(3.1))
            tf = tb.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = item["title"]
            p.font.size = Pt(36)
            p.font.bold = True
            p.font.color.rgb = theme["title"]

            if item.get("subtitle"):
                p_sub = tf.add_paragraph()
                p_sub.text = item["subtitle"]
                p_sub.space_before = Pt(14)
                p_sub.font.size = Pt(18)
                p_sub.font.color.rgb = theme["muted"]

            if fname or grp:
                author_parts = []
                if grp:
                    author_parts.append(grp)
                if fname:
                    author_parts.append(fname)
                author_line = "Bajardi: " + " — ".join(author_parts)

                abox = slide.shapes.add_textbox(Inches(1.2), Inches(5.45), title_w, Inches(0.8))
                atf = abox.text_frame
                atf.word_wrap = True
                ap = atf.paragraphs[0]
                ap.text = author_line
                ap.font.size = Pt(16)
                ap.font.bold = True
                ap.font.color.rgb = theme["text"]

            if has_cover_img:
                _place_picture_box(slide, img_stream, Inches(8.6), Inches(1.3), Inches(4.0), Inches(4.9), theme)

            # 1-slayd ham 1 / 20 deb raqamlanadi, shunda 2-slayd 2 / 20 bo'lib to'g'ri ketadi
            _add_footer(slide, idx, total_slides, theme)
            continue

        if slide_type == "references":
            _add_rect(slide, MSO_SHAPE.RECTANGLE, Inches(0.7), Inches(0.52), Inches(0.12), Inches(0.68), theme["accent"])
            header_box = slide.shapes.add_textbox(Inches(0.95), Inches(0.42), Inches(11.6), Inches(0.88))
            htf = header_box.text_frame
            htf.word_wrap = True
            hp = htf.paragraphs[0]
            hp.text = _capitalize_first(item["title"])
            hp.font.size = Pt(26)
            hp.font.bold = True
            hp.font.color.rgb = theme["title"]

            _add_rect(slide, MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(1.48), Inches(11.9), Inches(5.25), theme["card"])

            ref_box = slide.shapes.add_textbox(Inches(1.05), Inches(1.72), Inches(11.2), Inches(4.8))
            rtf = ref_box.text_frame
            rtf.word_wrap = True
            rtf.vertical_anchor = MSO_ANCHOR.TOP

            refs_to_show = item["refs"][:8]
            for r_idx, ref_text in enumerate(refs_to_show):
                rp = rtf.paragraphs[0] if r_idx == 0 else rtf.add_paragraph()
                rp.text = f"{r_idx + 1}.  {ref_text}"
                rp.font.size = Pt(15) if len(refs_to_show) <= 6 else Pt(13)
                rp.font.color.rgb = theme["text"]
                rp.space_after = Pt(12)

            _add_footer(slide, idx, total_slides, theme)
            continue

        if slide_type == "thanks":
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

            _add_footer(slide, idx, total_slides, theme)
            continue

        title_text = _capitalize_first(item.get("title") or f"{idx + 1}-slayd")
        subtitle_text = _capitalize_first(item.get("subtitle", ""))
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

        img_stream = _extract_image_stream(raw_img)
        if not img_stream and valid_streams:
            fallback_candidate = slide_images[content_idx % len(slide_images)] if slide_images else None
            img_stream = _extract_image_stream(fallback_candidate)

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
                tp.text = _capitalize_first(point)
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
                p.text = f"•  {_capitalize_first(point)}"
                p.font.size = Pt(18) if len(bullets) <= 4 else Pt(16)
                p.font.color.rgb = theme["text"]
                p.space_after = Pt(15)

        _add_footer(slide, idx, total_slides, theme)

    file_path = os.path.join(output_dir, f"presentation_{uuid.uuid4().hex[:8]}.pptx")
    prs.save(file_path)
    return file_path
