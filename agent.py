# -*- coding: utf-8 -*-
"""
SlideMaker AI — универсальный агент (версия 20)
- Картинка на титуле — фоном (нижний слой)
- Заголовок на титуле уменьшен
- «Лекция» → «Отчёт»
- Комментарии выводятся, если указаны
"""
import json
import copy
import io
import os
from datetime import datetime
from docx import Document
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE_TYPE

PLAN_FILE = "plan_project.json"
TEMPLATE_FILE = "template.pptx"
TITLE_IMAGE = "images/title_abstract.jpeg"

GREEN = RGBColor(0x00, 0x8A, 0x3E)
BLUE = RGBColor(0x1F, 0x4E, 0x9C)
GREY = RGBColor(0x55, 0x55, 0x55)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def unique_output_name(base):
    if not os.path.exists(base):
        return base
    name, ext = os.path.splitext(base)
    i = 2
    while os.path.exists(f"{name}_{i}{ext}"):
        i += 1
    return f"{name}_{i}{ext}"


def make_output_name(data):
    out = data.get("output_file")
    if out:
        return unique_output_name(out)
    ts = datetime.now().strftime("%Y-%m-%d_%H-%M")
    return unique_output_name(f"output_{ts}.pptx")


def read_plan(path=PLAN_FILE):
    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)
    plan = []
    for s in data["slides"]:
        bullets = []
        for b in s["bullets"]:
            if isinstance(b, list):
                bullets.append((b[0], b[1] if len(b) > 1 else ""))
            else:
                bullets.append((b, ""))
        plan.append((s["title"], bullets, s.get("image")))
    return data, plan


def set_run_font(run, size, bold=False, color=None):
    run.font.name = "Trebuchet MS"
    run.font.size = Pt(size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = color


def remove_bullet(paragraph):
    pPr = paragraph._p.get_or_add_pPr()
    for tag in ("a:buNone", "a:buChar", "a:buAutoNum"):
        for el in pPr.findall(qn(tag)):
            pPr.remove(el)
    pPr.append(pPr.makeelement(qn("a:buNone"), {}))


def auto_font_size(count, has_comments):
    if has_comments:
        if count <= 2: return 22
        if count == 3: return 20
        if count == 4: return 18
        return 16
    else:
        if count <= 2: return 24
        if count == 3: return 22
        if count == 4: return 20
        return 18


def set_text_placeholder(shape, bullets):
    tf = shape.text_frame
    tf.clear()
    count = len(bullets)
    has_comments = any(s for _, s in bullets)
    big_size = auto_font_size(count, has_comments)
    small_size = max(14, big_size - 4)
    first = True
    for big, small in bullets:
        if not first:
            tf.add_paragraph()
        first = False
        p = tf.paragraphs[-1]
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = 1.0
        r1 = p.add_run()
        r1.text = big
        set_run_font(r1, big_size, bold=True, color=BLUE)
        if small:
            p2 = tf.add_paragraph()
            p2.alignment = PP_ALIGN.LEFT
            p2.line_spacing = 1.0
            r2 = p2.add_run()
            r2.text = small
            set_run_font(r2, small_size, bold=False, color=GREY)
            remove_bullet(p2)


def set_title(shape, text, size=28, color=None):
    tf = shape.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    p.line_spacing = 1.0
    r = p.add_run()
    r.text = text
    set_run_font(r, size, bold=True, color=color or BLUE)


def get_bg_image_blob(slide):
    cSld = slide._element.find(qn('p:cSld'))
    if cSld is None: return None
    bg = cSld.find(qn('p:bg'))
    if bg is None: return None
    blip = bg.find('.//' + qn('a:blip'))
    if blip is None: return None
    rId = blip.get(qn('r:embed'))
    if not rId: return None
    try:
        return slide.part.related_part(rId).blob
    except Exception:
        return None


def clone_slide(prs, src_slide):
    new_slide = prs.slides.add_slide(src_slide.slide_layout)
    for shp in list(new_slide.shapes):
        shp._element.getparent().remove(shp._element)
    sw, sh = prs.slide_width, prs.slide_height
    bg_blob = get_bg_image_blob(src_slide)
    if bg_blob is not None:
        pic = new_slide.shapes.add_picture(io.BytesIO(bg_blob), 0, 0, sw, sh)
        spTree = new_slide.shapes._spTree
        spTree.remove(pic._element)
        spTree.insert(2, pic._element)
    for shp in src_slide.shapes:
        if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
            new_slide.shapes.add_picture(
                image_file=io.BytesIO(shp.image.blob),
                left=shp.left, top=shp.top, width=shp.width, height=shp.height)
        else:
            new_el = copy.deepcopy(shp._element)
            new_slide.shapes._spTree.append(new_el)
    return new_slide


def fix_title_slide(slide, title_text, title_image=None):
    sw = slide.part.package.presentation_part.presentation.slide_width
    sh = slide.part.package.presentation_part.presentation.slide_height

    # Убираем глобус и лишние картинки
    for pic in list(slide.shapes):
        if pic.shape_type == MSO_SHAPE_TYPE.PICTURE:
            if pic.width >= int(sw * 0.9): continue
            if pic.left < int(sw * 0.2) and pic.top > int(sh * 0.5): continue
            if pic.left > int(sw * 0.5):
                pic._element.getparent().remove(pic._element)

    # Картинка-фон на титуле: если передана — ставим на весь слайд в самый низ
    if title_image and os.path.exists(title_image):
        bg_pic = slide.shapes.add_picture(title_image, 0, 0, sw, sh)
        spTree = slide.shapes._spTree
        spTree.remove(bg_pic._element)
        spTree.insert(2, bg_pic._element)
    else:
        # иначе — стандартная картинка
        new_pic = slide.shapes.add_picture(TITLE_IMAGE, 0, 0, sw, sh)
        spTree = slide.shapes._spTree
        spTree.remove(new_pic._element)
        spTree.insert(2, new_pic._element)

    # Заголовок — белым, уменьшен, чтобы не уезжал
    for shp in slide.shapes:
        if shp.name == "Title 1" and shp.has_text_frame:
            set_title(shp, title_text, size=24, color=WHITE)
            # сдвигаем и уменьшаем ширину, чтобы текст не вылезал
            shp.left = int(sw * 0.12)
            shp.width = int(sw * 0.76)

    # Подзаголовок на зелёной полосе — «Отчёт»
    for shp in slide.shapes:
        if shp.name == "Subtitle 2" and shp.has_text_frame:
            if shp.top < int(sh * 0.5):
                shp.text_frame.clear()
            else:
                tf = shp.text_frame
                tf.clear()
                p = tf.paragraphs[0]
                p.alignment = PP_ALIGN.LEFT
                r = p.add_run()
                r.text = "Отчёт"
                set_run_font(r, 20, bold=True, color=WHITE)


def fix_slide_number(slide):
    for shp in slide.shapes:
        if "Slide Number" in shp.name and shp.has_text_frame:
            shp.width = int(shp.width * 2.5)
            shp.left = int(shp.left - shp.width * 0.5)


def add_slide_image(slide, image_path):
    if not os.path.exists(image_path):
        print(f"  ВНИМАНИЕ: картинка не найдена: {image_path}")
        return
    sw = slide.part.package.presentation_part.presentation.slide_width
    sh = slide.part.package.presentation_part.presentation.slide_height
    img_w = int(sw * 0.28); img_h = int(sh * 0.45)
    left = int(sw * 0.68); top = int(sh * 0.30)
    pic = slide.shapes.add_picture(image_path, left, top, img_w, img_h)
    pic.line.color.rgb = GREEN
    pic.line.width = Pt(2)


def narrow_text_field(slide):
    for shp in slide.shapes:
        if shp.name == "Subtitle 2" and shp.has_text_frame:
            sw = slide.part.package.presentation_part.presentation.slide_width
            shp.width = int(sw * 0.60)


def generate_pptx(plan, title_text, output_file, title_image=None):
    prs = Presentation(TEMPLATE_FILE)
    src_title = prs.slides[0]
    src_text = prs.slides[2]
    new_slides = []
    for i, (title, bullets, image) in enumerate(plan):
        src = src_title if i == 0 else src_text
        new_slides.append(clone_slide(prs, src))
    xml_slides = prs.slides._sldIdLst
    for sld in list(xml_slides)[:6]:
        rId = sld.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        prs.part.drop_rel(rId)
        xml_slides.remove(sld)
    for i, (new_slide, (title, bullets, image)) in enumerate(zip(new_slides, plan)):
        for shp in new_slide.shapes:
            if shp.name == "Title 1" and shp.has_text_frame:
                set_title(shp, title, size=30 if i == 0 else 28)
                break
        for shp in new_slide.shapes:
            if shp.name == "Subtitle 2" and shp.has_text_frame:
                set_text_placeholder(shp, bullets)
                break
        if i == 0:
            fix_title_slide(new_slide, title_text, title_image)
        else:
            if image:
                add_slide_image(new_slide, image)
                narrow_text_field(new_slide)
        fix_slide_number(new_slide)
    prs.save(output_file)


def run_agent():
    print("=" * 50)
    print("SlideMaker AI — универсальный агент (версия 20)")
    print("=" * 50)
    data, plan = read_plan()
    output_file = make_output_name(data)
    # картинка-фон для титула: если в плане у первого слайда есть "image" — используем её
    title_image = None
    if plan and len(plan) > 0 and plan[0][2]:
        title_image = plan[0][2]
    print(f"План: {PLAN_FILE} | слайдов: {len(plan)}")
    print(f"Лекция: {data.get('lecture_file', '(не указана)')}")
    print(f"Выход: {output_file}")
    print("Генерирую PPTX...")
    generate_pptx(plan, data.get("title", "Презентация"), output_file, title_image)
    print(f"Готово! Файл: {output_file}")


if __name__ == "__main__":
    run_agent()