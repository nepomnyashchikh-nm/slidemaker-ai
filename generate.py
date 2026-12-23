# -*- coding: utf-8 -*-
"""
SlideMaker AI — Этап 1 (версия 16)
- Титул: картинка title_abstract на весь слайд, на заднем плане
"""
import copy
import io
from docx import Document
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE_TYPE
from PIL import Image

TEMPLATE_FILE = "template.pptx"
OUTPUT_FILE = "output_lecture1.pptx"

GREEN = RGBColor(0x00, 0x8A, 0x3E)
BLUE = RGBColor(0x1F, 0x4E, 0x9C)
GREY = RGBColor(0x55, 0x55, 0x55)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

SLIDES_PLAN = [
    ("Квантитативная лингвистика: определение, цели, задачи", [
        ("Лекция 1", ""),
    ]),
    ("О чём эта лекция", [
        ("Квантитативная лингвистика как наука", ""),
        ("Определение квантитативной лингвистики", ""),
        ("Основные цели и задачи", ""),
        ("Базовые методы исследования", ""),
        ("Заслуги применения квантитативных методов", ""),
    ]),
    ("Компьютерная лингвистика и современное языкознание", [
        ("Связь с прикладными областями языкознания", ""),
        ("Автоматическая обработка естественного языка (NLP)", ""),
        ("Развивалась в рамках «искусственного интеллекта»", ""),
        ("Количественная информация — не только результат науки, но и продукт", ""),
    ]),
    ("Декларативная и процедурная части", [
        ("Декларативная часть — то, что система «знает»", "Словари, тексты, грамматические таблицы, базы данных, корпусы"),
        ("Процедурная часть — то, что система «делает»", "Алгоритмы обработки, поиска, анализа"),
        ("Методологическая проблема", "Правильное соотношение между «знанием» и алгоритмами"),
    ]),
    ("Методологическая проблема", [
        ("Сколько ресурсов вкладывать в «знание» системы", "Декларативные компоненты"),
        ("Сколько — в алгоритмы", "Процедурные компоненты"),
        ("Это важная методологическая проблема компьютерной лингвистики", "Оценка необходимого соотношения"),
    ]),
    ("Преимущества декларативного подхода", [
        ("Основной акцент — на декларативные средства", ""),
        ("Признание ограниченных возможностей алгоритмического подхода", ""),
        ("Утверждение плодотворности метода аналогии", ""),
        ("Статистический подход к оценке и анализу лингвистических данных", ""),
    ]),
    ("Связь с квантитативной лингвистикой", [
        ("Квантитативная лингвистика опирается на статистический подход", "Статистика и данные — основа"),
        ("На данные и аналогии из больших массивов текстов", "Данные и аналогии"),
        ("Язык слишком сложен для конечного набора алгоритмов", "Статистика и данные — необходимое дополнение"),
    ]),
    ("Основные задачи компьютерной лингвистики (1)", [
        ("Автоматизация составления и обработки машинных словарей", ""),
        ("Автоматизация обнаружения и исправления ошибок при вводе текстов", ""),
        ("Автоматическое индексирование документов и запросов", ""),
        ("Автоматическая классификация и реферирование документов", ""),
        ("Лингвистическое обеспечение поиска информации", ""),
    ]),
    ("Основные задачи компьютерной лингвистики (2)", [
        ("Машинный перевод текстов", "С одних естественных языков на другие"),
        ("Общение пользователей с интеллектуальными системами", "На естественном или близком к нему языке"),
        ("Извлечение фактографической информации", "Из неформализованных текстов"),
        ("Количественный и статистический анализ языковых данных", "Выводит нас к предмету курса"),
    ]),
    ("Количественный и статистический анализ", [
        ("Область пересечения компьютерной и квантитативной лингвистики", "Компьютерная лингвистика — широкое направление, включающее автоматическую обработку языка"),
        ("Выход на предмет нашего курса", "Количественный и статистический анализ языковых данных — последний пункт задач компьютерной лингвистики"),
        ("Что это даёт", "Позволяет перейти от общих задач компьютерной лингвистики к количественным методам"),
    ]),
    ("Квантитативная лингвистика как наука", [
        ("Область языкознания, изучающая язык с помощью количественных методов", "На пересечении лингвистики, математики и статистики"),
        ("Возникла на пересечении лингвистики, математики и статистики", "Количественные характеристики языковых единиц"),
        ("Предмет — количественные характеристики языковых единиц и явлений", "Частоты, распределения, вероятности, закономерности"),
        ("Не просто «считает слова»", "Исследует закономерности в количественных данных"),
    ]),
    ("Закон Ципфа", [
        ("Описывает связь между частотой слова и его рангом в частотном списке", "Закономерность, повторяющаяся в разных языках"),
        ("Это не просто наблюдение, а закономерность", "Повторяется в разных языках и текстах"),
    ]),
    ("Цели квантитативной лингвистики", [
        ("Описать количественные свойства языковых единиц и их распределения", ""),
        ("Выявить статистические закономерности в языке и речи", ""),
        ("Построить модели, объясняющие эти закономерности", ""),
        ("Разработать методы количественного анализа", ""),
        ("Обеспечить эмпирическую базу для теоретических обобщений", ""),
    ]),
    ("Определение (строгое)", [
        ("Раздел языкознания, изучающий количественные характеристики языковых единиц и явлений", "Количественные характеристики"),
        ("Статистические закономерности их распределения и функционирования в речи", "Статистические закономерности"),
        ("С использованием математико-статистических методов и компьютерных технологий", "Инструментарий и средство обработки"),
        ("Важно каждое слово определения", "Количественные характеристики → частоты, вероятности, объёмы, соотношения"),
    ]),
    ("Связь с другими дисциплинами", [
        ("Тесно связана с компьютерной, корпусной и математической лингвистикой", ""),
        ("Но не тождественна им", ""),
        ("Компьютерная лингвистика — более широкое направление", ""),
        ("Корпусная лингвистика — работает с корпусами текстов", ""),
        ("Квантитативная лингвистика — применяет количественные методы к языковым данным", ""),
    ]),
    ("Цели квантитативной лингвистики (подробно)", [
        ("Описание количественных свойств языка", "Какие единицы как часто встречаются, как распределяются"),
        ("Выявление статистических закономерностей", "Закон Ципфа, закон Menzerath-Altmann, законы распределения частот"),
        ("Построение моделей", "Математические и статистические модели"),
        ("Разработка методов", "Применимых к фонетике, морфологии, лексике, синтаксису, дискурсу"),
        ("Обеспечение эмпирической базы для теории", "Количественное подтверждение или опровержение"),
    ]),
    ("Задачи квантитативной лингвистики", [
        ("Сбор и обработка количественных данных о языковых единицах", "Количественные данные"),
        ("Статистический анализ распределений", "Распределения"),
        ("Проверка гипотез о языковых явлениях", "Гипотезы"),
        ("Сравнение количественных характеристик разных языков, жанров, авторов", "Сопоставительный анализ"),
        ("Разработка и применение корпусных методов", "Корпусные методы"),
        ("Интеграция количественных методов с качественным анализом", "Числа + интерпретация"),
    ]),
    ("Базовые методы (1): статистические и корпусные", [
        ("Статистические методы", "Описательная статистика (средние, дисперсии, распределения), инференциальная статистика (проверка гипотез, доверительные интервалы), корреляционный анализ, регрессионный анализ"),
        ("Корпусные методы", "Работа с корпусами текстов: поиск, извлечение конкордансов, анализ частот, коллокаций, дистрибуции"),
    ]),
    ("Базовые методы (2): вероятностные и многомерные", [
        ("Вероятностные методы", "Моделирование языковых явлений с помощью вероятностных распределений: распределение Ципфа, распределение Пуассона, отрицательное биномиальное распределение"),
        ("Методы многомерного анализа", "Кластерный анализ, факторный анализ, анализ соответствий — для выявления структуры данных"),
    ]),
    ("Базовые методы (3): лексикография, стилистика, социолингвистика", [
        ("Квантитативные методы в лексикографии", "Частотные словари, словари сочетаемости, ассоциативные словари"),
        ("Методы квантитативной стилистики", "Анализ авторского стиля, жанровых различий, стилометрия"),
        ("Методы квантитативной социолингвистики", "Анализ вариативности в зависимости от социальных факторов"),
        ("Методы не существуют изолированно", "Комбинируются в реальном исследовании"),
    ]),
    ("Заслуги квантитативных методов (1)", [
        ("Объективность", "Позволяют проверить интуитивные наблюдения исследователя"),
        ("Верифицируемость", "Результаты воспроизводимы, соответствуют принципам научного метода"),
        ("Масштаб", "Корпусы в миллионы и миллиарды словоупотреблений"),
    ]),
    ("Заслуги квантитативных методов (2)", [
        ("Выявление закономерностей", ""),
        ("Прикладная ценность", ""),
        ("Интеграция с компьютерными технологиями", ""),
    ]),
    ("Заключение", [
        ("Квантитативная лингвистика — не просто «подсчёт слов»", ""),
        ("Область, изучающая количественные закономерности языка", ""),
        ("Опирается на статистические методы и компьютерные технологии", ""),
        ("Имеет теоретическое и прикладное значение", ""),
    ]),
    ("Для ваших профилей (PR и перевод)", [
        ("Количественные данные о языке — мощный инструмент", "Для PR и синхронного перевода"),
        ("Для PR: анализ медиатекстов", "Количественные данные о языке"),
        ("Для синхронного перевода: оценка качества перевода", "Количественные данные о языке"),
    ]),
    ("В следующих лекциях", [
        ("Квантитативные исследования лексики", ""),
        ("Дискурс и корпусная лингвистика", ""),
        ("Коллокации и когнитивная лингвистика", ""),
        ("Языковые законы и области применения количественных методов", ""),
    ]),
]

SLIDE_IMAGES = {
    11: "images/words_frequency.jpeg",
    21: "images/linguist_computer.jpeg",
}
TITLE_IMAGE = "images/title_abstract.jpeg"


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
        if count <= 2:
            return 22
        if count == 3:
            return 20
        if count == 4:
            return 18
        return 16
    else:
        if count <= 2:
            return 24
        if count == 3:
            return 22
        if count == 4:
            return 20
        return 18


def set_text_placeholder(shape, bullets, title_color=None):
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
        set_run_font(r1, big_size, bold=True, color=title_color or BLUE)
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
    if cSld is None:
        return None
    bg = cSld.find(qn('p:bg'))
    if bg is None:
        return None
    blip = bg.find('.//' + qn('a:blip'))
    if blip is None:
        return None
    rId = blip.get(qn('r:embed'))
    if not rId:
        return None
    try:
        image_part = slide.part.related_part(rId)
        return image_part.blob
    except Exception:
        return None


def clone_slide(prs, src_slide):
    new_slide = prs.slides.add_slide(src_slide.slide_layout)
    for shp in list(new_slide.shapes):
        shp._element.getparent().remove(shp._element)

    sw = prs.slide_width
    sh = prs.slide_height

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
                left=shp.left,
                top=shp.top,
                width=shp.width,
                height=shp.height,
            )
        else:
            new_el = copy.deepcopy(shp._element)
            new_slide.shapes._spTree.append(new_el)
    return new_slide


def fix_title_slide(slide):
    sw = slide.part.package.presentation_part.presentation.slide_width
    sh = slide.part.package.presentation_part.presentation.slide_height

    # Удаляем глобус (все картинки справа, кроме фона и логотипа)
    for pic in list(slide.shapes):
        if pic.shape_type == MSO_SHAPE_TYPE.PICTURE:
            if pic.width >= int(sw * 0.9):
                continue
            if pic.left < int(sw * 0.2) and pic.top > int(sh * 0.5):
                continue
            if pic.left > int(sw * 0.5):
                pic._element.getparent().remove(pic._element)

    # Наша картинка — на весь слайд, на задний план
    new_pic = slide.shapes.add_picture(TITLE_IMAGE, 0, 0, sw, sh)
    spTree = slide.shapes._spTree
    spTree.remove(new_pic._element)
    spTree.insert(2, new_pic._element)  # сразу после фона (индекс 2 — после bg)

    # Тема — белым
    for shp in slide.shapes:
        if shp.name == "Title 1" and shp.has_text_frame:
            set_title(shp, "Квантитативная лингвистика: определение, цели, задачи", size=30, color=WHITE)

    # Верхний Subtitle 2 — очищаем; нижний (девиз) — заменяем на «Лекция 1»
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
                r.text = "Лекция 1"
                set_run_font(r, 20, bold=True, color=WHITE)


def fix_slide_number(slide):
    for shp in slide.shapes:
        if "Slide Number" in shp.name and shp.has_text_frame:
            shp.width = int(shp.width * 2.5)
            shp.left = int(shp.left - shp.width * 0.5)


def add_slide_image(slide, image_path):
    sw = slide.part.package.presentation_part.presentation.slide_width
    sh = slide.part.package.presentation_part.presentation.slide_height
    img_w = int(sw * 0.28)
    img_h = int(sh * 0.45)
    left = int(sw * 0.68)
    top = int(sh * 0.30)
    pic = slide.shapes.add_picture(image_path, left, top, img_w, img_h)
    pic.line.color.rgb = GREEN
    pic.line.width = Pt(2)


def narrow_text_field(slide):
    for shp in slide.shapes:
        if shp.name == "Subtitle 2" and shp.has_text_frame:
            sw = slide.part.package.presentation_part.presentation.slide_width
            shp.width = int(sw * 0.60)


def generate():
    print("Открываю шаблон...")
    prs = Presentation(TEMPLATE_FILE)
    src_title = prs.slides[0]
    src_text = prs.slides[2]

    new_slides = []
    for i, (title, bullets) in enumerate(SLIDES_PLAN):
        src = src_title if i == 0 else src_text
        new_slide = clone_slide(prs, src)
        new_slides.append(new_slide)

    xml_slides = prs.slides._sldIdLst
    old_ids = list(xml_slides)[:6]
    for sld in old_ids:
        rId = sld.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        prs.part.drop_rel(rId)
        xml_slides.remove(sld)

    print("Заполняю новые слайды...")
    for i, (new_slide, (title, bullets)) in enumerate(zip(new_slides, SLIDES_PLAN)):
        for shp in new_slide.shapes:
            if shp.name == "Title 1" and shp.has_text_frame:
                set_title(shp, title, size=30 if i == 0 else 28)
                break
        for shp in new_slide.shapes:
            if shp.name == "Subtitle 2" and shp.has_text_frame:
                set_text_placeholder(shp, bullets)
                break
        if i == 0:
            fix_title_slide(new_slide)
        if i in SLIDE_IMAGES:
            add_slide_image(new_slide, SLIDE_IMAGES[i])
            narrow_text_field(new_slide)
        fix_slide_number(new_slide)

    prs.save(OUTPUT_FILE)
    print(f"Готово! Файл сохранён: {OUTPUT_FILE}")


if __name__ == "__main__":
    generate()