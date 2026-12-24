# -*- coding: utf-8 -*-
"""Отчёт по ГОСТ 7.32-2017: собрать .docx из markdown и проверить готовый файл.

    python otchet.py build отчёт.md            → отчёт.docx рядом с исходником
    python otchet.py build отчёт.md -o Отчёт.docx
    python otchet.py check Отчёт.docx           проверка; код возврата 1 = не сдано
    python otchet.py check Отчёт.docx --size 12 если методичка разрешает 12 пт
    python otchet.py отчёт.md                   то же, что build (короткая форма)

Зависимость одна: python-docx (pip install python-docx).

Разметка исходника:

    # ВВЕДЕНИЕ              структурный элемент: по центру, с новой страницы
    # 1 Анализ              раздел: с новой страницы, полужирный
    ## 1.1 Обзор            подраздел
    ### 1.1.1 Деталь        пункт
    обычный абзац           по ширине, отступ 1,25 см, интервал 1,5
    - пункт списка          перечисление через тире
    1) пункт списка         перечисление с номером
    ![](рисунок.png)        рисунок по центру
    Рисунок 1 — Схема       подпись под рисунком (строка после картинки)
    Таблица 1 — Данные      подпись над таблицей (строка перед таблицей)
    | a | b |               таблица: первая строка — шапка
    (1) E = mc2             строка, начинающаяся с номера в скобках, — формула
    > цитата                врезка
"""
import argparse
import os
import re
import sys

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt

# --- параметры ГОСТ 7.32-2017, п. 6.1.1 (и привычный дефолт методичек) --------
FONT = "Times New Roman"
SIZE = 14          # кегль основного текста; ГОСТ требует «не менее 12»
SIZE_SMALL = 12    # таблицы
LINE = 1.5         # межстрочный интервал
INDENT = Cm(1.25)  # абзацный отступ
MARGINS = dict(left=Mm(30), right=Mm(15), top=Mm(20), bottom=Mm(20))
TEXT_WIDTH = Cm(21) - MARGINS["left"] - MARGINS["right"]   # 16,5 см

# структурные элементы: прописными, по центру, полужирным, без номера (п. 6.2.1)
STRUCTURAL = {"СОДЕРЖАНИЕ", "ВВЕДЕНИЕ", "ЗАКЛЮЧЕНИЕ", "РЕФЕРАТ", "ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ",
              "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ", "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
              "ПРИЛОЖЕНИЕ"}

MM = 36000   # EMU в миллиметре (914400 / 25.4)

CAP_FIG = re.compile(r"^Рисунок\s+([А-ЯA-Z]?\.?\d+(?:\.\d+)?)\s*[—–-]\s*(\S.*)$")
CAP_TAB = re.compile(r"^Таблица\s+([А-ЯA-Z]?\.?\d+(?:\.\d+)?)\s*[—–-]\s*(\S.*)$")


# ================================ сборка ======================================

def style_font(style, size=SIZE, bold=False, italic=False):
    style.font.name = FONT
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.italic = italic
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), FONT)


def setup(doc):
    """Страница, стили, нумерация страниц."""
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    for k, v in MARGINS.items():
        setattr(sec, f"{k}_margin", v)
    sec.different_first_page_header_footer = True      # на титуле номера нет

    normal = doc.styles["Normal"]
    style_font(normal)
    pf = normal.paragraph_format
    pf.line_spacing = LINE
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = INDENT
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    for name, before, after, page_break in (
        ("Heading 1", 12, 12, True),
        ("Heading 2", 12, 6, False),
        ("Heading 3", 6, 6, False),
    ):
        st = doc.styles[name]
        style_font(st, bold=True)
        spf = st.paragraph_format
        spf.first_line_indent = INDENT
        spf.space_before = Pt(before)
        spf.space_after = Pt(after)
        spf.keep_with_next = True
        spf.page_break_before = page_break
        spf.line_spacing = LINE
        spf.alignment = WD_ALIGN_PARAGRAPH.LEFT

    # номер страницы — внизу по центру, без точки (п. 6.3.1)
    footer = sec.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.paragraph_format.first_line_indent = Cm(0)
    run = footer.add_run()
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    run._r.addnext(fld)


def add_caption(doc, text):
    p = doc.add_paragraph(text)
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    return p


def add_table_caption(doc, text):
    p = doc.add_paragraph(text)
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    return p


def add_figure(doc, path, base):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.keep_with_next = True
    full = path if os.path.isabs(path) else os.path.join(base, path)
    if not os.path.exists(full):
        sys.exit(f"нет файла рисунка: {full}")
    p.add_run().add_picture(full, width=TEXT_WIDTH)
    return p


def add_list_item(doc, text, marker):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.left_indent = INDENT
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.add_run(f"{marker} {text}")
    return p


def add_formula(doc, text):
    """Формула: по центру, номер (n) у правого края (п. 6.8)."""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.space_before = Pt(6)
    pf.space_after = Pt(6)
    pf.tab_stops.add_tab_stop(Cm(8.25), WD_TAB_ALIGNMENT.CENTER)
    pf.tab_stops.add_tab_stop(TEXT_WIDTH, WD_TAB_ALIGNMENT.RIGHT)
    p.add_run("\t" + text)
    return p


def add_table(doc, rows):
    head, body = rows[0], rows[1:]
    t = doc.add_table(rows=1, cols=len(head))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, cell in enumerate(head):
        c = t.rows[0].cells[i]
        c.text = ""
        run = c.paragraphs[0].add_run(cell)
        run.bold = True
        run.font.size = Pt(SIZE_SMALL)
        run.font.name = FONT
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        c.paragraphs[0].paragraph_format.first_line_indent = Cm(0)
        c.paragraphs[0].paragraph_format.line_spacing = 1.0
    for row in body:
        cells = t.add_row().cells
        for i, val in enumerate(row[:len(head)]):
            cells[i].text = ""
            run = cells[i].paragraphs[0].add_run(val)
            run.font.size = Pt(SIZE_SMALL)
            run.font.name = FONT
            num = re.fullmatch(r"[-−]?[\d\s.,]+", val.strip()) is not None
            cells[i].paragraphs[0].alignment = (WD_ALIGN_PARAGRAPH.RIGHT if num
                                                else WD_ALIGN_PARAGRAPH.LEFT)
            cells[i].paragraphs[0].paragraph_format.first_line_indent = Cm(0)
            cells[i].paragraphs[0].paragraph_format.line_spacing = 1.0
    return t


def cell_split(line):
    return [c.strip() for c in line.strip().strip("|").split("|")]


def build(src, out):
    base = os.path.dirname(os.path.abspath(src))
    lines = open(src, encoding="utf-8").read().split("\n")
    doc = Document()
    setup(doc)
    i = 0
    while i < len(lines):
        s = lines[i].strip()
        if not s:
            i += 1
            continue
        if s.startswith("|") and i + 1 < len(lines) and set(s) <= set("|-: "):
            i += 1                       # разделитель markdown-таблицы
            continue
        if s.startswith("|"):
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                row = lines[i].strip()
                if set(row) <= set("|-: "):
                    i += 1
                    continue
                rows.append(cell_split(row))
                i += 1
            add_table(doc, rows)
            continue
        if s.startswith("!["):
            m = re.match(r"!\[[^\]]*\]\(([^)]+)\)", s)
            if m:
                add_figure(doc, m.group(1), base)
            i += 1
            continue
        if s.startswith("#"):
            level = len(s) - len(s.lstrip("#"))
            title = s[level:].strip()
            if level == 1 and title.upper() in STRUCTURAL:
                p = doc.add_paragraph()
                pf = p.paragraph_format
                pf.first_line_indent = Cm(0)
                pf.page_break_before = True
                pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
                pf.space_after = Pt(12)
                pf.keep_with_next = True
                run = p.add_run(title.upper())
                run.bold = True
                run.font.name = FONT
                run.font.size = Pt(SIZE)
            else:
                doc.add_heading(title, level=min(level, 4))
            i += 1
            continue
        if re.match(r"^Рисунок [А-ЯA-Z]?\.?\d", s):
            add_caption(doc, s)
            i += 1
            continue
        if re.match(r"^Таблица [А-ЯA-Z]?\.?\d", s):
            add_table_caption(doc, s)
            i += 1
            continue
        if re.match(r"^\(\d+(\.\d+)?\)\s", s):
            add_formula(doc, s)
            i += 1
            continue
        if re.match(r"^[-—•]\s", s):
            add_list_item(doc, s[2:].strip(), "—")
            i += 1
            continue
        if re.match(r"^\d\)\s", s):
            add_list_item(doc, s[2:].strip(), s[0] + ")")
            i += 1
            continue
        if s.startswith(">"):
            p = doc.add_paragraph(s[1:].strip())
            p.paragraph_format.left_indent = INDENT
            i += 1
            continue
        # обычный абзац: склеиваем соседние строки до пустой
        buf = [s]
        i += 1
        while i < len(lines) and lines[i].strip() and not re.match(
                r"^(#|\||!\[|Рисунок |Таблица |[-—•]\s|\d\)\s|>\s|\(\d)", lines[i].strip()):
            buf.append(lines[i].strip())
            i += 1
        doc.add_paragraph(" ".join(buf))
    doc.save(out)
    return doc


# =============================== проверка =====================================

def mm(v):
    return round(v / MM, 1) if v is not None else None


def check(path, size=14):
    """Возвращает (ошибки, предупреждения, что в порядке)."""
    errs, warns, oks = [], [], []

    if not os.path.exists(path):
        sys.exit(f"нет файла {path}")
    try:
        doc = Document(path)
    except Exception:
        sys.exit(f"{path} — не .docx (или повреждён): сохраните файл как Word Document (*.docx)")

    # --- страница ---------------------------------------------------------
    for i, s in enumerate(doc.sections, 1):
        w, h = mm(s.page_width), mm(s.page_height)
        if not (abs(w - 210) < 1 and abs(h - 297) < 1):
            errs.append(f"страница {i}: формат {w}×{h} мм, нужен А4 (210×297)")
        got = (mm(s.left_margin), mm(s.right_margin), mm(s.top_margin), mm(s.bottom_margin))
        if got != (30.0, 15.0, 20.0, 20.0):
            errs.append(f"страница {i}: поля {got} мм, нужны (30, 15, 20, 20)")
        else:
            oks.append("поля 30/15/20/20 мм")
        if "PAGE" not in s.footer._element.xml:
            errs.append(f"страница {i}: в нижнем колонтитуле нет номера страницы")
        elif s.footer.paragraphs[0].alignment != WD_ALIGN_PARAGRAPH.CENTER:
            errs.append(f"страница {i}: номер страницы не по центру")
        else:
            oks.append("номер страницы внизу по центру")
        if not s.different_first_page_header_footer:
            errs.append("номер печатается на титульном листе (нужен «особый колонтитул первой страницы»)")
        elif "PAGE" in s.first_page_footer._element.xml:
            errs.append("на титульном листе есть номер страницы")
        else:
            oks.append("на титуле номера нет")

    # --- основной стиль ---------------------------------------------------
    st = doc.styles["Normal"]
    name = st.font.name or ""
    fsize = st.font.size.pt if st.font.size else None
    if name != FONT:
        errs.append(f"шрифт основного стиля «{name}», нужен {FONT}")
    if fsize is None or fsize < 12:
        errs.append(f"кегль {fsize}, ГОСТ требует не меньше 12 пт")
    elif abs(fsize - size) > 0.5:
        warns.append(f"кегль {fsize} пт, ожидался {size} (по умолчанию 14)")
    else:
        oks.append(f"шрифт {name} {fsize:g} пт")
    sp = st.paragraph_format.line_spacing
    if sp is None or abs(float(sp) - 1.5) > 0.01:
        warns.append(f"межстрочный интервал {sp}, ожидался 1,5")
    else:
        oks.append("интервал 1,5")
    ind = st.paragraph_format.first_line_indent
    if ind is None or abs(mm(ind) - 12.5) > 1:
        warns.append(f"абзацный отступ {mm(ind)} мм, ожидался 12,5 (1,25 см)")
    else:
        oks.append("абзацный отступ 1,25 см")

    # --- содержимое -------------------------------------------------------
    paras = doc.paragraphs
    text_all = "\n".join(p.text for p in paras)
    figs, tabs, refs_fig, refs_tab = [], [], set(), set()

    for i, p in enumerate(paras):
        t = p.text.strip()
        if not t:
            continue
        m = CAP_FIG.match(t)
        if m:
            figs.append(m.group(1))
            if t.endswith("."):
                errs.append(f"подпись рисунка с точкой в конце: «{t}»")
            if p.alignment != WD_ALIGN_PARAGRAPH.CENTER:
                errs.append(f"подпись рисунка не по центру: «{t}»")
            prev = paras[i - 1] if i else None
            if prev is not None and prev.text.strip() and not prev.text.strip().startswith(
                    ("Рисунок", "[", "A", "Б")):
                warns.append(f"перед подписью «{t}» нет рисунка (подпись должна идти под рисунком)")
        m = CAP_TAB.match(t)
        if m:
            tabs.append(m.group(1))
            if t.endswith("."):
                errs.append(f"название таблицы с точкой в конце: «{t}»")
            if p.alignment == WD_ALIGN_PARAGRAPH.CENTER:
                errs.append(f"название таблицы по центру, нужно слева: «{t}»")
        if t.endswith(".") and (p.style.name or "").startswith("Heading"):
            errs.append(f"заголовок с точкой в конце: «{t}»")
        if re.match(r"^\d+\.?\s*(" + "|".join(STRUCTURAL) + ")", t.upper()):
            errs.append(f"структурный элемент пронумерован или написан строчными: «{t}»")
        if "  " in t:
            warns.append("двойной пробел: «" + t[:60] + "»")
        for f in re.finditer(r"рисун\w*\s+([А-ЯA-Z]?\.?\d+)", t, re.I):
            refs_fig.add(f.group(1))
        for f in re.finditer(r"таблиц\w*\s+([А-ЯA-Z]?\.?\d+)", t, re.I):
            refs_tab.add(f.group(1))

    imgs = len(doc.inline_shapes)
    if imgs != len(figs):
        errs.append(f"рисунков {imgs}, подписей «Рисунок …» {len(figs)} — у каждого рисунка одна подпись")
    if len(doc.tables) != len(tabs):
        errs.append(f"таблиц {len(doc.tables)}, названий «Таблица …» {len(tabs)}")
    for n in figs:
        if n not in refs_fig:
            errs.append(f"на рисунок {n} нет ссылки в тексте")
    for n in tabs:
        if n not in refs_tab:
            errs.append(f"на таблицу {n} нет ссылки в тексте")
    if figs or tabs:
        oks.append(f"рисунков {len(figs)}, таблиц {len(tabs)}, ссылки расставлены")

    # --- литера -----------------------------------------------------------
    used = sorted({int(x) for x in re.findall(r"\[(\d+)", text_all)})
    listed = len(re.findall(r"^\s*(\[?\d+\]?|\d+\.)\s+\S", text_all, re.M))
    missing = [u for u in used if u > listed]
    if missing:
        errs.append("ссылки на источники, которых нет в списке: " + ", ".join(map(str, missing)))
    elif used:
        oks.append(f"ссылки [{used[0]}…{used[-1]}], записей в списке около {listed}")

    return errs, warns, oks


# ================================ команды =====================================

def cmd_build(a):
    if not os.path.exists(a.src):
        sys.exit(f"нет файла {a.src}")
    out = a.out or os.path.splitext(a.src)[0] + ".docx"
    doc = build(a.src, out)
    print(f"собрано: {out}  абзацев {len(doc.paragraphs)}, таблиц {len(doc.tables)}")
    print(f"дальше: python otchet.py check {out}")


def cmd_check(a):
    errs, warns, oks = check(a.docx, a.size)
    for t in oks:
        print("  ✓", t)
    for t in warns:
        print("  !", t)
    for t in errs:
        print("  ✗", t)
    print(f"ошибок: {len(errs)}, предупреждений: {len(warns)}")
    return 1 if errs else 0


def main():
    argv = sys.argv[1:]
    if argv and argv[0] not in ("build", "check", "-h", "--help"):
        argv = ["build"] + argv          # короткая форма: otchet.py отчёт.md
    ap = argparse.ArgumentParser(
        prog="otchet.py",
        description="Отчёт по ГОСТ 7.32-2017: сборка .docx из markdown и проверка")
    sub = ap.add_subparsers(dest="cmd")
    b = sub.add_parser("build", help="собрать .docx из markdown")
    b.add_argument("src", help="исходник .md")
    b.add_argument("-o", "--out", help="куда писать .docx (по умолчанию рядом с исходником)")
    c = sub.add_parser("check", help="проверить готовый .docx")
    c.add_argument("docx", help="файл .docx")
    c.add_argument("--size", type=int, default=SIZE, help="ожидаемый кегль (14 по умолчанию)")
    a = ap.parse_args(argv)
    if a.cmd == "check":
        return cmd_check(a)
    cmd_build(a)
    return 0


if __name__ == "__main__":
    sys.exit(main())
