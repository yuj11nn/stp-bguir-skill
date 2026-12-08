"""Проверка docx на соответствие СТП 01–2024 (БГУИР).

python check.py работа.docx [--pdf работа.pdf] [--no-pdf] [--json]

ОШИБКА – нарушено требование стандарта или правило, за которое работу возвращают.
ПРОВЕРЬ – подозрительное место: решает человек. Программа не судит о содержании и о том, какие разделы нужны.
"""
import argparse
import json
import os
import re
import sys
import tempfile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH as A
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

import render

CAP_T = r'Таблица\s+([А-Я]?\.?\d+(?:\.\d+)*)'
CAP_F = r'Рисунок\s+([А-Я]?\.?\d+(?:\.\d+)*)'
H0 = r'(СОДЕРЖАНИЕ|РЕФЕРАТ|ВВЕДЕНИЕ|ПРЕДИСЛОВИЕ|ЗАКЛЮЧЕНИЕ|СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ|ПЕРЕЧЕНЬ УСЛОВНЫХ .*|ПРИЛОЖЕНИЕ [А-Я].*)'


class Report:
    def __init__(self):
        self.x = []

    def add(self, lvl, pt, msg, where=''):
        self.x.append(dict(level=lvl, clause=pt, message=msg, where=' '.join(where.split())[:90]))

    def err(self, *a):
        self.add('ОШИБКА', *a)

    def warn(self, *a):
        self.add('ПРОВЕРЬ', *a)


def chain(st):
    while st is not None:
        yield st
        st = st.base_style


def eff(p, attr):
    v = getattr(p.paragraph_format, attr)
    for s in chain(p.style):
        if v is not None:
            return v
        v = getattr(s.paragraph_format, attr)
    return v


def eff_font(p, r, attr):
    v = getattr(r.font, attr)
    for s in ([r.style] if r.style is not None and r._r.rPr is not None and r._r.rPr.rStyle is not None else []) \
            + list(chain(p.style)):
        if v is not None:
            return v
        v = getattr(s.font, attr)
    return v


def mm(x):
    return None if x is None else round(x / 36000, 1)


class Doc:
    def __init__(self, path):
        self.d = Document(path)
        self.b = []
        for e in self.d.element.body:
            if e.tag == qn('w:p'):
                self.b.append(Paragraph(e, self.d._body))
            elif e.tag == qn('w:tbl'):
                self.b.append(Table(e, self.d._body))
            elif e.tag == qn('w:sdt'):          # содержание, вставленное Word
                for q in e.iter(qn('w:p')):
                    self.b.append(Paragraph(q, self.d._body))
        num = {}
        try:
            root = self.d.part.numbering_part.element
            ab = {a.get(qn('w:abstractNumId')): a for a in root.findall(qn('w:abstractNum'))}
            for n in root.findall(qn('w:num')):
                a = ab.get(n.find(qn('w:abstractNumId')).get(qn('w:val')))
                num[n.get(qn('w:numId'))] = a
        except (KeyError, NotImplementedError, AttributeError):
            pass
        self.num = num

    def marker(self, p):
        """Формат автоматического номера абзаца: «–», «%1», «%1.» или None."""
        for x in [p._p.pPr] + [s.element.pPr for s in chain(p.style)]:
            np = x.numPr if x is not None else None
            if np is not None and np.numId is not None:
                a = self.num.get(str(np.numId.val))
                lv = str(np.ilvl.val if np.ilvl is not None else 0)
                if a is None:
                    return None
                for lvl in a.findall(qn('w:lvl')):
                    if lvl.get(qn('w:ilvl')) == lv:
                        t = lvl.find(qn('w:lvlText'))
                        return t.get(qn('w:val')) if t is not None else None
        return None


def text(p):
    return ''.join(t.text or '' for t in p._p.iter(qn('w:t'))) if isinstance(p, Paragraph) else ''


def blank(p):
    return (isinstance(p, Paragraph) and not text(p).strip() and not has_img(p)
            and p._p.find('.//' + qn('m:oMath')) is None)


def has_img(p):
    return p._p.find('.//' + qn('w:drawing')) is not None or p._p.find('.//' + qn('w:pict')) is not None


def is_toc(p):
    return isinstance(p, Paragraph) and (p.style.name.lower().startswith(('toc', 'оглавление'))
                                         or bool(re.search(r'(\t|\.{4,}|…{2,})\s*\d+$', text(p))))


def check_docx(path, R):
    D = Doc(path)
    b = D.b
    # --- страница ---
    for i, s in enumerate(D.d.sections):
        m = [mm(x) for x in (s.left_margin, s.right_margin, s.top_margin, s.bottom_margin)]
        if sorted((mm(s.page_width), mm(s.page_height))) != [210.0, 297.0]:
            R.err('2.1.1', f'Часть {i + 1}: лист {mm(s.page_width)}×{mm(s.page_height)} мм, нужен А4')
        framed = m[0] <= 21 and m[1] <= 6
        if not framed and any(abs(x - y) > .6 for x, y in zip(m, (30, 15, 20, 20))):
            R.err('2.1.1', f'Часть {i + 1}: поля {m} мм, нужно левое 30, правое 15, верхнее и нижнее 20')
    # --- границы основного текста ---
    T = [text(x).strip() for x in b]
    start = 0
    for i, t in enumerate(T):
        if t.upper() == 'СОДЕРЖАНИЕ':
            start = i + 1
            while start < len(b) and (blank(b[start]) or is_toc(b[start])):
                start += 1
            break
    else:
        start = next((i for i, t in enumerate(T) if t.upper() == 'ВВЕДЕНИЕ' or isinstance(b[i], Paragraph) and (
            re.match(r'1\s+[А-ЯЁ]{3}', t) or t and b[i].style.name.startswith('Heading 1'))), 0)
        R.warn('2.2.7', 'Не найдено СОДЕРЖАНИЕ: для пояснительной записки оно обязательно')
    end = len(b)
    for i in range(start, len(b)):
        if isinstance(b[i], Table):
            h = ' '.join(c.text for c in b[i].rows[0].cells)
            if 'Обозначение' in h and 'Дополнительные' in h or 'обознач' in h and 'Кол' in h:
                end = i
                break
    refs = next((i for i in range(start, end) if re.match('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ', T[i].upper())), None)
    refs_end = next((i for i in range(refs + 1, end) if re.match('ПРИЛОЖЕНИЕ', T[i])), end) if refs else None
    in_refs = lambda i: refs is not None and refs < i < refs_end
    # --- абзацы ---
    kinds = {}
    fonts, sizes, sp, al, ind, ls = {}, {}, [], [], [], []
    seen_h1 = False
    for i in range(start, end):
        p, t = b[i], T[i]
        if not isinstance(p, Paragraph):
            kinds[i] = 'tbl'
            continue
        st = p.style.name
        mk = D.marker(p)
        bold = bool(p.runs) and all(eff_font(p, r, 'bold') for r in p.runs if r.text.strip())
        if blank(p):
            k = 'sect' if p._p.find('.//' + qn('w:sectPr')) is not None else 'blank'
        elif has_img(p):
            k = 'img'
        elif p._p.find('.//' + qn('m:oMath')) is not None and len(re.sub(r'[\s().\dА-Я]', '', t)) < 2:
            k = 'formula'
        elif re.fullmatch(H0, t.upper().strip()) and len(t) < 160 and (bold or t.isupper()):
            k = 'h0'
        elif re.match(CAP_F + r'(\s*[–—-]|\s*$|\.)', t):
            k = 'capf'
        elif re.match(CAP_T + r'(\s*[–—-]|\s*$|\.)', t) or re.match('Продолжение таблицы', t):
            k = 'capt'
        elif st.startswith('Heading 1') or bold and re.match(r'\d+\.?\s+[А-ЯЁ]', t) and len(t) < 200:
            k = 'h1'
        elif re.match(r'Heading [2-9]', st) or bold and re.match(r'\d+(\.\d+)+\.?\s+\S', t) and len(t) < 250:
            k = 'h2'
        elif 'Листинг' in st or any((eff_font(p, r, 'name') or '').startswith(('Courier', 'Consolas')) for r in p.runs):
            k = 'code'
        elif mk is not None or re.match(r'([•●▪\-–—]|\d+[.)]?|[а-я]\))\s+\S', t) and not re.match(r'(\d+|[а-я])\s–\s', t.replace('\u00a0', ' ')):
            k = 'li'
        else:
            k = 'p'
        kinds[i] = k
        for r in p.runs:
            if not r.text.strip() or k == 'code':
                continue
            f, z = eff_font(p, r, 'name'), eff_font(p, r, 'size')
            if f:
                fonts.setdefault(f, t)
            if z:
                sizes.setdefault(z.pt, t)
        if any((eff(p, a) or 0) > 0 for a in ('space_before', 'space_after')):
            sp.append(t)
        if k == 'p' and not in_refs(i) and not re.match(r'(где|Здесь)\b', t) and len(t) > 100:
            if eff(p, 'alignment') != A.JUSTIFY:
                al.append(t)
            f = eff(p, 'first_line_indent')
            if not (eff(p, 'left_indent') or 0) and abs((mm(f) or 0) - 12.5) > .6:
                ind.append(t)
        x = eff(p, 'line_spacing')
        if k in ('p', 'li', 'blank') and x is not None:
            v = x if isinstance(x, float) else round(x.pt)
            if v not in (1.0, 18):
                ls.append(t or 'пустая строка')
        # заголовки
        if k in ('h1', 'h2', 'h0'):
            if t.endswith('.') and not t.endswith('др.'):
                R.err('2.2.5', 'В конце заголовка точка не ставится', t)
            if k != 'h0' and re.match(r'\d+(\.\d+)*\.\s', t):
                R.err('2.2.2', 'После номера раздела или подраздела точка не ставится', t)
            caps = t == t.upper() or any(eff_font(p, r, 'all_caps') for r in p.runs)
            if k in ('h1', 'h0') and not caps and not t.startswith('ПРИЛОЖЕНИЕ'):
                R.err('2.2.5', 'Заголовок раздела пишут прописными буквами', t)
            if k == 'h2' and len(t) > 12 and re.sub(r'[\d. ]', '', t).isupper():
                R.err('2.2.5', 'Заголовок подраздела пишут строчными буквами с первой прописной', t)
            if p.runs and not bold:
                R.err('2.1.1', 'Заголовок должен быть полужирным', t)
            if any(r.underline for r in p.runs):
                R.err('2.2.5', 'Заголовки не подчёркивают', t)
            a = eff(p, 'alignment')
            if k == 'h0' and a != A.CENTER:
                R.err('2.1.1', 'Ненумерованный заголовок располагают по центру', t)
            if k != 'h0' and a not in (A.LEFT, None):
                R.err('2.1.1', 'Нумерованный заголовок выравнивают по левому краю', t)
            n = b[i + 1] if i + 1 < end else None
            if n is not None and not blank(n):
                R.err('2.1.1', 'После заголовка нет пустой строки', t)
            if k == 'h2' and i > start and not blank(b[i - 1]) and not eff(p, 'page_break_before'):
                R.err('прил. Л', 'Перед подразделом нет пустой строки', t)
            if k == 'h1':
                seen_h1 = True
                if not eff(p, 'page_break_before') and not prev_break(b, i):
                    R.warn('2.2.6', 'Раздел рекомендуют начинать с новой страницы', t)
        # перечисления
        if k == 'li' and not in_refs(i):
            m = mk if mk is not None else re.match(r'\S+', t).group(0)
            if re.match(r'[•●▪·oо§]$', m) or m in ('-', '—'):
                R.err('2.3.5', f'Маркер перечисления «{m}»: нужен знак тире «–»', t)
            elif re.fullmatch(r'(%1|\d+)\.', m):
                R.err('2.3.7', 'Номер элемента перечисления пишут без точки: «1 Текст.»', t)
            elif re.fullmatch(r'(%1|\d+)', m) and t[-1] not in '.:!?;':
                R.err('2.3.7', 'Элемент нумерованного перечисления заканчивают точкой', t)
            elif m == '–' and t[-1] not in ';.:':
                R.err('2.3.5', 'Элемент перечисления заканчивают точкой с запятой, последний – точкой', t)
            elif m == '–' and re.match(r'(– )?[А-ЯЁ][а-яё]+\s[а-яё]', t):
                R.warn('2.3.5', 'Элемент простого перечисления пишут со строчной буквы', t)
            pr = next((T[j] for j in range(i - 1, start, -1) if T[j]), '')
            if re.search(r'\b(из|на|то|как|в|для|с|и|что|от|по):$', pr):
                R.err('2.3.10', 'Вводную фразу нельзя обрывать на предлоге или союзе', pr[-80:])
        # формула и «где»
        if re.match(r'где\s*:', t):
            R.err('2.4.7', 'После слова «где» двоеточие не ставят', t)
        if re.match(r'где\s+\S+\s*[–—-]', t) and (eff(p, 'first_line_indent') or 0) > 0:
            R.err('2.4.7', 'Слово «где» пишут с начала строки, без абзацного отступа', t)
        if k == 'formula':
            if not re.search(r'\([А-Я]?\.?\d+(\.\d+)*\)\s*$', t) and T[i + 1:i + 2] != ['']:
                pass
            elif not re.search(r'\([А-Я]?\.?\d+(\.\d+)*\)\s*$', t):
                R.warn('2.4.6', 'Формулы в отдельных строках нумеруют', 'формула после: ' + next(
                    (T[j] for j in range(i - 1, start, -1) if T[j]), ''))
            if i and not blank(b[i - 1]) and kinds.get(i - 1) != 'formula' and not eff(p, 'page_break_before'):
                R.err('2.4.3', 'Перед формулой нет пустой строки', T[i - 1])
            if i + 1 < end and not blank(b[i + 1]) and not (
                    isinstance(b[i + 1], Paragraph) and b[i + 1]._p.find('.//' + qn('m:oMath')) is not None):
                R.err('2.4.3', 'После формулы нет пустой строки', T[i + 1])
        # знаки
        if k in ('p', 'li', 'capf', 'capt') and not in_refs(i):
            if re.search(r'[а-яёА-ЯЁ,)] - [а-яёА-ЯЁ(]', t):
                R.err('2.3.2', 'Вместо тире «–» стоит дефис', t)
            if re.search(r'"[^"]+"', t):
                R.warn('2.3.2', 'Кавычки в русском тексте – «ёлочки»', t)
            if re.search(r'[→⇒←↔➔]|->|=>', t):
                R.warn('2.3.11', 'Стрелка в тексте: замените словами, знаком тире или запятой', t)
            for m in re.finditer(r'(?<![\w.,])(?<!\d\s)(%|№|>|<|=)(?=\s[а-яё])', t):
                R.warn('2.3.11', f'Знак «{m.group(1)}» без числа в тексте пишут словом', t[max(0, m.start() - 30):])
            if re.search(r'\bв \d[\d,]* (Вт|В|А|Гц|кГц|МГц|мм|см|м|кг|г)\b', t) and re.search('мощност|длин|масс|част', t):
                R.warn('2.3.12', 'Перед числом с единицей не ставят предлог «в»: «мощностью 600 Вт»', t)
            if re.search(r'(^|[\s(])(мы получили|мы нашли|будем иметь)\b', t.lower()):
                R.warn('2.4.1', 'Пишите «получаем», «находим», «определяем»', t)
            if re.search(r'\.\s*\[\d+(, ?\d+)*\]\s*($|[А-ЯЁ])', t) and not re.search(r'(др|п|т)\.\s*\[\d', t):
                R.err('2.8.2', 'Точку ставят после ссылки на источник: «текст [6].»', t)
            if re.search(r'(^|\s)(рис|табл)\.\s*\d', t):
                R.err('2.5.5', 'Слова «рисунок» и «таблица» не сокращают', t)
    for f, t in fonts.items():
        if f != 'Times New Roman':
            R.err('2.1.1', f'Шрифт {f}, нужен Times New Roman', t)
    for z, t in sizes.items():
        if not 14 <= z <= 14 and not (z == 16 and t.upper() == 'СОДЕРЖАНИЕ'):
            R.err('2.1.1', f'Размер шрифта {z:g}, в тексте нужен 14', t)
    for xs, pt, msg in ((sp, 'прил. Л', 'Отступ сделан интервалом «до/после» абзаца: уберите его и поставьте пустую строку (Enter)'),
                        (al, '2.1.1', 'Текст не выровнен по ширине'),
                        (ind, '2.1.1', 'Абзацный отступ не 1,25 см'),
                        (ls, '2.1.1', 'Межстрочный интервал не одинарный')):
        if xs:
            R.err(pt, f'{msg} – абзацев: {len(xs)}', xs[0])
    # --- пустые строки ---
    for i in range(start + 1, end):
        if kinds[i] == 'blank' and kinds[i - 1] == 'blank':
            R.err('прил. Л', 'Две пустые строки подряд', next((T[j] for j in range(i - 1, start, -1) if T[j]), ''))
    # --- рисунки и таблицы ---
    joined = [(i, T[i]) for i in range(start, end) if kinds.get(i) in ('p', 'li', 'h2', 'h0')]
    for i in range(start, end):
        if isinstance(b[i], Table):
            joined.append((i, ' '.join(c.text for r in b[i].rows for c in r.cells)))
    joined.sort(key=lambda x: x[0])

    def first_ref(kind, n):
        pat = re.compile(rf'{kind}\w*[\s ]+(?:[А-Я\d.,\s –]|и(?=\s))*?(?<![\d.]){re.escape(n)}(?![\d]|\.\d)')
        for i, t in joined:
            if pat.search(t):
                return i
        m = re.match(r'(.*?)(\d+)$', n)                       # «рисунки 2.1–2.4»
        for i, t in joined:
            for a, c in re.findall(rf'{kind}\w*[\s ]+([\w.]+)[\s ]*[–-][\s ]*([\w.]+)', t):
                x, y = re.match(r'(.*?)(\d+)$', a), re.match(r'(.*?)(\d+)$', c.rstrip('.'))
                if x and y and x[1] == y[1] == m[1] and int(x[2]) <= int(m[2]) <= int(y[2]):
                    return i
        return None
    last, heads = {}, {}
    for i in range(start, end):
        t, k = T[i], kinds[i]
        if k in ('capf', 'capt') and not t.startswith('Продолжение'):
            w, pat, pt, low = ('Рисунок', CAP_F, '2.5.5', '[Рр]исун') if k == 'capf' else ('Таблица', CAP_T, '2.6.2', '[Тт]аблиц')
            n = re.match(pat, t).group(1)
            if t.endswith('.') and not re.search(r'[, ](ед|шт|руб|р|мин|г|др|л)\.$', t):
                R.err(pt, 'В конце названия точка не ставится', t)
            if not re.match(pat + r'[\s ]–[\s ][А-ЯЁA-Z«\d]', t):
                R.err(pt, f'Нужно «{w} {n} – Название»: тире с пробелами, название с прописной', t)
            x = re.match(r'(.*?)(\d+)$', n)
            if ', лист' not in t:
                if int(x[2]) != last.get((k, x[1]), 0) + 1:
                    R.err(pt, f'Нарушен порядок номеров: {w.lower()} {n}', t)
                last[k, x[1]] = int(x[2])
                r = first_ref(low, n)
                if r is None:
                    R.err('2.5.6' if k == 'capf' else '2.6.1', f'В тексте нет ссылки: {w.lower()} {n}', t)
                elif r > i:
                    R.err('2.5.3' if k == 'capf' else '2.6.1', f'{w} {n} стоит раньше первой ссылки', t)
        if k == 'capf':
            if eff(b[i], 'alignment') != A.CENTER:
                R.err('2.5.5', 'Подпись рисунка располагают по центру', t)
            if not blank(b[i - 1]) and kinds.get(i - 1) == 'img':
                R.err('2.5.3', 'Между рисунком и подписью нет пустой строки', t)
            if i + 1 < end and not blank(b[i + 1]) and kinds[i + 1] not in ('h1', 'h0') and not brk(b[i + 1]):
                R.err('2.5.3', 'После подписи рисунка нет пустой строки', t)
        if k == 'img':
            if i and not blank(b[i - 1]) and not brk(b[i]) and kinds.get(i - 1) not in ('h1', 'h2'):
                R.err('2.5.3', 'Перед рисунком нет пустой строки', T[i - 1])
            if not any(kinds.get(j) == 'capf' for j in range(i + 1, min(i + 5, end))):
                R.err('2.5.5', 'У рисунка нет подписи «Рисунок N – Название»', T[i - 1])
        if k == 'capt':
            if i + 1 < end and blank(b[i + 1]):
                R.err('2.6.3', 'Между названием таблицы и таблицей пустая строка не нужна', t)
            if eff(b[i], 'alignment') not in (A.LEFT, A.JUSTIFY, None) or (
                    (eff(b[i], 'first_line_indent') or 0) > 0):
                R.err('2.6.2', 'Слово «Таблица» пишут от левой границы таблицы', t)
            if i and not blank(b[i - 1]) and not brk(b[i]):
                R.err('2.6.3', 'Перед названием таблицы нет пустой строки', t)
        if k == 'tbl':
            m = re.match(r'(Продолжение таблицы|Таблица)\s+([А-Я\d.]+\d)', T[i - 1] if i else '')
            if m:
                h = [[re.sub(r'\s+', ' ', c.text.strip()) for c in r.cells] for r in b[i].rows[:4]]
                if m[1] == 'Таблица':
                    heads[m[2]] = h
                elif m[2] in heads and h[0] != heads[m[2]][0] and not (
                        h[0] == [str(x + 1) for x in range(len(h[0]))] and h[0] in heads[m[2]]):
                    R.err('2.6.4', 'В продолжении должна быть та же головка или номера граф, которые есть и в первой части', T[i - 1])
            check_table(b[i], T[i - 1] if i else '', kinds.get(i - 1), R)
            n = b[i + 1] if i + 1 < end else None
            if n is not None and not blank(n) and not brk(n) and kinds[i + 1] not in ('h1', 'h0'):
                R.err('2.6.3', 'После таблицы нет пустой строки', T[i - 1])
    # --- источники ---
    cited = []
    for i, t in joined:
        if in_refs(i):
            continue
        for m in re.findall(r'\[(\d+(?:[\s ]*[,–-][\s ]*\d+)*)\]', t):
            for part in re.split(r',', m):
                x = [int(v) for v in re.findall(r'\d+', part)]
                cited += range(x[0], x[-1] + 1)
    order = list(dict.fromkeys(cited))
    if refs is None:
        if cited:
            R.err('2.8.1', 'Есть ссылки на источники, но нет раздела СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
    else:
        items = [T[i] for i in range(refs + 1, refs_end) if T[i] and isinstance(b[i], Paragraph)]
        items = [x for x in items if not re.match(r'\d+$', x)]
        if order != sorted(order):
            R.err('2.8.2', f'Ссылки идут не по возрастанию: {order[:15]}')
        miss = [n for n in range(1, len(items) + 1) if n not in order]
        if miss:
            R.warn('2.8.4', f'На источники {miss} нет ссылок: так можно только с учебными материалами в конце списка')
        if order and max(order) > len(items):
            R.err('2.8.3', f'Ссылка [{max(order)}], а в списке источников {len(items)}')
        for x in items:
            if re.search(r'wikipedia|википеди|\bwiki\b|fandom', x.lower()):
                R.err('1.2.16', 'Вики-сайты источником быть не могут', x)
            if re.search(r'https?://', x) and 'Электронный ресурс' not in x:
                R.err('2.8, ГОСТ 7.1', 'Для сайта нужно «[Электронный ресурс]. – Режим доступа : …»', x)
            if not re.search(r'\s–\s', x.replace(' ', ' ')):
                R.warn('2.8, ГОСТ 7.1', 'Области описания разделяют знаком « – »', x)
            if re.search(r'[А-ЯЁ]\.[А-ЯЁ]\.', x):
                R.err('2.8, прим. 2', 'Между инициалами нужен пробел', x)
            if re.search(r'\bМн\. ?:', x):
                R.err('2.8, прим. 5', 'Минск пишут полностью', x)
    # --- приложения ---
    apps = [(i, re.match(r'ПРИЛОЖЕНИЕ ([А-Я])', T[i])) for i in range(start, end) if kinds[i] == 'h0']
    apps = [(i, m.group(1)) for i, m in apps if m]
    good = 'АБВГДЕЖИКЛМНПРСТУФХЦШЩЭЮЯ'
    if [a for _, a in apps] != list(good[:len(apps)]):
        R.err('2.7.2', f'Обозначения приложений {[a for _, a in apps]}, нужно {list(good[:len(apps)])}')
    for i, a in apps:
        near = ' '.join(T[i:i + 3])
        if not re.search(r'\((обязательное|рекомендуемое|справочное)\)', near):
            R.err('2.7.3', f'Приложение {a}: под обозначением нужно (обязательное), (рекомендуемое) или (справочное)')
        if not any(re.search(rf'[Пп]риложени\w*[\s ][^.]*?\b{a}\b', t) for j, t in joined if j < i):
            R.err('2.7.2', f'В тексте нет ссылки на приложение {a}')
    # --- незаполненное ---
    full = '\n'.join(T + [c.text for x in b if isinstance(x, Table) for r in x.rows for c in r.cells])
    holes = [t for t in T if re.search(r'_{3,}|\bХХ+%?|TODO|\[вставить|Lorem', t)]
    if holes:
        R.warn('–', f'Незаполненных мест: {len(holes)} – заполнить или оставить под ручку', holes[0])
    if re.search(r'Error! |Ошибка! ', full):
        R.err('–', 'Битая ссылка Word («Ошибка! …»)')
    i = next((j for j, t in enumerate(T) if t == 'РЕФЕРАТ'), None)
    if i is not None and i < start:
        stop = next((j for j in range(i + 1, start) if re.match('СОДЕРЖАНИЕ|БЕЛОРУССКИЙ ГОС|ЗАДАНИЕ', T[j])), start)
        xs = [x for x in T[i + 1:stop] if x]
        n = sum(len(x) for x in xs[1:])
        if n and not 850 <= n <= 1200:
            R.warn('1.2.8', f'Реферативная часть: {n} знаков, рекомендовано 850–1200')
    return D


def brk(p):
    if not isinstance(p, Paragraph):
        return False
    return bool(eff(p, 'page_break_before')) or any(
        x.get(qn('w:type')) == 'page' for x in p._p.iter(qn('w:br')))


def prev_break(b, i):
    for j in range(i - 1, max(-1, i - 3), -1):
        if isinstance(b[j], Paragraph) and (brk(b[j]) or b[j]._p.find('.//' + qn('w:sectPr')) is not None):
            return True
    return i == 0


def check_table(t, cap, k, R):
    if k != 'capt':
        R.err('2.6.2', 'Над таблицей нет названия «Таблица N – Заголовок»', t.rows[0].cells[0].text + ' | ' + cap)
    head = [c.text.strip() for c in t.rows[0].cells]
    if any(re.fullmatch(r'№( ?п/п)?|Номер по порядку', h) for h in head):
        R.err('2.6.5', 'Графа «№ п/п» запрещена: номер пишут перед наименованием в первой графе', cap)
    for h in head:
        if h.endswith('.') and not re.search(r'(шт|руб|ед|мин|др|вкл|включ)\.$', h):
            R.err('2.6.5', 'В конце заголовка графы точка не ставится', f'{cap}: {h}')
        if re.match(r'[а-яё]{2}', h):         # «t, мин» и «h(t)» – обозначения, они есть и в СТП (рисунок 2.5)
            R.err('2.6.5', 'Заголовок графы пишут с прописной буквы', f'{cap}: {h}')
    left = {ci + 1 for r in t.rows[1:] for ci, c in enumerate(r.cells)
            if ci and c._tc is not r.cells[0]._tc and c.text.strip()
            and len(c.text.strip()) <= 20
            and any(p.text.strip() and eff(p, 'alignment') not in (A.CENTER, A.RIGHT) for p in c.paragraphs)}
    if left:
        R.warn('2.6', f'Короткие значения не по центру, графы {", ".join(map(str, sorted(left)))}: в примерах СТП '
                      '(рисунки 2.2–2.4) слева стоит только первая графа с наименованиями', cap)
    same = not any(re.match(r'\d+ |.*, \S+$', r.cells[0].text.strip()) for r in t.rows[1:])
    for ci in range(1, len(t.columns)) if same else ():
        xs = [r.cells[ci].text for r in t.rows[1:] if len(r.cells) > ci]
        ok = [x for x in xs if re.fullmatch(r'[−–]?\d[\d\s]*(,\d+)?', x.strip())]
        if len(ok) > 1 and len(ok) == len(xs):
            # сколько места до запятой: цифра = 2 неразрывных пробела
            pre = {sum(1 if z.isspace() else 2 for z in x.partition(',')[0]) for x in ok}
            if len(pre) > 1 and all(eff(r.cells[ci].paragraphs[0], 'alignment') == A.CENTER for r in t.rows[1:]):
                R.warn('2.6.9', f'Графа {ci + 1}: разряды чисел не друг под другом (нужно для значений одной величины)', cap)
    empty = arrows = bold = 0
    for ri, r in enumerate(t.rows):
        for c in r.cells:
            s = c.text.strip()
            empty += not s and c._tc.find('.//' + qn('m:oMath')) is None and c._tc.find('.//' + qn('w:drawing')) is None
            arrows += bool(re.search(r'[→⇒←↔]|->|=>', s))
            bold += bool(s) and any(x.bold for p in c.paragraphs for x in p.runs)
            for p in c.paragraphs:
                for x in p.runs:
                    z, f = eff_font(p, x, 'size'), eff_font(p, x, 'name')
                    if x.text.strip() and (f and f != 'Times New Roman' or z and z.pt > 14):
                        R.err('2.1.1', f'В таблице шрифт {f} {z.pt if z else ""}', cap)
                        return
    if empty:
        R.err('2.6.9', f'Пустых ячеек: {empty}. При отсутствии данных ставят тире', cap)
    if arrows:
        R.warn('2.6', f'Стрелки в ячейках ({arrows}): в примерах СТП они есть только в записи операций; '
                      'в обычном тексте замените словами', cap)
    if bold:
        R.warn('2.6', f'Полужирный в таблице ({bold} яч.): в примерах СТП таблицы набраны обычным шрифтом', cap)
    for bd in t._tbl.iter(qn('w:tblBorders'), qn('w:tcBorders')):
        for e in bd:
            if int(e.get(qn('w:sz')) or 0) > 8:
                R.warn('2.6', 'Линии таблицы толще 1 пт: в примерах СТП они тонкие', cap)
                return
            if e.tag in (qn('w:tl2br'), qn('w:tr2bl')) and e.get(qn('w:val')) not in (None, 'nil', 'none'):
                R.err('2.6.5', 'Косая линия в головке таблицы запрещена', cap)
                return


def check_pdf(pdf, R):
    import fitz
    d = fitz.open(pdf)
    L = []
    for p in d:
        it = [(b[1], b[3], ' '.join(b[4].split())) for b in p.get_text('blocks') if b[6] == 0 and b[4].strip()]
        num = [x for x in it if x[0] > 780 and re.fullmatch(r'\d+', x[2])]
        it = sorted(x for x in it if x not in num)
        im = [(x['bbox'][1], x['bbox'][3], '') for x in p.get_image_info()]
        L.append((it, im, num, p))
    body = next((i for i, x in enumerate(L) if any('СОДЕРЖАНИЕ' == t[2][:10] for t in x[0][:2])), None)
    if body is None:                     # без содержания: с первой пронумерованной страницы
        body = next((i for i, x in enumerate(L) if x[2]), 0)
    tabs = [None] * len(L)
    for i in range(body, len(L)):
        tabs[i] = [t.bbox for t in L[i][3].find_tables().tables]
    for i in range(body, len(L)):
        it, im, num, p = L[i]
        if not it and not im:
            R.err('–', f'Страница {i + 1} файла пустая')
            continue
        framed = any(re.search(r'Н\.контр|№ докум', t[2]) for t in it)
        if framed:
            continue
        if not num:
            R.err('2.2.8', f'На странице {i + 1} файла нет номера')
        elif min(w[0] for w in p.get_text('words') if w[1] > 780) < 480:
            R.err('2.2.8', f'Номер страницы {num[0][2]} не в правом нижнем углу')
        name = f'с. {num[0][2]}' if num else f'лист {i + 1}'
        top = min(x[0] for x in it + im)
        if top > 70 and i > body:
            R.err('прил. Л', f'{name}: страница начинается с пустой строки', it[0][2] if it else '')
        if i + 1 >= len(L):
            continue
        nt, ni = L[i + 1][0], L[i + 1][1]
        if not nt:
            continue
        first = nt[0][2]
        new = re.match(r'(\d+ [А-ЯЁ«]{2}[А-ЯЁ«» ,\-–]*)|' + H0, first) or any(
            re.search(r'Н\.контр|№ докум', t[2]) for t in nt)
        low = max(x[1] for x in it + im)
        foot = [x for x in it if re.match(r'\d+\)\s', x[2]) and x[0] > 650]
        if not new and 785 - low > 170 and not foot:
            R.err('вёрстка', f'{name}: внизу пусто {round((785 - low) / 2.835)} мм. Перенесите вперёд текст или '
                             'начните таблицу и продолжите её дальше, уменьшите рисунок', it[-1][2])
        if re.match(r'\d+(\.\d+)+ [А-ЯЁ]', it[-1][2]) and len(it[-1][2]) < 120 and it[-1][1] == low \
                and 'Bold' in str(p.get_text('dict')['blocks'][-2:]) and not it[-1][2].endswith(('.', ';', ':')):
            R.warn('2.1.1', f'{name}: похоже, подраздел оторван от текста', it[-1][2])
        if re.match(r'(Таблица [А-Я\d.]+ –|Продолжение таблицы)', it[-1][2].split('  ')[0]) and it[-1][1] == low \
                and not (tabs[i] and tabs[i][-1][3] >= low - 2):
            R.err('2.6.3', f'{name}: название таблицы оторвано от таблицы', it[-1][2])
        if tabs[i] and tabs[i + 1]:
            a, c = max(tabs[i], key=lambda x: x[3]), min(tabs[i + 1], key=lambda x: x[1])
            if a[3] >= low - 4 and c[1] < 75 and not first.startswith('Продолжение таблицы'):
                R.err('2.6.4', f'{name}: таблица перешла на следующую страницу без слов «Продолжение таблицы»', first)
        for ln in p.get_text('text').split('\n'):
            if re.fullmatch(r'\[\d+(, \d+)*\][.,;]?', ln.strip()):
                R.err('2.8.2', f'{name}: ссылка {ln.strip()} ушла на новую строку одна')
    n = len(L)
    d.close()
    return n


def main():
    a = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    a.add_argument('docx')
    a.add_argument('--pdf', help='готовый PDF (лучше всего – сохранённый из Word)')
    a.add_argument('--no-pdf', action='store_true', help='не проверять вёрстку страниц')
    a.add_argument('--json', action='store_true')
    x = a.parse_args()
    R = Report()
    check_docx(x.docx, R)
    n = None
    if not x.no_pdf:
        try:
            if x.pdf:
                n = check_pdf(x.pdf, R)
            else:
                with tempfile.TemporaryDirectory() as t:
                    f = os.path.join(t, 'a.pdf')
                    render.to_pdf(x.docx, f)
                    n = check_pdf(f, R)
        except (RuntimeError, ImportError) as e:
            R.warn('–', f'Вёрстка страниц не проверена: {e}')
    e = sum(i['level'] == 'ОШИБКА' for i in R.x)
    if x.json:
        print(json.dumps(dict(pages=n, errors=e, warnings=len(R.x) - e, items=R.x), ensure_ascii=False, indent=1))
    else:
        for i in sorted(R.x, key=lambda i: i['level']):
            c = i['clause']
            print(f'{i["level"]}  [{"СТП " + c if c[0].isdigit() or c.startswith("прил") else c}]  {i["message"]}'
                  + (f'\n         «{i["where"]}»' if i['where'] else ''))
        print(f'\nИтого: ошибок {e}, проверить глазами {len(R.x) - e}' + (f', страниц в файле {n}' if n else ''))
    return 1 if e else 0


if __name__ == '__main__':
    sys.exit(main())
