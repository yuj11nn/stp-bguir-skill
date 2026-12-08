"""Генератор пояснительных записок по СТП 01–2024 (БГУИР).

    from stp import Work
    w = Work(kind='курсовой проект', topic='Тема', student='И. О. Фамилия', group='000000')
    w.title_page(); w.contents(); w.heading('Введение'); w.p('Текст.')
    w.section('Анализ области'); w.subsection('Аналоги'); w.p('Данные в таблице {t:cmp}.')
    w.table('cmp', 'Сравнение аналогов', [['Название', 'Год'], ['А', '2020']])
    w.save('работа.docx')

Каждый элемент работы – отдельный вызов: не вызвали – элемента нет. Порядок вызовов = порядок в документе.
Полный список вызовов и примеры – в references/generator.md.
"""
import json
import os
import re
import sys
import tempfile

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT as VA
from docx.enum.table import WD_ROW_HEIGHT_RULE as RH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as A
from docx.enum.text import WD_LINE_SPACING as LS
from docx.enum.text import WD_TAB_ALIGNMENT as TA
from docx.enum.text import WD_TAB_LEADER as TL
from docx.oxml import OxmlElement as OE
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Mm, Pt, RGBColor

import mathml
import oxml
import render

FONT = 'Times New Roman'
TEXT_W = 165                                   # ширина текста, мм: 210 - 30 - 15
LETTERS = 'АБВГДЕЖИКЛМНПРСТУФХЦШЩЭЮЯ'          # без Ё З Й О Ч Ъ Ы Ь (СТП 2.7.2)
BLANK = '______________'
# вид работы: (родительный, дательный, код в шифре, по умолчанию «к …»?)
KINDS = {
    'дипломный проект': ('дипломного проекта', 'дипломному проекту', 'ДП'),
    'дипломная работа': ('дипломной работы', 'дипломной работе', 'ДР'),
    'курсовой проект': ('курсового проекта', 'курсовому проекту', 'КП'),
    'курсовая работа': ('курсовой работы', 'курсовой работе', 'КР'),
    'отчёт по лабораторной работе': ('лабораторной работы', 'лабораторной работе', ''),
    'отчёт по практике': ('практики', 'практике', ''),
    'реферат': ('реферата', 'реферату', ''),
    'типовой расчёт': ('типового расчёта', 'типовому расчёту', ''),
}
UNITS = (r'мм|см|дм|км|м|мс|мкс|нс|с|мин|ч|сут|г|кг|т|А|мА|мкА|В|мВ|кВ|Вт|мВт|кВт|МВт|Ом|кОм|МОм|Ф|мкФ|нФ|пФ|Гн|мГн|'
         r'Гц|кГц|МГц|ГГц|дБ|Н|Па|кПа|МПа|Дж|кДж|К|°С|%|бит|байт|Кбайт|Мбайт|Гбайт|Тбайт|кбит/с|Мбит/с|Гбит/с|'
         r'м/с|рад/с|руб\.|р\.|шт\.|ед\.|л\.|тыс\.|млн|млрд|лет|года|год|г\.|гг\.')


def pf(p, al=None, fi=None, li=None, kn=None):
    """Абзац без интервалов до и после: промежутки в работе – только пустые строки."""
    f = p.paragraph_format
    if al is not None:
        f.alignment = al
    if fi is not None:
        f.first_line_indent = Cm(fi)
    if li is not None:
        f.left_indent = Cm(li)
    if kn is not None:
        f.keep_with_next = kn
    f.space_before = f.space_after = Pt(0)
    return p


def font(o, size=14, bold=None, italic=None, name=FONT):
    o.font.name, o.font.size = name, Pt(size)
    if bold is not None:
        o.font.bold = bold
    if italic is not None:
        o.font.italic = italic
    rf = (o.element if hasattr(o, 'element') else o._element).get_or_add_rPr().find(qn('w:rFonts'))
    for a in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
        rf.set(qn('w:' + a), name)
    for a in ('asciiTheme', 'hAnsiTheme', 'cstheme', 'eastAsiaTheme'):
        rf.attrib.pop(qn('w:' + a), None)


def hang(prefix, size=14, bold=False):
    """Ширина начала строки («1.2 », «Таблица 1.2 – ») в см: по ней выравниваются следующие строки."""
    w = {'.': .25, ' ': .25, '–': .5, 'Т': .611, 'а': .444, 'б': .509, 'л': .499, 'и': .535, 'ц': .535}
    return round(sum(w.get(c, .5 if c.isdigit() else .7) for c in prefix) * size / 72 * 2.54, 2)


class Work:
    def __init__(self, kind='курсовой проект', topic='', student='', group='', faculty='', department='',
                 department_short='', speciality='', speciality_name='', course='', discipline='', supervisor='',
                 head='', year=None, number='', code=None, literal='Т', city='Минск', signers=None, spacing=None,
                 section_break=True):
        """Неизвестные данные оставляйте пустыми: в документе будут прочерки, а save() их перечислит.

        kind       – один из ключей KINDS либо (именительный, родительный, дательный, код)
        speciality – код специальности, number – номер темы по приказу: из них складывается шифр (1.2.6)
        code       – готовый шифр целиком, если кафедра требует другой; code='' – без шифра
        signers    – подписи в штампах: {'Разраб.': 'Фамилия', 'Пров.': …, 'Т.контр.': …, 'Н.контр.': …, 'Утв.': …}
        literal    – литера в штампе: «Т» для диплома (3.1.4.2)
        spacing    – None: одинарный интервал; 18: точно 18 пт (СТП 2.1.1 называет «1,0 (18 пунктов)»)
        section_break – False: разделы идут подряд, а не с новой страницы (для коротких отчётов, 2.2.6)
        """
        if isinstance(kind, str):
            if kind not in KINDS:
                raise ValueError(f'kind: {", ".join(KINDS)} – или кортеж из четырёх строк')
            self.kind, forms = kind, KINDS[kind]
        else:
            self.kind, forms = kind[0], kind[1:]
        self.gen, self.dat, self.kcode = forms
        self.diploma = self.kcode in ('ДП', 'ДР')
        self.topic, self.student, self.group = topic, student, group
        self.faculty, self.department = faculty, department
        self.department_short, self.speciality = department_short, speciality
        self.speciality_name, self.course, self.discipline = speciality_name, course, discipline
        self.supervisor, self.head, self.year = supervisor, head, year
        self.number, self.literal, self.city = number, literal, city
        if code is None:
            code = f'БГУИР {self.kcode} {speciality or "_-__-____-__"} {number or "___"} ПЗ' if self.kcode else ''
        self.code = code
        self.signers = signers if signers is not None else {'Разраб.': (student or '').split(' ')[-1]}
        self.spacing, self.section_break = spacing, section_break
        self.ops, self.src = [], {}
        self.layout = {'split': {}, 'top': [], 'pull': {}, 'fill': 0}
        self.notes = []

    # ---------- содержимое: каждый метод добавляет один элемент ----------
    def _add(self, k, **kw):
        kw['k'] = k
        self.ops.append(kw)
        return self

    def title_page(self, people=None, approve=None, lines=None, extra=None):
        """Титульный лист (1.2.6, прил. В).

        people  – [(роль, имя), …]; имя None – строка-заголовок («Консультанты:»). По умолчанию набор зависит от вида
                  работы: для диплома – все роли из приложения В. Уберите или добавьте нужные, передав свой список
        approve – гриф «К защите допустить»: [строки] либо False. lines – строки вместо «ПОЯСНИТЕЛЬНАЯ ЗАПИСКА …»
        extra   – дополнительные строки под кафедрой, например ['Дисциплина: …']
        """
        return self._add('title', people=people, approve=approve, lines=lines, extra=extra)

    def title_back(self):
        """Оборот титула диплома: решение рабочей комиссии (прил. В). В счёт страниц не идёт."""
        return self._add('tback')

    def abstract(self, text, drawings=0, head=None):
        """Реферат (1.2.8): text – строка или список абзацев, 850–1200 знаков, одна страница."""
        return self._add('abstract', text=[text] if isinstance(text, str) else list(text), drawings=drawings, head=head)

    def task(self, own=False, initial=None, questions=None, graphics=None, consultants=None, schedule=None,
             order='', issued='', due='', full_name=''):
        """Задание (1.2.9, прил. Б). own=True – бланк вставит сам студент: оставляем две страницы в нумерации."""
        return self._add('task', own=own, initial=initial or [], questions=questions or [], graphics=graphics or [],
                         consultants=consultants or [], schedule=schedule or [], order=order, issued=issued, due=due,
                         full_name=full_name)

    def contents(self, levels=2):
        """Содержание (1.2.10, 2.2.7)."""
        return self._add('toc', levels=levels)

    def heading(self, text, toc=True):
        """Ненумерованный раздел: введение, заключение, перечень обозначений, список источников."""
        return self._add('h0', text=text, toc=toc)

    def section(self, text, key=None):
        """Раздел «1 НАЗВАНИЕ» с новой страницы."""
        return self._add('h1', text=text, key=key)

    def subsection(self, text, key=None):
        """Подраздел «1.1 Название»."""
        return self._add('h2', text=text, key=key)

    def item(self, text, key=None):
        """Пункт «1.1.1»: полужирный только номер, текст в той же строке. Без подразделов – «1.1» (2.2.4)."""
        return self._add('item', text=text, key=key)

    def subitem(self, text, key=None):
        """Подпункт «1.1.1.1»: обычным шрифтом, без пустых строк."""
        return self._add('sub', text=text, key=key)

    def p(self, text):
        """Абзац. Разметка: {t:ключ} {f:} {e:} {a:} {s:} {r:} – номера, $U_{вх}$ – символ, {n:текст} – сноска."""
        return self._add('p', text=text)

    def bullets(self, items):
        """Простое перечисление: «– элемент;» (2.3.5)."""
        return self._add('list', kind='-', items=list(items))

    def numbered(self, items):
        """Сложное перечисление из предложений: «1 Текст.» (2.3.7). Номер без точки."""
        return self._add('list', kind='1', items=list(items))

    def lettered(self, items):
        """Перечисление, на элементы которого ссылаются: «а) …;», вложенный список – «1) …;» (2.3.8)."""
        return self._add('list', kind='a', items=list(items))

    def definitions(self, items):
        """Перечень обозначений и сокращений: [(обозначение, расшифровка), …]."""
        return self._add('defs', items=list(items))

    def table(self, key, caption, rows, widths=None, head=1, align=None, note=None, number_row=False, size=12,
              width=TEXT_W, vertical=(), double=0, close=False):
        """Таблица (2.6). rows[0:head] – головка; «<» – слить с ячейкой слева, «^» – с ячейкой сверху.

        Строка из одного элемента – подзаголовок на всю ширину. align – строка по столбцам: l, c, n (числа, разряды
        друг под другом). number_row – на следующих страницах вместо головки строка с номерами граф.
        vertical – номера граф с заголовком вдоль столбца, снизу вверх (2.6.5, рисунок 2.3).
        double – после какой графы двойная линия: узкая таблица в две части (2.6.8, рисунок 2.5).
        close – провести нижнюю линию там, где таблица прервана концом страницы (по умолчанию её нет, 2.6.4).
        """
        n = max(len(r) for r in rows)
        rows = [list(map(str, r)) for r in rows]
        for r in rows:
            if len(r) not in (1, n):
                raise ValueError(f'Таблица {key}: в строке {r} ячеек {len(r)}, а нужно {n}')
        if number_row:
            rows.insert(head, [str(i + 1) for i in range(n)])
        return self._add('table', key=key, caption=caption, rows=rows, widths=widths, head=head, align=align,
                         note=note, nrow=number_row, size=size, width=width, cols=n,
                         vertical=set(vertical), double=double, close=close)

    def figure(self, key, caption, path, width=150, legend=None, height=None):
        """Рисунок (2.5). legend – пояснения между рисунком и подписью: «1 – датчик; 2 – усилитель»."""
        paths = [path] if isinstance(path, (str, os.PathLike)) else list(path)
        for x in paths:
            if not os.path.isfile(x):
                raise FileNotFoundError(x)
        for i, x in enumerate(paths):
            self._add('figure', key=key, caption=caption, path=str(x), width=width, height=height,
                      legend=legend if i == len(paths) - 1 else None, sheet=i + 1 if len(paths) > 1 else 0)
        return self

    def formula(self, key, tex, where=None, here=False, end=None):
        """Формула отдельной строкой (2.4). where – [('U_{вх}', 'напряжение на входе, В'), …]."""
        return self._add('formula', key=key, tex=[tex] if isinstance(tex, str) else list(tex), where=where or [],
                         here=here, end=end)

    def note(self, text):
        """Примечание (2.9.3): строка или список – тогда примечания нумеруются."""
        return self._add('note', text=[text] if isinstance(text, str) else list(text))

    def code_listing(self, text, size=10):
        """Текст программы. СТП шрифт листинга не задаёт, «распечатки программ» советует уносить в приложения."""
        return self._add('code', text=text, size=size)

    def source(self, key, text):
        """Описание источника по ГОСТ 7.1–2003. В список попадёт в порядке первой ссылки {r:ключ}."""
        self.src[key] = text
        return self

    def sources(self, title='Список использованных источников', tail=()):
        """Список источников (2.8). tail – ключи учебных материалов без ссылок: они идут в конец (2.8.4)."""
        self.heading(title)
        return self._add('refs', tail=list(tail))

    def appendix(self, key, title, kind='обязательное'):
        """Приложение с новой страницы (2.7). kind: обязательное, рекомендуемое, справочное."""
        return self._add('app', key=key, title=title, kind=kind)

    def elements_list(self, name, code, rows):
        """Перечень элементов ПЭ3 (1.2.18, прил. Г): строки (поз. обозначение, наименование, кол., примечание)."""
        rows = [('', r, '', '') if isinstance(r, str) else tuple(r) for r in rows]
        return self._add('framed', title='Перечень элементов', name=name, code=code, rows=rows, pe=True)

    def statement(self, texts=None, graphics=None, code=None):
        """Ведомость документов (1.2.19, прил. Д): строки (обозначение, наименование, доп. сведения)."""
        code = code or (re.sub('ПЗ$', 'Д1', self.code) if self.code else '')
        return self._add('framed', title='Ведомость документов', name=self.topic, code=code, texts=texts,
                         graphics=graphics or [], pe=False)

    # ---------- нумерация ----------
    def _order(self):
        out, i, ops = [], 0, range(len(self.ops))
        for i in ops:
            if i not in out:
                n = self.layout['pull'].get(i, 0)
                out += [x for x in range(i + 1, i + 1 + n)] + [i]
        return out

    def _number(self):
        self.num, self.cites, self.toc = {}, [], []
        h1 = h2 = it = sb = 0
        sec, c, has_h1, ap = '', {}, any(o['k'] == 'h1' for o in self.ops), 0
        seen = set()

        def put(key, v):
            if key:
                if key in seen:
                    raise ValueError(f'Ключ {key} использован дважды')
                seen.add(key)
                self.num[key] = v
        for i in self._order():
            o = self.ops[i]
            k = o['k']
            if k == 'h0' and o['toc']:
                self.toc.append((1, o['text'], i))
            elif k == 'h1':
                h1, h2, it, sb, c = h1 + 1, 0, 0, 0, {}
                sec = o['n'] = str(h1)
                put(o['key'] and 's:' + o['key'], sec)
                self.toc.append((1, f'{sec} {o["text"]}', i))
            elif k == 'h2':
                h2, it, sb = h2 + 1, 0, 0
                o['n'] = f'{sec}.{h2}'
                put(o['key'] and 's:' + o['key'], o['n'])
                self.toc.append((2, f'{o["n"]} {o["text"]}', i))
            elif k == 'item':
                it, sb = it + 1, 0
                o['n'] = '.'.join(x for x in (sec, str(h2) if h2 else '', str(it)) if x)
                put(o['key'] and 's:' + o['key'], o['n'])
            elif k == 'sub':
                sb += 1
                o['n'] = '.'.join(x for x in (sec, str(h2) if h2 else '', str(it) if it else '', str(sb)) if x)
                put(o['key'] and 's:' + o['key'], o['n'])
            elif k == 'app':
                sec, c, h2, it = LETTERS[ap], {}, 0, 0
                ap += 1
                o['n'] = sec
                put('a:' + o['key'], sec)
                self.toc.append((1, f'Приложение {sec} ({o["kind"]}) {o["title"]}', i))
            elif k == 'framed':
                self.toc.append((1, o['title'], i))
            elif k in ('table', 'figure', 'formula'):
                if k == 'figure' and o['sheet'] > 1:
                    o['n'] = self.num['f:' + o['key']]
                else:
                    c[k] = c.get(k, 0) + 1
                    o['n'] = f'{sec}.{c[k]}' if sec and (has_h1 or ap) else str(c[k])
                    put({'table': 't:', 'figure': 'f:', 'formula': 'e:'}[k] + o['key'], o['n'])
            for m in re.findall(r'\{r:([^}]+)\}', json.dumps(o, ensure_ascii=False, default=str)):
                for x in re.split(r'\s*,\s*', m):
                    if x not in self.src:
                        raise ValueError(f'Ссылка на источник {x}, а описания source() нет')
                    if x not in self.cites:
                        self.cites.append(x)

    def _text(self, t):
        def ref(m):
            k = m.group(1)
            if k in ('pages', 'figures', 'tables', 'formulas', 'sources'):
                return str(self.stats.get(k, '__'))
            if k.startswith('r:'):
                n = sorted(self.cites.index(x) + 1 for x in re.split(r'\s*,\s*', k[2:]))
                return '[' + ', '.join(map(str, n)) + ']'
            if k not in self.num:
                raise ValueError(f'Ссылка {{{k}}} никуда не ведёт')
            self.used.add(k)
            return self.num[k]
        t = re.sub(r'\{((?:[tfears]:[^}]+)|pages|figures|tables|formulas|sources)\}', ref, t)
        t = re.sub(r'"([^"]*)"', r'«\1»', t)
        t = re.sub(r' - ', ' – ', t)
        N = '\u00a0'
        t = re.sub(r' (\[\d)', N + r'\1', t)                                   # ссылка не уходит на строку одна (2.8.2)
        t = re.sub(r'((?:[Рр]исун|[Тт]аблиц|[Фф]ормул|[Рр]аздел|[Пп]одраздел|[Пп]ункт|[Пп]риложени|[Вв]ыражени|'
                   r'[Уу]равнени)\w*) (\(?\d|[А-Я]\b)', r'\1' + N + r'\2', t)
        t = re.sub(r'(\d) (' + UNITS + r')(?![\w/])', r'\1' + N + r'\2', t)
        t = re.sub(r'(\d\$) (' + UNITS + r')(?![\w/])', r'\1' + N + r'\2', t)
        t = re.sub(r'\b([А-ЯЁ]\.) (?=[А-ЯЁ](?:\.|[а-яё]))', r'\1' + N, t)      # И. О. Фамилия
        t = re.sub(r'\b(т\.) (д|п|е|ч|к)\.', r'\1' + N + r'\2.', t)
        return t.replace(' –', N + '–').replace('№ ', '№' + N)

    # ---------- построение docx ----------
    def _tag(self, r, *what):
        """При пробной вёрстке каждому элементу даём свой почти чёрный цвет и находим его в PDF."""
        if self.probe:
            self.tags.append(what)
            r.font.color.rgb = RGBColor.from_string(f'{len(self.tags):06X}')

    def _rich(self, p, text, size=None, tag=None):
        for part in re.split(r'(\$[^$]+\$|\{n:[^}]+\})', self._text(text)):
            if not part:
                continue
            if part[0] == '$' and len(part) > 2:
                for s, it, pos in mathml.inline(part[1:-1]):
                    r = p.add_run(s)
                    r.italic = it or None
                    if pos:
                        setattr(r.font, 'subscript' if pos == 'sub' else 'superscript', True)
                    if size:
                        r.font.size = Pt(size)
                    if tag:
                        self._tag(r, *tag)
            elif part.startswith('{n:'):
                self.fn.add(p, part[3:-1].strip())
            else:
                r = p.add_run(part)
                if size:
                    r.font.size = Pt(size)
                if tag:
                    self._tag(r, *tag)
        return p

    def _styles(self):
        d = self.d
        n = d.styles['Normal']
        font(n)
        pf(n, A.JUSTIFY, 1.25, 0)
        n.paragraph_format.widow_control = True
        if self.spacing:
            n.paragraph_format.line_spacing_rule = LS.EXACTLY
            n.paragraph_format.line_spacing = Pt(self.spacing)
        else:
            n.paragraph_format.line_spacing = 1.0
        n.element.get_or_add_rPr().append(parse_xml(f'<w:lang {nsdecls("w")} w:val="ru-RU"/>'))
        have = {x.name for x in d.styles}

        def mk(name, al, fi=0, kn=None, size=14, bold=None, caps=None, brk=None, lvl=None):
            s = d.styles[name] if name in have else d.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
            s.base_style, s.quick_style, s.hidden = n, True, False
            font(s, size, bold, False)
            s.font.color.rgb = RGBColor(0, 0, 0)
            s.font.all_caps = caps
            pf(s, al, fi, 0, kn)
            s.paragraph_format.page_break_before = brk
            s.paragraph_format.keep_together = kn
            if size < 14:
                s.paragraph_format.line_spacing = 1.0
            if kn:
                s.element.get_or_add_pPr().append(OE('w:suppressAutoHyphens'))
                s.next_paragraph_style = n
            if lvl is not None:
                s.element.get_or_add_pPr().append(parse_xml(f'<w:outlineLvl {nsdecls("w")} w:val="{lvl}"/>'))
        mk('Heading 1', A.LEFT, 0, True, bold=True, caps=True, brk=True)
        mk('Heading 2', A.LEFT, 0, True, bold=True)
        mk('СТП Заголовок без номера', A.CENTER, 0, True, bold=True, brk=True, lvl=0)
        mk('СТП Заголовок вне содержания', A.CENTER, 0, True, bold=True, brk=True)
        mk('СТП Рисунок', A.CENTER, 0, True)
        mk('СТП Подпись рисунка', A.CENTER)
        mk('СТП Название таблицы', A.LEFT, 0, True)
        mk('СТП Текст таблицы', A.LEFT, size=12)
        mk('СТП Листинг', A.LEFT, size=10)
        for i in (1, 2):
            mk(f'toc {i}', A.LEFT)
            f = d.styles[f'toc {i}'].paragraph_format
            f.right_indent = Cm(1)
            f.tab_stops.add_tab_stop(Mm(TEXT_W), TA.RIGHT, TL.DOTS)
            f.left_indent = Cm(.5 * (i - 1))

    def _numbering(self):
        root = self.d.part.numbering_part.element
        w = nsdecls('w')
        tnr = f'<w:rPr><w:rFonts w:ascii="{FONT}" w:hAnsi="{FONT}" w:cs="{FONT}"/></w:rPr>'
        for k, (aid, fmt, txt) in enumerate(((90, 'bullet', '–'), (91, 'decimal', '%1'), (92, 'decimal', '[%1]'))):
            root.insert(k, parse_xml(
                f'<w:abstractNum {w} w:abstractNumId="{aid}"><w:multiLevelType w:val="singleLevel"/>'
                f'<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/><w:suff w:val="space"/>'
                f'<w:lvlText w:val="{txt}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="0" w:firstLine="709"/></w:pPr>'
                f'{tnr}</w:lvl></w:abstractNum>'))
        for i in (90, 92):
            root.append(parse_xml(f'<w:num {w} w:numId="{i}"><w:abstractNumId w:val="{i}"/></w:num>'))
        self.numid = 200

    def _newnum(self):
        self.numid += 1
        self.d.part.numbering_part.element.append(parse_xml(
            f'<w:num {nsdecls("w")} w:numId="{self.numid}"><w:abstractNumId w:val="91"/><w:lvlOverride w:ilvl="0">'
            f'<w:startOverride w:val="1"/></w:lvlOverride></w:num>'))
        return self.numid

    @staticmethod
    def _setnum(p, i):
        np = p._p.get_or_add_pPr().get_or_add_numPr()
        np.get_or_add_ilvl().val = 0
        np.get_or_add_numId().val = i

    def _line(self, t='', al=A.LEFT, size=14, bold=False, italic=False, li=0):
        p = pf(self.d.add_paragraph(), al, 0, li)
        if t:
            r = p.add_run(t)
            r.bold, r.italic, r.font.size = bold or None, italic or None, Pt(size)
        return p

    def _blank(self, n=1, size=14, kn=None):
        for _ in range(n):
            p = self.d.add_paragraph()
            p.paragraph_format.keep_with_next = kn
            if size != 14:
                p._p.get_or_add_pPr().append(
                    parse_xml(f'<w:rPr {nsdecls("w")}><w:sz w:val="{size * 2}"/><w:szCs w:val="{size * 2}"/></w:rPr>'))

    def _thin(self, brk=False):
        """Строка в 1 пт: Word требует абзац между таблицами."""
        p = pf(self.d.add_paragraph(), A.LEFT, 0, 0)
        p.paragraph_format.line_spacing_rule = LS.EXACTLY
        p.paragraph_format.line_spacing = Pt(1)
        p.paragraph_format.page_break_before = brk or None
        return p

    def _tbl(self, nr, ws, grid=True, mar=(57, 57, 0)):
        t = self.d.add_table(nr, len(ws))
        t.autofit, t.alignment = False, WD_TABLE_ALIGNMENT.CENTER
        if grid:
            t.style = 'Table Grid'
        pr = t._tbl.tblPr
        for x in pr.findall(qn('w:tblW')):
            pr.remove(x)
        w = nsdecls('w')
        pr.append(parse_xml(f'<w:tblW {w} w:w="{round(sum(ws) * 56.693)}" w:type="dxa"/>'))
        a, b, v = mar
        pr.append(parse_xml(
            f'<w:tblCellMar {w}><w:top w:w="{v}" w:type="dxa"/><w:left w:w="{a}" w:type="dxa"/>'
            f'<w:bottom w:w="{v}" w:type="dxa"/><w:right w:w="{b}" w:type="dxa"/></w:tblCellMar>'))
        for g, x in zip(t._tbl.tblGrid.findall(qn('w:gridCol')), ws):
            g.set(qn('w:w'), str(round(x * 56.693)))
        for r in t.rows:
            for c, x in zip(r.cells, ws):
                c.width = Mm(x)
        return t

    @staticmethod
    def _under(c):
        c._tc.get_or_add_tcPr().append(parse_xml(
            f'<w:tcBorders {nsdecls("w")}><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders>'))

    def _gap(self, kn=None):
        """Пустая строка, но не вторая подряд."""
        if not self.sp:
            self._blank(kn=kn)
        self.sp = True

    def build(self, out, probe=False):
        """Собрать docx без подбора переносов. Обычно вызывают save()."""
        self.probe, self.tags, self.used, self.uneven = probe, [], set(), set()
        if not hasattr(self, 'stats'):
            self.stats, self.pages = {}, {}
        self._number()
        self.stats.update(figures=sum(k[0] == 'f' for k in self.num), tables=sum(k[0] == 't' for k in self.num),
                          formulas=sum(k[0] == 'e' for k in self.num),
                          sources=len(self.cites) + sum(len(o['tail']) for o in self.ops if o['k'] == 'refs'))
        d = self.d = Document()
        self.fn = oxml.Footnotes(d)
        self._styles()
        self._numbering()
        s = d.sections[0]
        s.page_width, s.page_height = Mm(210), Mm(297)
        s.left_margin, s.right_margin, s.top_margin, s.bottom_margin = Mm(30), Mm(15), Mm(20), Mm(20)
        s.footer_distance = s.header_distance = Mm(10)
        self.sp, self.prev, self.numbered, self.framed = True, None, False, False
        own = sum(2 for o in self.ops if o['k'] == 'task' and o['own'])
        self.offset = own - sum(1 for o in self.ops if o['k'] == 'tback')
        for i in self._order():
            o = self.ops[i]
            self.i, self.top = i, i in self.layout['top']
            front = o['k'] in ('title', 'tback', 'abstract', 'task')
            if front and self.numbered:
                raise ValueError('Титул, реферат и задание идут до содержания (СТП 1.2.5)')
            if not front and not self.numbered:
                self._start_numbered()
            if self.framed and o['k'] != 'framed':
                raise ValueError('После перечня элементов и ведомости в записке ничего нет (СТП 1.2.18, 1.2.19)')
            if self.prev in ('table', 'figure', 'formula', 'code') and not self.top and o['k'] not in (
                    'h0', 'h1', 'app', 'framed', 'refs'):       # раздел сам решает, нужна ли строка
                self._gap()
            getattr(self, '_op_' + o['k'])(o)
            self.prev = o['k']
        c = d.core_properties
        c.author, c.title, c.subject = self.student, self.topic, self.kind
        c.comments, c.language = '', 'ru-RU'
        oxml.fix_order(d.element)
        oxml.fix_order(d.styles.element)
        for s in d.sections:
            if not s.footer.is_linked_to_previous:
                oxml.fix_order(s.footer._element)
        self.fn.save()
        d.save(out)

    def _start_numbered(self):
        self.numbered = True
        body = any(o['k'] in ('title', 'abstract') or o['k'] == 'task' and not o['own'] for o in self.ops)
        s = self.d.add_section(WD_SECTION.NEW_PAGE) if body else self.d.sections[0]
        s.footer.is_linked_to_previous = False
        if self.offset and self.pages.get('_body'):
            s._sectPr.append(parse_xml(f'<w:pgNumType {nsdecls("w")} w:start="{self.pages["_body"]}"/>'))
        p = pf(s.footer.paragraphs[0], A.RIGHT, 0, 0)
        oxml.field(p, ' PAGE ')
        self.first_page = True

    def _brk(self, p):
        """Первый элемент нового раздела Word уже стоит на новой странице."""
        if self.first_page:
            p.paragraph_format.page_break_before = False
        self.first_page = False

    # --- титул, реферат, задание ---
    def _op_title(self, o):
        C, n = A.CENTER, [0]

        def L(t='', *a, w=62, **k):
            p = self._line(t, *a, **k)
            n[0] += max(1, -(-len(t) // (w - int(k.get('li', 0) * 3))))
            return p

        def B(x=1):
            self._blank(x)
            n[0] += x
        g, d = self.gen, self.diploma
        lab = self.kind.startswith('отчёт')
        L('Министерство образования Республики Беларусь', C)
        B()
        L('Учреждение образования', C)
        L('БЕЛОРУССКИЙ ГОСУДАРСТВЕННЫЙ УНИВЕРСИТЕТ', C)
        L('ИНФОРМАТИКИ И РАДИОЭЛЕКТРОНИКИ', C)
        B(2)
        L('Факультет ' + (self.faculty or '_' * 30))
        B()
        L('Кафедра ' + (self.department or '_' * 30))
        for x in o['extra'] if o['extra'] is not None else [f'Дисциплина: {self.discipline}'] * bool(self.discipline):
            B()
            L(x)
        ap = o['approve']
        if ap is None and self.kcode:
            ap = (['Заведующий кафедрой ' + (self.department_short or ''), '____________ ' + (self.head or BLANK)] if d
                  else [f'Руководитель {g}', '____________ ' + (self.supervisor or BLANK)])
        B(2)
        if ap:
            L('К защите допустить:', italic=True, li=9.5)
            for x in ap:
                L(x, li=9.5)
            B(2)
        ls = o['lines']
        if ls is None:
            ls = (['ОТЧЁТ', f'по {self.dat}', 'на тему'] if lab else ['РЕФЕРАТ', 'на тему'] if self.kind == 'реферат'
                  else ['ТИПОВОЙ РАСЧЁТ', 'на тему'] if self.kind == 'типовой расчёт'
                  else ['ПОЯСНИТЕЛЬНАЯ ЗАПИСКА', g if d else f'к {self.dat}', 'на тему'])
        for x in ls:
            L(x, C)
        B()
        L(self.topic.upper() or BLANK * 2, C, bold=True, w=46)
        if self.code:
            B()
            L(self.code, C)
        B(2)
        people = o['people']
        st = 'Студент' + (f' гр. {self.group}' if self.group and not d else '')
        if people is None:
            people = [(st, self.student), ('Руководитель', self.supervisor)]
            if d:
                people += [('Консультанты:', None), ('    от кафедры ' + self.department_short, ''),
                           ('    по экономическому разделу', ''), ('    по разделу охраны труда', ''),
                           ('Нормоконтролёр', ''), ('Рецензент', '')]
        for k, (a, b) in enumerate(people):
            if k and not (a.startswith(' ') and len(people) > 4):
                B()
            p = L(a + ('' if b is None else '\t' + (b or BLANK)))
            p.paragraph_format.tab_stops.add_tab_stop(Cm(11.5))
        B(max(1, 45 - n[0] - self.layout['fill']))
        p = self._line('', C)
        r = p.add_run(f'{self.city} {self.year or "20__"}')
        self._tag(r, self.i, 'city')
        self.sp = True

    def _newpage(self, p):
        if self.prev:
            p.paragraph_format.page_break_before = True
        return p

    def _op_tback(self, o):
        for k, x in enumerate(('Решением рабочей комиссии', f'допущен(а) к защите {self.gen}', '',
                               'Председатель рабочей комиссии', '_______________ ( ___________________ )', '',
                               f'«___» ______________ {self.year or "20__"} г.')):
            p = self._line(x)
            if not k:
                self._newpage(p)

    def _op_abstract(self, o):
        p = self._newpage(self._line('РЕФЕРАТ', A.CENTER, bold=True))
        self._blank()
        dr = f', чертежей (плакатов) – {o["drawings"]} л. формата А1' if o['drawings'] else ''
        head = o['head'] or (f'{self.topic.upper()} : {self.kind} / {self.student or BLANK}. – {self.city} : БГУИР, '
                             f'{self.year or "20__"}, – п.з. – {{pages}} с.{dr}.')
        self._rich(self.d.add_paragraph(), head)
        self._blank()
        for x in o['text']:
            p = self._rich(self.d.add_paragraph(), x, tag=(self.i, 'abstract'))

    def _op_task(self, o):
        if o['own']:
            return
        S, d, C = 12, self.d, A.CENTER

        def put(c, t, al=A.LEFT, size=S):
            p = pf(c.paragraphs[0], al, 0, 0)
            p.add_run(t).font.size = Pt(size)

        def row(label, text, w, al=C):
            t = self._tbl(1, (w, TEXT_W - w), False, (28, 28, 0))
            put(t.rows[0].cells[0], label)
            put(t.rows[0].cells[1], text, al)
            self._under(t.rows[0].cells[1])
            self._thin()

        def label(t, brk=False):
            if not brk:
                self._blank(size=S)
            p = self._line(t, A.JUSTIFY, S)
            p.paragraph_format.keep_with_next, p.paragraph_format.page_break_before = True, brk or None

        def under(xs, least=1):
            xs = list(xs) + [''] * (least - len(xs))
            t = self._tbl(len(xs), (TEXT_W,), False, (28, 28, 0))
            for r, x in zip(t.rows, xs):
                put(r.cells[0], x)
                self._under(r.cells[0])
            self._thin()
        y, what = self.year or '20__', self.dat
        self._newpage(self._line('БЕЛОРУССКИЙ ГОСУДАРСТВЕННЫЙ УНИВЕРСИТЕТ ИНФОРМАТИКИ И РАДИОЭЛЕКТРОНИКИ', C, S))
        self._blank(size=S)
        row('Кафедра', self.department, 22)
        self._line('(наименование кафедры)', C, 9)
        for x in ('УТВЕРЖДАЮ', f'Заведующий кафедрой {self.department_short}', f'____________ {self.head or BLANK}',
                  f'«____» _____________ {y} г.'):
            self._line(x, size=S, li=9.5)
        self._blank(size=S)
        self._line('ЗАДАНИЕ', C, S, True)
        self._line(f'на {"дипломную работу" if self.kcode == "ДР" else "курсовую работу" if self.kcode == "КР" else self.kind}', C, S, True)
        self._blank(size=S)
        row('Обучающемуся', o['full_name'], 33)
        self._line('(фамилия, собственное имя, отчество (если таковое имеется))', C, 9)
        t = self._tbl(1, (14, 30, 36, 85), False, (28, 28, 0))
        for c, (x, u) in zip(t.rows[0].cells, (('Курс', 0), (str(self.course), 1), ('  Учебная группа', 0),
                                               (self.group, 1))):
            put(c, x, C if u else A.LEFT)
            if u:
                self._under(c)
        self._thin()
        row('Специальность', ' '.join(x for x in (self.speciality, self.speciality_name and
                                                 f'«{self.speciality_name}»') if x), 33)
        label(f'Тема {self.gen}')
        under([self.topic])
        if self.diploma:
            self._blank(size=S)
            row('Утверждена приказом ректора', o['order'], 62)
        label(f'Исходные данные к {what}')
        under(o['initial'], 3)
        label('Перечень подлежащих разработке вопросов или краткое содержание расчётно-пояснительной записки')
        under(o['questions'], 6)
        label('Перечень графического материала (с точным указанием обязательных чертежей и графиков)', True)
        under(o['graphics'], 3)
        label(f'Консультанты по {what} (с указанием разделов, по которым они консультируют)')
        under(o['consultants'], 2)
        label(f'Примерный календарный график выполнения {self.gen}')
        rows = [(f'Наименование этапов {self.gen}', 'Срок выполнения', 'Примечание')] + [
            tuple(x) + ('',) * (3 - len(x)) for x in (o['schedule'] or [('',)] * 5)]
        t = self._tbl(len(rows), (95, 38, 32))
        for k, (r, x) in enumerate(zip(t.rows, rows)):
            for c, v in zip(r.cells, x):
                put(c, v, C if not k else A.LEFT, 11)
        for x in (f'Дата выдачи задания {o["issued"] or f"«____» ____________ {y} г."}',
                  f'Срок сдачи законченного {self.gen} {o["due"] or f"«____» ____________ {y} г."}',
                  f'Руководитель {self.gen}   ________________   {self.supervisor or BLANK}'):
            self._blank(size=S)
            self._line(x, size=S)
        self._line('(подпись)                         (инициалы, фамилия)', size=9, li=7.4)
        for x in ('Подпись обучающегося _____________________', f'Дата «____» ______________ {y} г.'):
            self._blank(size=S)
            self._line(x, size=S)

    def _op_toc(self, o):
        d = self.d
        p = d.add_paragraph('СОДЕРЖАНИЕ', style='СТП Заголовок вне содержания')
        self._brk(p)
        self._tag(p.runs[0], self.i, 'body')
        self._blank(kn=True)
        toc = [x for x in self.toc if x[0] <= o['levels']]
        for k, (lv, t, i) in enumerate(toc):
            p = d.add_paragraph(style=f'toc {lv}')
            m = re.match(r'[\d.]+ ', t)
            h = hang(m.group(0)) if m else 0
            p.paragraph_format.left_indent = Cm(.5 * (lv - 1) + h)
            p.paragraph_format.first_line_indent = Cm(-h)
            if not k:
                oxml.fld_char(p, 'begin')
                oxml.fld_code(p, f' TOC \\o "1-{o["levels"]}" \\t "СТП Заголовок без номера;1" ')
                oxml.fld_char(p, 'separate')
            p.add_run(f'{self._text(t)}\t{self.pages.get(i, "00")}')
            if k == len(toc) - 1:
                oxml.fld_char(p, 'end')

    # --- текст ---
    def _op_h0(self, o):
        st = 'СТП Заголовок без номера' if o['toc'] else 'СТП Заголовок вне содержания'
        p = self.d.add_paragraph(o['text'].upper(), style=st)
        self._brk(p)
        self._tag(p.runs[0], self.i, 'head')
        self.sp = False
        self._gap(True)

    def _head(self, o, style):
        p = self.d.add_paragraph(style=style)
        h = hang(o['n'] + ' ')
        p.paragraph_format.left_indent, p.paragraph_format.first_line_indent = Cm(1.25 + h), Cm(-h)
        self._tag(p.add_run(f'{o["n"]} {self._text(o["text"])}'), self.i, 'head')
        return p

    def _op_h1(self, o):
        flow = not self.section_break and not self.first_page
        if flow and not self.top:
            self._gap()
        p = self._head(o, 'Heading 1')
        self._brk(p)
        if flow:
            p.paragraph_format.page_break_before = self.top
        self.sp = False
        self._gap(True)

    def _pb(self, p):
        if self.top:
            p.paragraph_format.page_break_before = True
        return p

    def _op_h2(self, o):
        if not self.top:
            self._gap()
        self._pb(self._head(o, 'Heading 2'))
        self.sp = False
        self._gap(True)

    def _op_item(self, o):
        if not self.top:
            self._gap()
        p = self._pb(self.d.add_paragraph())
        r = p.add_run(o['n'] + ' ')
        r.bold = True
        self._tag(r, self.i, 'p')
        self._rich(p, o['text'], tag=(self.i, 'p'))
        p.paragraph_format.keep_with_next = True if o['text'].rstrip().endswith(':') else None
        self.sp = False

    def _op_sub(self, o):
        self._op_p(dict(o, text=f'{o["n"]} {o["text"]}'))

    def _op_p(self, o):
        p = self._pb(self._rich(self.d.add_paragraph(), o['text'], tag=(self.i, 'p')))
        nxt = self.ops[self.i + 1]['k'] if self.i + 1 < len(self.ops) else ''
        if o['text'].rstrip().endswith(':') or nxt == 'formula':
            p.paragraph_format.keep_with_next = True
        self.sp = False

    def _op_list(self, o):
        num = self._newnum() if o['kind'] == '1' else 90
        first = [True]

        def one(t, pre='', li=0.0, end=None):
            p = self.d.add_paragraph()
            if pre:
                p.add_run(pre + ' ')
                p.paragraph_format.first_line_indent = Cm(1.25 + li)
            else:
                self._setnum(p, num)
            self._rich(p, t.rstrip(' ;.,') + end if end else t, tag=(self.i, 'p'))
            if first[0]:
                self._pb(p)
            first[0] = False
        xs = o['items']
        low = 'абвгдежиклмнпрстуфхцшщэюя'
        for k, x in enumerate(xs):
            last = k == len(xs) - 1
            if o['kind'] == '1':
                one(x if x.rstrip()[-1] in '.!?:' else x + '.')
            elif o['kind'] == '-':
                one(x, end='.' if last else ';')
            elif isinstance(x, (tuple, list)):
                one(x[0], low[k] + ')', end=':')
                for j, y in enumerate(x[1]):
                    one(y, f'{j + 1})', 1.25, '.' if last and j == len(x[1]) - 1 else ';')
            else:
                one(x, low[k] + ')', end='.' if last else ';')
        self.sp = False

    def _op_defs(self, o):
        for k, (a, b) in enumerate(o['items']):
            p = self.d.add_paragraph()
            self._rich(p, f'{a} – {b.rstrip(" ;.")}' + ('.' if k == len(o['items']) - 1 else ';'), tag=(self.i, 'p'))
        self.sp = False

    def _op_note(self, o):
        xs = o['text']
        if len(xs) == 1:
            self._pb(self._rich(self.d.add_paragraph(), 'Примечание – ' + xs[0], tag=(self.i, 'p')))
        else:
            self._pb(self._rich(self.d.add_paragraph(), 'Примечания', tag=(self.i, 'p')))
            for k, x in enumerate(xs):
                self._rich(self.d.add_paragraph(), f'{k + 1} {x}', tag=(self.i, 'p'))
        self.sp = False

    def _op_code(self, o):
        self._gap()
        for x in o['text'].expandtabs(4).strip('\n').split('\n'):
            p = self.d.add_paragraph(style='СТП Листинг')
            r = p.add_run(x)
            font(r, o['size'], name='Courier New')
            if x.strip():
                self._tag(r, self.i, 'code')
        self.sp = False

    # --- формулы ---
    def _op_formula(self, o):
        if not self.top:
            self._gap(True)
        ends = o['end'] if o['end'] is not None else '.' if o['here'] or not o['where'] else ','
        for k, t in enumerate(o['tex']):
            last = k == len(o['tex']) - 1
            p = pf(self.d.add_paragraph(), A.LEFT, 0, 0, True)
            if self.spacing:
                p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.tab_stops.add_tab_stop(Mm(TEXT_W / 2), TA.CENTER)
            p.paragraph_format.tab_stops.add_tab_stop(Mm(TEXT_W), TA.RIGHT)
            if not k:
                self._pb(p)
            p.add_run('\t')
            p._p.append(parse_xml(mathml.omml(t + (('\\text{' + ends + '}') if last and ends else ''))))
            if last:
                self._tag(p.add_run(f'\t({o["n"]})'), self.i, 'formula')
        self.sp = False
        if o['where']:
            self._blank(kn=True)
            n, li = len(o['where']), 1.25 + 1.35 if o['here'] else .9
            for j, (a, b) in enumerate(o['where']):
                p = pf(self.d.add_paragraph(), A.JUSTIFY, 0 if j else -li if not o['here'] else -1.35, li)
                if not j:
                    p.paragraph_format.tab_stops.add_tab_stop(Cm(li))
                    p.add_run('Здесь\t' if o['here'] else 'где\t')
                self._rich(p, f'${a}$ – {b.rstrip(" ;.")}' + (';' if j < n - 1 else '.'), tag=(self.i, 'p'))
                p.paragraph_format.keep_with_next = j < n - 1 or None
            self.sp = False

    # --- рисунки ---
    def _op_figure(self, o):
        if not self.top:
            self._gap()
        p = self._pb(self.d.add_paragraph(style='СТП Рисунок'))
        kw = {'height': Mm(o['height'])} if o['height'] else {'width': Mm(o['width'])}
        p.paragraph_format.line_spacing = 1.0
        p.add_run().add_picture(o['path'], **kw)
        p._p.findall('.//' + qn('wp:docPr'))[0].set('descr', o['caption'])
        self._blank(kn=True)
        if o['legend']:
            q = self._rich(self.d.add_paragraph(style='СТП Подпись рисунка'), o['legend'], tag=(self.i, 'cap'))
            q.paragraph_format.keep_with_next = True
        t = f'Рисунок {o["n"]} – {o["caption"].rstrip(".")}' + (f', лист {o["sheet"]}' if o['sheet'] > 1 else '')
        self._rich(self.d.add_paragraph(style='СТП Подпись рисунка'), t, tag=(self.i, 'cap'))
        self.sp = False

    # --- таблицы ---
    def _widths(self, o):
        if o['widths']:
            s = sum(o['widths'])
            if abs(s - o['width']) > 1:
                raise ValueError(f'Таблица {o["key"]}: ширины столбцов дают {s} мм, а нужно {o["width"]}')
            return list(o['widths'])
        plain = lambda s: re.sub(r'[${}\\]', '', s)
        mn, want = [], []
        for c in range(o['cols']):
            xs = [plain(r[c]) for j, r in enumerate(o['rows']) if len(r) > 1 and r[c] not in ('<', '^')
                  and not (j < o['head'] and (c + 1 in o['vertical'] or (r + [''])[c + 1] == '<'))] or ['']
            word = max(len(w) for x in xs for w in re.split(r'[\s-]', x))
            mn.append(min(60, max(14 if c + 1 in o['vertical'] else 12, word * 2.3 + 4)))
            want.append(max(mn[-1], (sum(len(x) ** 1.5 for x in xs) / len(xs)) ** (1 / 1.5) * 2.1 + 4))
        free = o['width'] - sum(mn)
        if free < 0:
            return [x * o['width'] / sum(mn) for x in mn]
        ex = [w - m + .01 for w, m in zip(want, mn)]
        return [m + free * e / sum(ex) for m, e in zip(mn, ex)]

    @staticmethod
    def _edge(c, **kw):
        """Линии ячейки: bottom='nil', right='double'."""
        pr = c._tc.get_or_add_tcPr()
        b = pr.find(qn('w:tcBorders'))
        if b is None:
            b = OE('w:tcBorders')
            nxt = [x for x in pr if x.tag in [qn('w:' + t) for t in ('shd', 'noWrap', 'tcMar', 'textDirection', 'vAlign')]]
            nxt[0].addprevious(b) if nxt else pr.append(b)
        for side in ('left', 'bottom', 'right'):        # порядок задан схемой
            if side in kw:
                e = OE('w:' + side)
                e.set(qn('w:val'), kw[side])
                if kw[side] != 'nil':
                    e.set(qn('w:sz'), '4')
                    e.set(qn('w:space'), '0')
                    e.set(qn('w:color'), '000000')
                b.append(e)

    @staticmethod
    def _rise(txt, w, size):
        """Высота (мм), в которую заголовок вдоль столбца шириной w помещается без переносов в словах."""
        k, ch = max(1, int((w - 2) / (size * .42))), size * .2
        words = txt.split()
        h = max(map(len, words))
        while True:
            n, cur = 1, 0
            for x in words:
                if cur and cur + 1 + len(x) > h:
                    n, cur = n + 1, 0
                cur += len(x) + (1 if cur else 0)
            if n <= k:
                return h * ch + 4
            h += 1

    def _op_table(self, o):
        NUM = r'[−–±+]?\d[\d\u00a0 ]*(,\d+)?'
        rows, h, n = o['rows'], o['head'], o['cols']
        ws = self._widths(o)
        start = h + (1 if o['nrow'] else 0)
        body = [r for r in rows[start:] if len(r) > 1]
        kinds = []
        for c in range(n):
            xs = [r[c].strip() for r in body if r[c] not in ('<', '^')] or ['']
            m = max(len(re.sub(r'[${}\\]', '', x)) for x in xs)
            if o['align']:
                kinds.append(o['align'][c])
            elif all(re.fullmatch(NUM, x) or x == '–' for x in xs):
                kinds.append('n')
            else:                        # графы по центру, слева только боковик с наименованиями (рисунки 2.2–2.4)
                kinds.append('l' if c == 0 and m > 5 else 'c')
        digits = [max([len(r[c].strip().split(',')[0]) for r in body] or [0]) if kinds[c] == 'n' else 0
                  for c in range(n)]
        decs = [max([len(r[c].strip().partition(',')[2]) for r in body] or [0]) if kinds[c] == 'n' else 0
                for c in range(n)]
        for c in range(n):
            if kinds[c] == 'n' and len({len(r[c].strip().partition(',')[2]) for r in body if r[c].strip() != '–'}) > 1:
                self.uneven.add(f'Таблица {o["n"]}: в графе {c + 1} разное число знаков после запятой (СТП 2.6.9)')
        if not self.top:
            self._gap()
        cuts = [start] + self.layout['split'].get(self.i, []) + [len(rows)]
        for part, (a, b) in enumerate(zip(cuts, cuts[1:])):
            p = self.d.add_paragraph(style='СТП Название таблицы')
            pre = f'Таблица {o["n"]} – '
            if part:
                self._tag(p.add_run(f'Продолжение таблицы {o["n"]}'), self.i, 'cap', part)
                p.paragraph_format.page_break_before = True
            else:
                p.paragraph_format.left_indent = Cm(hang(pre) + (TEXT_W - o['width']) / 20)
                p.paragraph_format.first_line_indent = Cm(-hang(pre))
                self._rich(p, pre + o['caption'].rstrip('.'), tag=(self.i, 'cap', part))
                self._pb(p)
            top = list(range(h + o['nrow'])) if not part else [h] if o['nrow'] else list(range(h))
            idx = top + list(range(a, b))
            last = part == len(cuts) - 2
            t = self._tbl(len(idx) + (1 if o['note'] and last else 0), ws, True, (70, 57, 20))
            grid, rise = [[c for c in r.cells] for r in t.rows], {}
            for ri, src in enumerate(idx):
                tr = t.rows[ri]._tr.get_or_add_trPr()
                tr.append(OE('w:cantSplit'))
                if ri < len(top):
                    tr.append(OE('w:tblHeader'))
                row = rows[src]
                if len(row) == 1:
                    row = row + ['<'] * (n - 1)
                for ci, txt in enumerate(row):
                    if txt in ('<', '^'):
                        continue
                    r2, c2 = ri, ci
                    while c2 + 1 < n and row[c2 + 1] == '<':
                        c2 += 1
                    while r2 + 1 < len(idx) and idx[r2 + 1] == idx[r2] + 1 and len(rows[idx[r2 + 1]]) > ci \
                            and rows[idx[r2 + 1]][ci] == '^':
                        r2 += 1
                    c = grid[ri][ci]
                    if (r2, c2) != (ri, ci):
                        c = c.merge(grid[r2][c2])
                        for x in c.paragraphs[1:]:
                            x._p.getparent().remove(x._p)
                    c.vertical_alignment = VA.CENTER
                    if ci + 1 in o['vertical'] and src < h and c2 == ci:
                        e = OE('w:textDirection')
                        e.set(qn('w:val'), 'btLr')
                        c._tc.tcPr.find(qn('w:vAlign')).addprevious(e)
                        rise[r2] = max(rise.get(r2, 0), self._rise(txt, ws[ci], o['size']) - 6 * (r2 - ri))
                    q = c.paragraphs[0]
                    q.style = self.d.styles['СТП Текст таблицы']
                    isnum = kinds[ci] == 'n' and ri >= len(top) and txt.strip() != '–'
                    s = txt.strip() or '–'
                    if isnum:           # разряды друг под другом: цифра = два неразрывных пробела (2.6.9)
                        ip, _, dp = s.partition(',')
                        # после последней цифры Word не сжимает неразрывные пробелы
                        s = '\u00a0' * 2 * (digits[ci] - len(ip)) + s + (
                            '\u00a0' * (2 * (decs[ci] - len(dp)) + (0 if dp else 1)) if decs[ci] > len(dp) else '')
                    self._rich(q, s, o['size'], (self.i, 'row', part, src if ri >= len(top) else -1))
                    if ri < len(top) or kinds[ci] in 'cn' or len(rows[src]) == 1:
                        q.alignment = A.CENTER
                    if ri < len(top):
                        q.paragraph_format.keep_with_next = True
            for ri, x in rise.items():
                t.rows[ri].height = Mm(x)
            for r in t.rows:
                for ci, tc in enumerate(r.cells):
                    if o['double'] and ci + 1 == o['double']:
                        self._edge(tc, right='double')
                    elif o['double'] and ci == o['double']:
                        self._edge(tc, left='double')
            if not last and not o['close']:
                for tc in t.rows[-1].cells:
                    self._edge(tc, bottom='nil')
            if o['note'] and last:
                c = grid[-1][0].merge(grid[-1][-1])
                for x in c.paragraphs[1:]:
                    x._p.getparent().remove(x._p)
                t.rows[-1]._tr.get_or_add_trPr().append(OE('w:cantSplit'))
                c.paragraphs[0].style = self.d.styles['СТП Текст таблицы']
                c.paragraphs[0].alignment = A.JUSTIFY       # с отступом и по ширине, как на рисунке 2.4
                c.paragraphs[0].paragraph_format.first_line_indent = Cm(0.75)
                self._rich(c.paragraphs[0], 'Примечание – ' + o['note'].rstrip('.'), o['size'],
                           (self.i, 'row', part, len(rows)))
        self.sp = False

    # --- источники и приложения ---
    def _op_refs(self, o):
        for k in self.cites + [x for x in o['tail'] if x not in self.cites]:
            x = self.src[k]
            p = self.d.add_paragraph()
            self._setnum(p, 92)
            self._tag(p.add_run(x.replace(' – ', '\u00a0– ')), self.i, 'p')
            p.alignment = A.LEFT if 'http' in x else A.JUSTIFY
        self.sp = False

    def _op_app(self, o):
        p = self.d.add_paragraph(style='СТП Заголовок без номера')
        self._brk(p)
        for j, x in enumerate((f'ПРИЛОЖЕНИЕ {o["n"]}', f'({o["kind"]})', self._text(o['title']))):
            r = p.add_run(x)
            self._tag(r, self.i, 'head')
            if j < 2:
                r.add_break()
        self.sp = False
        self._gap(True)

    # --- документы со штампом ---
    @staticmethod
    def _cell(t, r0, c0, r1, c1, txt, size=8, al=A.CENTER):
        c = t.cell(r0, c0)
        if (r0, c0) != (r1, c1):
            c = c.merge(t.cell(r1, c1))
        for p in c.paragraphs[1:]:
            p._p.getparent().remove(p._p)
        c.vertical_alignment = VA.CENTER
        for k, s in enumerate(str(txt).split('\n')):
            p = pf(c.paragraphs[0] if not k else c.add_paragraph(), al, 0, 0)
            p.paragraph_format.line_spacing = 1.0
            font(p.add_run(s), size, False, True, 'Arial')
        return c

    def stamp(self, form, code, name, sub='', sheet='', sheets='1'):
        """Основная надпись (рис. 3.1): 'а' 185×55 – чертежи; 'б' 185×40 – текстовые; 'в' 185×15 – следующие листы."""
        X = self._cell
        if form == 'в':
            ws, n = [7, 10, 23, 15, 10, 110, 10], 3
            t = self._tbl(n, ws, True, (15, 15, 0))
            self._exact(t, [5] * n)
            for r in (0, 1):
                for c in range(5):
                    X(t, r, c, r, c, '')
            for c, s in enumerate(('Изм.', 'Л.', '№ докум.', 'Подп.', 'Дата')):
                X(t, 2, c, 2, c, s, 6.5 if not c else 7.5)
            X(t, 0, 5, 2, 5, code, 14)
            X(t, 0, 6, 0, 6, 'Лист', 7)
            X(t, 1, 6, 2, 6, sheet, 9)
            return t
        f1 = form == 'а'
        ws = [7, 10, 23, 15, 10, 70] + ([5, 5, 5, 5, 12, 18] if f1 else [5, 5, 5, 15, 20])
        n, h, z = (11, 4, 11) if f1 else (8, 2, 10)
        t = self._tbl(n, ws, True, (15, 15, 0))
        self._exact(t, [5] * n)
        for r in range(h):
            for c in range(5):
                X(t, r, c, r, c, '')
        for c, s in enumerate(('Изм.', 'Л.', '№ докум.', 'Подп.', 'Дата')):
            X(t, h, c, h, c, s, 6.5 if not c else 7.5)
        who = ['Разраб.', 'Пров.', 'Т.контр.'] + (['Реценз.'] if f1 else []) + ['Н.контр.', 'Утв.']
        for k, s in enumerate(who):
            r = h + 1 + k
            X(t, r, 0, r, 1, s, 8, A.LEFT)
            X(t, r, 2, r, 2, '' if s == 'Реценз.' else self.signers.get(s, ''), 8, A.LEFT)
            X(t, r, 3, r, 3, '')
            X(t, r, 4, r, 4, '')
        X(t, 0, 5, 2, z, code, 16 if f1 else 14)
        dep = ', '.join(x for x in (self.department_short, self.group and f'гр. {self.group}') if x)
        lit = (('', 6), (self.literal, 7), ('', 8))
        if f1:
            X(t, 3, 5, 7, 5, f'{name}\n{sub}'.strip(), 12 if len(name + sub) < 50 else 10)
            X(t, 8, 5, 10, 5, '', 10)              # графа 3 – материал, только на чертежах деталей
            X(t, 3, 6, 3, 8, 'Лит.')
            X(t, 3, 9, 3, 10, 'Масса')
            X(t, 3, 11, 3, 11, 'Масштаб', 7)
            for s, c in lit:
                X(t, 4, c, 6, c, s, 10)
            X(t, 4, 9, 6, 10, '')
            X(t, 4, 11, 6, 11, '')
            X(t, 7, 6, 7, 9, f'Лист {sheet}')
            X(t, 7, 10, 7, 11, f'Листов {sheets}')
            X(t, 8, 6, 10, 11, dep, 11)
        else:
            X(t, 3, 5, 7, 5, f'{name}\n{sub}', 9.5 if len(name) < 60 else 8)
            X(t, 3, 6, 3, 8, 'Лит.')
            X(t, 3, 9, 3, 9, 'Лист')
            X(t, 3, 10, 3, 10, 'Листов')
            for s, c in lit + ((sheet, 9), (sheets, 10)):
                X(t, 4, c, 4, c, s, 9)
            X(t, 5, 6, 7, 10, dep, 11)
        return t

    @staticmethod
    def _exact(t, hs):
        for r, h in zip(t.rows, hs):
            r.height, r.height_rule = Mm(h), RH.EXACTLY

    def _op_framed(self, o):
        if not self.framed:
            s = self.d.add_section(WD_SECTION.NEW_PAGE)
            s.left_margin, s.right_margin, s.top_margin, s.bottom_margin = Mm(20), Mm(5), Mm(5), Mm(3)
            s.footer_distance = s.header_distance = Mm(0)
            s.footer.is_linked_to_previous = False
            for x in list(s.footer._element):
                s.footer._element.remove(x)
            s.footer.add_paragraph().paragraph_format.line_spacing = Pt(1)
            for x in s._sectPr.findall(qn('w:pgNumType')):
                s._sectPr.remove(x)
        E = ('', '', '')
        total = self.stats.get('pages', '')
        if o['pe']:
            rows, ws = o['rows'], (20, 110, 10, 45)
            heads, group = ('Поз.\nобознач.', 'Наименование', 'Кол.', 'Примечание'), lambda r: not r[0] and r[1]
        else:
            tx = o['texts'] if o['texts'] is not None else [(self.code, 'Пояснительная записка', f'{total} с.')]
            tx = [tuple(str(x).replace('{pages}', str(total)) for x in r) for r in tx]
            rows = [E, ('', 'Текстовые документы', ''), E] + tx
            if o['graphics']:
                rows += [E, ('', 'Графические документы', ''), E] + [tuple(r) for r in o['graphics']]
            ws, heads = (62, 88, 35), ('Обозначение', 'Наименование', 'Дополнительные сведения')
            group = lambda r: r[1] in ('Текстовые документы', 'Графические документы')
            out = []                 # длинное наименование занимает несколько строк
            for r in rows:
                ls = [''] if not r[1] else []
                for w in r[1].split():
                    if ls and len(ls[-1]) + len(w) < 38:
                        ls[-1] += ' ' + w
                    else:
                        ls.append(w)
                out += [(r[0] if not k else '', x, r[2] if not k else '') for k, x in enumerate(ls)]
            rows = out
        chunks, rest = [rows[:28]], rows[28:]
        while rest:
            chunks, rest = chunks + [rest[:31]], rest[31:]
        for k, ch in enumerate(chunks):
            if k or self.framed:
                self._thin(True)
            n = 31 if k else 28
            t = self._tbl(n + 1, ws)
            self._exact(t, [15] + [8] * n)
            for c, s in enumerate(heads):
                q = self._cell(t, 0, c, 0, c, s, 11 if ws[c] > 30 else 8)
                if not c:
                    self._tag(q.paragraphs[0].runs[0], self.i, 'head', k)
            for r in range(n):
                x = ch[r] if r < len(ch) else ('',) * len(ws)
                for c, s in enumerate(x):
                    mid = c == 2 or o['pe'] and c == 0
                    q = self._cell(t, r + 1, c, r + 1, c, s, 10.5 if c or o['pe'] else 9.5, A.CENTER if mid else A.LEFT)
                    if c == 1 and group(x) and s:
                        q.paragraphs[0].alignment = A.CENTER
                        q.paragraphs[0].runs[0].underline = not o['pe'] or None
            self._thin()
            if k:
                self.stamp('в', o['code'], '', sheet=str(k + 1))
            elif o['pe']:
                self.stamp('б', o['code'], o['name'], o['title'], '1' if len(chunks) > 1 else '', str(len(chunks)))
            else:
                self.stamp('б', o['code'], o['name'], o['title'], str(total), str(total))
            self._thin()
            self.framed = True

    # ---------- подбор переносов ----------
    def _scan(self, pdf):
        """Страницы пробного PDF: [(y сверху, y снизу, метка), …] и картинки."""
        import fitz
        res = []
        with fitz.open(pdf) as d:
            for p in d:
                it = []
                for b in p.get_text('dict')['blocks']:
                    for ln in b.get('lines', []):
                        for s in ln['spans']:
                            if 0 < s['color'] <= len(self.tags) and s['text'].strip():
                                it.append((s['bbox'][1], s['bbox'][3], self.tags[s['color'] - 1]))
                im = [(x['bbox'][1], x['bbox'][3]) for x in p.get_image_info()]
                res.append((sorted(it, key=lambda x: x[0]), sorted(im)))
        return res

    def _issue(self, pg):
        """Первое место, где вёрстка нарушает правила, и как его исправить."""
        TOP, BOT, order = 56.7, 785, self._order()
        body = next((i for i, (it, _) in enumerate(pg) if any(
            self.ops[x[2][0]]['k'] not in ('title', 'abstract') for x in it)), 0)
        for i, (it, im) in enumerate(pg):
            if i == 1 and it and it[0][2][1] == 'city':
                return 'fill', None, None
        rows = {}
        for i, (it, im) in enumerate(pg):
            for y0, y1, t in it:
                if t[1] == 'row':
                    rows.setdefault((t[0], t[2]), {}).setdefault(t[3], i)
        for i in range(body, len(pg)):
            it, im = pg[i]
            if not it or self.ops[it[0][2][0]]['k'] in ('framed', 'toc'):
                continue
            op = it[0][2][0]
            o, y = self.ops[op], min([it[0][0]] + [x[0] for x in im])
            if i > body:
                big = o['k'] == 'figure' or o['k'] == 'table' and not (it[0][2][1] == 'cap' and it[0][2][2])
                prev = [x for x in pg[i - 1][0]]
                if big and prev and it[0][2][1] == 'cap' and prev[-1][2][0] != op:
                    low = max([x[1] for x in prev] + [x[1] for x in pg[i - 1][1]])
                    if BOT - low > 60:
                        n = self._pullable(op)
                        if n:
                            return 'pull', op, n
                if o['k'] == 'figure' and im and im[0][0] > it[0][0] and it[0][2][1] == 'cap' \
                        and op not in self.layout['top']:
                    return 'top', op, None
                if y > TOP + 10 and op not in self.layout['top'] and o['k'] in (
                        'h1', 'h2', 'item', 'sub', 'p', 'list', 'note', 'table', 'figure', 'formula'):
                    return 'top', op, None
            last = it[-1][2]
            if last[1] == 'head' and self.ops[last[0]]['k'] in ('h1', 'h2') and last[0] not in self.layout['top'] \
                    and i + 1 < len(pg) and pg[i + 1][0] and not (im and im[-1][1] > it[-1][1]):
                return 'top', last[0], None
            if last[1] == 'cap' and self.ops[last[0]]['k'] == 'table' and not last[2] \
                    and last[0] not in self.layout['top']:
                return 'top', last[0], None
            for (t, part), rr in rows.items():
                if rr.get(min(k for k in rr if k >= 0) if any(k >= 0 for k in rr) else -1) != i:
                    continue
                o = self.ops[t]
                keys = sorted(k for k in rr if k >= 0)
                over = [k for k in keys if rr[k] > i]
                if not over:
                    continue
                start = o['head'] + (1 if o['nrow'] else 0)
                cut, a, R = over[0], keys[0], o['rows']
                small = 1 if len(R) - start <= 4 else 2
                end = len(R)
                if end - cut < small:
                    cut = end - small
                while cut > a and cut < end and (any(c == '^' for c in R[cut]) or len(R[cut - 1]) == 1):
                    cut -= 1
                if cut - a < small:
                    if part or t in self.layout['top']:
                        if over[0] - a < 1 or over[0] >= end:
                            continue
                        cut = over[0]
                    else:
                        return 'top', t, None
                if cut in self.layout['split'].get(t, []):
                    continue
                return 'split', t, cut
        return None

    def _pullable(self, op):
        """Сколько элементов за рисунком или таблицей можно поставить перед ними, чтобы не было пустоты."""
        n = self.layout['pull'].get(op, 0)
        k = op + n + 1
        if n >= 8 or k >= len(self.ops) or self.ops[k]['k'] not in ('p', 'note'):
            return 0
        t = self.ops[k].get('text', '')
        nxt = self.ops[k + 1]['k'] if k + 1 < len(self.ops) else ''
        if nxt == 'formula':
            return 0
        if isinstance(t, str) and t.rstrip().endswith(':'):
            return n + 2 if nxt == 'list' else 0
        return n + 1

    def _pages_from(self, pg):
        body = None
        self.pages = {}
        for i, (it, _) in enumerate(pg):
            for _, _, t in it:
                k = self.ops[t[0]]['k']
                if body is None and k not in ('title', 'abstract'):
                    body = i
                if t[1] == 'head':
                    self.pages.setdefault(t[0], i + 1 + self.offset)
        self.pages['_body'] = (body or 0) + 1 + self.offset
        self.stats['pages'] = len(pg) + self.offset

    def save(self, out, pdf=None, log=True):
        """Собрать документ: подобрать переносы таблиц и страницы содержания, сохранить docx (и PDF)."""
        out = os.path.abspath(out)
        say = print if log else (lambda *a: None)
        self.notes, self.stats, self.pages = [], {}, {}
        self.layout = {'split': {}, 'top': [], 'pull': {}, 'fill': 0}
        eng = render.find()
        if not eng:
            self.notes.append('Нет LibreOffice или Word: страницы в содержании не проставлены, таблицы не разбиты. '
                              'Откройте файл в Word, нажмите Ctrl+A и F9, проверьте переносы таблиц.')
            self.build(out)
        else:
            with tempfile.TemporaryDirectory() as t:
                a, b = os.path.join(t, 'a.docx'), os.path.join(t, 'a.pdf')

                def shot():
                    self.build(a, probe=True)
                    render.to_pdf(a, b)
                    return self._scan(b)
                for step in range(120):
                    pg = shot()
                    x = self._issue(pg)
                    if not x:
                        break
                    what, op, v = x
                    if what == 'fill':
                        self.layout['fill'] += 1
                    elif what == 'top':
                        self.layout['top'].append(op)
                    elif what == 'pull':
                        self.layout['pull'][op] = v
                        if op in self.layout['top']:
                            self.layout['top'].remove(op)
                        self.layout['split'].pop(op, None)
                    else:
                        self.layout['split'].setdefault(op, []).append(v)
                        self.layout['split'][op].sort()
                else:
                    self.notes.append('Переносы подобраны не до конца: проверьте документ глазами.')
                self._pages_from(pg)
                for _ in range(2):              # номера страниц могли сдвинуть строки содержания
                    old = dict(self.pages)
                    self._pages_from(shot())
                    if old == self.pages:
                        break
            self.build(out)
            say(f'Вёрстка: {eng[0]}, страниц {self.stats["pages"]}, проб {step + 1}')
            if pdf:
                render.to_pdf(out, pdf)
        self._advice()
        for x in self.notes:
            say('!', x)
        say('Готово:', out)
        return self

    def _advice(self):
        N = self.notes
        N += sorted(self.uneven)
        names = {'t': 'таблицу', 'f': 'рисунок', 'a': 'приложение'}
        for k, v in self.num.items():
            if k[0] in names and k not in self.used:
                N.append(f'В тексте нет ссылки на {names[k[0]]} {v} ({k}): добавьте {{{k}}}')
        for k in self.src:
            if k not in self.cites and not any(k in o['tail'] for o in self.ops if o['k'] == 'refs'):
                N.append(f'Источник {k} описан, но ссылки на него нет: в список он не попал')
        if self.cites and not any(o['k'] == 'refs' for o in self.ops):
            N.append('Есть ссылки на источники, но нет списка: вызовите sources()')
        need = dict(topic='тема', student='студент', faculty='факультет', department='кафедра',
                    supervisor='руководитель', year='год')
        if any(o['k'] == 'title' for o in self.ops):
            empty = [v for k, v in need.items() if not getattr(self, k)]
            if self.kcode and '_' in self.code:
                empty.append('шифр (код специальности и номер темы)')
            if empty:
                N.append('Заполнить от руки или спросить: ' + ', '.join(empty))
        for o in self.ops:
            if o['k'] == 'abstract':
                n = sum(len(x) for x in o['text'])
                if not 850 <= n <= 1200:
                    N.append(f'Реферат: {n} знаков, рекомендовано 850–1200 (СТП 1.2.8)')


if __name__ == '__main__':
    sys.exit(__doc__)
