"""Рамка и основная надпись для графического материала: файл draw.io нужного формата и штампы для плакатов.

python frame.py лист.drawio --format А1 --code "ГУИР.000000.001 СА" --name "Алгоритм авторизации" --sub "Схема алгоритма"
                --dep "ИСиТ, гр. 000000" --sign "Разраб.=Иванов" --sign "Пров.=Петров" --sign "Утв.=Сидоров"
python frame.py штампы.docx --poster "ГУИР.000000.002 ПЛ|Результаты моделирования|Плакат" ...

Чертёж: рамка 20 мм слева и 5 мм с остальных сторон, штамп формы «а» 185×55 в правом нижнем углу (СТП 3.1.3, 3.1.4).
Плакат: рамки нет, штамп стоит на обороте, поэтому печатается отдельно на А4 и наклеивается (СТП 3.1.4.1).
"""
import argparse
from xml.sax.saxutils import quoteattr

K = 100 / 25.4                                   # draw.io: 100 точек на дюйм
FORMATS = {'А1': (841, 594), 'А2': (594, 420), 'А3': (420, 297), 'А4': (210, 297)}
LAT = str.maketrans('Aa', 'АА')


class Sheet:
    def __init__(self, w, h):
        self.w, self.h, self.c = w, h, []

    def _cell(self, style, geo, value=''):
        self.c.append(f'<mxCell id="f{len(self.c) + 2}" value={quoteattr(value)} style="{style}" {geo}</mxCell>')

    def rect(self, x, y, w, h, t='', size=3.5, b=.5, al='center'):
        """Прямоугольник в миллиметрах, size – высота шрифта, мм; b – толщина линии, мм."""
        self._cell(f'rounded=0;whiteSpace=wrap;html=1;fillColor=none;strokeColor=#000000;strokeWidth={b * K:.2f};'
                   f'fontFamily=Arial;fontStyle=2;fontSize={size * K * 1.35:.1f};fontColor=#000000;align={al};'
                   'verticalAlign=middle;spacing=1;locked=1;',
                   f'vertex="1" parent="1"><mxGeometry x="{x * K:.2f}" y="{y * K:.2f}" width="{w * K:.2f}" '
                   f'height="{h * K:.2f}" as="geometry"/>', t.replace('\n', '<br>'))

    def xml(self, name):
        return ('<mxfile host="app.diagrams.net"><diagram name=' + quoteattr(name) +
                f'><mxGraphModel grid="1" gridSize="10" page="1" pageScale="1" pageWidth="{round(self.w * K)}" '
                f'pageHeight="{round(self.h * K)}" math="0" shadow="0"><root><mxCell id="0"/><mxCell id="1" parent="0"/>'
                + ''.join(self.c) + '</root></mxGraphModel></diagram></mxfile>')


def stamp(s, x, y, code, name, sub, dep, signs, literal='Т', sheet='', sheets='1', scale='', mass='', material=''):
    """Форма «а»: графы по рисунку 3.1 СТП."""
    thin, th = .35, .7
    cols, names = (7, 10, 23, 15, 10), ('Изм.', 'Л.', '№ докум.', 'Подп.', 'Дата')
    for r in range(5):
        cx = x
        for w, n in zip(cols, names):
            s.rect(cx, y + r * 5, w, 5, n if r == 4 else '', 2.2, thin)
            cx += w
    for i, role in enumerate(('Разраб.', 'Пров.', 'Т.контр.', 'Реценз.', 'Н.контр.', 'Утв.')):
        yy = y + 25 + i * 5
        s.rect(x, yy, 17, 5, role, 2.5, thin, 'left')
        # фамилию рецензента вписывают ручкой
        s.rect(x + 17, yy, 23, 5, '' if role == 'Реценз.' else signs.get(role, ''), 2.5, thin, 'left')
        s.rect(x + 40, yy, 15, 5, '', 2.5, thin)
        s.rect(x + 55, yy, 10, 5, '', 2.5, thin)
    s.rect(x + 65, y, 120, 15, code, 7, th)
    s.rect(x + 65, y + 15, 70, 25, f'{name}\n{sub}'.strip(), 4 if len(name + sub) < 50 else 3.2, th)
    s.rect(x + 65, y + 40, 70, 15, material, 3.5, th)      # графа 3: материал детали
    s.rect(x + 135, y + 15, 15, 5, 'Лит.', 2.5, thin)
    s.rect(x + 150, y + 15, 17, 5, 'Масса', 2.5, thin)
    s.rect(x + 167, y + 15, 18, 5, 'Масштаб', 2.5, thin)
    for i, t in enumerate(('', literal, '')):
        s.rect(x + 135 + i * 5, y + 20, 5, 15, t, 3.5, thin)
    s.rect(x + 150, y + 20, 17, 15, mass, 3.5, thin)
    s.rect(x + 167, y + 20, 18, 15, scale, 3.5, thin)
    s.rect(x + 135, y + 35, 20, 5, f'Лист {sheet}'.strip(), 2.5, thin)
    s.rect(x + 155, y + 35, 30, 5, f'Листов {sheets}', 2.5, thin)
    s.rect(x + 135, y + 40, 50, 15, dep, 4 if len(dep) < 20 else 3, th)
    s.rect(x, y, 185, 55, '', b=th)


def drawing(path, fmt='А1', portrait=False, **kw):
    w, h = FORMATS[fmt.translate(LAT)]
    if portrait and w > h:
        w, h = h, w
    s = Sheet(w, h)
    s.rect(0, 0, w, h, b=.1)
    s.rect(20, 5, w - 25, h - 10, b=.7)
    stamp(s, w - 190, h - 60, **kw)
    with open(path, 'w', encoding='utf8') as f:
        f.write(s.xml(kw['name'].replace('\n', ' ')))


def posters(path, items, signs, dep, literal='Т'):
    from docx import Document
    from docx.shared import Mm

    import oxml
    from stp import Work
    d, _, g = dep.partition(', гр. ')
    w = Work(signers=signs, department_short=d, group=g, literal=literal, code='')
    w.d, w.probe, w.tags = Document(), False, []
    w._styles()
    s = w.d.sections[0]
    s.page_width, s.page_height = Mm(210), Mm(297)
    s.left_margin = s.right_margin = Mm(12)
    s.top_margin = s.bottom_margin = Mm(15)
    for it in items:
        code, name, sub = (it.split('|') + ['', ''])[:3]
        w.stamp('а', code, name, sub)
        w._blank(2)
    oxml.fix_order(w.d.element)
    oxml.fix_order(w.d.styles.element)
    w.d.save(path)


def main():
    a = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    a.add_argument('out')
    a.add_argument('--format', default='А1')
    a.add_argument('--portrait', action='store_true')
    for k in ('code', 'name', 'sub', 'dep', 'sheet', 'scale', 'mass', 'material'):
        a.add_argument('--' + k, default='')
    a.add_argument('--sheets', default='1')
    a.add_argument('--literal', default='Т')
    a.add_argument('--sign', action='append', default=[], help='Роль=Фамилия')
    a.add_argument('--poster', action='append', default=[], help='обозначение|наименование|вид документа')
    x = a.parse_args()
    signs = dict(s.split('=', 1) for s in x.sign)
    if x.poster:
        posters(x.out, x.poster, signs, x.dep, x.literal)
    else:
        drawing(x.out, x.format, x.portrait, code=x.code, name=x.name.replace('\\n', '\n'), sub=x.sub, dep=x.dep,
                signs=signs, literal=x.literal, sheet=x.sheet, sheets=x.sheets, scale=x.scale, mass=x.mass, material=x.material)
    print('Готово:', x.out)


if __name__ == '__main__':
    main()
