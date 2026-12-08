"""Формулы: небольшое подмножество LaTeX -> OMML (редактор формул Word) и -> обычные прогоны текста.

Начертание по СТП 2.4.2: латиница курсивом, русские и греческие буквы, цифры и функции прямым.
"""
import re
from xml.sax.saxutils import escape

M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

SYM = dict(
    alpha='α', beta='β', gamma='γ', delta='δ', epsilon='ε', varepsilon='ε', zeta='ζ', eta='η',
    theta='θ', iota='ι', kappa='κ', lambda_='λ', mu='μ', nu='ν', xi='ξ', pi='π', rho='ρ',
    sigma='σ', tau='τ', phi='φ', varphi='φ', chi='χ', psi='ψ', omega='ω',
    Gamma='Γ', Delta='Δ', Theta='Θ', Lambda='Λ', Xi='Ξ', Pi='Π', Sigma='Σ', Phi='Φ', Psi='Ψ', Omega='Ω',
    cdot='·', times='×', div='÷', pm='±', le='≤', leq='≤', ge='≥', geq='≥', ne='≠', neq='≠',
    approx='≈', equiv='≡', sim='~', infty='∞', partial='∂', nabla='∇', to='→', rightarrow='→',
    in_='∈', notin='∉', subset='⊂', cup='∪', cap='∩', forall='∀', exists='∃', ldots='…', dots='…',
    degree='°', circ='°', quad='  ', prime='′')
SYM['lambda'] = SYM.pop('lambda_')
SYM['in'] = SYM.pop('in_')
FUNC = {'sin', 'cos', 'tg', 'ctg', 'tan', 'arcsin', 'arccos', 'arctg', 'lg', 'ln', 'log', 'exp',
        'max', 'min', 'lim', 'sign', 'mod'}
NARY = {'sum': '∑', 'prod': '∏', 'int': '∫', 'oint': '∮'}


def tokens(s):
    return re.findall(r'\\[A-Za-z]+|\\.|[{}_^]|\s+|.', s)


class _P:
    """Разбор в дерево: ('r', текст, прямой?) и составные узлы."""

    def __init__(self, s):
        self.t, self.i = tokens(s), 0

    def peek(self):
        return self.t[self.i] if self.i < len(self.t) else None

    def next(self):
        self.i += 1
        return self.t[self.i - 1]

    def space(self):
        while self.peek() and self.peek().isspace():
            self.i += 1

    def seq(self, stop=()):
        out = []
        while self.peek() is not None and self.peek() not in stop:
            a = self.atom()
            if a:
                out.append(a)
        return out

    def group(self):
        self.space()
        if self.peek() == '{':
            self.next()
            x = self.seq(('}',))
            if self.peek() is None:
                raise ValueError('В формуле не закрыта скобка {')
            self.next()
            return x
        a = self.base()
        return [a] if a else []

    def raw(self):
        self.space()
        if self.next() != '{':
            raise ValueError('После \\text нужна скобка {')
        s = ''
        while self.peek() not in ('}', None):
            s += self.next()
        self.next()
        return s

    def scripts(self):
        sub = sup = None
        while True:
            self.space()
            if self.peek() == '_':
                self.next()
                sub = self.group()
            elif self.peek() == '^':
                self.next()
                sup = self.group()
            else:
                return sub, sup

    def atom(self):
        a = self.base()
        if a is None:
            return None
        sub, sup = self.scripts()
        if a[0] == 'nary':
            self.space()
            body = self.atom() if self.peek() not in (None, '}', '\\right') else None
            return ('nary', a[1], sub or [], sup or [], [body] if body else [])
        if sub is None and sup is None:
            return a
        return ('scr', [a], sub, sup)

    def base(self):
        t = self.next()
        if t.isspace():
            return None
        if t == '{':
            x = self.seq(('}',))
            self.next()
            return ('grp', x)
        if t in ('}', '_', '^'):
            raise ValueError(f'Лишний знак «{t}» в формуле')
        if t[0] != '\\':
            if t in ',;' and (self.peek() or '').isspace():
                t += ' '
            t = {'-': '−', '*': '·'}.get(t, t)
            return ('r', t, not re.match('[A-Za-z]', t))
        c = t[1:]
        if c == 'frac':
            return ('frac', self.group(), self.group())
        if c == 'sqrt':
            self.space()
            deg = []
            if self.peek() == '[':
                self.next()
                deg = self.seq((']',))
                self.next()
            return ('sqrt', deg, self.group())
        if c in ('text', 'mathrm'):
            return ('r', self.raw(), True)
        if c in ('overline', 'bar'):
            return ('bar', self.group())
        if c in NARY:
            return ('nary', NARY[c])
        if c in FUNC:
            return ('r', c + ' ', True)
        if c == 'left':
            beg = self.next()
            x = self.seq(('\\right',))
            if self.peek() is None:
                raise ValueError('\\left без \\right')
            self.next()
            return ('d', beg.strip('\\.'), self.next().strip('\\.'), x)
        if c == 'cases':
            parts = re.split(r'\s*;;\s*', self._braced())
            return ('cases', [_P(p).seq() for p in parts])
        if c in SYM:
            return ('r', SYM[c], True)
        if c in (',', ';', ' '):
            return ('r', ' ', True)
        if len(c) == 1 and not c.isalpha():
            return ('r', c, True)
        raise ValueError(f'Неизвестная команда \\{c} в формуле')

    def _braced(self):
        self.space()
        self.next()
        n, s = 1, ''
        while n and self.peek() is not None:
            t = self.next()
            n += (t == '{') - (t == '}')
            if n:
                s += t
        return s


def _run(t, plain):
    sty = '<m:rPr><m:sty m:val="p"/></m:rPr>' if plain else ''
    return (f'<m:r>{sty}<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>'
            f'<w:sz w:val="28"/></w:rPr><m:t xml:space="preserve">{escape(t)}</m:t></m:r>')


def _x(nodes):
    out, buf = '', None
    for n in nodes or []:
        if n[0] == 'r':
            if buf and buf[1] == n[2]:
                buf[0] += n[1]
                continue
            out += _run(*buf) if buf else ''
            buf = [n[1], n[2]]
            continue
        out += _run(*buf) if buf else ''
        buf = None
        out += _node(n)
    return out + (_run(*buf) if buf else '')


def _node(n):
    k = n[0]
    if k == 'grp':
        return _x(n[1])
    if k == 'frac':
        return f'<m:f><m:num>{_x(n[1])}</m:num><m:den>{_x(n[2])}</m:den></m:f>'
    if k == 'sqrt':
        hide = '' if n[1] else '<m:radPr><m:degHide m:val="1"/></m:radPr>'
        return f'<m:rad>{hide}<m:deg>{_x(n[1])}</m:deg><m:e>{_x(n[2])}</m:e></m:rad>'
    if k == 'bar':
        return f'<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>{_x(n[1])}</m:e></m:bar>'
    if k == 'd':
        return (f'<m:d><m:dPr><m:begChr m:val="{escape(n[1])}"/><m:endChr m:val="{escape(n[2])}"/></m:dPr>'
                f'<m:e>{_x(n[3])}</m:e></m:d>')
    if k == 'cases':
        rows = ''.join(f'<m:e>{_x(r)}</m:e>' for r in n[1])
        return ('<m:d><m:dPr><m:begChr m:val="{"/><m:endChr m:val=""/></m:dPr><m:e><m:eqArr>'
                + rows + '</m:eqArr></m:e></m:d>')
    if k == 'nary':
        loc = 'subSup' if n[1] in '∫∮' else 'undOvr'
        hide = ('' if n[2] else '<m:subHide m:val="1"/>') + ('' if n[3] else '<m:supHide m:val="1"/>')
        return (f'<m:nary><m:naryPr><m:chr m:val="{n[1]}"/><m:limLoc m:val="{loc}"/>{hide}</m:naryPr>'
                f'<m:sub>{_x(n[2])}</m:sub><m:sup>{_x(n[3])}</m:sup><m:e>{_x(n[4])}</m:e></m:nary>')
    if k == 'scr':
        e, sub, sup = _x(n[1]), n[2], n[3]
        if sub is not None and sup is not None:
            return f'<m:sSubSup><m:e>{e}</m:e><m:sub>{_x(sub)}</m:sub><m:sup>{_x(sup)}</m:sup></m:sSubSup>'
        if sub is not None:
            return f'<m:sSub><m:e>{e}</m:e><m:sub>{_x(sub)}</m:sub></m:sSub>'
        return f'<m:sSup><m:e>{e}</m:e><m:sup>{_x(sup)}</m:sup></m:sSup>'
    raise ValueError(k)


def omml(s):
    """Формула в отдельной строке -> XML-строка <m:oMath>."""
    return f'<m:oMath xmlns:m="{M_NS}" xmlns:w="{W_NS}">{_x(_P(s).seq())}</m:oMath>'


def inline(s):
    """Символ в тексте -> [(текст, курсив, None|'sub'|'sup'), ...]. Дроби здесь не поддерживаются."""
    out = []

    def walk(nodes, pos):
        for n in nodes or []:
            if n[0] == 'r':
                # знаки отношений и сложения в строке отделяются неразрывными пробелами
                t = f' {n[1]} ' if n[1] in tuple('=<>≤≥≈≠+') + ('−',) and out and not pos else n[1]
                out.append((t, not n[2], pos))
            elif n[0] == 'grp':
                walk(n[1], pos)
            elif n[0] == 'scr':
                walk(n[1], pos)
                walk(n[2], 'sub')
                walk(n[3], 'sup')
            elif n[0] == 'd':
                out.append((n[1], False, pos))
                walk(n[3], pos)
                out.append((n[2], False, pos))
            else:
                raise ValueError(f'«{s}»: такую формулу вынесите в отдельную строку через formula()')
    walk(_P(s).seq(), None)
    return out
