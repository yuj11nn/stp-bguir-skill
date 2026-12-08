"""Контактный лист: страницы docx/pdf одной картинкой, чтобы посмотреть на вёрстку глазами.

python preview.py работа.docx лист.png [--pages 1-8,12] [--dpi 70] [--cols 4]
"""
import argparse
import os
import tempfile

import fitz
from PIL import Image

import render


def sheet(src, out, pages=None, dpi=70, cols=4):
    with tempfile.TemporaryDirectory() as t:
        if src.lower().endswith('.docx'):
            pdf = os.path.join(t, 'a.pdf')
            render.to_pdf(src, pdf)
            src = pdf
        d = fitz.open(src)
        nums = range(1, len(d) + 1)
        if pages:
            nums = []
            for x in pages.split(','):
                a, _, b = x.partition('-')
                nums += range(int(a), int(b or a) + 1)
        ims = []
        for n in nums:
            if n <= len(d):
                m = d[n - 1].get_pixmap(dpi=dpi)
                ims.append(Image.frombytes('RGB', (m.width, m.height), m.samples))
        d.close()
    w, h = max(i.width for i in ims) + 6, max(i.height for i in ims) + 6
    res = Image.new('RGB', (w * min(cols, len(ims)), h * -(-len(ims) // cols)), '#888')
    for k, i in enumerate(ims):
        res.paste(i, (k % cols * w + 3, k // cols * h + 3))
    res.save(out)
    return len(ims)


if __name__ == '__main__':
    a = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    a.add_argument('src')
    a.add_argument('out')
    a.add_argument('--pages')
    a.add_argument('--dpi', type=int, default=70)
    a.add_argument('--cols', type=int, default=4)
    x = a.parse_args()
    print('страниц на листе:', sheet(x.src, x.out, x.pages, x.dpi, x.cols))
