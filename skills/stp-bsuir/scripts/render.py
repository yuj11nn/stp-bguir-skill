"""docx -> pdf тем, что есть на компьютере: Word (через docx2pdf), LibreOffice или wordcraft-cli."""
import os
import shutil
import subprocess
import sys
import tempfile

SOFFICE = ('soffice', 'libreoffice', '/Applications/LibreOffice.app/Contents/MacOS/soffice',
           r'C:\Program Files\LibreOffice\program\soffice.exe',
           r'C:\Program Files (x86)\LibreOffice\program\soffice.exe')


def find():
    """Вернуть (вид, путь) или None. STP_RENDER=word|soffice|wordcraft|none выбирает вручную."""
    want = os.environ.get('STP_RENDER', '')
    if want == 'none':
        return None
    got = {}
    if sys.platform == 'win32' or want == 'word':
        try:
            import docx2pdf  # noqa: F401
            got['word'] = 'docx2pdf'
        except ImportError:
            pass
    for c in SOFFICE:
        p = shutil.which(c) or (c if os.path.isfile(c) else None)
        if p:
            got['soffice'] = p
            break
    p = shutil.which('wordcraft-cli') or os.path.expanduser('~/.local/bin/wordcraft-cli')
    if os.path.isfile(p):
        got['wordcraft'] = p
    if want:
        return (want, got[want]) if want in got else None
    for k in ('word', 'soffice', 'wordcraft'):
        if k in got:
            return k, got[k]
    return None


def to_pdf(docx, pdf):
    r = find()
    if not r:
        raise RuntimeError('Нечем превратить docx в PDF: поставьте LibreOffice (или docx2pdf при наличии Word)')
    kind, path = r
    docx, pdf = os.path.abspath(docx), os.path.abspath(pdf)
    if kind == 'word':
        import docx2pdf
        docx2pdf.convert(docx, pdf)
    elif kind == 'soffice':
        with tempfile.TemporaryDirectory() as t:
            subprocess.run([path, '--headless', f'-env:UserInstallation=file://{t}/profile'.replace('\\', '/'),
                            '--convert-to', 'pdf', '--outdir', t, docx],
                           check=True, capture_output=True, timeout=240)
            name = os.path.splitext(os.path.basename(docx))[0] + '.pdf'
            shutil.move(os.path.join(t, name), pdf)
    else:
        subprocess.run([path, 'convert', docx, pdf], check=True, capture_output=True, timeout=240)
    return kind


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print('python render.py файл.docx [файл.pdf]   |  найдено:', find())
    else:
        out = sys.argv[2] if len(sys.argv) > 2 else os.path.splitext(sys.argv[1])[0] + '.pdf'
        print(to_pdf(sys.argv[1], out), '->', out)
