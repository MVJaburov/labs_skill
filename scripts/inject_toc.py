#!/usr/bin/env python3
"""Подставляет в документ содержание (поле TOC с готовыми номерами страниц).

Запуск:  python3 inject_toc.py raw.docx toc.json итог.docx

raw.docx  — документ, где на месте содержания стоит абзац с текстом @@TOC@@;
toc.json  — список заголовков [{"level": 1|2, "text": "..."}] в порядке следования
            (docx_kit/helpers.js сохраняет его сам: S.toc);
итог.docx — документ с полем TOC. Номера страниц берутся из PDF, который делает LibreOffice;
            подстановка повторяется, пока номера не перестанут меняться.
В Word номера могут отличаться на страницу: после открытия обновите поле (ПКМ → «Обновить поле»).
Также убирает из XML неподдерживаемый элемент w:highlightCs, который создаёт docx-js.
"""
import json, os, re, shutil, subprocess, sys, tempfile, zipfile
from pathlib import Path
from xml.sax.saxutils import escape


def soffice_cmd():
    for c in ('soffice', 'libreoffice'):
        if shutil.which(c):
            return [c]
    h = '/mnt/skills/public/docx/scripts/office/soffice.py'
    if os.path.exists(h):
        return [sys.executable, h]
    sys.exit('Нужен LibreOffice (soffice).')


def to_pdf(docx, outdir):
    pdf = Path(outdir) / (Path(docx).stem + '.pdf')
    pdf.unlink(missing_ok=True)
    profile = (Path(outdir) / 'lo-profile').resolve().as_uri()
    subprocess.run(soffice_cmd() + [f'-env:UserInstallation={profile}', '--headless',
                   '--convert-to', 'pdf', '--outdir', outdir, os.path.abspath(docx)], check=True)
    if not pdf.is_file():
        sys.exit(f'LibreOffice did not create {pdf}')
    return str(pdf)


def page_texts(pdf):
    n = int(re.search(r'Pages:\s+(\d+)', subprocess.check_output(['pdfinfo', pdf]).decode('ascii', errors='replace')).group(1))
    return [re.sub(r'\s+', ' ', subprocess.check_output(['pdftotext', '-enc', 'UTF-8', '-f', str(i), '-l', str(i), pdf, '-']).decode())
            for i in range(1, n + 1)]


def locate(pages, toc):
    toc_page = next(i for i, t in enumerate(pages) if 'СОДЕРЖАНИЕ' in t and i > 0)
    cur, out = toc_page + 1, []
    for e in toc:
        key = (e['text'][:12] + ' (обязательное)') if e['text'].startswith('ПРИЛОЖЕНИЕ') else re.sub(r'\s+', ' ', e['text'])
        p = next((i for i in range(cur, len(pages)) if key in pages[i]), None)
        if p is None:
            sys.exit(f'Заголовок не найден в PDF: {key}')
        out.append((e['level'], e['text'], p + 1))
        cur = p
    return out


def toc_xml(entries):
    parts = []
    for k, (lvl, text, page) in enumerate(entries):
        s = f'<w:p><w:pPr><w:pStyle w:val="TOC{lvl}"/></w:pPr>'
        if k == 0:
            s += ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-2" \\h \\z \\u </w:instrText></w:r>'
                  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>')
        s += f'<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>{page}</w:t></w:r>'
        if k == len(entries) - 1:
            s += '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        parts.append(s + '</w:p>')
    return ''.join(parts)


def inject(raw, entries, out):
    tmp = tempfile.mkdtemp()
    with zipfile.ZipFile(raw) as z:
        z.extractall(tmp)
    path = os.path.join(tmp, 'word', 'document.xml')
    d = open(path, encoding='utf8').read()
    pat = re.compile(r'<w:p(?: [^>]*)?>(?:(?!<w:p[ >]).)*?@@TOC@@.*?</w:p>', re.S)
    if not pat.search(d):
        sys.exit('В документе нет абзаца @@TOC@@.')
    d = pat.sub(lambda m: toc_xml(entries), d, count=1)
    d = re.sub(r'<w:highlightCs[^>]*/>', '', d)
    open(path, 'w', encoding='utf8').write(d)
    if os.path.exists(out):
        os.remove(out)
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
        for r, _, files in os.walk(tmp):
            for f in files:
                full = os.path.join(r, f)
                z.write(full, os.path.relpath(full, tmp))
    shutil.rmtree(tmp)


def main():
    raw, toc_json, out = sys.argv[1:4]
    toc = json.load(open(toc_json, encoding='utf8'))
    work = tempfile.mkdtemp()
    entries = locate(page_texts(to_pdf(raw, work)), toc)
    for attempt in range(4):
        cand = os.path.join(work, 'candidate.docx')
        inject(raw, entries, cand)
        new = locate(page_texts(to_pdf(cand, work)), toc)
        if new == entries:
            break
        entries = new
    inject(raw, entries, out)
    print(f'Содержание подставлено: {len(entries)} строк, итераций {attempt + 1}. Файл: {out}')


if __name__ == '__main__':
    main()
