#!/usr/bin/env python3
"""Проверка готового отчёта .docx до выдачи пользователю.

Запуск:  python3 scripts/lint_report.py отчёт.docx [--check-layout]

Что проверяет (всё, что можно проверить механически):
  1. ссылки на источники [n] идут в порядке первого появления; нет ссылок на несуществующие
     источники и неиспользованных источников;
  2. рисунки и таблицы: нумерация подряд, на каждый есть ссылка в тексте, ссылка стоит не позже объекта;
  3. приложения: на каждое есть ссылка в основной части;
  4. оставшиеся заготовки: рамки «МЕСТО ДЛЯ СКРИНШОТА», подсвеченные поля, [поля на кириллице];
  5. речь от первого лица в основной части (в образцах кафедры текст безличный);
  6. даты обращения к источникам (не позже сегодняшней);
  7. с --check-layout: сверяет номера страниц в содержании с фактическими (через LibreOffice)
     и ищет подписи рисунков/таблиц, оказавшиеся первой строкой страницы.

Код возврата 1, если найдена хотя бы одна ОШИБКА. «ПРОВЕРИТЬ» требует решения человека.
"""
import argparse, datetime, os, re, shutil, subprocess, sys, tempfile
from pathlib import Path
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph

SRC_HEAD = "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"
problems = {"ОШИБКА": [], "ПРОВЕРИТЬ": [], "ИНФО": []}


def add(level, msg):
    problems[level].append(msg)


def iter_paragraphs(doc):
    """Абзацы в порядке следования, включая ячейки таблиц (без повторов объединённых ячеек)."""
    body = doc.element.body
    for child in body.iterchildren():
        tag = child.tag.split('}')[1]
        if tag == 'p':
            yield Paragraph(child, doc), False
        elif tag == 'tbl':
            seen = set()
            for row in Table(child, doc).rows:
                for cell in row.cells:
                    if id(cell._tc) in seen:
                        continue
                    seen.add(id(cell._tc))
                    for p in cell.paragraphs:
                        yield p, True


def expand(group):
    """'1, 3–5' -> [1, 3, 4, 5]"""
    nums = []
    for part in re.split(r'\s*,\s*|\s+и\s+', group.strip()):
        m = re.fullmatch(r'(\d+)\s*[–-]\s*(\d+)', part)
        if m:
            nums += list(range(int(m.group(1)), int(m.group(2)) + 1))
        elif part.isdigit():
            nums.append(int(part))
    return nums


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--check-layout', action='store_true', help='сверить содержание и подписи по PDF (нужен LibreOffice)')
    args = ap.parse_args()

    doc = Document(args.docx)
    items = []  # (index, text, style, in_table, paragraph)
    for i, (p, in_table) in enumerate(iter_paragraphs(doc)):
        items.append((i, p.text.strip(), (p.style.name if p.style is not None else ''), in_table, p))

    def is_code(style):
        return style.lower() in ('code', 'listing')

    # --- границы разделов ---
    start_body = next((i for i, t, s, tb, p in items if t.upper() in ('ВВЕДЕНИЕ', 'РЕФЕРАТ') and not s.lower().startswith('toc')), 0)
    src_idx = next((i for i, t, s, tb, p in items if t == SRC_HEAD and not s.lower().startswith('toc')), None)
    app_idx = [i for i, t, s, tb, p in items if re.match(r'ПРИЛОЖЕНИЕ\s+[А-Я]\b', t) and not s.lower().startswith('toc')]
    end_main = src_idx if src_idx is not None else (app_idx[0] if app_idx else len(items))
    main_items = [it for it in items if start_body <= it[0] < end_main and not is_code(it[2])]

    # --- 1. источники ---
    if src_idx is None:
        add("ОШИБКА", "Не найден заголовок «СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ».")
        n_sources = 0
        sources = []
    else:
        stop = app_idx[0] if app_idx else len(items)
        sources = [it for it in items if src_idx < it[0] < stop and it[1]]
        n_sources = len(sources)
    cited, first_seen = [], []
    for i, t, s, tb, p in main_items:
        for m in re.finditer(r'(?<![\w>\]$])\[(\d+(?:\s*[,–-]\s*\d+)*)\]', t):
            for n in expand(m.group(1)):
                cited.append(n)
                if n not in first_seen:
                    first_seen.append(n)
    if first_seen and first_seen != sorted(first_seen):
        add("ОШИБКА", f"Источники нумеруются не в порядке первого упоминания. Порядок первых ссылок: {first_seen}. "
                      "Переставьте записи списка и обновите ссылки (ГОСТ 7.32–2017, п. 6.16).")
    for n in sorted(set(cited)):
        if n > n_sources:
            add("ОШИБКА", f"Ссылка [{n}] есть в тексте, а в списке только {n_sources} источников.")
    for n in range(1, n_sources + 1):
        if n not in cited:
            add("ПРОВЕРИТЬ", f"Источник {n} не упомянут в тексте ссылкой [{n}].")
    today = datetime.date.today()
    for k, (i, t, s, tb, p) in enumerate(sources, 1):
        for d in re.findall(r'(\d{2})\.(\d{2})\.(\d{4})', t):
            try:
                dt = datetime.date(int(d[2]), int(d[1]), int(d[0]))
            except ValueError:
                continue
            if dt > today:
                add("ПРОВЕРИТЬ", f"Источник {k}: дата обращения {'.'.join(d)} позже сегодняшней ({today:%d.%m.%Y}).")
    urls = [re.search(r'https?://\S+', t).group(0) for i, t, s, tb, p in sources if re.search(r'https?://\S+', t)]
    if urls:
        add("ИНФО", f"Сетевых источников: {len(urls)}. Ссылки не проверялись автоматически — откройте их или сообщите пользователю, что не открывались.")

    # --- 2. рисунки и таблицы ---
    def check_objects(kind_caption, kind_ref, label):
        caps, refs = {}, {}
        order = []
        cap_re = re.compile(rf'^{kind_caption}\s+(\d+)\s+[—–-]\s+\S')
        ref_re = re.compile(kind_ref + r'\s+(\d+(?:\s*[–-]\s*\d+)?(?:\s*(?:,|и)\s*\d+(?:\s*[–-]\s*\d+)?)*)', re.I)
        for i, t, s, tb, p in items:
            if start_body <= i < end_main:
                m = cap_re.match(t)
                if m:
                    n = int(m.group(1)); order.append(n); caps.setdefault(n, i)
                    continue
                if is_code(s):
                    continue
                for m in ref_re.finditer(t):
                    for n in expand(m.group(1)):
                        refs.setdefault(n, i)
        if order != list(range(1, len(order) + 1)):
            add("ОШИБКА", f"{label}: нумерация подписей {order} не идёт подряд с 1.")
        for n in caps:
            if n not in refs:
                add("ОШИБКА", f"{label} {n}: в тексте нет ссылки.")
            elif refs[n] > caps[n]:
                add("ПРОВЕРИТЬ", f"{label} {n}: первая ссылка стоит после самого объекта — упомяните объект до его появления.")
        for n in refs:
            if n not in caps:
                add("ОШИБКА", f"Ссылка на несуществующий объект: {label.lower()} {n}.")
        return len(caps)

    n_fig = check_objects('Рисунок', r'рисун(?:ок|ка|ке|ки|ков|ку|ком)', 'Рисунок')
    n_tab = check_objects('Таблица', r'таблиц[а-я]*', 'Таблица')
    add("ИНФО", f"Рисунков: {n_fig}, таблиц: {n_tab}, источников: {n_sources}, приложений: {len(app_idx)}.")

    # --- 3. приложения ---
    for i in app_idx:
        letter = re.match(r'ПРИЛОЖЕНИЕ\s+([А-Я])', items[i][1]).group(1)
        if not any(re.search(rf'приложени[а-я]*\s+{letter}\b', t, re.I) for _, t, s, tb, p in main_items):
            add("ОШИБКА", f"На приложение {letter} нет ссылки в основной части.")

    # --- 4. заготовки ---
    boxes = [t for i, t, s, tb, p in items if 'МЕСТО ДЛЯ СКРИНШОТА' in t]
    if boxes:
        nums = ', '.join(re.findall(r'№\s*(\d+)', ' '.join(boxes)))
        add("ИНФО", f"Рамок под скриншоты ещё {len(boxes)} (№ {nums}). Они должны быть заменены пользователем.")
    hl = []
    for i, t, s, tb, p in items:
        for r in p.runs:
            if r.font.highlight_color is not None and r.text.strip() and 'МЕСТО ДЛЯ СКРИНШОТА' not in r.text:
                hl.append(r.text.strip())
    if hl:
        add("ИНФО", "Подсвеченные поля для заполнения пользователем: " + '; '.join(dict.fromkeys(hl)))
    for i, t, s, tb, p in main_items:
        for m in re.finditer(r'\[([^\]\d][^\]]*)\]', t):
            if re.search(r'[А-Яа-яЁё]', m.group(1)) and not (i in [x[0] for x in items if 'МЕСТО' in x[1]]):
                add("ПРОВЕРИТЬ", f"Похоже на незаполненное поле: [{m.group(1)}]")
    for i, t, s, tb, p in items:
        if re.search(r'TODO|XXX|\?\?\?', t):
            add("ОШИБКА", f"Служебная пометка в тексте: «{t[:60]}»")

    # --- 5. первое лицо ---
    pron = re.compile(r'(?<![А-Яа-яЁё])(я|мне|мной|мы|нами|нам|наш[а-яё]*)(?![А-Яа-яЁё])', re.I)
    for i, t, s, tb, p in main_items:
        if tb:
            continue
        m = pron.search(t)
        if m:
            add("ПРОВЕРИТЬ", f"Речь от первого лица («{m.group(0)}»): «{t[:80]}…». В образцах кафедры текст безличный — «выполнено», «получено».")

    # --- 6. вёрстка по PDF ---
    if args.check_layout:
        layout_check(args.docx, items, n_fig)

    # --- итог ---
    code = 1 if problems["ОШИБКА"] else 0
    for level in ("ОШИБКА", "ПРОВЕРИТЬ", "ИНФО"):
        for msg in problems[level]:
            print(f"[{level}] {msg}")
    if not problems["ОШИБКА"] and not problems["ПРОВЕРИТЬ"]:
        print("Механические проверки пройдены. Содержательную вычитку это не заменяет.")
    sys.exit(code)


def find_soffice():
    for cand in ('soffice', 'libreoffice'):
        if shutil.which(cand):
            return [cand]
    helper = '/mnt/skills/public/docx/scripts/office/soffice.py'
    if os.path.exists(helper):
        return [sys.executable, helper]
    return None


def layout_check(path, items, n_fig):
    cmd = find_soffice()
    if not cmd or not all(shutil.which(tool) for tool in ('pdfinfo', 'pdftotext')):
        add("ПРОВЕРИТЬ", "--check-layout: нет LibreOffice или Poppler (pdfinfo и pdftotext), проверка вёрстки пропущена.")
        return
    tmp = tempfile.mkdtemp()
    src = os.path.join(tmp, 'doc.docx')
    shutil.copy(path, src)
    profile = (Path(tmp) / 'lo-profile').resolve().as_uri()
    subprocess.run(cmd + [f'-env:UserInstallation={profile}', '--headless', '--convert-to', 'pdf', '--outdir', tmp, src], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    pdf = os.path.join(tmp, 'doc.pdf')
    if not os.path.exists(pdf):
        add("ПРОВЕРИТЬ", "--check-layout: не удалось получить PDF.")
        return
    info = subprocess.check_output(['pdfinfo', pdf]).decode('ascii', errors='replace')
    n = int(re.search(r'Pages:\s+(\d+)', info).group(1))
    pages = [subprocess.check_output(['pdftotext', '-enc', 'UTF-8', '-f', str(k), '-l', str(k), '-layout', pdf, '-']).decode() for k in range(1, n + 1)]
    flat = [re.sub(r'\s+', ' ', t) for t in pages]
    # содержание
    toc = []
    for i, t, s, tb, p in items:
        if s.lower().startswith('toc') and '\t' in p.text:
            title, page = p.text.rsplit('\t', 1)
            if page.strip().isdigit():
                toc.append((re.sub(r'\s+', ' ', title.strip()), int(page)))
    if not toc:
        add("ПРОВЕРИТЬ", "В содержании не найдены строки с номерами страниц (поле TOC не заполнено?). Обновите поле в Word.")
    else:
        toc_page = next((k for k, t in enumerate(flat) if 'СОДЕРЖАНИЕ' in t and k > 0), 1)
        cur = toc_page + 1
        for title, page in toc:
            key = title
            if key.startswith('ПРИЛОЖЕНИЕ'):
                key = key[:12] + ' (обязательное)'
            real = next((k + 1 for k in range(cur, n) if key in flat[k]), None)
            if real is None:
                add("ПРОВЕРИТЬ", f"Содержание: заголовок «{title}» не найден в PDF.")
            else:
                cur = real - 1
                if real != page:
                    add("ОШИБКА", f"Содержание: «{title}» указано на стр. {page}, фактически на стр. {real}. Обновите поле.")
    # подписи на первой строке страницы
    for k, t in enumerate(pages, 1):
        first = next((ln.strip() for ln in t.splitlines() if ln.strip()), '')
        if re.match(r'Рисунок\s+\d+\s+[—–-]', first) and k > 1:
            add("ПРОВЕРИТЬ", f"Стр. {k}: страница начинается с подписи «{first[:50]}». Подпись рисунка могла оторваться от объекта (в LibreOffice рамка и подпись иногда расходятся) — проверьте в Word.")
    # пустые страницы
    for k, t in enumerate(flat, 1):
        if len(t.replace(str(k), '').strip()) < 3 and k > 1:
            add("ПРОВЕРИТЬ", f"Стр. {k} выглядит пустой.")
    add("ИНФО", f"Страниц в PDF (LibreOffice): {n}. Число страниц в Word может отличаться на 1–2.")


if __name__ == '__main__':
    main()
