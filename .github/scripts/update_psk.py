#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Обновление архива предельных значений ПСК для МФО в index.html.

Источник: страница Банка России «Среднерыночные значения полной стоимости
потребительского кредита (займа)» — https://www.cbr.ru/statistics/bank_sector/psk/

Предельное значение ПСК (ч. 11 ст. 6 ФЗ № 353-ФЗ) определяется на дату
заключения договора: Банк России публикует значения, применяемые к договорам,
заключаемым в конкретном календарном квартале. Поэтому калькулятор хранит
архив значений по всем кварталам (с I квартала 2015 г.) в объекте
MFO_PSK_HISTORY между маркерами // <PSK_HISTORY_BEGIN> и // <PSK_HISTORY_END>.

Скрипт:
  1. собирает со страницы ЦБ ссылки на все файлы *_mfo.xlsx / *_mfo.pdf;
  2. для файлов, которых ещё нет в архиве, скачивает и разбирает их
     (квартал применения берётся из текста файла: «заключаемых в … квартале …»);
  3. перезаписывает блок MFO_PSK_HISTORY (по одному кварталу в строке);
  4. если новых данных нет — файл остаётся нетронутым (код выхода 0).

Запуск:
  python3 .github/scripts/update_psk.py [index.html] [--rebuild] [--cache DIR]
    --rebuild    — заново разобрать все файлы (для PDF нужен pdftotext из poppler-utils)
    --cache DIR  — брать уже скачанные файлы из каталога DIR (если есть)
Зависимости: requests, openpyxl
"""

import io
import json
import os
import re
import subprocess
import sys
import tempfile

PAGE_URL = 'https://www.cbr.ru/statistics/bank_sector/psk/'
BASE_URL = 'https://www.cbr.ru'
FILE_PREFIX = '/Collection/Collection/File/'
UA = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 '
                  '(KHTML, like Gecko) Chrome/124.0 Safari/537.36',
    'Accept-Language': 'ru-RU,ru;q=0.9',
}
BEGIN = '// <PSK_HISTORY_BEGIN>'
END = '// <PSK_HISTORY_END>'


ROMAN = {'I': 1, 'II': 2, 'III': 3, 'IV': 4}
ROMAN_R = {v: k for k, v in ROMAN.items()}

def num(v):
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        s = v.strip().replace('\xa0', '').replace(' ', '').replace(',', '.')
        if re.fullmatch(r'\d+(\.\d+)?', s):
            return float(s)
    return None

def days_of(label):
    t = label.lower().replace('\xa0', ' ')
    t = re.sub(r',?\s*в том числе:?', '', t)
    m = list(re.finditer(r'до\s+(\d+)\s*(дн|дня|дней|месяц|месяца|месяцев|год|года|лет)', t))
    if m:
        n, unit = int(m[-1].group(1)), m[-1].group(2)
        if unit.startswith('дн') or unit.startswith('дня') or unit.startswith('дней'):
            return n
        if unit.startswith('месяц'):
            return {1: 30, 2: 60, 6: 180}.get(n, n * 30)
        return 365 * n
    if re.match(r'\s*свыше', t):
        return 'Infinity'
    return None

def amount_of(label):
    t = label.lower().replace('\xa0', ' ')
    m = list(re.finditer(r'до\s+(\d+)\s*тыс', t))
    if m:
        return int(m[-1].group(1)) * 1000
    if re.match(r'\s*(свыше|от)', t):
        return None
    return 'NA'

def build(rows, quarter_key=None):
    """rows: [(номер, метка, среднерыночное, предельное_или_None, raw_limit)]"""
    labels = {r[0]: r[1] for r in rows}
    # группы
    grp_unsec = grp_sec = None
    for n, lab, *_ in rows:
        l = lab.lower()
        if n.count('.') <= 1 and 'без обеспечения' in l and not l.startswith('pos'):
            grp_unsec = n
        if n.count('.') <= 1 and 'иным обеспечением' in l:
            grp_sec = n
    unsec, sec = [], []
    for n, lab, avg, lim, raw in rows:
        if avg is None and lim is None and raw is None:
            continue
        for grp, out in ((grp_unsec, unsec), (grp_sec, sec)):
            if grp is None or not n.startswith(grp + '.'):
                continue
            depth = n.count('.') - grp.count('.')
            if depth == 1:
                d, a = days_of(lab), None
            elif depth == 2:
                parent = n.rsplit('.', 1)[0]
                d, a = days_of(labels[parent]), amount_of(lab)
            else:
                raise ValueError('depth ' + n)
            if d is None or a == 'NA':
                raise ValueError('cannot parse %s %r' % (n, lab))
            out.append({'row': n, 'maxDays': d, 'maxAmount': a, 'avg': avg, 'psk': lim})
    return unsec, sec

def quarter_from_text(text, published_ddmmyyyy):
    t = re.sub(r'\s+', ' ', text)
    m = re.search(r'заключаемых\s+во?\s+([IVX]+)\s+квартале\s+(\d{4})', t)
    if m:
        return int(m.group(2)), ROMAN[m.group(1)]
    # старые файлы (2014–2015) без указания квартала: публикация в ноябре/феврале/мае/августе
    d, mth, y = int(published_ddmmyyyy[:2]), int(published_ddmmyyyy[2:4]), int(published_ddmmyyyy[4:])
    nxt = {11: (y + 1, 1), 2: (y, 2), 5: (y, 3), 8: (y, 4)}
    return nxt[mth]

def parse_xlsx(content, published):
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(content), data_only=True)
    ws = wb[wb.sheetnames[0]]
    rows, text = [], []
    for r in ws.iter_rows(values_only=True):
        cells = [c for c in r]
        for c in cells:
            if isinstance(c, str):
                text.append(c)
        n = cells[1] if len(cells) > 1 else None
        if isinstance(n, str) and re.fullmatch(r'\d+(\.\d+)*', n.strip()):
            n = n.strip()
            lab = str(cells[2] or '')
            avg = num(cells[3]); lim = num(cells[4])
            raw = cells[4] if cells[4] not in (None, '') else None
            rows.append((n, lab, avg, lim, raw))
    return quarter_from_text(' '.join(text), published), rows

def parse_pdf(content, published):
    with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as f:
        f.write(content); path = f.name
    try:
        text = subprocess.run(['pdftotext', '-layout', path, '-'], capture_output=True, check=True).stdout.decode('utf-8')
    finally:
        os.unlink(path)
    rows = []
    for line in text.splitlines():
        m = re.match(r'^\s*(\d+(?:\.\d+)*)\s{2,}(.*)$', line)
        if not m:
            continue
        n, rest = m.group(1), m.group(2)
        if n in ('1', '2', '3', '4') and re.fullmatch(r'[\d\s]+', rest):
            continue  # строка нумерации граф
        # значения — отдельные токены, отделённые от текста категории 2+ пробелами
        parts = re.split(r'\s{2,}', rest.strip())
        vals = []
        while parts and re.fullmatch(r'\d+,\d+|\*{3,}', parts[-1]):
            vals.insert(0, parts.pop())
        lab = re.sub(r'\*+$', '', ' '.join(parts)).strip()
        avg = lim = raw = None
        if vals:
            avg = num(vals[0])
            if len(vals) > 1:
                raw = vals[1]; lim = num(vals[1])
        rows.append((n, lab, avg, lim, raw))
    return quarter_from_text(text, published), rows, text

def finalize(unsec, sec, has_limit_col):
    # для старых файлов без графы «Предельные значения» — среднерыночное + 1/3 (ч. 11 ст. 6)
    for c in unsec + sec:
        if c['psk'] is None and not has_limit_col and c['avg'] is not None:
            c['psk'] = round(c['avg'] * 4 / 3, 3)
    return unsec, sec


def http_get(url, binary=False):
    import requests
    r = requests.get(url, headers=UA, timeout=90)
    r.raise_for_status()
    return r.content if binary else r.text


def list_files(page_html):
    """[(id/имя_файла, дата_публикации ДДММГГГГ)] для всех файлов МФО на странице."""
    found = {}
    for path, date in re.findall(
            r'href="' + re.escape(FILE_PREFIX) + r'(\d+/(\d{7,8})_mfo\.(?:xlsx|pdf))"', page_html):
        found[path] = date if len(date) == 8 else None
    # Дата публикации — из текста ссылки (ДД.ММ.ГГГГ); имя файла бывает с опечаткой (1402025_mfo.xlsx)
    for path, text in re.findall(
            r'href="' + re.escape(FILE_PREFIX) + r'(\d+/\d{7,8}_mfo\.(?:xlsx|pdf))"[^>]*>\s*(\d{2}\.\d{2}\.\d{4})\s*<', page_html):
        found[path] = text.replace('.', '')
    for path, pub in list(found.items()):
        if pub is None:
            print('ПРОПУСК {}: не удалось определить дату публикации'.format(path))
            del found[path]
    return sorted(found.items(), key=lambda x: x[1][4:] + x[1][2:4] + x[1][:2])


def parse_file(content, rel_path, published):
    if rel_path.endswith('.xlsx'):
        quarter, rows = parse_xlsx(content, published)
        text = ''
        has_limit = True
    else:
        quarter, rows, text = parse_pdf(content, published)
        has_limit = 'Предельные' in text
    unsec, sec = build(rows)
    unsec, sec = finalize(unsec, sec, has_limit)
    labels = ' '.join(r[1] for r in rows).lower()
    entry = {
        'pub': '{}.{}.{}'.format(published[:2], published[2:4], published[4:]),
        'file': rel_path,
    }
    if not has_limit:
        entry['derived'] = True  # предельные = среднерыночные + 1/3 (графы нет в файле)
    if 'месяц' in labels:
        entry['m'] = True  # категории сроков в месяцах (2015 — III кв. 2016)
    def dd(d):
        return None if d == 'Infinity' else d

    def pv(v):
        if v is None:
            return None
        v = round(float(v), 3)
        return int(v) if v.is_integer() else v

    entry['u'] = [[dd(c['maxDays']), c['maxAmount'], pv(c['psk'])] for c in unsec]
    entry['s'] = [[dd(c['maxDays']), pv(c['psk'])] for c in sec]
    if not entry['u'] or not entry['s']:
        raise SystemExit('Файл {} разобран некорректно'.format(rel_path))
    return '%d-%d' % quarter, entry


def qsort_key(k):
    y, q = k.split('-')
    return int(y) * 10 + int(q)


def read_history(html):
    m = re.search(re.escape(BEGIN) + r'.*?const MFO_PSK_HISTORY = (\{.*?\n\});\s*' + re.escape(END), html, re.S)
    if not m:
        raise SystemExit('В index.html не найден блок MFO_PSK_HISTORY между маркерами')
    return json.loads(m.group(1)), m


def render_history(hist):
    lines = []
    for k in sorted(hist, key=qsort_key):
        lines.append('    ' + json.dumps(k) + ': ' + json.dumps(hist[k], ensure_ascii=False, separators=(', ', ': ')))
    return ('{}\n// Архив предельных значений ПСК для МФО по кварталам ЗАКЛЮЧЕНИЯ договора (данные Банка России,\n'
            '// https://www.cbr.ru/statistics/bank_sector/psk/). Блок генерируется скриптом\n'
            '// .github/scripts/update_psk.py — не редактируйте вручную.\n'
            '// Ключ — «ГГГГ-К» (год и квартал заключения договора). pub — дата публикации, file — файл ЦБ.\n'
            '// u — займы без обеспечения: [макс. срок в днях | null = без ограничения, макс. сумма ₽ | null, ПСК % год. | null = не установлена];\n'
            '// s — займы с иным обеспечением (кроме залога): [макс. срок в днях | null, ПСК % год.].\n'
            '// m: true — категории сроков в файле ЦБ заданы в месяцах (30/60/180/365 = 1/2/6/12 мес.);\n'
            '// derived: true — в файле только среднерыночные значения, предельные = среднерыночные + 1/3 (ч. 11 ст. 6).\n'
            'const MFO_PSK_HISTORY = {{\n{}\n}};\n{}').format(BEGIN, ',\n'.join(lines), END)


def main():
    args = sys.argv[1:]
    rebuild = '--rebuild' in args
    cache = None
    if '--cache' in args:
        cache = args[args.index('--cache') + 1]
    pos = [a for i, a in enumerate(args) if not a.startswith('--') and (i == 0 or args[i - 1] != '--cache')]
    index_path = pos[0] if pos else 'index.html'

    with open(index_path, encoding='utf-8') as f:
        html = f.read()
    hist, match = read_history(html)
    if rebuild:
        hist = {}
    known_files = {v['file'] for v in hist.values()}

    print('Загружаю страницу статистики ПСК…')
    files = list_files(http_get(PAGE_URL))
    print('Файлов МФО на странице: {}'.format(len(files)))

    added = []
    for rel_path, published in files:
        if rel_path in known_files:
            continue
        name = rel_path.split('/')[-1]
        if rel_path.endswith('.pdf') and subprocess.run(['which', 'pdftotext'], capture_output=True).returncode != 0:
            print('ПРОПУСК {}: для PDF нужен pdftotext (poppler-utils)'.format(name))
            continue
        content = None
        if cache and os.path.exists(os.path.join(cache, name)):
            with open(os.path.join(cache, name), 'rb') as f:
                content = f.read()
        if content is None:
            content = http_get(BASE_URL + FILE_PREFIX + rel_path, binary=True)
        key, entry = parse_file(content, rel_path, published)
        old = hist.get(key)
        # при повторной публикации за тот же квартал берём более позднюю
        if old and old['pub'][6:] + old['pub'][3:5] + old['pub'][:2] > published[4:] + published[2:4] + published[:2]:
            continue
        hist[key] = entry
        added.append(key)
        print('  {} ← {} (опубл. {})'.format(key, name, entry['pub']))

    new_block = render_history(hist)
    html_new = html[:match.start()] + new_block + html[match.end():]
    if html_new == html:
        print('Изменений нет — архив ПСК актуален.')
        return
    with open(index_path, 'w', encoding='utf-8') as f:
        f.write(html_new)
    latest = max(hist, key=qsort_key)
    print('index.html обновлён: кварталов в архиве — {}, последний — {}.'.format(len(hist), latest))


if __name__ == '__main__':
    main()
