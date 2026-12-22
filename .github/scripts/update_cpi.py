#!/usr/bin/env python3
"""
Обновление таблицы ИПЦ (индекс потребительских цен по РФ, % к предыдущему месяцу)
для расчёта индексации присуждённых сумм (ст. 208 ГПК РФ).

Источники:
  1. Росстат — файл «Индексы потребительских цен на товары и услуги по Российской
     Федерации, месяцы (с 1991 г.)» (ipc_mes_MM-YYYY.xlsx). Сайт Росстата часто
     недоступен с зарубежных серверов (в т. ч. GitHub Actions), поэтому он
     используется, когда доступен.
  2. Публичные таблицы, воспроизводящие данные Росстата: roschart.ru и
     urist-otvet.ru.

Правила включения (чтобы в расчёт не попало ошибочное значение):
  - значение Росстата принимается всегда;
  - без Росстата новое значение принимается, только если ОБА независимых
    источника приводят одинаковое значение;
  - уже имеющиеся значения не удаляются и не перезаписываются (кроме данных
    Росстата); расхождения выводятся в лог.

Результат:
  - блок `const CPITABLE = {...}` между маркерами // <CPI_TABLE_BEGIN> и
    // <CPI_TABLE_END> в index.html;
  - файл cpi.json в корне репозитория (раздаётся через GitHub Pages и
    подхватывается приложением без пересборки).

Запуск: python3 .github/scripts/update_cpi.py index.html [--json cpi.json]
"""
import datetime as dt
import io
import json
import re
import sys
from pathlib import Path

import requests

UA = {"User-Agent": "Mozilla/5.0 (Legal-settlement CPI updater)"}
BEGIN = "// <CPI_TABLE_BEGIN>"
END = "// <CPI_TABLE_END>"
MONTHS_RU = ["январь", "февраль", "март", "апрель", "май", "июнь", "июль",
             "август", "сентябрь", "октябрь", "ноябрь", "декабрь"]


def get(url, timeout=40):
    r = requests.get(url, headers=UA, timeout=timeout)
    r.raise_for_status()
    return r


def num(text):
    text = str(text).strip().replace("\xa0", "").replace(" ", "").replace("%", "")
    text = re.sub(r"\d\)$", "", text)  # сноски вида «102,402)»
    if not text:
        return None
    try:
        value = float(text.replace(",", "."))
    except ValueError:
        return None
    return value if 50 < value < 1000 else None


def plausible(month, value):
    # с 2000 г. месячный ИПЦ находился в пределах 99–108 %
    return value is not None and (month < "2000-01" or 98.0 <= value <= 110.0)


# ---------- Росстат ----------
def from_rosstat():
    page = get("https://rosstat.gov.ru/statistics/price", timeout=30).text
    links = re.findall(r'href="([^"]*ipc_mes[^"]*\.xlsx)"', page, re.I)
    if not links:
        raise RuntimeError("ссылка на ipc_mes_*.xlsx не найдена")
    url = links[0]
    if url.startswith("/"):
        url = "https://rosstat.gov.ru" + url
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(get(url).content), data_only=True, read_only=True)
    ws = wb["01"] if "01" in wb.sheetnames else wb[wb.sheetnames[1]]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    years = None
    out = {}
    for row in rows:
        cells = ["" if c is None else str(c).strip() for c in row]
        if years is None:
            ys = [(i, int(float(c))) for i, c in enumerate(cells) if re.fullmatch(r"(19|20)\d\d(\.0)?", c)]
            if len(ys) > 10:
                years = ys
            continue
        label = cells[0].lower() if cells else ""
        if "к декабрю" in label:
            break  # дальше накопленные индексы — не нужны
        if label in MONTHS_RU:
            m = MONTHS_RU.index(label) + 1
            for i, y in years:
                v = num(cells[i]) if i < len(cells) else None
                if v is not None:
                    out[f"{y}-{m:02d}"] = v
    if not out:
        raise RuntimeError("не удалось разобрать файл Росстата")
    return out, url


# ---------- roschart.ru ----------
def from_roschart():
    html = get("https://roschart.ru/indeks-potrebitelskih-cen").text
    out = {}
    for y, body in re.findall(r'href="/inflyaciya/(\d{4})">\d{4}</a></td>(.*?)</tr>', html, re.S):
        cells = re.findall(r"<td>([^<]*)</td>", body)[:12]
        for i, c in enumerate(cells):
            v = num(c)
            if v is not None:
                out[f"{y}-{i + 1:02d}"] = v
    if not out:
        raise RuntimeError("таблица не найдена")
    return out


# ---------- urist-otvet.ru ----------
def from_urist_otvet():
    html = get("https://urist-otvet.ru/spravochniki/indeks-potrebitelskih-cen-rosstata/").text
    out = {}
    for m, y, v in re.findall(r"<td>(\d{2})\.(\d{4})</td><td[^>]*>([\d,\.]+)%", html):
        val = num(v)
        if val is not None:
            out[f"{y}-{m}"] = val
    if not out:
        raise RuntimeError("таблица не найдена")
    return out


def read_table(src):
    i = src.index(BEGIN)
    j = src.index(END, i)
    block = src[i:j]
    return {k: float(v) for k, v in re.findall(r'"(\d{4}-\d{2})":\s*([\d.]+)', block)}, i, j


def render_table(table, meta):
    lines = [BEGIN,
             "// Генерируется .github/scripts/update_cpi.py — не редактируйте вручную.",
             "// ИПЦ по Российской Федерации, % к предыдущему месяцу (данные Росстата).",
             "const CPI_META = " + json.dumps(meta, ensure_ascii=False) + ";",
             "const CPITABLE = {"]
    keys = sorted(table)
    years = sorted({k[:4] for k in keys})
    for n, y in enumerate(years):
        items = ",".join(f'"{k}":{table[k]:.2f}' for k in keys if k.startswith(y))
        lines.append("    " + items + ("," if n < len(years) - 1 else ""))
    lines.append("};")
    return "\n".join(lines) + "\n"


def main():
    args = sys.argv[1:]
    if not args:
        print(__doc__)
        return 2
    html_path = Path(args[0])
    json_path = Path(args[args.index("--json") + 1]) if "--json" in args else html_path.parent / "cpi.json"
    src = html_path.read_text(encoding="utf-8")
    table, i, j = read_table(src)
    old = dict(table)

    sources = {}
    rosstat = None
    try:
        rosstat, rurl = from_rosstat()
        print(f"Росстат: {len(rosstat)} значений, последний месяц {max(rosstat)} ({rurl})")
    except Exception as e:  # noqa: BLE001
        print(f"Росстат недоступен: {e}")
    for name, fn in (("roschart.ru", from_roschart), ("urist-otvet.ru", from_urist_otvet)):
        try:
            sources[name] = fn()
            print(f"{name}: {len(sources[name])} значений, последний месяц {max(sources[name])}")
        except Exception as e:  # noqa: BLE001
            print(f"{name} недоступен: {e}")

    added, changed, skipped = [], [], []
    if rosstat:
        for k, v in rosstat.items():
            if not plausible(k, v):
                continue
            if k not in table:
                added.append(k)
            elif abs(table[k] - v) > 1e-9:
                changed.append(f"{k}: {table[k]} → {v}")
            table[k] = v
    months = sorted(set().union(*[set(s) for s in sources.values()])) if sources else []
    for k in months:
        vals = [s[k] for s in sources.values() if k in s]
        agree = len(vals) >= 2 and all(abs(v - vals[0]) < 1e-9 for v in vals)
        if k in table:
            if agree and abs(table[k] - vals[0]) > 1e-9 and not rosstat:
                print(f"ВНИМАНИЕ: {k} в таблице {table[k]}, в источниках {vals[0]} — оставлено без изменений")
            continue
        if agree and plausible(k, vals[0]):
            table[k] = vals[0]
            added.append(k)
        else:
            skipped.append(f"{k}: {vals}")

    if skipped:
        print("Не включены (нет подтверждения двумя источниками или Росстатом): " + "; ".join(skipped[-12:]))
    if not added and not changed:
        print("Изменений нет — таблица ИПЦ актуальна, последний месяц " + max(table))
        return 0

    last = max(table)
    meta = {
        "updated": dt.date.today().isoformat(),
        "last": last,
        "lastValue": table[last],
        "sources": (["Росстат"] if rosstat else []) + list(sources),
    }
    src = src[:i] + render_table(table, meta) + src[j:]
    html_path.write_text(src, encoding="utf-8")
    json_path.write_text(json.dumps({
        "ok": True, "source": "github", "updated": meta["updated"], "last": last,
        "values": [{"month": k, "index": table[k]} for k in sorted(table)],
    }, ensure_ascii=False, separators=(",", ":")) + "\n", encoding="utf-8")
    added = sorted(added)
    shown = ", ".join(added) if len(added) <= 24 else f"{len(added)} мес. ({added[0]} … {added[-1]})"
    print(f"Добавлено: {shown or '—'}")
    if changed:
        print("Уточнено по данным Росстата: " + "; ".join(changed))
    print(f"Последний месяц: {last} = {table[last]}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
