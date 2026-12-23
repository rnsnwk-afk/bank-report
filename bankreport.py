#!/usr/bin/env python3
"""Разбирает банковские выписки: раскладывает операции по категориям и делает отчёт.

Понимает CSV, Excel и обмен с 1С (1CClientBankExchange). Работает на вашем компьютере,
выписка никуда не отправляется.
"""
from __future__ import annotations

import argparse
import csv
import html
import io
import re
import sys
import tomllib
from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

MONTHS = "янв фев мар апр май июн июл авг сен окт ноя дек".split()
SIGNS = {"KZT": "₸", "RUB": "₽", "USD": "$", "EUR": "€"}
OTHER = "Без категории"
HEADS = {
    "date": ("дата", "дата операции", "дата проводки", "date", "дата документа", "күні"),
    "amount": ("сумма", "сумма операции", "amount", "сумма в валюте счета", "сумма платежа"),
    "debit": ("дебет", "расход", "списание", "debit", "оборот дт", "сумма по дебету"),
    "credit": ("кредит", "приход", "поступление", "зачисление", "credit", "оборот кт", "сумма по кредиту"),
    "text": ("назначение платежа", "назначение", "описание", "детали", "details", "description", "описание операции", "операция", "комментарий"),
    "party": ("контрагент", "получатель", "корреспондент", "наименование контрагента", "отправитель", "бенефициар/отправитель"),
}


class BankError(Exception):
    pass


@dataclass
class Move:
    day: date
    amount: Decimal  # расход с минусом
    party: str
    text: str
    source: str
    category: str = OTHER
    skip: bool = False

    @property
    def key(self):
        return self.day, self.amount, self.party.lower(), self.text.lower()


def clean(value) -> str:
    return " ".join(str(value).replace("\u00a0", " ").split()) if value is not None else ""


def money(value) -> Decimal | None:
    if value is None or isinstance(value, bool) or clean(value) in ("", "-", "—"):
        return None
    text = re.sub(r"[^\d,.\-−–+()]", "", str(value)).replace("−", "-").replace("–", "-").strip(".")
    minus = text.startswith(("-", "(")) or text.endswith("-")
    text = text.strip("-+()")
    if "," in text and "." in text:
        text = text.replace("," if text.rfind(".") > text.rfind(",") else ".", "")
    if text.count(",") > 1 or text.count(".") > 1:
        text = re.sub("[.,]", "", text)
    try:
        amount = Decimal(text.replace(",", ".")).quantize(Decimal("0.01"))
    except InvalidOperation:
        raise ValueError(f"сумма «{clean(value)}» не распознана") from None
    return -amount if minus else amount


def day(value) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = re.split(r"[ T]", clean(value))[0]
    for form in ("%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(text, form).date()
        except ValueError:
            pass
    raise ValueError(f"дата «{clean(value)}» не распознана")


def decode(data: bytes) -> str:
    if b"\xca\xee\xe4\xe8\xf0\xee\xe2\xea\xe0=DOS" in data[:300] or "Кодировка=DOS".encode("cp866") in data[:300]:
        return data.decode("cp866", "replace")
    try:
        return data.decode("utf-16" if data[:2] in (b"\xff\xfe", b"\xfe\xff") else "utf-8-sig")
    except UnicodeDecodeError:
        return data.decode("cp1251", "replace")


def read_1c(text: str, source: str) -> list[Move]:
    own, documents, current = set(), [], None
    for line in text.splitlines():
        name, _, value = line.strip().partition("=")
        if name == "СекцияДокумент":
            current = {}
        elif name == "КонецДокумента" and current is not None:
            documents.append(current)
            current = None
        elif current is not None:
            current.setdefault(name, value.strip())
        elif name == "РасчСчет":
            own.add(value.strip())
    if not own:
        raise BankError(f"{source}: в файле не указан ваш счёт (РасчСчет)")
    moves = []
    for n, d in enumerate(documents, 1):
        out, into = d.get("ПлательщикСчет") in own, d.get("ПолучательСчет") in own
        if out == into:
            continue  # перевод между своими счетами или чужой документ
        try:
            amount = money(d.get("Сумма")) or Decimal(0)
            when = day(d.get("ДатаСписано" if out else "ДатаПоступило") or d.get("Дата"))
        except ValueError as e:
            raise BankError(f"{source}, документ {n}: {e}") from None
        side = "Получатель" if out else "Плательщик"
        moves.append(Move(when, -amount if out else amount, clean(d.get(side + "1") or d.get(side)), clean(d.get("НазначениеПлатежа")), source))
    return moves


def find_head(rows) -> tuple[int, dict[str, int]] | None:
    """Над таблицей банки пишут реквизиты, поэтому заголовок ищется в первых 40 строках."""
    for i, row in enumerate(rows[:40]):
        cells = [re.sub(r"\s*[,(].*$", "", clean(c).lower().replace("ё", "е")).strip(" .:") for c in row]
        place = {}
        for key, names in HEADS.items():
            hits = [(names.index(c), n) for n, c in enumerate(cells) if c in names]
            if hits:
                place[key] = min(hits)[1]
        if "date" in place and ("amount" in place or {"debit", "credit"} <= set(place)):
            return i, place
    return None


def read_table(rows, source: str) -> list[Move]:
    found = find_head(rows)
    if not found:
        raise BankError(f"{source}: не нашлись колонки с датой и суммой")
    start, place = found
    moves, errors = [], []
    for n, row in enumerate(rows[start + 1 :], start + 2):
        cell = lambda k: row[place[k]] if k in place and place[k] < len(row) else None
        # итоги и подписи под таблицей идут без даты
        if not re.match(r"\d", clean(cell("date"))):
            continue
        try:
            if "amount" in place:
                amount = money(cell("amount"))
            else:
                debit, credit = money(cell("debit")), money(cell("credit"))
                amount = abs(credit or 0) - abs(debit or 0)
            if not amount:
                continue
            moves.append(Move(day(cell("date")), Decimal(amount), clean(cell("party")), clean(cell("text")), source))
        except ValueError as e:
            errors.append(f"строка {n}: {e}")
    if errors:
        raise BankError(f"{source}: " + "; ".join(errors[:5]) + (f" и ещё {len(errors) - 5}" if len(errors) > 5 else ""))
    return moves


def read(path: Path) -> list[Move]:
    if not path.is_file():
        raise BankError(f"Нет файла {path}")
    kind = path.suffix.lower()
    if kind == ".pdf":
        raise BankError(f"{path.name}: PDF не читается. Скачайте в банке выписку в Excel, CSV или для 1С")
    if kind in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook

        try:
            book = load_workbook(path, data_only=True)
        except Exception as e:  # noqa: BLE001 openpyxl бросает что угодно на битом файле
            raise BankError(f"{path.name} не открывается: {e}") from None
        tables = [[list(r) for r in s.iter_rows(values_only=True)] for s in book.worksheets]
        good = [t for t in tables if find_head(t)] or tables[:1]
        return [m for t in good for m in read_table(t, path.name)]
    if kind == ".xls":
        raise BankError(f"{path.name}: старый формат .xls. Откройте в Excel и сохраните как .xlsx")
    text = decode(path.read_bytes())
    if text.lstrip().startswith("1CClientBankExchange"):
        return read_1c(text, path.name)
    lines = text.split("\n")[:40]
    sign = max(";\t,", key=lambda s: sum(line.count(s) for line in lines))
    return read_table(list(csv.reader(io.StringIO(text, newline=""), delimiter=sign)), path.name)


def combine(files: list[list[Move]]) -> tuple[list[Move], int]:
    """Выписки часто пересекаются по датам. Операция из двух файлов считается один раз,
    а две одинаковые покупки внутри одного файла остаются двумя."""
    have, result, repeats = Counter(), [], 0
    for moves in files:
        inside = Counter()
        for m in moves:
            inside[m.key] += 1
            if inside[m.key] > have[m.key]:
                have[m.key] += 1
                result.append(m)
            else:
                repeats += 1
    return sorted(result, key=lambda m: m.day), repeats


def read_rules(path: Path) -> list[dict]:
    try:
        rules = tomllib.loads(path.read_text(encoding="utf-8")).get("rule", [])
    except FileNotFoundError:
        raise BankError(f"Нет файла {path}") from None
    except tomllib.TOMLDecodeError as e:
        raise BankError(f"Ошибка в {path.name}: {e}") from None
    for n, r in enumerate(rules, 1):
        if not r.get("category") or not r.get("words") or not isinstance(r["words"], list):
            raise BankError(f"{path.name}, правило {n}: нужны category и список words")
        if r.get("only") not in (None, "income", "expense"):
            raise BankError(f"{path.name}, правило {n}: only бывает income или expense")
        # слово ищется с начала: «такси» найдёт «Такси Город», но «азс» не сработает на «указы»
        r["find"] = re.compile("|".join(r"(?<!\w)" + re.escape(str(w).lower().replace("ё", "е")) for w in r["words"]))
    return rules


def classify(moves: list[Move], rules: list[dict]) -> None:
    for m in moves:
        text = f"{m.party} | {m.text}".lower().replace("ё", "е")
        for r in rules:
            if r.get("only") and (r["only"] == "income") != (m.amount > 0):
                continue
            if r["find"].search(text):
                m.category, m.skip = r["category"], bool(r.get("skip"))
                break


# ---------- отчёт ----------
def show(value: Decimal, sign: str = "") -> str:
    whole = f"{abs(value):,.0f}".replace(",", "\u00a0")
    return ("−" if value < 0 and whole != "0" else "") + whole + (f"\u00a0{sign}" if sign else "")


def short(value: float) -> str:
    for size, name in ((1e9, "млрд"), (1e6, "млн"), (1e3, "тыс.")):
        if value >= size:
            return f"{value / size:.1f}".rstrip("0").rstrip(".").replace(".", ",") + "\u00a0" + name
    return f"{value:.0f}"


def step(top: float) -> float:
    """Круглый шаг сетки, чтобы получилось 3–5 линий"""
    power = 10 ** (len(str(int(top))) - 1) if top >= 1 else 1
    return next(k * power for k in (0.2, 0.25, 0.5, 1, 2, 2.5) if top / (k * power) <= 5)


def month_name(key: tuple[int, int]) -> str:
    return f"{MONTHS[key[1] - 1]} {key[0]}"


def by_month(moves: list[Move]) -> dict[tuple[int, int], list[Decimal]]:
    first, last = moves[0].day, moves[-1].day
    months = {}
    y, m = first.year, first.month
    while (y, m) <= (last.year, last.month):  # пустой месяц тоже виден
        months[y, m] = [Decimal(0), Decimal(0)]
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    for x in moves:
        months[x.day.year, x.day.month][x.amount < 0] += abs(x.amount)
    return months


def chart(months: dict, sign: str) -> str:
    height, left, slot = 220, 74, 64
    top = float(max(max(v) for v in months.values())) or 1
    grid = step(top)
    ceiling = grid * -(-top // grid)
    y = lambda v: 14 + height * (1 - float(v) / ceiling)
    width = left + slot * len(months) + 8
    out = [f'<svg viewBox="0 0 {width} {height + 46}" style="width:{width}px" role="img" aria-label="Доходы и расходы по месяцам, числа в таблице ниже">']
    for i in range(round(ceiling / grid) + 1):
        out.append(f'<line x1="{left}" x2="{width}" y1="{y(i * grid):.1f}" y2="{y(i * grid):.1f}" class="{"base" if not i else "grid"}"/><text x="{left - 10}" y="{y(i * grid) + 4:.1f}" text-anchor="end">{short(i * grid)}</text>')

    def bar(x, value, name):
        if not value:
            return ""
        h = max(2.0, y(0) - y(value))
        r = min(4.0, h)
        return f'<path class="{name}" d="M{x} {y(0):.1f}v{-(h - r):.1f}q0 {-r} {r} {-r}h{20 - 2 * r}q{r} 0 {r} {r}v{h - r:.1f}z"/>'

    for i, (key, (plus, minus)) in enumerate(months.items()):
        x = left + i * slot + 11
        tip = f"{month_name(key)}|Доходы {show(plus, sign)}|Расходы {show(minus, sign)}|Остаток {show(plus - minus, sign)}"
        label = MONTHS[key[1] - 1] + (f" {key[0] % 100:02d}" if key[1] == 1 or not i else "")
        out.append(f'<g class="m" tabindex="0" data-tip="{html.escape(tip)}"><rect x="{left + i * slot}" y="14" width="{slot}" height="{height}" fill="transparent"/>{bar(x, plus, "in")}{bar(x + 22, minus, "out")}<text x="{x + 21}" y="{height + 38}" text-anchor="middle">{label}</text></g>')
    return "".join(out) + "</svg>"


CSS = """*{box-sizing:border-box}:root{color-scheme:light;--bg:#fff;--ink:#17191d;--soft:#5b6370;--line:#dfe3e9;--in:#2a78d6;--out:#eb6834;--head:#123a73}@media(prefers-color-scheme:dark){:root{color-scheme:dark;--bg:#191919;--ink:#efefef;--soft:#a5a9b0;--line:#363a40;--in:#3987e5;--out:#d95926;--head:#0e2a54}}body{margin:0;background:var(--bg);color:var(--ink);font:16px/1.5 system-ui,sans-serif}header{background:var(--head);color:#fff;padding:36px 24px 32px}header>div{max-width:992px;margin:auto}main{max-width:1040px;margin:auto;padding:0 24px 64px}h1{font-size:clamp(30px,6vw,50px);line-height:1.05;letter-spacing:-.03em;margin:0 0 6px}h2{font-size:23px;letter-spacing:-.02em;margin:46px 0 12px}p{margin:0 0 12px;max-width:70ch}.n{display:flex;flex-wrap:wrap;gap:16px 48px;margin-top:26px}.n b{display:block;font-size:clamp(26px,5vw,36px);letter-spacing:-.03em;line-height:1.15;white-space:nowrap}.s{overflow-x:auto}svg{display:block;max-width:none}svg text{font-size:12px;fill:var(--soft)}.grid{stroke:var(--line)}.base{stroke:var(--soft)}.in{fill:var(--in);background:var(--in)}.out{fill:var(--out);background:var(--out)}.m{outline:0}.m:hover rect,.m:focus-visible rect{fill:var(--line);fill-opacity:.55}.l{display:flex;gap:22px;color:var(--soft)}.l i{display:inline-block;width:12px;height:12px;border-radius:3px;margin-right:8px}.c{display:grid;grid-template-columns:minmax(110px,230px) 1fr auto;gap:18px 16px;align-items:center}.c>div{display:contents}.c i{display:block;height:16px;padding:0;border-radius:0 4px 4px 0;min-width:2px}.c b,.r{font-variant-numeric:tabular-nums;text-align:right;white-space:nowrap}.c small{color:var(--soft);font-weight:400;font-size:14px;display:inline-block;min-width:46px}table{border-collapse:collapse;width:100%}th,td{text-align:left;padding:9px 18px 9px 0;border-bottom:1px solid var(--line);vertical-align:top}th{font-weight:500;color:var(--soft)}td:last-child,th:last-child{padding-right:0}th.r{text-align:right}.two{display:grid;gap:20px 44px}.two>*{min-width:0}@media(min-width:900px){.two.few{grid-template-columns:auto 1fr}}#t{position:fixed;pointer-events:none;background:var(--ink);color:var(--bg);padding:9px 12px;border-radius:8px;font-size:14px;line-height:1.45;white-space:pre;opacity:0;transition:opacity .12s}@media(max-width:600px){header,main{padding-left:16px;padding-right:16px}.c{display:block}.c>div{display:grid;grid-template-columns:1fr auto;gap:6px 12px;margin-bottom:18px}.c .w{grid-column:1/-1;order:1}}"""
JS = """const t=document.getElementById('t');for(const m of document.querySelectorAll('.m')){const s=e=>{const b=m.getBoundingClientRect();t.textContent=m.dataset.tip.replaceAll('|','\\n');t.style.opacity=1;t.style.left=Math.max(8,Math.min(innerWidth-t.offsetWidth-8,b.left+b.width/2-t.offsetWidth/2))+'px';t.style.top=Math.max(8,b.top-t.offsetHeight-6)+'px'};const h=()=>t.style.opacity=0;m.onpointerenter=s;m.onpointerleave=h;m.onfocus=s;m.onblur=h}addEventListener('scroll',()=>t.style.opacity=0,true)"""


def categories(moves: list[Move], income: bool) -> list[tuple[str, Decimal, int]]:
    total, count = defaultdict(Decimal), Counter()
    for m in moves:
        if (m.amount > 0) == income:
            total[m.category] += abs(m.amount)
            count[m.category] += 1
    return sorted(((k, v, count[k]) for k, v in total.items()), key=lambda x: (-x[1], x[0]))


def to_html(all_moves: list[Move], currency: str) -> str:
    e, sign = html.escape, SIGNS.get(currency, currency)
    moves = [m for m in all_moves if not m.skip] or all_moves
    plus = sum((m.amount for m in moves if m.amount > 0), Decimal(0))
    minus = -sum((m.amount for m in moves if m.amount < 0), Decimal(0))
    months = by_month(moves)
    out = [f'<!DOCTYPE html><html lang="ru"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Доходы и расходы</title><style>{CSS}</style><header><div><h1>Доходы и расходы</h1><p>{moves[0].day:%d.%m.%Y} — {moves[-1].day:%d.%m.%Y}, операций: {len(moves)}</p><div class="n"><div><b>{show(plus, sign)}</b>пришло</div><div><b>{show(minus, sign)}</b>ушло</div><div><b>{show(plus - minus, sign)}</b>{"осталось" if plus >= minus else "не хватило"}</div></div></div></header><main>']
    rows = "".join(f'<tr><td>{month_name(k)}</td><td class="r">{show(a)}</td><td class="r">{show(b)}</td><td class="r">{show(a - b)}</td></tr>' for k, (a, b) in months.items())
    out.append(f'<h2>По месяцам</h2><div class="l"><span><i class="in"></i>Доходы</span><span><i class="out"></i>Расходы</span></div><div class="two{" few" if len(months) < 8 else ""}"><div class="s">{chart(months, sign)}</div><div class="s"><table><tr><th>Месяц</th><th class="r">Доходы</th><th class="r">Расходы</th><th class="r">Остаток</th></tr>{rows}</table></div></div>')
    for title, income, css, whole in (("На что ушло", False, "out", minus), ("Откуда пришло", True, "in", plus)):
        items = categories(moves, income)
        if items:
            bars = "".join(f'<div><span>{e(name)}</span><div class="w"><i class="{css}" style="width:{float(v / items[0][1]) * 100:.1f}%"></i></div><b>{show(v, sign)} <small>{float(v / whole) * 100:.0f}%</small></b></div>' for name, v, _ in items)
            out.append(f'<h2>{title}</h2><div class="c">{bars}</div>')
    party = defaultdict(lambda: [Decimal(0), 0])
    for m in moves:
        if m.amount < 0 and (m.party or m.text):
            party[m.party or m.text][0] -= m.amount
            party[m.party or m.text][1] += 1
    top = sorted(party.items(), key=lambda x: -x[1][0])[:10]
    if top:
        out.append('<h2>Кому платили больше всего</h2><div class="s"><table><tr><th>Получатель</th><th class="r">Платежей</th><th class="r">Сумма</th></tr>' + "".join(f'<tr><td>{e(n)}</td><td class="r">{c}</td><td class="r">{show(v, sign)}</td></tr>' for n, (v, c) in top) + "</table></div>")
    unknown = sorted((m for m in moves if m.category == OTHER), key=lambda m: -abs(m.amount))
    if unknown:
        out.append(f'<h2>Без категории: {len(unknown)}</h2><p>Добавьте слово из описания в rules.toml, и эти операции разложатся сами.</p><div class="s"><table><tr><th>Дата</th><th>Операция</th><th class="r">Сумма</th></tr>' + "".join(f'<tr><td>{m.day:%d.%m.%Y}</td><td>{e(" — ".join(x for x in (m.party, m.text) if x) or "без описания")}</td><td class="r">{show(m.amount, sign)}</td></tr>' for m in unknown[:30]) + "</table></div>")
    if skipped := [m for m in all_moves if m.skip]:
        out.append(f"<p style='margin-top:40px'>Не учтено переводов между своими счетами: {len(skipped)} на {show(sum(abs(m.amount) for m in skipped), sign)}.</p>")
    out.append(f'</main><div id="t" role="status"></div><script>{JS}</script></html>')
    return "".join(out)


def to_csv(moves: list[Move]) -> str:
    out = io.StringIO()
    w = csv.writer(out, delimiter=";", lineterminator="\r\n")
    w.writerow(["Дата", "Сумма", "Категория", "Контрагент", "Описание", "Файл"])
    # текст вида «=1+1» Excel принял бы за формулу
    safe = lambda s: "'" + s if s[:1] in ("=", "+", "-", "@") else s
    for m in moves:
        w.writerow([f"{m.day:%d.%m.%Y}", str(m.amount).replace(".", ","), safe(m.category), safe(m.party), safe(m.text), safe(m.source)])
    return out.getvalue()


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(prog="bankreport", description="Отчёт о доходах и расходах по выписке банка.")
    p.add_argument("files", type=Path, nargs="+", help="выписки: .csv, .xlsx или .txt для 1С")
    p.add_argument("-r", "--rules", type=Path, default=Path(__file__).with_name("rules.toml"), help="категории (rules.toml рядом с программой)")
    p.add_argument("-o", "--output", type=Path, default=Path("отчёт.html"), help="отчёт (отчёт.html)")
    p.add_argument("--csv", type=Path, help="ещё и таблица всех операций с категориями")
    p.add_argument("--currency", default="KZT", help="валюта для подписей (KZT)")
    p.add_argument("--from", dest="start", type=day, metavar="ДАТА", help="с какого числа, например 01.12.2026")
    p.add_argument("--to", dest="end", type=day, metavar="ДАТА", help="по какое число")
    a = p.parse_args(argv)
    try:
        rules = read_rules(a.rules)
        moves, repeats = combine([read(f) for f in dict.fromkeys(a.files)])
        moves = [m for m in moves if (not a.start or m.day >= a.start) and (not a.end or m.day <= a.end)]
        if not moves:
            raise BankError("Операций не нашлось")
        classify(moves, rules)
        a.output.write_text(to_html(moves, a.currency.upper()), encoding="utf-8")
        if a.csv:
            a.csv.write_text(to_csv(moves), encoding="utf-8-sig", newline="")
    except (BankError, OSError) as e:
        print(f"Ошибка: {e}", file=sys.stderr)
        return 1
    sign = SIGNS.get(a.currency.upper(), a.currency)
    counted = [m for m in moves if not m.skip]
    print(f"Операций: {len(moves)}" + (f", повторов между файлами убрано: {repeats}" if repeats else ""))
    print(f"Пришло: {show(sum((m.amount for m in counted if m.amount > 0), Decimal(0)), sign)}\nУшло:   {show(-sum((m.amount for m in counted if m.amount < 0), Decimal(0)), sign)}\n")
    for name, total, count in categories(counted, False):
        print(f"  {name:<24}{show(total, sign):>16}  операций: {count}")
    print(f"\nБез категории: {sum(m.category == OTHER for m in moves)}\nОтчёт: {a.output}")
    return 0


if __name__ == "__main__":
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(errors="replace")  # старая консоль Windows знает не все знаки
    sys.exit(main())
