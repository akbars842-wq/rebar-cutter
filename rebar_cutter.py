# -*- coding: utf-8 -*-
"""Раскрой арматурных стержней и подсчёт отходов, версия 2.0.0.

Запуск окна:   python rebar_cutter.py
Расчёт из CLI: python rebar_cutter.py --input спецификация.xlsx --output раскрой.xlsx
Пример:        python rebar_cutter.py --sample --output раскрой_пример.xlsx
Самопроверка:  python rebar_cutter.py --selftest
Фото/скан:     python rebar_cutter.py --input фото.jpg --ocr-text распознано.txt --output раскрой.xlsx
Только стандартная библиотека + openpyxl (+ pdfplumber для импорта PDF;
Pillow + Tesseract OCR rus+eng (+ pytesseract, numpy, pillow-heif) для фото и сканов).
"""
import sys, os, csv, math, re, time, argparse
from itertools import combinations
from collections import Counter, OrderedDict

VERSION = "2.0.0"

# масса 1 пог. м, кг: ГОСТ 34028-2016 / ГОСТ 5781-82 (номинальная)
_KGM_TABLE = {3: 0.055, 4: 0.098, 5: 0.154, 5.5: 0.187, 6: 0.222, 6.5: 0.260, 7: 0.302, 8: 0.395, 9: 0.499,
              10: 0.617, 12: 0.888, 14: 1.208, 16: 1.578, 18: 1.998, 20: 2.466, 22: 2.984, 25: 3.853, 28: 4.834,
              32: 6.313, 36: 7.990, 40: 9.865, 45: 12.48, 50: 15.41, 55: 18.65, 60: 22.19, 70: 30.21, 80: 39.46}


def kgm_steel(d):
    """Масса 1 пог. м стали, кг: по таблице ГОСТ, иначе по формуле 0.006165375·d² (ρ=7850 кг/м³)."""
    try: d = round(float(d), 1)
    except Exception: return 0.0
    if d <= 0: return 0.0
    if d in _KGM_TABLE: return _KGM_TABLE[d]
    return round(0.006165375 * d * d, 4)


class _KGMDict(dict):
    """Совместим с прежним KGM: любой диаметр 3–100 мм (в т.ч. дробный) даёт массу > 0."""
    def get(self, d, default=0): v = kgm_steel(d); return v if v > 0 else default
    def __getitem__(self, d): return kgm_steel(d)
    def __contains__(self, d):
        try: return 0 < float(d) <= 100
        except Exception: return False


KGM = _KGMDict(_KGM_TABLE)
COMPOSITE_RE = re.compile(r"^(АСП|АСК|АКС|АБП|АУП|АНП)", re.I)

GOST_REF = [
    ("ГОСТ 34028-2016", "Прокат арматурный для ж/б конструкций", "А240, А400, А500, А500С, А500СП, А550СК, А600, А600С, А600К, А800, А800К, А1000; Ø6–50 (для А240 до Ø40)"),
    ("ГОСТ 5781-82", "Сталь горячекатаная для армирования (старые классы)", "А-I→А240, А-II→А300, А-III→А400, А-IV→А600, А-V→А800, А-VI→А1000; Ø6–80"),
    ("ГОСТ Р 52544-2006", "Прокат арматурный свариваемый", "А500С, В500С; Ø4–40"),
    ("ГОСТ 10884-94", "Сталь арматурная термомеханически упрочнённая", "Ат400С, Ат500С, Ат600, Ат600С, Ат600К, Ат800, Ат800К, Ат1000, Ат1000К, Ат1200; Ø6–40"),
    ("ГОСТ 6727-80", "Проволока холоднотянутая для армирования", "Вр-I (Вр1, В-I): Ø3=0.055, Ø4=0.098, Ø5=0.154 кг/м"),
    ("ГОСТ 31938-2022", "Арматура композитная полимерная", "АСП, АСК, АБП и др.: плотность не 7850 — масса из файла или справочная ≈0.0016·d² кг/м с пометкой"),
    ("ГОСТ 13840-68 / ГОСТ Р 53772-2010", "Канаты арматурные", "К-7, К-19 — масса по ГОСТ каната (из файла)"),
    ("ГОСТ 21.501-2018", "СПДС. Правила выполнения рабочей документации КЖ", "Структура спецификаций: конструкции, разделы, позиции, ВРС"),
]


def gost_for(cls, file_gost=""):
    if file_gost: return file_gost
    c = str(cls or "")
    if COMPOSITE_RE.match(c): return "ГОСТ 31938-2022"
    if re.match(r"^К-?(7|19)", c): return "ГОСТ 13840-68 / ГОСТ Р 53772-2010"
    if c.startswith("Ат"): return "ГОСТ 10884-94"
    if c in ("Вр-I", "В-I", "Вр-II", "В-II", "Вр500", "В500"): return "ГОСТ 6727-80"
    if c in ("В500С",): return "ГОСТ Р 52544-2006"
    if c == "А300": return "ГОСТ 5781-82"
    if re.match(r"^А\d", c): return "ГОСТ 34028-2016"
    return ""


def row_kgm(row):
    """кг/м для строки: композит — из массы файла (или справочно), сталь — ГОСТ/формула."""
    if COMPOSITE_RE.match(str(row.cls or "")):
        if row.mass_unit > 0 and row.length > 0 and row.unit == "шт": return row.mass_unit / (row.length / 1000.0)
        return round(0.0016 * float(row.diam) ** 2, 4)
    return kgm_steel(row.diam)


def _gkgm(g):
    return g.get("kgm") or _gkgm(g)


def _dnorm(d):
    try: f = round(float(str(d).replace(",", ".")), 1)
    except Exception: return 0
    return int(f) if f == int(f) else f


HEADERS = ["Лист (стр. PDF)", "Элемент", "Кол-во элементов", "Поз.", "Диаметр, мм", "Класс стали",
           "Длина, мм", "Кол-во на элемент", "Масса ед., кг", "Ед. (шт / пог.м)", "Примечание"]

SRC_NAME = ""
SRC_PATH = "Учебный пример (15 позиций)"


class Row:
    def __init__(self, sheet="", element="", n_elem=1, pos="", diam=0, cls="", length=0, qty=0,
                 mass_unit=0.0, unit="шт", note="", gost=""):
        self.sheet = str(sheet); self.element = str(element); self.n_elem = int(round(float(n_elem or 1)))
        self.pos = str(pos); self.diam = _dnorm(diam); self.cls = norm_class(cls)
        self.length = float(length or 0); self.qty = float(qty or 0); self.mass_unit = float(mass_unit or 0)
        u = str(unit or "шт").strip().lower().replace(" ", "")
        self.unit = "пог.м" if u.startswith("пог") or u in ("м", "мп", "м.п.") else "шт"
        self.note = str(note or ""); self.gost = str(gost or "")
        if self.unit == "шт":
            self.length = int(round(self.length)); self.qty = int(round(self.qty))

    def as_list(self):
        return [self.sheet, self.element, self.n_elem, self.pos, self.diam, self.cls, self.length,
                self.qty, self.mass_unit, self.unit, self.note]


_ROMAN = {"I": "1", "II": "2", "III": "3", "IV": "4", "V": "5", "VI": "6"}
_OLD_A = {"1": "А240", "2": "А300", "3": "А400", "4": "А600", "5": "А800", "6": "А1000"}


def norm_class(s):
    raw = str(s or "").strip()
    if not raw: return ""
    t = raw.upper().replace(" ", "").replace("‑", "-").replace("–", "-")
    if re.match(r"^B500[ABC]$", t) or re.match(r"^S\d{3}$", t): return t        # EN 10080 / латинские — как есть
    t = t.replace("A", "А").replace("C", "С").replace("K", "К").replace("B", "В").replace("P", "Р").replace("T", "Т")
    t = t.replace("АТ", "Ат").replace("ВР", "Вр")
    m = re.match(r"^А-?(VI|IV|V|III|II|I|[1-6])$", t)
    if m: return _OLD_A[_ROMAN.get(m.group(1), m.group(1))]
    m = re.match(r"^А-?(240|300|400|500|550|600|800|1000)(СП|СК|С|К)?$", t)
    if m: return "А" + m.group(1) + (m.group(2) or "")
    m = re.match(r"^Ат-?(\d{3,4})(С|К)?$", t)
    if m: return "Ат" + m.group(1) + (m.group(2) or "")
    m = re.match(r"^(Вр|В)-?(I|II|1|2)$", t)
    if m: return m.group(1) + "-" + ("I" if m.group(2) in ("I", "1") else "II")
    m = re.match(r"^(Вр|В)-?500(С)?$", t)
    if m: return m.group(1) + "500" + (m.group(2) or "")
    m = re.match(r"^К-?(7|19)$", t)
    if m: return "К-" + m.group(1)
    m = re.match(r"^(АСП|АСК|АКС|АБП|АУП|АНП)", t)
    if m: return m.group(1)
    return raw


def num(x, default=0.0):
    try:
        return float(str(x).replace(",", ".").replace("\xa0", "").strip())
    except Exception:
        return default


# ------------------------------------------------------------------ Учебный пример (15 позиций)
# (лист РД, стр. PDF, элемент, число элементов по л.5, [(поз., Ø, класс, L мм, шт., масса ед. кг)])
A5 = "А500С"; A = "А500"; A2 = "А240"
# ------------------------------------------------------------------ учебный пример (вымышленные данные)
# (лист, стр., элемент, число элементов, [(поз., Ø, класс, L мм, шт., масса ед. кг)])
A5 = "А500С"; A = "А500"; A2 = "А240"
SAMPLE_SPEC = [
 ("лист 1", 0, "Ф-1", 4, [(1,12,A5,3200,24,2.84),(2,12,A5,2800,16,2.49),(3,8,A2,2100,40,0.83),(4,16,A5,4500,12,7.1)]),
 ("лист 1", 0, "Ф-2", 2, [(1,12,A5,3600,20,3.2),(2,8,A2,1800,48,0.71),(3,20,A5,6200,10,15.29),(4,16,A5,4100,14,6.47)]),
 ("лист 2", 0, "Пл-1", 1, [(1,12,A5,5800,60,5.15),(2,12,A5,5400,55,4.8),(3,16,A5,7200,30,11.36),(4,8,A2,1400,120,0.55)]),
 ("лист 3", 0, "Б-1", 6, [(1,20,A5,8600,12,21.21),(2,16,A5,3900,18,6.15),(3,8,A2,2500,36,0.99)]),
]
SAMPLE_NOTES = [
 "Источник: учебный пример, данные вымышленные.",
 "Раскрой считается по длине стержня L из спецификации.",
]


def sample_rows():
    rows = []
    for sheet, page, el, n, items in SAMPLE_SPEC:
        for pos, d, cl, L, q, m in items:
            note = ""
            rows.append(Row("л.%s / стр.%d" % (sheet, page), el, n, pos, d, cl, L, q, m, "шт", note))
    return rows


# ------------------------------------------------------------------ ввод
def read_xlsx(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    for name in wb.sheetnames:
        if "спецификац" in name.lower(): ws = wb[name]; break
    return parse_table([list(r) for r in ws.iter_rows(values_only=True)])


def read_csv(path):
    for enc in ("utf-8-sig", "cp1251"):
        try:
            with open(path, encoding=enc, newline="") as f:
                txt = f.read()
            break
        except UnicodeDecodeError:
            continue
    delim = ";" if txt.count(";") >= txt.count(",") else ","
    return parse_table(list(csv.reader(txt.splitlines(), delimiter=delim)))


CLS_ANY = r"(?:Ат\s?-?\d{3,4}\s?[СCКK]?|[АA]\s?-?(?:1000|800|600|550|500|400|300|240)\s?(?:СП|СК|С|C|К|K)?|[АA]-?(?:VI|IV|V|III|II|I)\b|[ВB]р?-?(?:500[СC]?|II|I)\b|B500[ABC]|S\d{3}|К-?(?:7|19)\b|АСП|АСК|АКС|АБП)"
GOST_RE = re.compile(r"(ГОСТ\s?Р?\s?\d{3,5}(?:\.\d+)?[-–]\d{2,4}|СТО\s?[\d.\-]+)", re.I)


def parse_diameter_class(diameter_value, class_value=""):
    raw = str(diameter_value or "").strip()
    raw_nog = GOST_RE.sub(" ", raw)
    match = re.search(r"[ØОO∅⌀]\s*(\d{1,3}(?:[.,]\d)?)", raw_nog) or re.search(r"(\d{1,3}(?:[.,]\d)?)", re.sub(CLS_ANY, " ", raw_nog))
    diameter = _dnorm(match.group(1)) if match else _dnorm(num(raw))
    steel = str(class_value or "").strip()
    if not steel:
        m = re.search(CLS_ANY, raw_nog)
        if m: steel = m.group(0)
    return diameter, norm_class(steel)


def _clipboard_cells(line):
    if "\t" in line: return next(csv.reader([line], delimiter="\t"))
    if ";" in line: return next(csv.reader([line], delimiter=";"))
    if re.search(r"\s{2,}", line.strip()): return re.split(r"\s{2,}", line.strip())
    return line.split()


def _normalize_clipboard_headers(headers):
    out = []
    for value in headers:
        h = str(value or "").strip().lower().replace("ё", "е")
        if ("кол" in h or "колич" in h) and ("на" in h or "детал" in h):
            out.append("Кол-во на элемент")
            continue
        if ("кол" in h or "колич" in h) and ("элемент" in h or "конструкц" in h):
            out.append("Кол-во элементов")
            continue
        if "диаметр" in h or h in ("d", "ø", "⌀", "диам.", "диам"):
            out.append("Диаметр, мм")
        elif "длин" in h or h in ("l", "length", "l, мм"):
            out.append("Длина, мм")
        elif "класс" in h or "сталь" in h or h in ("class", "steel"):
            out.append("Класс стали")
        elif "лист" in h or "стр." in h:
            out.append("Лист (стр. PDF)")
        elif "элемент" in h or h in ("марка", "элемент/марка"):
            out.append("Элемент")
        elif "поз" in h or h in ("position", "pos"):
            out.append("Поз.")
        elif "масса" in h or h in ("weight", "kg"):
            out.append("Масса ед., кг")
        elif h.startswith("ед") or h in ("unit", "единица"):
            out.append("Ед. (шт / пог.м)")
        elif "примеч" in h or h in ("note", "комментарий"):
            out.append("Примечание")
        else:
            out.append(value)
    return out


def parse_clipboard_text(text):
    """Разбирает табличный текст буфера обмена с заголовком или в порядке HEADERS."""
    raw = str(text or "").strip()
    if not raw: raise ValueError("Буфер обмена пуст")
    table = [_clipboard_cells(line) for line in raw.replace("\r\n", "\n").replace("\r", "\n").split("\n") if line.strip()]
    if not table: raise ValueError("В буфере обмена нет строк")
    first = [str(x or "").strip().lower() for x in table[0]]
    has_d = any("диаметр" in x or x in ("d", "ø", "⌀", "диам.", "диам") for x in first)
    has_l = any("длин" in x or x in ("l", "length", "l, мм") for x in first)
    if has_d and has_l:
        normalized = [_normalize_clipboard_headers(table[0])] + table[1:]
        rows = parse_table(normalized)
    else:
        rows = []
        for line_no, values in enumerate(table, 1):
            values = list(values[:len(HEADERS)]) + [""] * max(0, len(HEADERS) - len(values))
            try:
                diameter, steel = parse_diameter_class(values[4], values[5])
                if diameter <= 0 or num(values[7]) <= 0: continue
                rows.append(Row(values[0], values[1], num(values[2], 1) or 1, values[3], diameter, steel,
                                num(values[6]), num(values[7]), num(values[8]), values[9] or "шт", values[10]))
            except Exception as e:
                raise ValueError("Строка буфера %d: %s" % (line_no, e))
    if not rows: raise ValueError("В буфере не найдено строк спецификации с диаметром, длиной и количеством")
    return rows


def parse_table(table):
    """Ищет строку заголовков по ключевым словам; остальные строки -> Row."""
    def idx(hdr, *keys):
        for i, h in enumerate(hdr):
            hl = str(h or "").lower().replace("ё", "е")
            if all(k in hl for k in keys): return i
        return None
    hi = None
    for i, row in enumerate(table[:30]):
        joined = " ".join(str(c or "").lower() for c in row)
        has_d = "диаметр" in joined or re.search(r"(^|[\t ;])(?:d|ø|⌀)([\t ;]|$)", joined) is not None
        has_l = "длина" in joined or re.search(r"(^|[\t ;])l([\t ;]|$)", joined) is not None
        if has_d and has_l: hi = i; break
    if hi is None: raise ValueError("Не найдена строка заголовков (нужны столбцы «Диаметр» и «Длина»)")
    h = _normalize_clipboard_headers(table[hi])
    c = dict(sheet=idx(h, "лист") if idx(h, "лист") is not None else idx(h, "стр"), el=None,
             nel=idx(h, "кол", "элемент"), pos=idx(h, "поз"), d=idx(h, "диаметр"), cl=idx(h, "класс"),
             L=idx(h, "длина"), q=idx(h, "кол", "на"), m=idx(h, "масса"), u=idx(h, "ед"), note=idx(h, "примеч"),
             g=idx(h, "обознач") if idx(h, "обознач") is not None else idx(h, "гост"))
    if c["cl"] is None: c["cl"] = idx(h, "марка", "стал") if idx(h, "марка", "стал") is not None else idx(h, "марка", "армат")
    if c["el"] is None: c["el"] = idx(h, "конструкц")
    if c["el"] is None:
        for i, x in enumerate(h):
            if str(x or "").strip().lower() in ("элемент", "марка", "марка элемента"): c["el"] = i
    if c["q"] is None:
        qidx = idx(h, "кол-во")
        if qidx != c["nel"]: c["q"] = qidx
    def get(row, key, default=""):
        i = c.get(key)
        return row[i] if i is not None and i < len(row) and row[i] not in (None, "") else default
    rows = []
    for row in table[hi + 1:]:
        if not any(x not in (None, "") for x in row): continue
        diameter, steel = parse_diameter_class(get(row, "d"), get(row, "cl"))
        quantity = num(get(row, "q"))
        if diameter <= 0 or quantity <= 0: continue
        rows.append(Row(get(row, "sheet"), get(row, "el"), num(get(row, "nel"), 1) or 1, get(row, "pos"),
                        diameter, steel, num(get(row, "L")), quantity, num(get(row, "m")),
                        get(row, "u", "шт"), get(row, "note"),
                        (GOST_RE.search(str(get(row, "g")) + " " + str(get(row, "d"))) or [""])[0]))
    return rows


PDF_RE = re.compile(r"[ØОO0∅]\s*(\d{1,3}(?:[.,]\d)?)\s*(" + CLS_ANY + r")\s*,?\s*L\s*=\s*(\d{2,5})\s*(?:мм)?\s+(\d{1,4})\s+([\d]+[.,]?\d*)")


CONS_RE = re.compile(r"^\s*(?:Спецификаци\w*\s+(?:на\s+)?)?((?:Фундамент\w*|Фм|Ф|Колонн\w*|К|Пилон\w*|Пл|Плит\w*(?:\s+перекрыти\w*|\s+покрыти\w*)?|Пм|Пп|Стен\w*|Ст|Балк\w*|Б|Ригел\w*|Р|Ростверк\w*|Лестниц\w*|ЛМ|Диафрагм\w*|Ядр\w*|Парапет\w*|Сва\w*|См|Каркас\w*|Кр|Сетк\w*|С)\s?-?[А-ЯA-Z]{0,3}\s?\d+(?:[.,]\d+)?[а-яa-z]?(?:\s?\(\S+\))?)\s*$", re.I)
SKIP_RE = re.compile(r"^\s*(итого|всего|ведомость\s+расхода|врс\b|детали\s*$|сборочные\s+единицы\s*$|материалы\s*$|документаци|стандартные\s+изделия\s*$|прочие\s+изделия\s*$|поз\.?\s+обознач)", re.I)
SPDS_RE = re.compile(r"[ØО∅⌀]\s*(\d{1,3}(?:[.,]\d)?)\s*(" + CLS_ANY + r")?[^\n]*?L\s*(?:ср)?\s*=\s*(\d{2,5})(?:\s*(?:\.\.\.|…|-|÷)\s*(\d{2,5}))?\s*(?:мм)?[\s,;]+(\d{1,5}(?:[.,]\d+)?)(?:\s*(?:шт|м\.?п\.?|п\.?м\.?|м)\.?)?(?:[\s;]+(\d+(?:[.,]\d+)?))?", re.I)
LAST_AUDIT = {"skip": [], "cons": [], "mode": "", "pages": 0, "sheets": []}


def cons_header(line):
    m = CONS_RE.match(str(line or "").strip())
    return m.group(1).strip() if m else ""


def _skip_reason(line):
    l = line.strip().lower()
    if l.startswith(("итого", "всего")): return "строка итогов"
    if "ведомость расхода" in l or re.match(r"^врс\b", l): return "ведомость расхода стали (ВРС)"
    if "поз" in l and "обознач" in l: return "строка заголовков"
    return "заголовок раздела СПДС"


def spds_lines_to_rows(lines, sheet="", note="из текста — проверить"):
    """Разбор строк СПДС КЖ (ГОСТ 21.501-2018): заголовки конструкций наследуются строками ниже,
    итоги/ВРС/разделы пропускаются с причиной, ГОСТ берётся из строки, переменная длина помечается."""
    rows = []; cur = ""
    for raw in lines:
        line = re.sub(r"\s+", " ", str(raw or "")).strip()
        if not line: continue
        h = cons_header(line)
        if h: cur = h
        if h and h not in LAST_AUDIT["cons"]: LAST_AUDIT["cons"].append(h)
        if h: continue
        if SKIP_RE.match(line):
            LAST_AUDIT["skip"].append((sheet, line[:80], _skip_reason(line))); continue
        m = SPDS_RE.search(line)
        if not m: continue
        pos = ""
        pm = re.match(r"^(?:поз\.?\s*)?(\d{1,3}[а-я]?)\s", line, re.I)
        if pm: pos = pm.group(1)
        pm2 = re.search(r"поз\.?\s*(\d{1,3}[а-я]?)", line, re.I)
        if pm2: pos = pm2.group(1)
        unit = "пог.м" if re.search(r"\d\s*(м\.?п|п\.?м|пог)", line[m.start(5):], re.I) else "шт"
        nt = note
        L = num(m.group(3))
        if m.group(4):
            L = (num(m.group(3)) + num(m.group(4))) / 2.0
            nt += "; переменная длина L=%s…%s — принята средняя, уточните" % (m.group(3), m.group(4))
        elif re.search(r"L\s*ср", line, re.I): nt += "; Lср — переменная длина"
        g = GOST_RE.search(line)
        rows.append(Row(sheet, cur, 1, pos or len(rows) + 1, num(m.group(1)), m.group(2) or "", L,
                        num(m.group(5)), num(m.group(6) or 0), unit, nt, g.group(0) if g else ""))
    return rows


def read_pdf(path, pages=None):
    """Грубый разбор текстового слоя PDF. Сканы без текста не читаются — тогда нужен Excel.
    Результат ОБЯЗАТЕЛЬНО проверять в таблице предпросмотра перед расчётом."""
    if not os.path.isfile(path):
        raise ValueError("Файл PDF не найден: " + str(path))
    try:
        import pdfplumber
    except ImportError:
        raise ValueError("Для импорта PDF нужен установленный pdfplumber; используйте Excel или CSV.")
    rows = []; seen_text = False
    with pdfplumber.open(path) as pdf:
        for pn, pg in enumerate(pdf.pages, 1):
            if pages and pn not in pages: continue
            t = pg.extract_text() or ""
            if t.strip(): seen_text = True
            m = re.search(r"Спецификаци\w*\s+на\s+(\S+)", t)
            el = m.group(1) if m else ""
            for ln in t.splitlines():
                for mm in PDF_RE.finditer(ln):
                    rows.append(Row("стр.%d" % pn, el, 1, len(rows) + 1, num(mm.group(1)), mm.group(2),
                                    int(mm.group(3)), int(mm.group(4)), num(mm.group(5)), "шт", "из PDF — проверить"))
    if not rows:
        LAST_AUDIT["mode"] = "PDF: разбор строк СПДС"
        with pdfplumber.open(path) as pdf:
            for pn, pg in enumerate(pdf.pages, 1):
                if pages and pn not in pages: continue
                rows += spds_lines_to_rows((pg.extract_text() or "").splitlines(), "стр.%d" % pn, "из PDF — проверить")
    if not rows and seen_text:
        try:
            with pdfplumber.open(path) as pdf:
                txt = "\n".join((pg.extract_text() or "") for pn, pg in enumerate(pdf.pages, 1) if not pages or pn in pages)
            rows = parse_ocr_text(txt, sheet="PDF текст")
        except Exception:
            rows = []
    if not rows:
        raise ValueError("В PDF не найдено строк вида «Ø12А500С, L=2750 мм  13  2.45» "
                         + ("(текстовый слой есть, но формат другой)." if seen_text else "(PDF — скан без текстового слоя; используйте Excel)."))
    return rows


def load_any(path):
    ext = os.path.splitext(path)[1].lower()
    LAST_AUDIT.update(skip=[], cons=[], mode="", pages=0, sheets=[]); del PAGE_LOG[:]
    if ext in (".xlsx", ".xlsm"):
        try:
            rows = read_xlsx(path); LAST_AUDIT["mode"] = "Excel: таблица по заголовкам"; return rows
        except ValueError:
            import openpyxl
            wb = openpyxl.load_workbook(path, data_only=True); rows = []
            for name in wb.sheetnames:
                lines = ["  ".join(str(x) for x in r if x not in (None, "")) for r in wb[name].iter_rows(values_only=True)]
                got = spds_lines_to_rows(lines, name, "из текста строки Excel — проверить")
                if got: LAST_AUDIT["sheets"].append(name); rows += got
            if rows: LAST_AUDIT["mode"] = "Excel: разбор строк СПДС"; return rows
            raise
    if ext in (".csv", ".txt"): return read_csv(path)
    if ext == ".pdf":
        try:
            return read_pdf_hybrid(path)
        except ValueError:
            if not _pdf_has_text(path): return read_image(path)   # скан без текстового слоя → OCR
            print("В текстовом слое PDF спецификация не найдена — запускаю распознавание страниц как изображений (OCR)…")
            LAST_AUDIT["mode"] = "PDF: OCR страниц (текстовый слой без спецификации)"
            return read_image(path)
    if ext in IMAGE_EXT: return read_image(path)
    raise ValueError("Неизвестный формат: " + ext)


def kerf_int(kerf, warn=None):
    """Ядро Python-версии считает в целых мм: дробный рез округляется ВВЕРХ (с запасом) с предупреждением."""
    k = float(kerf)
    if k < 0: raise ValueError("Рез не может быть отрицательным")
    if abs(k - round(k)) < 1e-9: return int(round(k))
    up = int(math.ceil(k))
    if warn: warn("Рез %s мм округлён вверх до %d мм: Python-версия считает в целых миллиметрах (с запасом)." % (("%g" % k).replace(".", ","), up))
    return up


def ocr_preview_dialog(root, text, source, on_apply, get_current=lambda: []):
    """Окно предпросмотра OCR: правка текста, «Переразобрать», замечания по строкам, применить/добавить."""
    import tkinter as tk
    from tkinter import ttk, messagebox
    win = tk.Toplevel(root)
    win.title("Распознанная спецификация — проверьте перед применением")
    win.geometry("1100x720")
    ttk.Label(win, text="Распознанный текст (можно поправить и нажать «Переразобрать текст»): " + os.path.basename(source)).pack(anchor="w", padx=8, pady=(8, 2))
    txt = tk.Text(win, height=12, wrap="none", font=("Consolas", 10))
    txt.pack(fill="both", padx=8)
    txt.insert("1.0", text)
    cols = ("Поз.", "Элемент", "Ø, мм", "Класс", "Длина, мм", "Кол-во", "Замечания")
    tv = ttk.Treeview(win, columns=cols, show="headings", height=14)
    for c, wd in zip(cols, (60, 110, 60, 90, 100, 80, 440)):
        tv.heading(c, text=c); tv.column(c, width=wd, anchor="center")
    tv.tag_configure("warn", background="#ffe2b8")
    tv.pack(fill="both", expand=True, padx=8, pady=6)
    info = ttk.Label(win, text="")
    info.pack(anchor="w", padx=8)
    state = {"rows": []}
    def reparse():
        rows = parse_ocr_text(txt.get("1.0", "end"), sheet="OCR " + os.path.basename(source))
        state["rows"] = rows
        tv.delete(*tv.get_children()); nw = 0
        for r in rows:
            w = ocr_warnings(r); nw += 1 if w else 0
            tv.insert("", "end", values=[r.pos, r.element, r.diam, r.cls, r.length, r.qty, "; ".join(w)], tags=("warn",) if w else ())
        info.configure(text="Распознано позиций: %d, с замечаниями: %d. Сверьте с исходным документом." % (len(rows), nw))
        return rows
    def apply(append):
        rows = state["rows"]
        if not rows:
            messagebox.showwarning("OCR", "Нет распознанных позиций — поправьте текст и нажмите «Переразобрать текст».", parent=win)
            return None
        rows = (list(get_current()) + list(rows)) if append else list(rows)
        on_apply(rows)
        win.destroy()
        return rows
    bar = ttk.Frame(win)
    bar.pack(fill="x", padx=8, pady=8)
    ttk.Button(bar, text="Переразобрать текст", command=reparse).pack(side="left", padx=3)
    ttk.Button(bar, text="Применить (заменить спецификацию)", command=lambda: apply(False)).pack(side="left", padx=3)
    ttk.Button(bar, text="Добавить к текущей", command=lambda: apply(True)).pack(side="left", padx=3)
    ttk.Button(bar, text="Отмена", command=win.destroy).pack(side="right", padx=3)
    reparse()
    return {"win": win, "text": txt, "tree": tv, "reparse": reparse, "apply": apply, "state": state, "info": info}


# ------------------------------------------------------------------ импорт изображений и сканов (OCR)
# Tesseract OCR (rus+eng). Путь к tesseract.exe ищется: переменная REBAR_TESSERACT, PATH,
# C:\Program Files\Tesseract-OCR\tesseract.exe. Языковые данные: REBAR_TESSDATA или папка
# tessdata рядом с программой (rus.traineddata + eng.traineddata), иначе — стандартная папка Tesseract.
# Результат распознавания ВСЕГДА проверять в предпросмотре перед расчётом.
OCR_STD = [6, 8, 10, 12, 14, 16, 18, 20, 22, 25, 28, 32, 36, 40]
OCR_CLS = ["240", "300", "400", "500", "600"]
IMAGE_EXT = (".png", ".jpg", ".jpeg", ".webp", ".gif", ".bmp", ".tif", ".tiff", ".heic", ".heif")
_HERE = os.path.dirname(os.path.abspath(__file__))
_CLASS_RE = re.compile(r"^[АВ](240|300|400|500|600)[СВ]?$")


def _rnd(x):
    return int(math.floor(float(x) + 0.5))


def _ocr_num(x):
    try:
        return float(str(x).replace(",", "."))
    except ValueError:
        return 0.0


def ocr_fix_digits(t):
    t = re.sub(r"[OоОoQ]", "0", str(t)); t = re.sub(r"[SЅs]", "5", t); t = re.sub(r"[Зз]", "3", t)
    return re.sub(r"[Il|!]", "1", t.replace("б", "6"))


def _canon_class(L, D, S):
    d = ocr_fix_digits(D)
    if d not in OCR_CLS: return None
    return ("В" if re.search(r"[BВвb]", L) else "А") + d + (("С" if re.search(r"[CСcс]", S) else "В") if S else "")


def ocr_norm_line(s):
    """Нормализация строки OCR: Ø/Ф/d → Ø, классы А500С (лат./кир.), L=, мусорные символы."""
    s = "" if s is None else str(s)
    s = re.sub(r"[|¦\[\]{}]", " ", s); s = re.sub(r"[\u00a0\t]", " ", s); s = re.sub(r"[—–]", "-", s)
    s = re.sub(r"[Øø⌀∅@]\s?(?=[0-9OоОЗIl])", "Ø", s)
    s = re.sub(r"(^|[^A-Za-zА-Яа-яЁё0-9-])[Фф]\s?(?=[0-9OоЗ]{1,2}(?![0-9-]))", r"\1Ø", s)
    s = re.sub(r"(^|[^A-Za-zА-Яа-яЁё0-9])[dD]\s?(?=[0-9]{1,2}(?![0-9]))", r"\1Ø", s)
    s = re.sub(r"(Ø[0-9OоЗIl]{1,2})(?=[A-Za-zА-Яа-я])", r"\1 ", s)
    s = re.sub(r"([AАaаBВ])[SЅ]\s?(?=[0-9OоО]{3}(?:[CСcсBВ]|\s|$))", r"\1", s)   # AS500C → A500C
    s = re.sub(r"(\d)([AАBВ][0-9OоОЗS]{3})", r"\1 \2", s)
    def cls(m):
        c = _canon_class(m.group(2), m.group(3), m.group(4) or "")
        return m.group(1) + " " + c + " " if c else m.group(0)
    s = re.sub(r"(^|[^0-9A-Za-zА-Яа-яЁё])([AАaаBВ])\s?-?\s?([0-9OоОoSЅЗз]{3})\s?([CСcсBВ])?(?=$|[^0-9A-Za-zА-Яа-яЁё])", cls, s)
    s = re.sub(r"(^|[^A-Za-zА-Яа-яЁё])[LlІ]\s*[=:]\s*", r"\1L=", s)
    s = re.sub(r"(^|\s)[Il!](?=\s|$)", r"\1", s)
    s = re.sub(r"(^|\s)[aа@](?=\d{1,2}(\s|$))", r"\1Ø", s)
    return re.sub(r"\s+", " ", s).strip()


def ocr_fix_diam(cell):
    """Ячейка диаметра перед классом с ошибками OCR: G12/@20/012 → 12, 212/916/6012 → 12/16, 98 → 8."""
    m = re.match(r"^[^\d\s]{0,2}(\d{1,4})$", ocr_fix_digits(str(cell).strip()))
    if not m: return None
    d = m.group(1)
    for cand in (d, d[-2:], d[-1:]):
        if cand and int(cand) in OCR_STD and (cand == d or len(d) > len(cand)): return int(cand)
    return None


def _ocr_tok(t):
    r = _ocr_tok0(t); r["x"] = t
    return r


def _ocr_tok0(t):
    x = re.sub(r"^[,;:]+|[,;:]+$", "", t)
    m = re.match(r"^Ø([0-9OоОЗзIl]{1,2})$", x)
    if m: return {"k": "d", "v": int(ocr_fix_digits(m.group(1)))}
    m = re.match(r"^L=([0-9OоОЗз.,]+?)[.,]?(мм|mm|м|m)?$", x)
    if m: return {"k": "L", "v": _ocr_num(ocr_fix_digits(m.group(1))), "u": "m" if m.group(2) in ("м", "m") else ""}
    if _CLASS_RE.match(x): return {"k": "c", "v": x}
    if re.match(r"^(мм|mm)\.?$", x, re.I): return {"k": "u", "v": "mm"}
    if re.match(r"^(м|m)\.?$", x): return {"k": "u", "v": "m"}
    if re.match(r"^шт\.?$", x, re.I): return {"k": "u", "v": "pcs"}
    if re.search(r"[0-9]", x):
        m = re.match(r"^([0-9OоОoЗзSIl.,]+?)(мм|mm|м|шт)?\.?$", x)
        if m:
            f = re.sub(r"[.,]$", "", ocr_fix_digits(m.group(1)))
            if re.match(r"^\d+([.,]\d+)?$", f):
                u = m.group(2)
                return {"k": "n", "raw": f, "v": _ocr_num(f), "int": not re.search(r"[.,]", f),
                        "u": "m" if u == "м" else "pcs" if u == "шт" else ("mm" if u else "")}
    if re.match(r"^[А-ЯA-Z][А-Яа-яA-Za-z]{0,3}-?\d+(?:[.,]\d+)?[а-яa-z]?$", x): return {"k": "e", "v": x}
    return {"k": "w", "v": x}


def _ocr_parse_row(line, ctx):
    T = [_ocr_tok(t) for t in line.split(" ") if t]
    ci = next((i for i, t in enumerate(T) if t["k"] == "c"), -1)
    di = next((i for i, t in enumerate(T) if t["k"] == "d" and t["v"] in OCR_STD), -1)
    if di < 0: di = next((i for i, t in enumerate(T) if t["k"] == "d"), -1)
    if di < 0 and ci > 0 and T[ci - 1]["k"] in ("n", "w", "e"):
        fixed = ocr_fix_diam(T[ci - 1]["x"])   # Ø прочитан как лишний символ: 916 → 16, G12 → 12
        if fixed is not None:
            di = ci - 1; T[di] = {"k": "d", "v": fixed, "x": T[ci - 1]["x"]}
    if di < 0: return None
    nums = []; Lt = None
    for i in range(di + 1, len(T)):
        t = T[i]
        if t["k"] == "L":
            if not Lt: Lt = {"v": t["v"], "u": t["u"], "i": i}
            continue
        if t["k"] == "n":
            u = t["u"]
            if not u and i + 1 < len(T) and T[i + 1]["k"] == "u": u = T[i + 1]["v"]
            nums.append({"v": t["v"], "int": t["int"], "u": u, "i": i})
    length = qty = mass = 0
    if Lt:
        length = Lt["v"]
        if Lt["u"] == "m" or (ctx["lenM"] and length < 100): length *= 1000
        rest = [n for n in nums if n["i"] > Lt["i"]] or nums
    else:
        rest = list(nums)
        if rest:
            n0 = rest.pop(0); length = n0["v"]
            if n0["u"] == "m" or (ctx["lenM"] and length < 100) or (not n0["int"] and length < 30): length *= 1000
    qi = next((i for i, n in enumerate(rest) if n["int"] and n["u"] != "m"), -1)
    if qi >= 0:
        qty = rest[qi]["v"]
        if qi + 1 < len(rest): mass = rest[qi + 1]["v"]
    pos = el = ""
    for i in range(di):
        t = T[i]
        if t["k"] == "n" and t["int"] and not pos and t["v"] < 10000: pos = str(int(t["v"]))
        if t["k"] == "e": el = t["v"]
    return dict(pos=pos, element=el, diam=int(T[di]["v"]), cls=T[ci]["v"] if ci >= 0 else "",
                length=_rnd(length), qty=_rnd(qty), mass=mass)


def ocr_warnings(row):
    """Подозрительные строки для предпросмотра."""
    w = []
    if int(row.diam) not in OCR_STD: w.append("нестандартный диаметр Ø%s" % row.diam)
    if float(row.length) > 12000: w.append("длина > 12000 мм")
    if float(row.length) < 100: w.append("слишком малая длина")
    if not float(row.qty) > 0: w.append("кол-во = 0")
    if not row.cls: w.append("класс не распознан")
    return w


def parse_ocr_text(text, sheet="OCR"):
    """Текст OCR → строки Row (устойчивый разбор: строки + табличный путь по табуляциям)."""
    lines = text if isinstance(text, list) else str(text or "").splitlines()
    ctx = {"lenM": False, "el": ""}; found = []
    for raw in lines:
        line = ocr_norm_line(raw)
        if not line: continue
        low = line.lower()
        if "длин" in low: ctx["lenM"] = "мм" not in low and re.search(r"[\s,(]м(?![а-яa-z])", low) is not None
        h = re.search(r"(спецификаци[а-я]*\s+на|элемент|марка)\s*[:№]?\s*([А-ЯA-Z][А-Яа-яA-Za-z]{0,3}-?\d+(?:[.,]\d+)?)", line, re.I)
        r = _ocr_parse_row(line, ctx)
        if r and r["length"] > 0:
            if r["element"]: ctx["el"] = r["element"]
            else: r["element"] = ctx["el"]
            found.append(r)
        elif h and not r:
            ctx["el"] = h.group(2)
    rows = [Row(sheet, r["element"], 1, r["pos"] or str(i + 1), r["diam"], r["cls"], r["length"], r["qty"],
                r["mass"] or 0, "шт", "OCR — проверить") for i, r in enumerate(found)]
    if any("\t" in str(l) for l in lines):
        table = []
        for l in lines:
            c = str(l).split("\t")
            for q in range(1, len(c)):
                if _CLASS_RE.match(ocr_norm_line(c[q])):
                    fx = ocr_fix_diam(c[q - 1])
                    if fx is not None: c[q - 1] = str(fx)
                    c[q] = ocr_norm_line(c[q])
            table.append(c)
        try:
            trows = parse_table(table)
        except Exception:
            trows = []
        good = lambda rs: sum(1 for r in rs if not ocr_warnings(r))
        if good(trows) > good(rows):
            for r in trows: r.note = "OCR — проверить"
            rows = trows
    return rows


def find_tesseract():
    import shutil
    for c in (os.environ.get("REBAR_TESSERACT"), shutil.which("tesseract"),
              r"C:\Program Files\Tesseract-OCR\tesseract.exe", r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
              os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Tesseract-OCR", "tesseract.exe"),
              "/usr/bin/tesseract", "/usr/local/bin/tesseract", "/opt/homebrew/bin/tesseract"):
        if c and os.path.isfile(c): return c
    return None


def find_tessdata(lang="rus+eng"):
    need = [x + ".traineddata" for x in lang.split("+")]
    for d in (os.environ.get("REBAR_TESSDATA"), os.path.join(_HERE, "tessdata")):
        if d and all(os.path.isfile(os.path.join(d, n)) for n in need): return d
    return None


def _ocr_prep(img):
    """Pillow: поворот по EXIF, белый фон, оттенки серого, масштаб, контраст, удаление линий таблицы."""
    from PIL import Image, ImageOps, ImageFilter
    try: img = ImageOps.exif_transpose(img)
    except Exception: pass
    if img.mode in ("RGBA", "LA", "P", "PA"):
        img = img.convert("RGBA"); bg = Image.new("RGBA", img.size, (255, 255, 255, 255))
        img = Image.alpha_composite(bg, img)
    g = img.convert("L")
    w, h = g.size
    scale = min(max(1800.0, min(3500.0, float(w))) / w, (8e6 / float(w * h)) ** 0.5)
    if abs(scale - 1) > 0.05:
        g = g.resize((max(1, _rnd(w * scale)), max(1, _rnd(h * scale))), Image.LANCZOS)
    g = ImageOps.autocontrast(g, cutoff=2)
    g = g.filter(ImageFilter.MedianFilter(3))
    try:
        import numpy as np
        a = np.array(g); dark = a < 150; H, W = dark.shape
        kill = np.zeros_like(dark)
        for arr, L, out in ((dark, max(60, _rnd(W * 0.035)), kill), (dark.T, max(60, _rnd(H * 0.035)), kill.T)):
            cs = np.concatenate([np.zeros((arr.shape[0], 1), np.int32), np.cumsum(arr, axis=1, dtype=np.int32)], axis=1)
            if arr.shape[1] < L: continue
            full = (cs[:, L:] - cs[:, :-L]) == L            # окно длиной L целиком тёмное
            cf = np.concatenate([np.zeros((full.shape[0], 1), np.int32), np.cumsum(full, axis=1, dtype=np.int32)], axis=1)
            idx = np.arange(arr.shape[1])
            lo = np.clip(idx - L + 1, 0, full.shape[1]); hi = np.clip(idx + 1, 0, full.shape[1])
            out |= (cf[:, hi] - cf[:, lo]) > 0
        k = kill.copy()
        k[1:, :] |= kill[:-1, :]; k[:-1, :] |= kill[1:, :]; k[:, 1:] |= kill[:, :-1]; k[:, :-1] |= kill[:, 1:]
        a[k] = 255
        g = Image.fromarray(a)
    except ImportError:
        pass
    return g


def _ocr_words_to_lines(data):
    """TSV Tesseract → строки; большой промежуток между словами → табуляция (колонки таблицы)."""
    groups = OrderedDict()
    for i, txt in enumerate(data["text"]):
        txt = str(txt or "").strip()
        if not txt or int(float(data["conf"][i])) < 0: continue
        key = (data["page_num"][i], data["block_num"][i], data["par_num"][i], data["line_num"][i])
        groups.setdefault(key, []).append((int(data["left"][i]), int(data["width"][i]), int(data["height"][i]), txt))
    lines = []
    for words in groups.values():
        words.sort()
        hgt = sorted(w[2] for w in words)[len(words) // 2] or 10
        out = words[0][3]
        for prev, cur in zip(words, words[1:]):
            gap = cur[0] - (prev[0] + prev[1])
            out += ("\t" if gap > max(1.5 * hgt, 25) else " ") + cur[3]
        lines.append(out)
    return lines


def ocr_image(img, lang="rus+eng"):
    """Распознаёт одно изображение PIL; возвращает список строк."""
    exe = find_tesseract()
    if not exe:
        raise ValueError("Не найден Tesseract OCR. Установите его (https://github.com/UB-Mannheim/tesseract/wiki) "
                         "или укажите путь к tesseract.exe в переменной REBAR_TESSERACT.")
    tessdata = find_tessdata(lang)
    if tessdata is None and "rus" in lang:
        import subprocess
        langs = subprocess.run([exe, "--list-langs"], capture_output=True, text=True, errors="replace").stdout
        if "rus" not in langs.split():
            raise ValueError("Нет русского языка для Tesseract. Положите rus.traineddata и eng.traineddata в папку "
                             + os.path.join(_HERE, "tessdata") + " (из github.com/tesseract-ocr/tessdata).")
    prepared = _ocr_prep(img)
    args = ["--psm", "6", "-c", "preserve_interword_spaces=1"]
    try:
        import pytesseract
        pytesseract.pytesseract.tesseract_cmd = exe
        if tessdata: os.environ["TESSDATA_PREFIX"] = tessdata   # путь с пробелами/кириллицей — без кавычек в config
        data = pytesseract.image_to_data(prepared, lang=lang, config=" ".join(args), output_type=pytesseract.Output.DICT)
    except ImportError:
        import subprocess, tempfile
        fd, tmp = tempfile.mkstemp(suffix=".png"); os.close(fd)
        try:
            prepared.save(tmp)
            cmd = [exe, tmp, "stdout", "-l", lang] + (["--tessdata-dir", tessdata] if tessdata else []) + args + ["tsv"]
            p = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
            if p.returncode != 0: raise ValueError("Tesseract завершился с ошибкой: " + p.stderr.strip()[-400:])
        finally:
            os.remove(tmp)
        rows = list(csv.reader(p.stdout.splitlines(), delimiter="\t", quoting=csv.QUOTE_NONE))
        hdr = rows[0]; data = {k: [] for k in hdr}
        for r in rows[1:]:
            r = r + [""] * (len(hdr) - len(r))
            for k, v in zip(hdr, r): data[k].append(v)
    return _ocr_words_to_lines(data)


def open_image_pages(path):
    """Все страницы изображения (TIFF — многостраничный; HEIC/HEIF — при установленном pillow-heif)."""
    from PIL import Image, ImageSequence
    ext = os.path.splitext(path)[1].lower()
    if ext in (".heic", ".heif"):
        try:
            import pillow_heif
            pillow_heif.register_heif_opener()
        except ImportError:
            raise ValueError("Для фото HEIC/HEIF с iPhone нужен пакет pillow-heif: pip install pillow-heif. "
                             "Или сохраните фото как JPEG (на iPhone: Настройки → Камера → Форматы → «Наиболее совместимый»).")
    im = Image.open(path)
    pages = [fr.copy() for fr in ImageSequence.Iterator(im)] if ext in (".tif", ".tiff") else [im.copy()]
    if ext == ".gif": pages = [pages[0].convert("RGBA")]
    return pages


def render_pdf_pages(path, pages=None, max_pages=None):
    """Скан-PDF → изображения страниц (pypdfium2, ставится вместе с pdfplumber)."""
    try:
        import pypdfium2 as pdfium
    except ImportError:
        raise ValueError("Для распознавания скан-PDF нужен pypdfium2 (pip install pdfplumber) — или сохраните страницы как PNG/JPG.")
    doc = pdfium.PdfDocument(path); out = []
    try:
        for i in range(len(doc)):
            if pages and (i + 1) not in pages: continue
            if max_pages and len(out) >= max_pages: break
            page = doc[i]; w = page.get_width() or 595
            scale = max(1.5, min(4.0, 2200.0 / w))
            out.append(page.render(scale=scale).to_pil())
    finally:
        doc.close()
    return out


def ocr_file_text(path, pages=None, lang="rus+eng"):
    """Файл изображения или скан-PDF → распознанный текст (строки; колонки через табуляцию)."""
    if not os.path.isfile(path): raise ValueError("Файл не найден: " + str(path))
    ext = os.path.splitext(path)[1].lower()
    images = render_pdf_pages(path, pages) if ext == ".pdf" else open_image_pages(path)
    lines = []
    for n, im in enumerate(images, 1):
        lines.extend(ocr_image(im, lang))
    return "\n".join(lines)


def read_image(path, pages=None):
    rows = parse_ocr_text(ocr_file_text(path, pages), sheet="OCR " + os.path.basename(path))
    if not rows: raise ValueError("Распознавание завершено, но строк спецификации не найдено. Проверьте качество снимка.")
    return rows


def _pdf_has_text(path):
    try:
        import pdfplumber
        with pdfplumber.open(path) as pdf:
            return any((pg.extract_text() or "").strip() for pg in pdf.pages)
    except Exception:
        return True


# ------------------------------------------------------------------ ядро раскроя

# ------------------------------------------------------------------ v4: постраничный гибридный разбор PDF
STD_DIAMS = (3, 4, 5, 6, 8, 10, 12, 14, 16, 18, 20, 22, 25, 28, 32, 36, 40, 45, 50, 55, 60, 70, 80)
SPDS_OCR_RE = re.compile(r"(?:^|[\s|‚,_—\-])(\d{1,3})[\s|‚,_—\-]*(?:ГОСТ|TOCT|ТОСТ|OCT|ОСТ|ГОCT|FOCT)\s*Р?\s*\d{4,5}\s*[-–]\s*\d{2,4}[\s|]*([^\s|,]{3,12}(?:\s?[СCсc])?)\s*,?\s*L\s*[=\-:]\s*(\d{2,5})\s*(?:мм|MM)?[\s|.,;)]*(\d{1,4})\b[\s|.,;)]*(\d+[.,]\d+)?", re.I)
PAGE_LOG = []


def ocr_diam_class(tok):
    """«984240» → (8, А240); «9124500» → (12, А500); «012A500C» → (12, А500С); «914А500С» → (14, А500С)."""
    t = str(tok).strip().replace(" ", "")
    m = re.match(r"^(.*?)([AАaа4ВвB8]?)(240|300|400|500|550|600|800|1000)([СCсcКK]|СП|СК)?$", t)
    if not m: return None
    rest = m.group(1); suf = (m.group(4) or "").upper().replace("C", "С").replace("K", "К")
    letter = m.group(2)
    cls = ("В" if letter in ("В", "в", "B") and m.group(3) == "500" else "А") + m.group(3) + suf
    rest = re.sub(r"^[ØОOо@∅⌀]", "", rest)
    if not re.match(r"^\d{1,3}$", rest): return None
    d = int(rest)
    if len(rest) >= 2 and d not in STD_DIAMS and int(rest[1:]) in STD_DIAMS: d = int(rest[1:])
    elif len(rest) == 3 and int(rest[1:]) in STD_DIAMS: d = int(rest[1:])
    if d <= 0 or d > 100: return None
    return d, norm_class(cls)


def spds_ocr_rows(lines, sheet, element=""):
    """Строки спецификации СПДС «Поз. | ГОСТ … | ØdКласс, L=… мм | Кол. | Масса» в OCR/тексте листа,
    в том числе когда слева в той же строке оказался шум чертежа (многоколоночный лист А3/А1)."""
    rows = []; rest = []
    for raw in lines:
        line = str(raw or "")
        m = SPDS_OCR_RE.search(line)
        dc = ocr_diam_class(m.group(2)) if m else None
        if not dc:
            rest.append(line); continue
        g = GOST_RE.search(line.replace("TOCT", "ГОСТ").replace("ТОСТ", "ГОСТ"))
        rows.append(Row(sheet, element, 1, m.group(1), dc[0], dc[1], int(m.group(3)), int(m.group(4)),
                        num(m.group(5) or 0), "шт", "PDF/OCR — проверить", g.group(0) if g else "ГОСТ 34028-2016"))
    return rows, rest


_CONS_PREFIX = r"(Фбм|Фм|ФМ|Цп|ЦП|Пр|Пм|Пп|Фб|Ст|Кл|Бм|Б|К|Р|П|С|Ф)"


def fix_cons_code(s):
    s = str(s or "").strip()
    m = re.match(_CONS_PREFIX + r"\s*-?\s*([0-9бБ?ЗзОоIl|!]{1,3}(?:[.,][0-9бЗзОо?]{1,2})?)([аa])?", s)
    if not m: return ""
    tr = str.maketrans({"б": "6", "Б": "6", "?": "7", "З": "3", "з": "3", "О": "0", "о": "0", "I": "1", "l": "1", "|": "1", "!": "1", ",": "."})
    pre = m.group(1); pre = {"ФМ": "Фм", "ЦП": "Цп"}.get(pre, pre)
    return pre + m.group(2).translate(tr) + ("а" if m.group(3) else "")


def page_title_cons(text):
    """Марка конструкции листа: «Спецификация на Фм1» (без ссылок «… см. л. 12»), иначе из штампа."""
    for l in str(text or "").splitlines():
        if re.search(r"см\.|cм\.|cM\.|см\s|лист\s*\d", l, re.I): continue
        m = re.search(r"Спецификаци\w*\s+(?:элементов\s+)?(?:на|ha|Ha|нa|Нa)\s+(.{2,40})", l)
        if m:
            codes = [fix_cons_code(x) for x in re.split(r"[,;\t|]+", m.group(1))]
            codes = [c for c in codes if c]
            if codes: return ", ".join(codes[:3])
    for l in str(text or "").splitlines():
        m = re.search(r"(Фундамент\w*|Ростверк\w*|Колонн\w*|Плит\w*|Стен\w*|Балк\w*|Пилон\w*|Цокол\w*)\s+([^\t|]{2,12})", l)
        if m:
            c = fix_cons_code(m.group(2))
            if c: return c
    return ""


def parse_page_text(lines, page_no, element=""):
    lines = list(lines)
    title = element or page_title_cons("\n".join(lines))
    a, rest = spds_ocr_rows(lines, "стр.%d" % page_no, title)
    b = [r for r in (parse_ocr_text(rest, sheet="стр.%d" % page_no) if rest else []) if r.cls and r.length >= 100 and r.qty > 0]
    for r in b:
        if not r.element: r.element = title
    rows = [r for r in a + b if r.diam > 0 and r.length > 0 and r.qty > 0]
    for r in rows:
        if not r.element: r.element = "стр.%d" % page_no
    return rows


def _render_page(path, pn):
    """Страница PDF → изображение: 300 dpi для А4, 220 dpi для листов крупнее (текст таблиц ≥ 20 px)."""
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(path)
    try:
        pg = doc[pn - 1]; w, h = pg.get_size()
        return pg.render(scale=(300 if max(w, h) < 1300 else 220) / 72.0).to_pil()
    finally:
        doc.close()


def read_pdf_hybrid(path, pages=None, ocr=True, progress=print):
    """Читает ВСЕ страницы PDF: текстовый слой постранично; страницы без строк спецификации
    (векторный «текст-кривые», скан, пустой слой) распознаются OCR. Итог по каждой странице — в PAGE_LOG."""
    del PAGE_LOG[:]
    if not os.path.isfile(path): raise ValueError("Файл PDF не найден: " + str(path))
    try:
        import pdfplumber
    except ImportError:
        raise ValueError("Для импорта PDF нужен установленный pdfplumber; используйте Excel или CSV.")
    rows = []; need = []; texts = {}; scan_pages = {}
    with pdfplumber.open(path) as pdf:
        total = len(pdf.pages)
        for pn, pg in enumerate(pdf.pages, 1):
            if pages and pn not in pages: continue
            t = pg.extract_text() or ""; texts[pn] = t
            got = []
            for ln in t.splitlines():
                for mm in PDF_RE.finditer(ln):
                    got.append(Row("стр.%d" % pn, page_title_cons(t), 1, len(got) + 1, num(mm.group(1)), mm.group(2),
                                   int(mm.group(3)), int(mm.group(4)), num(mm.group(5)), "шт", "из PDF — проверить"))
            if not got: got = spds_lines_to_rows(t.splitlines(), "стр.%d" % pn, "из PDF — проверить")
            if not got and t.strip(): got = [r for r in parse_page_text(t.splitlines(), pn) if r.cls]
            has_img = bool(getattr(pg, "images", None))
            if has_img and got and ocr: scan_pages[pn] = got; got = []   # скан со скрытым OCR-слоем: сравним с собственным OCR
            chars = len(re.sub(r"\s", "", t))
            if got:
                for r in got:
                    if not r.element: r.element = page_title_cons(t) or "стр.%d" % pn
                rows += got; PAGE_LOG.append((pn, "текст", len(got), sorted({r.element for r in got})))
            elif chars < 200 or has_img or re.search(r"спецификац", t, re.I):
                need.append(pn)
            else:
                PAGE_LOG.append((pn, "текст, нет спецификации", 0, []))
    if need and ocr:
        progress("Текстовый слой: строк %d. Страниц без текста спецификации: %d из %d — распознаю OCR…" % (len(rows), len(need), total))
        imgs = None
        for k, pn in enumerate(need, 1):
            progress("  OCR: стр. %d (%d из %d)…" % (pn, k, len(need)))
            try:
                img = _render_page(path, pn)
                got = parse_page_text(ocr_image(img), pn)
                if pn in scan_pages and len(scan_pages[pn]) > len(got):
                    got = scan_pages[pn]; rows += got
                    PAGE_LOG.append((pn, "текст (скрытый слой скана)", len(got), sorted({r.element for r in got}))); continue
            except Exception as e:
                PAGE_LOG.append((pn, "OCR: ошибка " + str(e)[:80], 0, [])); continue
            rows += got
            PAGE_LOG.append((pn, "OCR" if got else "OCR, нет спецификации", len(got), sorted({r.element for r in got})))
    elif need:
        for pn in need: PAGE_LOG.append((pn, "нужен OCR (отключён)", 0, []))
    PAGE_LOG.sort(key=lambda x: x[0])
    LAST_AUDIT["pages"] = total
    LAST_AUDIT["mode"] = "PDF: постраничный гибридный разбор (текст + OCR)"
    rows.sort(key=lambda r: int(re.sub(r"\D", "", r.sheet) or 0))
    if not rows:
        raise ValueError("В PDF (страниц: %d) не найдено строк спецификации ни в текстовом слое, ни после OCR." % total)
    return rows


def page_log_text():
    if not PAGE_LOG: return ""
    total = LAST_AUDIT.get("pages") or len(PAGE_LOG)
    out = ["  Прочитано страниц: %d из %d" % (len(PAGE_LOG), total)]
    for pn, how, n, cons in PAGE_LOG:
        out.append("    стр.%-3d %-26s позиций %-3d %s" % (pn, how, n, ", ".join(cons)))
    return "\n".join(out)

def split_long(length, stock, lap):
    """Деталь длиннее хлыста: режем на сегменты <= stock, добавляя нахлёст lap на каждый стык."""
    if length <= stock: return [length]
    if lap >= stock: raise ValueError("Нахлёст не может быть больше длины хлыста")
    segs = []; rem = length
    while rem > stock:
        segs.append(stock); rem = rem - stock + lap
    segs.append(rem)
    return segs


class Packer:
    def __init__(self, stock, kerf, thr):
        self.L = int(stock)
        self.kerf = int(kerf)
        self.thr = int(thr)

    def free(self, length_sum, item_count):
        """Полезный остаток; последний рез не нужен при точном попадании."""
        exact = self.L - length_sum - self.kerf * (item_count - 1)
        if exact == 0: return 0
        remnant = self.L - length_sum - self.kerf * item_count
        if remnant >= 0: return remnant
        return None

    def bfd(self, lengths):
        """Best-Fit Decreasing без локального поиска — эталон алгоритма 1."""
        bins = []
        for piece in sorted(lengths, reverse=True):
            best = None
            best_free = None
            for b in bins:
                free = self.free(b[0] + piece, b[1] + 1)
                if free is not None and (best_free is None or free < best_free):
                    best, best_free = b, free
                    if free == 0: break
            if best is None:
                bins.append([piece, 1, [piece]])
            else:
                best[0] += piece
                best[1] += 1
                best[2].append(piece)
        return bins

    def ffd(self, lengths):
        """First-Fit Decreasing: первая подходящая карта в порядке создания."""
        bins = []
        for piece in sorted(lengths, reverse=True):
            target = None
            for b in bins:
                if self.free(b[0] + piece, b[1] + 1) is not None:
                    target = b
                    break
            if target is None:
                bins.append([piece, 1, [piece]])
            else:
                target[0] += piece
                target[1] += 1
                target[2].append(piece)
        return bins

    def dp(self, lengths, tlimit=3.0):
        """Фиксирует самую длинную деталь и заполняет карту bounded subset-sum."""
        remain = Counter(lengths)
        bins = []
        deadline = time.perf_counter() + max(0.0, float(tlimit))
        while remain and time.perf_counter() < deadline:
            first = max(remain)
            remain[first] -= 1
            if remain[first] <= 0: del remain[first]
            items = [first]
            capacity = self.L + self.kerf - (first + self.kerf)
            if capacity > 0 and remain:
                mask = (1 << (capacity + 1)) - 1
                reachable = 1
                steps = []
                for length in sorted(remain):
                    available = remain[length]
                    take_group = 1
                    while available:
                        take = min(take_group, available)
                        available -= take
                        take_group *= 2
                        weight = (length + self.kerf) * take
                        before = reachable
                        reachable = (before | (before << weight)) & mask
                        steps.append((weight, take, length, before))
                target = reachable.bit_length() - 1
                for weight, take, length, before in reversed(steps):
                    if (before >> target) & 1: continue
                    if target < weight or not ((before >> (target - weight)) & 1):
                        raise RuntimeError("Не удалось восстановить карту DP")
                    items.extend([length] * take)
                    target -= weight
                    remain[length] -= take
                    if remain[length] <= 0: del remain[length]
            items.sort(reverse=True)
            bins.append([sum(items), len(items), items])
        if remain:
            tail = []
            for length, count in remain.items(): tail.extend([length] * count)
            bins.extend(self.bfd(tail))
        return bins

    def rem(self, b):
        value = self.free(b[0], b[1])
        return value if value is not None else -1

    def score(self, bins):
        scrap = useful = squares = 0
        for b in bins:
            remnant = self.rem(b)
            if remnant < 0: return (len(bins) + 10 ** 6, 10 ** 12, 0, 0)
            if 0 < remnant < self.thr: scrap += remnant
            elif remnant >= self.thr: useful += remnant
            squares += remnant * remnant
        return len(bins), scrap, -useful, -squares

    def improve(self, bins, tlimit=3.0):
        """Локальный поиск: ликвидация неполных хлыстов и обмены 1-1, 2-1, 2-2."""
        deadline = time.perf_counter() + max(0.0, float(tlimit))
        bins = [[b[0], b[1], list(b[2])] for b in bins]
        changed = True
        while changed and time.perf_counter() < deadline:
            changed = False
            order = sorted(range(len(bins)), key=lambda i: (sum(bins[i][2]), len(bins[i][2])))[:80]
            for i in order:
                if time.perf_counter() >= deadline or len(bins) <= 1: break
                source = bins[i]
                others = [b for j, b in enumerate(bins) if j != i]
                trial = [[b[0], b[1], list(b[2])] for b in others]
                ok = True
                for piece in sorted(source[2], reverse=True):
                    best = None
                    best_free = None
                    for target in trial:
                        free = self.free(target[0] + piece, target[1] + 1)
                        if free is not None and (best_free is None or free < best_free):
                            best, best_free = target, free
                    if best is None:
                        ok = False
                        break
                    best[0] += piece
                    best[1] += 1
                    best[2].append(piece)
                if ok:
                    bins = trial
                    changed = True
                    break

        while time.perf_counter() < deadline:
            order = sorted(bins, key=lambda b: (self.rem(b), sum(b[2])))[:72]
            improved = False
            for ia in range(len(order)):
                if time.perf_counter() >= deadline: break
                a = order[ia]
                for ib in range(ia + 1, len(order)):
                    if time.perf_counter() >= deadline: break
                    b = order[ib]
                    old_score = self.score([a, b])
                    a_moves = [()] + [c for n in (1, 2) for c in combinations(range(len(a[2])), n)]
                    b_moves = [()] + [c for n in (1, 2) for c in combinations(range(len(b[2])), n)]
                    accepted = False
                    for move_a in a_moves:
                        moved_a = set(move_a)
                        for move_b in b_moves:
                            if not move_a and not move_b: continue
                            moved_b = set(move_b)
                            na = [x for i, x in enumerate(a[2]) if i not in moved_a]
                            na.extend(b[2][i] for i in move_b)
                            nb = [x for i, x in enumerate(b[2]) if i not in moved_b]
                            nb.extend(a[2][i] for i in move_a)
                            if not na and not nb: continue
                            candidate = ([[sum(na), len(na), na], [sum(nb), len(nb), nb]]
                                         if na and nb else [[sum(na or nb), len(na or nb), na or nb]])
                            if self.score(candidate) < old_score:
                                if not na:
                                    bins.remove(a)
                                    b[0], b[1], b[2] = candidate[0]
                                elif not nb:
                                    bins.remove(b)
                                    a[0], a[1], a[2] = candidate[0]
                                else:
                                    a[0], a[1], a[2] = candidate[0]
                                    b[0], b[1], b[2] = candidate[1]
                                improved = accepted = True
                                break
                        if accepted: break
                    if accepted: break
                if improved: break
            if not improved: break
        return bins


def pattern_stats(items, stock, kerf):
    k = len(items); s = sum(items); r = stock - s - kerf * k
    if stock - s - kerf * (k - 1) == 0: return k - 1, 0, kerf * (k - 1)
    if r >= 0: return k, r, kerf * k
    raise ValueError("Детали не помещаются на хлыст: %s" % (items,))


def calc(rows, stock=11700, kerf=5, thr=1000, lap_factor=0, merge_a500=False, tlimit=3.0, algo="auto", split=False):
    """Рассчитывает BFD и DP по группам; auto выбирает меньше хлыстов, затем меньше лома."""
    if stock <= 0: raise ValueError("Длина хлыста должна быть больше нуля")
    if kerf < 0 or thr < 0 or tlimit < 0 or tlimit > 3.0:
        raise ValueError("Рез и порог не могут быть отрицательными; лимит поиска должен быть от 0 до 3 секунд")
    if algo not in ("auto", "bfd", "dp"): raise ValueError("Алгоритм должен быть auto, bfd или dp")
    groups = OrderedDict(); pog = []; warnings = []
    for row in rows:
        if row.unit == "пог.м":
            pog.append(row)
            continue
        if row.diam <= 0 or row.length <= 0 or row.qty <= 0 or row.n_elem <= 0:
            raise ValueError("Строка %s поз.%s: диаметр, длина, количества должны быть больше нуля" % (row.element, row.pos))
        cls = row.cls
        if merge_a500 and cls in ("А500", "А500С"): cls = "А500С"
        cons = (row.element or row.sheet or "—") if split else ""
        group = groups.setdefault((cons, row.diam, cls), dict(rows=[], need=Counter(), seg=Counter(), splices=0, long=[]))
        group["rows"].append(row)
        total = int(row.qty * row.n_elem)
        group["need"][int(row.length)] += total
        segments = split_long(int(row.length), stock, int(lap_factor * row.diam))
        for segment in segments: group["seg"][segment] += total
        if len(segments) > 1:
            group["splices"] += (len(segments) - 1) * total
            group["long"].append("%s поз.%s: L=%d > хлыст %d, стыков на деталь: %d" %
                                 (row.element, row.pos, row.length, stock, len(segments) - 1))
        if row.length > 0 and row.mass_unit > 0 and not COMPOSITE_RE.match(row.cls or ""):
            calculated = row.length / 1000.0 * kgm_steel(row.diam)
            if abs(calculated - row.mass_unit) / row.mass_unit > 0.05:
                warnings.append("%s поз.%s Ø%s L=%d: масса ед. по спецификации %.2f кг, по L×кг/м = %.2f кг (расхождение %+.0f%%, допуск 5%%) — проверьте Ø/длину" %
                                (row.element, row.pos, row.diam, row.length, row.mass_unit, calculated,
                                 (calculated - row.mass_unit) / row.mass_unit * 100))
    result_groups = []
    packer = Packer(stock, kerf, thr)
    for (cons, diameter, steel), group in sorted(groups.items(), key=lambda item: (item[0][0], item[0][1], item[0][2])):
        pieces = _expand_counter(group["seg"])
        bfd_bins = packer.bfd(pieces)
        deadline = time.perf_counter() + tlimit
        dp_bins = packer.dp(pieces, tlimit * 0.65)
        best = min((bfd_bins, packer.ffd(pieces), dp_bins), key=packer.score)
        improved = packer.improve(best, max(0.0, deadline - time.perf_counter()))
        if packer.score(improved) < packer.score(best): best = improved
        bfd_stats = _bins_metrics(bfd_bins, stock, kerf, thr)
        dp_stats = _bins_metrics(best, stock, kerf, thr)
        if algo == "bfd":
            selected_bins = bfd_bins
        elif algo == "dp":
            selected_bins = best
        else:
            selected_bins = min((bfd_bins, best), key=packer.score)
        selected_name = "bfd" if selected_bins is bfd_bins else "dp"
        pattern_counts = Counter(tuple(sorted(b[2], reverse=True)) for b in selected_bins)
        patterns = []
        for items, count in sorted(pattern_counts.items(), key=lambda item: (-item[1], item[0])):
            cuts, remnant, kerf_total = pattern_stats(items, stock, kerf)
            patterns.append(dict(items=items, count=count, cuts=cuts, exact=cuts == len(items) - 1,
                                 kerf_total=kerf_total,
                                 remnant=remnant, useful=remnant >= thr))
        lower_bound = int(math.ceil(sum((length + kerf) * count for length, count in group["seg"].items()) /
                                    float(stock + kerf)))
        grows = group["rows"]; comp = COMPOSITE_RE.match(steel or "")
        if comp:
            km = [row_kgm(x) for x in grows]; kg_ = sum(km) / len(km); ksrc = "из файла / справочно (ГОСТ 31938-2022)"
        else:
            kg_ = kgm_steel(diameter); ksrc = "таблица ГОСТ" if round(float(diameter), 1) in _KGM_TABLE else "формула 0.006165375·d²"
        fg = next((x.gost for x in grows if getattr(x, "gost", "")), "")
        result_groups.append(dict(cons=cons, kgm=kg_, kgm_src=ksrc, gost=gost_for(steel, fg), diam=diameter, cls=steel, rows=group["rows"], need=group["need"],
                                  seg=group["seg"], splices=group["splices"], long=group["long"],
                                  patterns=patterns, bars=len(selected_bins), lb=lower_bound,
                                  selected_algo=selected_name, comparison=dict(bfd=bfd_stats, dp=dp_stats)))
    params = dict(stock=stock, kerf=kerf, thr=thr, lap_factor=lap_factor, merge_a500=merge_a500,
                  tlimit=tlimit, algo=algo, split=split)
    result = dict(groups=result_groups, pog=pog, warnings=warnings, params=params, algorithm=algo)
    result["breakdown"] = breakdown(result)
    result["checks"] = verify(result)
    result["comparison_total"] = comparison_totals(result)
    return result


def breakdown(res):
    """Разбивка: Конструкция × Ø × Марка — шт, длина нетто, масса нетто, доля заказа и закупка (пропорционально)."""
    P = res["params"]; out = []
    for g in res["groups"]:
        acc = OrderedDict()
        for x in g["rows"]:
            k = x.element or x.sheet or "—"; a = acc.setdefault(k, [0, 0.0])
            n = int(x.qty * x.n_elem); a[0] += n; a[1] += n * x.length / 1000.0
        tot = sum(v[1] for v in acc.values()) or 1.0
        buy = g["bars"] * P["stock"] / 1000.0 * g["kgm"]
        for k, (n, ln) in acc.items():
            out.append(dict(cons=k, diam=g["diam"], cls=g["cls"], gost=g["gost"], kgm=g["kgm"], pieces=n, len=ln,
                            net=ln * g["kgm"], share=ln / tot, buy=buy * ln / tot, bars=g["bars"] * ln / tot))
    out.sort(key=lambda b: (b["cons"], float(b["diam"]), b["cls"]))
    return out


def glabel(g):
    return ("%s · " % g["cons"] if g.get("cons") else "") + "Ø%s %s" % (g["diam"], g["cls"])


def import_audit(rows, path=""):
    """Протокол импорта: режим, листы/страницы, конструкции, позиции, ГОСТ, пропуски и замечания."""
    out = ["ПРОТОКОЛ ИМПОРТА" + (": " + os.path.basename(path) if path else "")]
    if LAST_AUDIT.get("mode"): out.append("  Режим: " + LAST_AUDIT["mode"])
    if LAST_AUDIT.get("sheets"): out.append("  Листы: " + ", ".join(LAST_AUDIT["sheets"]))
    cons = list(OrderedDict.fromkeys(r.element or r.sheet or "—" for r in rows))
    out.append("  Конструкций %d: %s" % (len(cons), ", ".join(cons[:30])))
    out.append("  Позиций %d" % len(rows))
    by = OrderedDict()
    for r in rows: by.setdefault((r.diam, r.cls), set()).add(gost_for(r.cls, r.gost))
    for (d, c), gs in sorted(by.items(), key=lambda k: (float(k[0][0]), k[0][1])):
        out.append("    Ø%s %-10s %.3f кг/м  %s" % (d, c or "—", row_kgm(Row(diam=d, cls=c)), "; ".join(sorted(x for x in gs if x)) or "ГОСТ не определён"))
    if PAGE_LOG: out.append(page_log_text())
    for sh, line, why in LAST_AUDIT.get("skip", []):
        out.append("  Пропущено [%s]: «%s» — %s" % (sh, line, why))
    for r in rows:
        w = []
        if round(float(r.diam), 1) not in _KGM_TABLE: w.append("нестандартный Ø%s — масса по формуле" % r.diam)
        if not r.cls: w.append("марка не указана")
        elif not gost_for(r.cls, r.gost): w.append("марка «%s» не найдена в справочнике" % r.cls)
        if r.unit == "шт" and r.mass_unit > 0 and r.length > 0 and not COMPOSITE_RE.match(r.cls):
            mg = kgm_steel(r.diam) * r.length / 1000.0
            if abs(r.mass_unit - mg) / mg > 0.05:
                w.append("масса ед. %s кг ≠ ГОСТ %.3f кг (Ø%s, L=%d): %+.0f%%" % (r.mass_unit, mg, r.diam, r.length, (r.mass_unit - mg) / mg * 100))
        if "переменная" in r.note or "Lср" in r.note: w.append("переменная длина")
        if r.unit == "пог.м": w.append("погонные метры")
        if w: out.append("  ⚠ поз.%s %s: %s" % (r.pos, r.element or r.sheet, "; ".join(w)))
    return "\n".join(out)


def _expand_counter(counter):
    out = []
    for length, count in counter.items(): out.extend([length] * count)
    return out


def _bins_metrics(bins, stock, kerf, threshold):
    bars = len(bins); kerf_total = useful = scrap = exact_hits = 0
    for b in bins:
        cuts, remnant, kerf_len = pattern_stats(b[2], stock, kerf)
        kerf_total += kerf_len
        if stock - sum(b[2]) - kerf * (len(b[2]) - 1) == 0: exact_hits += 1
        elif remnant >= threshold: useful += remnant
        else: scrap += remnant
    stock_len = bars * stock
    return dict(bars=bars, kerf=kerf_total, useful=useful, scrap=scrap, exact_hits=exact_hits,
                waste_pct=(kerf_total + scrap) / float(stock_len) * 100 if stock_len else 0,
                useful_pct=useful / float(stock_len) * 100 if stock_len else 0)


def _spec_mass_kg(rows, diameter):
    kgm = KGM.get(diameter, 0); total = 0.0
    for row in rows:
        quantity = row.qty * row.n_elem
        total += quantity * (row.mass_unit if row.mass_unit > 0 else row.length / 1000.0 * kgm)
    return total


def comparison_totals(res):
    totals = {"bfd": dict(bars=0, kerf=0, scrap=0, useful=0),
              "dp": dict(bars=0, kerf=0, scrap=0, useful=0)}
    params = res["params"]
    for group in res["groups"]:
        for name in ("bfd", "dp"):
            for key in totals[name]:
                totals[name][key] += group["comparison"][name][key]
    for name in ("bfd", "dp"):
        denom = totals[name]["bars"] * params["stock"]
        totals[name]["waste_pct"] = (totals[name]["kerf"] + totals[name]["scrap"]) / float(denom) * 100 if denom else 0
        totals[name]["useful_pct"] = totals[name]["useful"] / float(denom) * 100 if denom else 0
        totals[name]["mass_kg"] = sum(group["comparison"][name]["bars"] * params["stock"] / 1000.0 *
                                      _gkgm(group) for group in res["groups"])
    totals["bars_saved"] = totals["bfd"]["bars"] - totals["dp"]["bars"]
    totals["kg_saved"] = sum((group["comparison"]["bfd"]["bars"] - group["comparison"]["dp"]["bars"]) *
                             params["stock"] / 1000.0 * _gkgm(group) for group in res["groups"])
    totals["selected_bars_saved"] = sum(group["comparison"]["bfd"]["bars"] - group["bars"]
                                        for group in res["groups"])
    totals["selected_kg_saved"] = sum((group["comparison"]["bfd"]["bars"] - group["bars"]) *
                                      params["stock"] / 1000.0 * _gkgm(group)
                                      for group in res["groups"])
    return totals


def metrics(g, P):
    length = P["stock"]
    cut = sum(sum(p["items"]) * p["count"] for p in g["patterns"])
    kerf = sum(p["kerf_total"] * p["count"] for p in g["patterns"])
    useful = sum(p["remnant"] * p["count"] for p in g["patterns"] if p["useful"])
    scrap = sum(p["remnant"] * p["count"] for p in g["patterns"] if not p["useful"])
    useful_count = sum(p["count"] for p in g["patterns"] if p["useful"] and p["remnant"] > 0)
    exact_hits = sum(p["count"] for p in g["patterns"] if p.get("exact", False))
    stock_len = g["bars"] * length
    need_len = sum(item_length * count for item_length, count in g["need"].items())
    kgm = _gkgm(g)
    mass_spec = sum(row.qty * row.n_elem * row.mass_unit for row in g["rows"])
    return dict(cut=cut, kerf=kerf, useful=useful, scrap=scrap, n_use=useful_count, exact_hits=exact_hits,
                stock_len=stock_len, need_len=need_len, mass_theory=need_len / 1000.0 * kgm,
                mass_stock=stock_len / 1000.0 * kgm, mass_spec=mass_spec,
                waste_pct=(kerf + scrap) / float(stock_len) * 100 if stock_len else 0,
                useful_pct=useful / float(stock_len) * 100 if stock_len else 0,
                used_pct=cut / float(stock_len) * 100 if stock_len else 0)


def verify(res):
    """Независимая проверка: счёт деталей и баланс длин для каждой группы. Возвращает список строк-результатов."""
    P = res["params"]; L, kerf, thr = P["stock"], P["kerf"], P["thr"]; out = []
    for g in res["groups"]:
        placed = Counter()
        bal_ok = True; sum_total = 0
        for p in g["patterns"]:
            for x in p["items"]: placed[x] += p["count"]
            s = sum(p["items"]); k = len(p["items"]); r = L - s - kerf * k
            if L - s - kerf * (k - 1) == 0: cuts, remn = k - 1, 0
            elif r >= 0: cuts, remn = k, r
            else: bal_ok = False; cuts, remn = k, 0
            if remn != p["remnant"] or cuts * kerf != p["kerf_total"] or s > L: bal_ok = False
            sum_total += (s + cuts * kerf + remn) * p["count"]
        stock_total = g["bars"] * L
        cnt_ok = placed == g["seg"]
        n_req = sum(g["need"].values()); n_placed = sum(placed.values()) - g["splices"]
        m = metrics(g, P)
        lhs = m["cut"] + m["kerf"] + m["useful"] + m["scrap"]
        ok = bal_ok and cnt_ok and lhs == stock_total == sum_total and n_req == n_placed and sum(p["count"] for p in g["patterns"]) == g["bars"]
        out.append(dict(diam=g["diam"], cls=g["cls"], ok=ok, required=n_req, placed=n_placed, stock_total=stock_total,
                        lhs=lhs, text="Диам. %d %s: деталей %d из %d; резка %d + резы %d + деловой %d + лом %d = %d мм; хлысты %d x %d = %d мм -> %s" %
                        (g["diam"], g["cls"], n_placed, n_req, m["cut"], m["kerf"], m["useful"], m["scrap"], lhs, g["bars"], L, stock_total,
                         "СОШЛОСЬ" if ok else "ОШИБКА")))
    return out


# ------------------------------------------------------------------ Excel-отчёт
def fmt_items(items):
    c = Counter(items); parts = []
    for ln in sorted(c, reverse=True): parts.append("%d" % ln if c[ln] == 1 else "%d×%d" % (ln, c[ln]))
    return " + ".join(parts)


def export_xlsx(res, rows, path, title="Раскрой арматуры", notes=None):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    P = res["params"]; wb = openpyxl.Workbook()
    hf = Font(bold=True, color="FFFFFF"); hfill = PatternFill("solid", fgColor="1F4E78")
    gfill = PatternFill("solid", fgColor="DDEBF7"); okfill = PatternFill("solid", fgColor="C6EFCE")
    badfill = PatternFill("solid", fgColor="FFC7CE"); warnfill = PatternFill("solid", fgColor="FFEB9C")
    thin = Side(style="thin", color="999999"); border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def header(ws, r, vals):
        for i, v in enumerate(vals, 1):
            c = ws.cell(r, i, v); c.font = hf; c.fill = hfill; c.border = border
            c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
        ws.row_dimensions[r].height = 42

    def widths(ws, w):
        for i, x in enumerate(w, 1): ws.column_dimensions[get_column_letter(i)].width = x

    def put(ws, r, vals, fmt=None, fill=None, bold=False):
        for i, v in enumerate(vals, 1):
            c = ws.cell(r, i, v); c.border = border
            if fmt and i - 1 < len(fmt) and fmt[i - 1]: c.number_format = fmt[i - 1]
            if fill: c.fill = fill
            if bold: c.font = Font(bold=True)

    # ---- Сводка
    ws = wb.active; ws.title = "Сводка"
    ws["A1"] = title + " — версия " + VERSION; ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = ("Параметры: хлыст %d мм; рез %d мм; деловой остаток от %d мм; нахлёст %s; А500/А500С %s. Масса по ГОСТ 34028-2016 (кг/м по диаметру)." %
                (P["stock"], P["kerf"], P["thr"], ("%d×d" % P["lap_factor"]) if P["lap_factor"] else "не учитывается",
                 "объединены" if P["merge_a500"] else "считаются раздельно"))
    ws["A3"] = "Дата расчёта: " + time.strftime("%d.%m.%Y %H:%M")
    cols = ["Ø, мм", "Класс", "Позиций в спец.", "Деталей по спец., шт.", "Деталей в раскрое, шт.", "Длина деталей, м", "Масса теор. по L, кг",
            "Масса по спец. (масса ед.×шт.), кг", "Хлыстов, шт.", "Длина хлыстов, м", "Масса хлыстов, кг", "Теор. минимум хлыстов",
            "Резы, м", "Деловые остатки, м", "Деловых остатков, шт.", "Лом, м", "Отход (резы+лом), %", "Деловой остаток, %", "Использовано в детали, %", "Стыков (нахлёст), шт.", "Баланс"]
    header(ws, 5, cols); r = 6
    tot = Counter(); okmap = {(c["diam"], c["cls"]): c for c in res["checks"]}
    for g in res["groups"]:
        m = metrics(g, P); ck = okmap[(g["diam"], g["cls"])]
        vals = [g["diam"], g["cls"], len(g["rows"]), sum(g["need"].values()), ck["placed"], m["need_len"] / 1000.0, m["mass_theory"], m["mass_spec"],
                g["bars"], m["stock_len"] / 1000.0, m["mass_stock"], g["lb"], m["kerf"] / 1000.0, m["useful"] / 1000.0, m["n_use"], m["scrap"] / 1000.0,
                m["waste_pct"], m["useful_pct"], m["used_pct"], g["splices"], "СОШЛОСЬ" if ck["ok"] else "ОШИБКА"]
        put(ws, r, vals, [None, None, "0", "#,##0", "#,##0", "#,##0.00", "#,##0.0", "#,##0.0", "#,##0", "#,##0.00", "#,##0.0", "#,##0", "#,##0.00", "#,##0.00", "#,##0", "#,##0.00", "0.00", "0.00", "0.00", "0", None])
        ws.cell(r, 21).fill = okfill if ck["ok"] else badfill
        for k, v in dict(n=sum(g["need"].values()), pl=ck["placed"], nl=m["need_len"], mt=m["mass_theory"], ms=m["mass_spec"], b=g["bars"], sl=m["stock_len"],
                         mst=m["mass_stock"], lb=g["lb"], k=m["kerf"], u=m["useful"], nu=m["n_use"], s=m["scrap"], pos=len(g["rows"]), sp=g["splices"], c=m["cut"]).items():
            tot[k] += v
        r += 1
    allok = all(c["ok"] for c in res["checks"])
    wst = (tot["k"] + tot["s"]) / float(tot["sl"]) * 100 if tot["sl"] else 0
    put(ws, r, ["ИТОГО", "", tot["pos"], tot["n"], tot["pl"], tot["nl"] / 1000.0, tot["mt"], tot["ms"], tot["b"], tot["sl"] / 1000.0, tot["mst"], tot["lb"],
                tot["k"] / 1000.0, tot["u"] / 1000.0, tot["nu"], tot["s"] / 1000.0, wst, tot["u"] / float(tot["sl"]) * 100 if tot["sl"] else 0,
                tot["c"] / float(tot["sl"]) * 100 if tot["sl"] else 0, tot["sp"], "СОШЛОСЬ" if allok else "ОШИБКА"],
        [None, None, "0", "#,##0", "#,##0", "#,##0.00", "#,##0.0", "#,##0.0", "#,##0", "#,##0.00", "#,##0.0", "#,##0", "#,##0.00", "#,##0.00", "#,##0", "#,##0.00", "0.00", "0.00", "0.00", "0", None], gfill, True)
    ws.cell(r, 21).fill = okfill if allok else badfill
    r += 2
    ws.cell(r, 1, "Баланс по каждой группе: резка + резы + деловой остаток + лом = число хлыстов × длина хлыста; каждая деталь спецификации учтена (шт. по спецификации = шт. в раскрое).").font = Font(italic=True)
    if res["pog"]:
        r += 2; ws.cell(r, 1, "Позиции в пог. м (в раскрой НЕ включены, закупаются по длине)").font = Font(bold=True); r += 1
        header(ws, r, ["Ø, мм", "Класс", "Элемент", "Поз.", "Пог. м на 1 элемент", "Элементов", "Всего пог. м", "Масса теор., кг", "Хлыстов ≈ (округл. вверх)"]); r += 1
        for p in res["pog"]:
            tm = p.qty * p.n_elem
            put(ws, r, [p.diam, p.cls, p.element, p.pos, p.qty, p.n_elem, tm, tm * row_kgm(p), math.ceil(tm * 1000.0 / P["stock"])], [None] * 4 + ["0.00", "0", "0.00", "0.0", "0"]); r += 1
    widths(ws, [8, 9, 10, 13, 13, 12, 13, 15, 10, 12, 12, 12, 10, 12, 12, 10, 12, 11, 13, 11, 12]); ws.freeze_panes = "C6"

    # ---- Сравнение алгоритмов на листе «Сводка»
    r += 2
    ws.cell(r, 1, "Сравнение алгоритмов").font = Font(bold=True, size=12)
    r += 1
    header(ws, r, ["Ø, мм", "Класс", "BFD хлыстов", "BFD отход, %", "BFD деловой остаток, %",
                   "DP хлыстов", "DP отход, %", "DP деловой остаток, %",
                   "Экономия DP, шт.", "Экономия DP, кг"])
    r += 1
    for group in res["groups"]:
        bfd = group["comparison"]["bfd"]
        dp = group["comparison"]["dp"]
        delta = bfd["bars"] - dp["bars"]
        delta_kg = delta * P["stock"] / 1000.0 * _gkgm(group)
        put(ws, r, [group["diam"], group["cls"], bfd["bars"], bfd["waste_pct"], bfd["useful_pct"],
                    dp["bars"], dp["waste_pct"], dp["useful_pct"], delta, delta_kg],
            [None, None, "#,##0", "0.00", "0.00", "#,##0", "0.00", "0.00", "#,##0", "#,##0.0"])
        r += 1
    totals = res["comparison_total"]
    put(ws, r, ["ИТОГО", "", totals["bfd"]["bars"], totals["bfd"]["waste_pct"], totals["bfd"]["useful_pct"],
                totals["dp"]["bars"], totals["dp"]["waste_pct"], totals["dp"]["useful_pct"],
                totals["bars_saved"], totals["kg_saved"]],
        [None, None, "#,##0", "0.00", "0.00", "#,##0", "0.00", "0.00", "#,##0", "#,##0.0"], gfill, True)
    widths(ws, [8, 9, 10, 13, 13, 12, 13, 15, 10, 12, 12, 12, 10, 12, 12, 10, 12, 11, 13, 11, 12])

    # ---- Карты раскроя
    wc = wb.create_sheet("Карты раскроя")
    header(wc, 1, ["Ø, мм", "Класс", "№ схемы", "Хлыстов по схеме, шт.", "Схема раскроя (мм; N×L = N деталей длиной L)", "Деталей в хлысте", "Резов", "Остаток, мм", "Тип остатка", "Использование хлыста, %", "Комментарий"])
    r = 2
    for g in res["groups"]:
        wc.cell(r, 1, "Ø%s %s — хлыстов %d, длина хлыста %d мм" % (g["diam"], g["cls"], g["bars"], P["stock"])).font = Font(bold=True)
        for i in range(1, 12): wc.cell(r, i).fill = gfill
        r += 1
        for i, p in enumerate(g["patterns"], 1):
            used = sum(p["items"]) / float(P["stock"]) * 100
            typ = "—" if p["remnant"] == 0 else ("деловой" if p["useful"] else "лом")
            long_note = "есть сегмент-стык (деталь длиннее хлыста)" if any(x in [] for x in p["items"]) else ""
            txt = "%d шт. хлыстов по схеме: %s | ост. %d мм" % (p["count"], " + ".join(str(x) for x in p["items"]) if len(p["items"]) <= 8 else fmt_items(p["items"]), p["remnant"])
            put(wc, r, [g["diam"], g["cls"], i, p["count"], fmt_items(p["items"]), len(p["items"]), p["cuts"], p["remnant"], typ, used, ""],
                [None, None, "0", "0", None, "0", "0", "0", None, "0.0", None])
            wc.cell(r, 5).alignment = Alignment(wrap_text=True, vertical="top")
            if typ == "лом": wc.cell(r, 9).fill = warnfill
            r += 1
    widths(wc, [7, 9, 9, 12, 70, 11, 8, 11, 12, 13, 22]); wc.freeze_panes = "A2"

    # ---- Деловые остатки
    wr = wb.create_sheet("Деловые остатки")
    header(wr, 1, ["Ø, мм", "Класс", "Длина остатка, мм", "Количество, шт.", "Всего, м", "Масса, кг", "Откуда"]); r = 2; tl = 0; tm_ = 0
    for g in res["groups"]:
        cnt = Counter()
        for p in g["patterns"]:
            if p["useful"] and p["remnant"] > 0: cnt[p["remnant"]] += p["count"]
        for ln in sorted(cnt, reverse=True):
            tl += ln * cnt[ln]; tm_ += ln * cnt[ln] / 1000.0 * _gkgm(g)
            put(wr, r, [g["diam"], g["cls"], ln, cnt[ln], ln * cnt[ln] / 1000.0, ln * cnt[ln] / 1000.0 * _gkgm(g), "остаток раскроя, ≥ %d мм" % P["thr"]], [None, None, "0", "0", "0.00", "0.0", None]); r += 1
    put(wr, r, ["ИТОГО", "", "", "", tl / 1000.0, tm_, ""], [None, None, None, None, "0.00", "0.0", None], gfill, True)
    r += 2; wr.cell(r, 1, "Лом (остатки < %d мм) по группам:" % P["thr"]).font = Font(bold=True); r += 1
    header(wr, r, ["Ø, мм", "Класс", "Лом, шт.", "Лом, м", "Масса, кг"]); r += 1
    for g in res["groups"]:
        n = sum(p["count"] for p in g["patterns"] if not p["useful"] and p["remnant"] > 0)
        m = metrics(g, P)
        put(wr, r, [g["diam"], g["cls"], n, m["scrap"] / 1000.0, m["scrap"] / 1000.0 * _gkgm(g)], [None, None, "0", "0.00", "0.0"]); r += 1
    widths(wr, [8, 9, 18, 16, 12, 12, 34])

    # ---- Исходная спецификация
    wsrc = wb.create_sheet("Исходная спецификация")
    header(wsrc, 1, HEADERS + ["Всего шт. (× элементов)", "Всего длина, м", "Масса по спец., кг", "Масса по L×кг/м, кг", "Контроль массы ед."])
    r = 2
    for x in rows:
        if x.unit == "пог.м": tl_m = x.qty * x.n_elem; tcalc = tl_m * row_kgm(x); tn = ""; chk = "пог.м"
        else:
            tn = x.qty * x.n_elem; tl_m = tn * x.length / 1000.0; tcalc = tl_m * row_kgm(x)
            cm = x.length / 1000.0 * row_kgm(x)
            chk = "ок" if x.mass_unit and abs(cm - x.mass_unit) / x.mass_unit <= 0.03 else ("РАСХОЖДЕНИЕ: по L %.2f кг" % cm if x.mass_unit else "нет массы")
        put(wsrc, r, x.as_list() + [tn, tl_m, (x.qty * x.n_elem * x.mass_unit) if x.mass_unit else "", tcalc, chk], [None] * 6 + ["0", "0", "0.00", None, None, None] + ["#,##0", "0.00", "0.0", "0.0"])
        if chk.startswith("РАСХ"): wsrc.cell(r, 16).fill = warnfill
        r += 1
    widths(wsrc, [16, 10, 11, 7, 10, 10, 10, 11, 10, 12, 24, 12, 12, 12, 12, 30]); wsrc.freeze_panes = "A2"

    # ---- Проверки
    wp = wb.create_sheet("Проверки")
    wp["A1"] = "Проверка баланса и полноты"; wp["A1"].font = Font(bold=True, size=13); r = 3
    for c in res["checks"]:
        wp.cell(r, 1, c["text"]).fill = okfill if c["ok"] else badfill; r += 1
    r += 1
    wp.cell(r, 1, "Правило реза: если хлыст разрезан на k деталей и остаток больше нуля — k резов; при точном попадании остаток равен нулю и резов k−1.").alignment = Alignment(wrap_text=True)
    r += 1
    exact_total = sum(metrics(group, P)["exact_hits"] for group in res["groups"])
    wp.cell(r, 1, "Хлыстов с точным попаданием (без остатка): %d." % exact_total)
    r += 2
    wp.cell(r, 1, "Расхождения в исходных данных (масса ед. vs L×кг/м):").font = Font(bold=True); r += 1
    for w in (res["warnings"] or ["не найдено"]): wp.cell(r, 1, w); r += 1
    if any(g["long"] for g in res["groups"]):
        r += 1; wp.cell(r, 1, "Детали длиннее хлыста (стык/нахлёст):").font = Font(bold=True); r += 1
        for g in res["groups"]:
            for t in g["long"]: wp.cell(r, 1, "Ø%s %s: %s" % (g["diam"], g["cls"], t)); r += 1
    if notes:
        r += 1; wp.cell(r, 1, "Источник и состав выборки:").font = Font(bold=True); r += 1
        for t in notes: wp.cell(r, 1, t).alignment = Alignment(wrap_text=True, vertical="top"); wp.row_dimensions[r].height = 15 * (1 + len(t) // 140); r += 1
    wp.column_dimensions["A"].width = 150

    # ---- Спецификация с раскроем
    wspec = wb.create_sheet("Спецификация с раскроем")
    wspec["A1"] = "Спецификация с раскроем — версия " + VERSION
    wspec["A1"].font = Font(bold=True, size=14)
    wspec["A2"] = "Масса проекта: масса из спецификации, при её отсутствии — по длине и кг/м ГОСТ 34028-2016."
    spec_columns = ["Диаметр, мм", "Класс стали", "Проектная длина, м", "Масса проектная, т",
                    "Длина к закупке, м", "Масса к закупке, т", "Отход (резы + лом), м",
                    "Отход, кг", "Отход, %", "Деловой остаток, м", "Деловой остаток, кг",
                    "Деловой остаток, %", "Коэффициент запаса"]
    header(wspec, 4, spec_columns)
    spec_totals = Counter()
    rr = 5
    for group in res["groups"]:
        m = metrics(group, P)
        kgm = _gkgm(group)
        project_len = m["need_len"] / 1000.0
        project_mass = _spec_mass_kg(group["rows"], group["diam"]) / 1000.0
        purchase_len = m["stock_len"] / 1000.0
        purchase_mass = m["mass_stock"] / 1000.0
        waste_len = (m["kerf"] + m["scrap"]) / 1000.0
        waste_kg = waste_len * kgm
        business_len = m["useful"] / 1000.0
        business_kg = business_len * kgm
        vals = [group["diam"], group["cls"], project_len, project_mass, purchase_len, purchase_mass,
                waste_len, waste_kg, m["waste_pct"], business_len, business_kg, m["useful_pct"],
                purchase_len / project_len if project_len else 0]
        put(wspec, rr, vals, [None, None, "#,##0.00", "#,##0.000", "#,##0.00", "#,##0.000",
                              "#,##0.00", "#,##0.0", "0.00", "#,##0.00", "#,##0.0", "0.00", "0.000"])
        for key, value in dict(project_len=project_len, project_mass=project_mass, purchase_len=purchase_len,
                               purchase_mass=purchase_mass, waste_len=waste_len, waste_kg=waste_kg,
                               business_len=business_len, business_kg=business_kg).items():
            spec_totals[key] += value
        rr += 1
    total_waste_pct = spec_totals["waste_len"] / spec_totals["purchase_len"] * 100 if spec_totals["purchase_len"] else 0
    total_business_pct = spec_totals["business_len"] / spec_totals["purchase_len"] * 100 if spec_totals["purchase_len"] else 0
    put(wspec, rr, ["ИТОГО", "", spec_totals["project_len"], spec_totals["project_mass"],
                    spec_totals["purchase_len"], spec_totals["purchase_mass"], spec_totals["waste_len"],
                    spec_totals["waste_kg"], total_waste_pct, spec_totals["business_len"],
                    spec_totals["business_kg"], total_business_pct,
                    spec_totals["purchase_len"] / spec_totals["project_len"] if spec_totals["project_len"] else 0],
        [None, None, "#,##0.00", "#,##0.000", "#,##0.00", "#,##0.000", "#,##0.00", "#,##0.0",
         "0.00", "#,##0.00", "#,##0.0", "0.00", "0.000"], gfill, True)
    widths(wspec, [12, 14, 17, 16, 16, 15, 20, 14, 12, 19, 18, 19, 19])
    wspec.freeze_panes = "C5"

    # ---- Заявка на заказ арматуры
    worder = wb.create_sheet("Заявка на заказ арматуры")
    order_columns = ["№", "Наименование / сортамент", "Диаметр, мм", "Класс стали",
                     "Длина хлыста, м", "Кол-во хлыстов, шт.", "Итого длина, м",
                     "Масса теоретическая, кг", "Масса, т", "Запас/отход, %", "Примечание"]
    worder.merge_cells("A1:K1")
    worder["A1"] = "Заявка на поставку арматуры"
    worder["A1"].font = Font(bold=True, size=16)
    worder["A2"] = "Объект / источник: " + ("; ".join(notes) if notes else "не указан")
    worder.merge_cells("A2:K2")
    worder["A3"] = "Дата: " + time.strftime("%d.%m.%Y")
    worder["A4"] = "Заказчик: ______________________________"
    worder["D4"] = "Составил: __________________"
    worder["H4"] = "Согласовано: __________________"
    header(worder, 6, order_columns)
    order_totals = Counter()
    rr = 7
    for index, group in enumerate(res["groups"], 1):
        m = metrics(group, P)
        project_len = m["need_len"]
        gross_len = m["stock_len"]
        reserve_pct = (gross_len - project_len) / float(project_len) * 100 if project_len else 0
        grade = group["cls"] or "класс не указан"
        name = "Прокат арматурный %s %s" % (glabel(group) if group.get("cons") else "Ø%s %s" % (group["diam"], grade), group.get("gost") or gost_for(grade))
        mass_t = m["mass_stock"] / 1000.0
        vals = [index, name, group["diam"], group["cls"], P["stock"] / 1000.0, group["bars"],
                gross_len / 1000.0, m["mass_stock"], mass_t, reserve_pct, ""]
        put(worder, rr, vals, ["0", None, "0", None, "0.000", "#,##0", "#,##0.00", "#,##0.0", "#,##0.000", "0.00", None])
        order_totals["bars"] += group["bars"]
        order_totals["length_mm"] += gross_len
        order_totals["mass_kg"] += m["mass_stock"]
        order_totals["project_mm"] += project_len
        rr += 1
    reserve_pct = (order_totals["length_mm"] - order_totals["project_mm"]) / float(order_totals["project_mm"]) * 100 if order_totals["project_mm"] else 0
    put(worder, rr, ["ИТОГО", "", "", "", "", order_totals["bars"], order_totals["length_mm"] / 1000.0,
                     order_totals["mass_kg"], order_totals["mass_kg"] / 1000.0, reserve_pct, ""],
        [None, None, None, None, None, "#,##0", "#,##0.00", "#,##0.0", "#,##0.000", "0.00", None], gfill, True)
    widths(worder, [6, 54, 11, 13, 15, 18, 16, 22, 12, 14, 24])
    worder.freeze_panes = "A7"
    worder.sheet_properties.pageSetUpPr.fitToPage = True
    worder.page_setup.paperSize = "9"
    worder.page_setup.orientation = "landscape"
    worder.page_setup.fitToWidth = 1
    worder.page_setup.fitToHeight = 0
    worder.page_margins.left = 0.25
    worder.page_margins.right = 0.25
    worder.page_margins.top = 0.45
    worder.page_margins.bottom = 0.45
    worder.print_title_rows = "6:6"
    worder.print_area = "A1:K%d" % rr

    for s in wb.worksheets:
        s.page_setup.paperSize = "9"
        s.page_setup.orientation = "landscape"; s.page_setup.fitToWidth = 1; s.page_setup.fitToHeight = 0
        s.sheet_properties.pageSetUpPr.fitToPage = True
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    wk = wb.create_sheet("По конструкциям")
    header(wk, 1, ["Конструкция", "Диаметр, мм", "Марка", "ГОСТ", "кг/м", "Деталей, шт", "Длина нетто, м", "Масса нетто, кг", "Доля заказа Ø/марки", "К закупке, кг", "Хлыстов (доля)"])
    r = 2; cur = None; sub = [0, 0.0, 0.0, 0.0]; tot = [0, 0.0, 0.0, 0.0]
    for b in res.get("breakdown", []) + [None]:
        if cur is not None and (b is None or b["cons"] != cur):
            put(wk, r, ["Итого " + cur, "", "", "", "", sub[0], sub[1], sub[2], "", sub[3]], [None] * 5 + ["0", "0.00", "0.0", None, "0.0"], gfill, True); r += 1
            sub = [0, 0.0, 0.0, 0.0]
        if b is None: break
        cur = b["cons"]
        put(wk, r, [b["cons"], b["diam"], b["cls"], b["gost"], b["kgm"], b["pieces"], b["len"], b["net"], b["share"], b["buy"], b["bars"]],
            [None, None, None, None, "0.000", "0", "0.00", "0.0", "0.0%", "0.0", "0.00"]); r += 1
        for i, k in enumerate(("pieces", "len", "net", "buy")): sub[i] += b[k]; tot[i] += b[k]
    put(wk, r, ["ИТОГО по объекту", "", "", "", "", tot[0], tot[1], tot[2], "", tot[3]], [None] * 5 + ["0", "0.00", "0.0", None, "0.0"], okfill, True)
    widths(wk, [26, 10, 12, 30, 8, 11, 14, 14, 12, 13, 12])
    wg = wb.create_sheet("ГОСТ")
    header(wg, 1, ["Диаметр", "Марка", "ГОСТ (применён)", "кг/м", "Источник массы"])
    r = 2
    for g in res["groups"]:
        put(wg, r, [g["diam"], g["cls"], g["gost"], g["kgm"], g["kgm_src"]], [None, None, None, "0.000", None]); r += 1
    r += 1; wg.cell(r, 1, "Справочник ГОСТ").font = Font(bold=True); r += 1
    for code, name, scope in GOST_REF:
        put(wg, r, [code, name, scope]); r += 1
    widths(wg, [30, 44, 90, 9, 30])
    wb.save(path)
    return path


def export_spec_xlsx(rows, path, notes=None):
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Спецификация"
    ws.append(HEADERS)
    for c in ws[1]: c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1F4E78")
    for x in rows: ws.append(x.as_list())
    for i, w in enumerate([16, 10, 11, 7, 10, 10, 10, 11, 10, 12, 30], 1): ws.column_dimensions[chr(64 + i)].width = w
    if notes:
        wn = wb.create_sheet("Источник")
        for t in notes: wn.append([t])
        wn.column_dimensions["A"].width = 160
    wb.save(path); return path


def summary_text(res):
    P = res["params"]; lines = []; tb = ts = tk = tu = tl = tm = 0
    labels = {"auto": "Авто (лучший результат)", "bfd": "От длинного к короткому (BFD)",
              "dp": "Оптимальные комбинации (DP-карты + обмены)"}
    lines.append("Алгоритм: " + labels.get(P.get("algo", "auto"), P.get("algo", "auto")))
    for g in res["groups"]:
        m = metrics(g, P); tb += g["bars"]; tl += m["stock_len"]; tk += m["kerf"]; ts += m["scrap"]; tu += m["useful"]; tm += m["mass_stock"]
        lines.append("Диам. %-4s %-6s хлыстов %4d (мин. %4d) | отход %.2f%% | деловой ост. %.2f%% (%d шт.) | лом %.1f м" %
                     (g["diam"], g["cls"], g["bars"], g["lb"], m["waste_pct"], m["useful_pct"], m["n_use"], m["scrap"] / 1000.0))
        bfd = g["comparison"]["bfd"]; dp = g["comparison"]["dp"]
        lines.append("  BFD %d хлыстов / DP %d | отход %.2f%% / %.2f%% | экономия выбранного алгоритма: %d шт., %.1f кг" %
                     (bfd["bars"], dp["bars"], bfd["waste_pct"], dp["waste_pct"],
                      bfd["bars"] - g["bars"], (bfd["bars"] - g["bars"]) * P["stock"] / 1000.0 * _gkgm(g)))
    if tl:
        lines.append("ИТОГО хлыстов %d | нижняя граница %d | масса %.3f т" %
                     (tb, sum(g["lb"] for g in res["groups"]), tm / 1000.0))
        lines.append("Отход (резы+лом) %.2f%% | деловой остаток %.2f%% (%.1f м)" %
                     ((tk + ts) / float(tl) * 100, tu / float(tl) * 100, tu / 1000.0))
        comp = res["comparison_total"]
        lines.append("Сравнение BFD / DP: %d / %d хлыстов; отход %.2f%% / %.2f%%; DP экономит %d шт. и %.1f кг" %
                     (comp["bfd"]["bars"], comp["dp"]["bars"], comp["bfd"]["waste_pct"], comp["dp"]["waste_pct"],
                      comp["bars_saved"], comp["kg_saved"]))
    lines.append("Баланс: " + ("СОШЛОСЬ по всем группам" if all(c["ok"] for c in res["checks"]) else "ОШИБКА — смотрите лист «Проверки»"))
    if res["warnings"]: lines.append("Расхождения массы в исходных данных: %d (лист «Проверки»)" % len(res["warnings"]))
    return "\n".join(lines)


def selftest():
    import random
    random.seed(1); n = 0
    for stock, kerf, thr in ((11700, 5, 1000), (6000, 0, 500), (12000, 10, 1500), (3000, 5, 300)):
        rows = [Row("t", "E", random.randint(1, 3), i, random.choice((8, 12, 16)), random.choice(("А500С", "А240")), random.randint(300, 2900) if stock < 5000 else random.randint(300, 6000), random.randint(1, 30), 0) for i in range(25)]
        rows.append(Row("t", "long", 1, 99, 12, "А500С", stock + 2500, 3, 0))
        r = calc(rows, stock, kerf, thr, lap_factor=40, tlimit=0.05, algo="auto")
        assert all(c["ok"] for c in r["checks"]), r["checks"]; n += 1
    r = calc([Row("t", "E", 1, 1, 12, "А500С", 5850, 1, 0),
              Row("t", "E", 1, 2, 12, "А500С", 5845, 1, 0)], 11700, 5, 1000, tlimit=0.05)
    assert r["groups"][0]["bars"] == 1 and r["groups"][0]["patterns"][0]["cuts"] == 1
    assert r["groups"][0]["patterns"][0]["remnant"] == 0 and all(c["ok"] for c in r["checks"])
    split = calc([Row("t", "E", 1, 1, 12, "А500С", 5000, 2, 0)], 11700, 5, 1000, tlimit=0.05)
    assert split["groups"][0]["patterns"][0]["cuts"] == 2 and all(c["ok"] for c in split["checks"])
    print("selftest OK (%d случайных наборов + точное попадание и обычный рез)" % n)

# ------------------------------------------------------------------ окно (tkinter)
def run_gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
    root = tk.Tk()
    root.title("Раскрой арматуры v2 — мастер расчёта")
    root.geometry("1420x900")
    root.minsize(1100, 720)
    state = dict(rows=[], notes=None, source_path=None, res=None)
    primary = ttk.Style(root)
    primary.configure("Primary.TButton", font=("Segoe UI", 12, "bold"), padding=(14, 10))

    step1 = ttk.LabelFrame(root, text="Шаг 1. Загрузить или вставить спецификацию")
    step1.pack(fill="x", padx=10, pady=(8, 4))
    toolbar = ttk.Frame(step1)
    toolbar.pack(fill="x", padx=6, pady=4)

    preview = ttk.LabelFrame(root, text="Предпросмотр — двойной щелчок по ячейке для правки")
    preview.pack(fill="both", expand=True, padx=10, pady=4)
    holder = ttk.Frame(preview)
    holder.pack(fill="both", expand=True, padx=4, pady=4)
    tree = ttk.Treeview(holder, columns=list(range(len(HEADERS))), show="headings", height=14)
    column_widths = [110, 110, 100, 65, 90, 100, 90, 105, 100, 110, 260]
    for i, heading in enumerate(HEADERS):
        tree.heading(i, text=heading)
        tree.column(i, width=column_widths[i], anchor="center", stretch=False)
    yscroll = ttk.Scrollbar(holder, orient="vertical", command=tree.yview)
    xscroll = ttk.Scrollbar(preview, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
    tree.grid(row=0, column=0, sticky="nsew")
    yscroll.grid(row=0, column=1, sticky="ns")
    xscroll.pack(fill="x", padx=4, pady=(0, 4))
    holder.rowconfigure(0, weight=1)
    holder.columnconfigure(0, weight=1)

    def fill(rows):
        tree.delete(*tree.get_children())
        for row in rows:
            tree.insert("", "end", values=row.as_list())
        state["rows"] = list(rows)
        state["res"] = None

    def get_rows():
        rows = []
        for iid in tree.get_children():
            values = list(tree.item(iid)["values"])
            try:
                rows.append(Row(*[("" if value is None else value) for value in values]))
            except Exception as error:
                raise ValueError("Строка %s: %s" % (values, error))
        return rows

    def edit_cell(event):
        iid = tree.identify_row(event.y)
        column = tree.identify_column(event.x)
        if not iid or not column: return
        bbox = tree.bbox(iid, column)
        if not bbox: return
        x, y, width, height = bbox
        editor = ttk.Entry(tree)
        editor.place(x=x, y=y, width=width, height=height)
        editor.insert(0, tree.set(iid, int(column[1:]) - 1))
        editor.focus_set()
        def commit(_event=None):
            if editor.winfo_exists():
                tree.set(iid, int(column[1:]) - 1, editor.get())
                editor.destroy()
        editor.bind("<Return>", commit)
        editor.bind("<FocusOut>", commit)
        editor.bind("<Escape>", lambda _event: editor.destroy())
    tree.bind("<Double-1>", edit_cell)

    def set_source(rows, source=None, notes=None):
        fill(rows)
        state["source_path"] = source
        state["notes"] = list(notes or ([ "Источник: " + source ] if source else SAMPLE_NOTES))
        result_text.configure(text="Спецификация загружена: %d строк. Проверьте предпросмотр." % len(rows))

    def ocr_source(source):
        result_text.configure(text="Распознавание (Tesseract rus+eng): " + source + " …")
        root.config(cursor="watch"); root.update()
        try:
            text = ocr_file_text(source)
        except Exception as error:
            messagebox.showerror("Распознавание (OCR)", "Ошибка на этапе распознавания изображения: %s" % error)
            result_text.configure(text="Распознавание не выполнено.")
            return
        finally:
            root.config(cursor="")
        ocr_preview_dialog(root, text, source,
                           lambda rows: set_source(rows, source, ["Источник (OCR, проверено вручную): " + source]),
                           get_rows)

    def open_image():
        source = filedialog.askopenfilename(title="Выберите фото или скан спецификации", filetypes=[
            ("Изображения и скан-PDF", "*.png *.jpg *.jpeg *.webp *.gif *.bmp *.tif *.tiff *.heic *.heif *.pdf"),
            ("Все файлы", "*.*")])
        if source: ocr_source(source)

    def open_file(extension):
        filters = {"xlsx": ("Excel", "*.xlsx *.xlsm"), "csv": ("CSV", "*.csv *.txt"),
                   "pdf": ("PDF (текст или скан)", "*.pdf")}
        label, pattern = filters[extension]
        source = filedialog.askopenfilename(title="Выберите спецификацию",
                                            filetypes=[(label, pattern), ("Все файлы", "*.*")])
        if not source: return
        if extension == "pdf" and not _pdf_has_text(source):
            if messagebox.askyesno("Скан-PDF", "В PDF нет текстового слоя (скан). Распознать страницы через OCR?"):
                ocr_source(source)
            return
        try:
            rows = load_any(source)
            set_source(rows, source, ["Источник: " + source])
            if extension == "pdf":
                messagebox.showinfo("Импорт PDF", "PDF разобран. Сверьте строки с исходным документом перед расчётом.")
        except Exception as error:
            messagebox.showerror("Импорт", str(error))

    def use_clipboard():
        try:
            rows = parse_clipboard_text(root.clipboard_get())
            set_source(rows, None, ["Источник: вставка из буфера обмена"] )
        except Exception as error:
            messagebox.showerror("Буфер обмена", str(error))

    def use_sample():
        set_source(sample_rows(), None, SAMPLE_NOTES)

    ttk.Button(toolbar, text="Excel", command=lambda: open_file("xlsx")).pack(side="left", padx=3)
    ttk.Button(toolbar, text="CSV", command=lambda: open_file("csv")).pack(side="left", padx=3)
    ttk.Button(toolbar, text="PDF", command=lambda: open_file("pdf")).pack(side="left", padx=3)
    ttk.Button(toolbar, text="Фото / скан (OCR)", command=open_image).pack(side="left", padx=3)
    ttk.Button(toolbar, text="Буфер обмена", command=use_clipboard).pack(side="left", padx=3)
    ttk.Button(toolbar, text="Учебный пример (15 позиций)", command=use_sample).pack(side="left", padx=3)
    ttk.Button(toolbar, text="+ Строка", command=lambda: tree.insert("", "end", values=["", "", 1, "", 12, "А500С", 1000, 1, 0, "шт", ""])).pack(side="left", padx=(18, 3))
    ttk.Button(toolbar, text="− Удалить", command=lambda: [tree.delete(iid) for iid in tree.selection()]).pack(side="left", padx=3)

    step2 = ttk.LabelFrame(root, text="Шаг 2. Основные параметры")
    step2.pack(fill="x", padx=10, pady=4)
    v_stock = tk.StringVar(value="11700")
    v_kerf = tk.StringVar(value="5")
    v_thr = tk.StringVar(value="1000")
    v_lap = tk.StringVar(value="0")
    v_tlimit = tk.StringVar(value="3")
    v_merge = tk.BooleanVar(value=False)
    v_algo = tk.StringVar(value="Авто (лучший результат)")
    v_mode = tk.StringVar(value="Общий раскрой + разбивка по конструкциям")
    ttk.Label(step2, text="Длина хлыста, мм:").grid(row=0, column=0, padx=5, pady=7, sticky="e")
    ttk.Combobox(step2, textvariable=v_stock, values=("11700", "6000", "12000"), width=9).grid(row=0, column=1, padx=3)
    ttk.Label(step2, text="Рез, мм:").grid(row=0, column=2, padx=5, sticky="e")
    ttk.Entry(step2, textvariable=v_kerf, width=7).grid(row=0, column=3, padx=3)
    ttk.Label(step2, text="Деловой остаток от, мм:").grid(row=0, column=4, padx=5, sticky="e")
    ttk.Entry(step2, textvariable=v_thr, width=8).grid(row=0, column=5, padx=3)
    ttk.Label(step2, text="Нахлёст, ×d:").grid(row=0, column=6, padx=5, sticky="e")
    ttk.Entry(step2, textvariable=v_lap, width=6).grid(row=0, column=7, padx=3)
    ttk.Checkbutton(step2, text="Объединять А500 и А500С", variable=v_merge).grid(row=0, column=8, padx=12)
    ttk.Label(step2, text="Алгоритм:").grid(row=1, column=0, padx=5, pady=5, sticky="e")
    ttk.Combobox(step2, textvariable=v_algo, state="readonly", width=42, values=(
        "Авто (лучший результат)", "От длинного к короткому (BFD)",
        "Оптимальные комбинации (DP-карты + обмены)")).grid(row=1, column=1, columnspan=3, padx=3, sticky="w")
    ttk.Label(step2, text="Конструкции:").grid(row=2, column=0, padx=5, pady=5, sticky="e")
    ttk.Combobox(step2, textvariable=v_mode, state="readonly", width=42, values=("Общий раскрой + разбивка по конструкциям", "Раздельно по конструкциям")).grid(row=2, column=1, columnspan=3, padx=3, sticky="w")
    ttk.Label(step2, text="Лимит на группу, с (не более 3):").grid(row=1, column=4, padx=5, sticky="e")
    ttk.Entry(step2, textvariable=v_tlimit, width=8).grid(row=1, column=5, padx=3, sticky="w")

    summary_frame = ttk.LabelFrame(root, text="Шаг 3. Итоги расчёта")
    summary_frame.pack(fill="x", padx=10, pady=4)
    result_text = ttk.Label(summary_frame, text="Загрузите спецификацию для начала расчёта.", justify="left", anchor="w")
    result_text.pack(fill="x", padx=8, pady=7)
    action_frame = ttk.Frame(root)
    action_frame.pack(fill="x", padx=10, pady=(2, 10))

    def calculate_save():
        try:
            rows = get_rows()
            if not rows: raise ValueError("Таблица пуста")
            algo_labels = {"Авто (лучший результат)": "auto",
                           "От длинного к короткому (BFD)": "bfd",
                           "Оптимальные комбинации (DP-карты + обмены)": "dp"}
            tlimit = num(v_tlimit.get(), -1)
            if tlimit < 0 or tlimit > 3: raise ValueError("Лимит времени на группу должен быть от 0 до 3 секунд")
            kerf_value = kerf_int(num(v_kerf.get(), -1), lambda m: messagebox.showwarning("Рез", m))
            result = calc(rows, int(num(v_stock.get())), kerf_value, int(num(v_thr.get())),
                          num(v_lap.get()), v_merge.get(), tlimit, algo_labels[v_algo.get()],
                          split=v_mode.get().startswith("Раздельно"))
            state["rows"] = rows
            state["res"] = result
            result_text.configure(text=summary_text(result))
        except Exception as error:
            messagebox.showerror("Расчёт", str(error))
            return
        source = state.get("source_path")
        if source:
            initial_dir = os.path.dirname(os.path.abspath(source))
            base = os.path.splitext(os.path.basename(source))[0] + "_раскрой.xlsx"
        else:
            initial_dir = os.getcwd()
            base = "Пример_КЖ_0.2_раскрой.xlsx"
        target = filedialog.asksaveasfilename(title="Сохранить отчёт и заявку", initialdir=initial_dir,
                                               initialfile=base, defaultextension=".xlsx",
                                               filetypes=[("Excel", "*.xlsx")])
        if not target: return
        try:
            export_xlsx(result, rows, target, notes=state["notes"])
            result_text.configure(text=summary_text(result) + "\\nСохранён файл: " + target)
            messagebox.showinfo("Готово", "Отчёт и заявка сохранены:\\n" + target)
        except Exception as error:
            messagebox.showerror("Сохранение", str(error))

    ttk.Button(action_frame, text="Рассчитать и сохранить отчёт + заявку", style="Primary.TButton",
               command=calculate_save).pack(fill="x", ipady=5)
    use_sample()
    root.mainloop()


def main():
    ap = argparse.ArgumentParser(description="Раскрой арматуры v2: карты, остатки и заявка")
    ap.add_argument("--input")
    ap.add_argument("--output")
    ap.add_argument("--sample", action="store_true")
    ap.add_argument("--stock", type=int, default=11700)
    ap.add_argument("--kerf", type=float, default=5, help="ширина реза, мм (дробный округляется вверх)")
    ap.add_argument("--ocr-text", help="для фото/скана: сохранить распознанный текст в файл")
    ap.add_argument("--threshold", type=int, default=1000)
    ap.add_argument("--lap", type=float, default=0, help="нахлёст в диаметрах для деталей длиннее хлыста")
    ap.add_argument("--merge-a500", action="store_true")
    ap.add_argument("--algo", choices=("auto", "bfd", "dp"), default="auto")
    ap.add_argument("--tlimit", type=float, default=3.0, help="лимит локального поиска на группу, 0–3 секунды")
    ap.add_argument("--mode", choices=("joint", "split"), default="joint", help="joint — общий раскрой с разбивкой по конструкциям; split — раздельно по конструкциям")
    ap.add_argument("--selftest", action="store_true")
    ap.add_argument("--make-spec", help="сохранить спецификацию примера в .xlsx")
    ap.add_argument("--template", help="сохранить шаблон спецификации .xlsx")
    ap.add_argument("--gui", action="store_true")
    args = ap.parse_args()
    if args.selftest:
        selftest()
        return 0
    if args.template:
        export_spec_xlsx([Row("лист 1", "Эл-1", 1, 1, 12, "А500С", 2750, 10, 2.44, "шт", "образец строки — заменить")], args.template)
        print("Шаблон:", args.template)
        return 0
    if args.make_spec:
        export_spec_xlsx(sample_rows(), args.make_spec, SAMPLE_NOTES)
        print("Спецификация примера:", args.make_spec)
        return 0
    if not (args.input or args.sample) or args.gui:
        run_gui()
        return 0
    if args.sample:
        rows = sample_rows()
    elif os.path.splitext(args.input)[1].lower() in IMAGE_EXT:
        text = ocr_file_text(args.input)
        if args.ocr_text:
            with open(args.ocr_text, "w", encoding="utf-8") as f: f.write(text)
            print("Распознанный текст:", args.ocr_text)
        rows = parse_ocr_text(text, sheet="OCR " + os.path.basename(args.input))
        if not rows: raise SystemExit("Распознавание завершено, но строк спецификации не найдено")
        print("OCR: распознано позиций %d — ОБЯЗАТЕЛЬНО сверьте с исходником" % len(rows))
        for r in rows:
            w = ocr_warnings(r)
            print("  поз.%s Ø%s %s L=%s × %s%s" % (r.pos, r.diam, r.cls, r.length, r.qty, ("  ⚠ " + "; ".join(w)) if w else ""))
    else:
        rows = load_any(args.input)
    args.kerf = kerf_int(args.kerf, print)
    notes = SAMPLE_NOTES if args.sample else ["Источник: " + args.input]
    if not args.sample: print(import_audit(rows, args.input))
    result = calc(rows, args.stock, args.kerf, args.threshold, args.lap, args.merge_a500, args.tlimit, args.algo, split=args.mode == "split")
    print(summary_text(result))
    for check in result["checks"]: print(check["text"])
    if args.output:
        export_xlsx(result, rows, args.output, notes=notes)
        print("Отчёт:", args.output)
    return 0 if all(check["ok"] for check in result["checks"]) else 2

if __name__ == "__main__":
    sys.exit(main())
