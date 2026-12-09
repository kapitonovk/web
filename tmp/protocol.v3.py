"""
Read auction protocol files: DOCX and PDF.
Write one Excel file for merge with the database.

INPUT can be:
- one .docx or .pdf file
- a folder with .docx and/or .pdf files
- a .zip file with .docx and/or .pdf files inside

Examples:
python protocol.v2.updated.py protocols.zip -o updates.xlsx
python protocol.v2.updated.py protocols/ -o updates.xlsx
python protocol.v2.updated.py one.docx -o updates.xlsx
python protocol.v2.updated.py one.pdf -o updates.xlsx

Optional second file (--base):
your current database Excel.
Use it only if you want type 3 to fill
"протокол подведения итогов" from a date column.
"""

from argparse import ArgumentParser
from pathlib import Path
from re import DOTALL, IGNORECASE, match, search, sub
from sys import argv
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from docx import Document
from openpyxl import Workbook, load_workbook

try:
    import pdfplumber
except ImportError:
    pdfplumber = None

COL_ADDRESS = "адрес_исходник"
COL_CLEAN_ADDRESS = "Адрес"
COL_LOT = "№"
COL_STATUS = "статус"
COL_REVIEW = "протокол рассмотрения заявок"
COL_RESULT = "протокол подведения итогов"
COL_CUSTOMER = "покупатель"
COL_PRICE = "цена"
COL_SECOND_NAME = "2-я ставка: участник"
COL_SECOND_PRICE = "2-я ставка: цена"

DASH = "—"

DATE_COL_DEFAULT = "Дата аукциона"

STATUS = {
    1: "свободно",
    2: "Подготовка договора",
    3: "Проведение АУК",
}

MONTHS = {
    "января": "01",
    "февраля": "02",
    "марта": "03",
    "апреля": "04",
    "мая": "05",
    "июня": "06",
    "июля": "07",
    "августа": "08",
    "сентября": "09",
    "октября": "10",
    "ноября": "11",
    "декабря": "12",
}

STREET = [
    ("пр-кт", r"проспект|пр-кт\.?"),
    ("пр-д", r"проезд|пр-д\.?"),
    ("кв-л", r"квартал|кв-л\.?"),
    ("б-р", r"бульвар|б-р\.?"),
    ("пер.", r"переулок|пер\.?"),
    ("наб.", r"набережная|наб\.?"),
    ("пл.", r"площадь|пл\.?"),
    ("туп.", r"тупик|туп\.?"),
    ("ал.", r"аллея|ал\.?"),
    ("дор.", r"дорога|дор\.?"),
    ("ш.", r"шоссе|ш\.?"),
    ("ул.", r"улица|ул\.?"),
]

STOP = (
    r"д\.|дом|влд\.?|з/у|корп\.?|к\.|стр\.|строен|"
    r"кв\.|квартира|помещ|ком\.|комната|м\s*[/\-]\s*м"
)

HOUSE = [
    ("д.", r"д\.|дом|влд\.?|владение|з/у"),
    ("к.", r"корп\.?|корпус|(?<![а-яa-z])к\."),
    ("стр.", r"стр\.|строение"),
]

LOT_MARK = r"м\s*[/\-]\s*м|машино-?место|квартира|кв\.|помещение|помещ\.|пом\.|мм|м\/м"

# "Занявший второе место признается Участник ... (порядковый номер заявки N),
# предложивший цену в размере X руб."
SECOND_RE = (
    r"Занявш\w*\s+(?:второе|2-?е)\s+место\s+призна[её]тся\s+Участник\w*\s+"
    r"(?P<name>.{1,300}?)\s*"
    r"\(\s*порядковый\s+номер\s*заявки\s*\d+\s*\)\s*,?\s*"
    r"предложивш\w*\s+(?:(?!руб).){0,60}?размере\s+"
    r"(?P<price>\d[\d\s]*(?:[.,]\d{1,2})?)\s*руб"
)


def clean(text):
    return (text or "").replace("\xa0", " ").replace("\u202f", " ")


def read_text_docx(path):
    doc = Document(path)
    parts = []
    for p in doc.paragraphs:
        t = clean(p.text).strip()
        if t:
            parts.append(t)
    return "\n".join(parts)


def reflow_pdf_lines(lines):
    parts = []
    current = ""
    for line in lines:
        line = clean(line).strip()
        if not line:
            continue
        if match(r"^\d+\.\s", line):
            if current:
                parts.append(current)
            current = line
        elif current:
            current += " " + line
        else:
            current = line
    if current:
        parts.append(current)
    return "\n".join(parts)


def read_text_pdf(path):
    if pdfplumber is None:
        raise RuntimeError("Для PDF нужен пакет pdfplumber. Установите: pip install pdfplumber")
    lines = []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            lines.extend(text.splitlines())
    return reflow_pdf_lines(lines)


def read_text(path):
    if path.suffix.lower() == ".pdf":
        return read_text_pdf(path)
    return read_text_docx(path)


def is_protocol_name(path):
    name = path.name
    if path.suffix.lower() not in {".docx", ".pdf"}:
        return False
    if name.startswith(("~$", "._", ".")):
        return False
    return True


def find_docx(input_path):
    input_path = Path(input_path)
    if input_path.is_file() and input_path.suffix.lower() in {".docx", ".pdf"}:
        return [input_path]
    if input_path.is_dir():
        return sorted(p for p in input_path.rglob("*") if p.is_file() and is_protocol_name(p))
    if input_path.suffix.lower() == ".zip":
        tmp = TemporaryDirectory()
        with ZipFile(input_path) as z:
            z.extractall(tmp.name)
        folder = Path(tmp.name)
        files = sorted(p for p in folder.rglob("*") if p.is_file() and is_protocol_name(p))
        find_docx._tmp = tmp
        return files
    raise SystemExit(f"Input must be a .docx, .pdf, a folder, or a .zip: {input_path}")


def protocol_number(text):
    m = search(r"ПРОТОКОЛ\s*№\s*(\S+)", text)
    return m.group(1).strip() if m else ""


def protocol_date(text):
    m = search(r'"(\d{1,2})"\s+([а-яё]+)\s+(\d{4})', text, IGNORECASE)
    if not m:
        return ""
    day, month_name, year = m.group(1), m.group(2).lower(), m.group(3)
    month = MONTHS.get(month_name)
    if not month:
        return ""
    return f"{int(day):02d}.{month}.{year}"


def address(text):
    m = search(r"расположенного по адресу:\s*(.+)", text, IGNORECASE)
    if not m:
        return ""
    return m.group(1).strip().rstrip(".")


def split_addr(raw):
    m = search(rf"(.*?)(?:,\s*)?(?:{LOT_MARK})\s*(.+)$", raw, IGNORECASE)
    if not m:
        return raw, "", False, "no lot number"
    head = m.group(1).strip(" ,")
    tail = m.group(2).strip(" .")
    if search(r"\sи\s", tail, IGNORECASE):
        return head, tail, False, "several lots"
    lot = tail.split()[0] if tail else ""
    if not lot:
        return head, "", False, "no lot number"
    return head, lot, True, ""


def flip_ordinal(name):
    words = name.split()
    nums = []
    rest = []
    for w in words:
        if search(r"^\d+-(?:я|й)$", w, IGNORECASE):
            nums.append(w)
        else:
            rest.append(w)
    if nums:
        return " ".join(rest + nums)
    return name


def tidy_address(addr):
    street_name = None
    street_type = None
    rest = addr
    for short, pat in STREET:
        m = search(rf"(?:{pat})\s+(.+?)(?=,|$|\s+(?:{STOP}))", addr, IGNORECASE)
        if m:
            street_name = m.group(1).strip(" .")
            street_type = short
            rest = addr[m.end():]
            break
    if street_name is None:
        for short, pat in STREET:
            m = search(rf"([^,]+)\s+(?:{pat})(?=,|$)", addr, IGNORECASE)
            if m:
                street_name = m.group(1).strip(" .")
                street_type = short
                rest = addr[m.end():]
                break
    if not street_name:
        return ""
    street_name = flip_ordinal(street_name)
    parts = [f"{street_name} {street_type}"]
    for label, pat in HOUSE:
        m = search(
            rf"(?:{pat})\s*([0-9A-Za-zА-Яа-яЁё][0-9A-Za-zА-Яа-яЁё/_-]*)",
            rest,
            IGNORECASE,
        )
        if m:
            parts.append(f"{label} {m.group(1).upper()}")
    return ", ".join(parts)


def match_key(tidy, lot):
    s = f"{tidy} | {lot}".lower().replace("ё", "е")
    return sub(r"\s+", " ", s).strip()


def classify(text):
    one = "единственным участником аукциона" in text.lower()
    failed = "несостоявшимся" in text.lower()
    if one:
        return 2
    if failed:
        return 1
    if "аукцион признан" not in text.lower():
        return 3
    return 0


def customer_and_price(text):
    m = search(
        r"единственным участником аукциона:\s*(.+?)\s*\(порядковый номер заявки",
        text,
        IGNORECASE,
    )
    customer = m.group(1).strip() if m else ""
    m = search(r"на сумму\s+([\d\s]+(?:[.,]\d{1,2})?)\s*руб", text, IGNORECASE)
    price = ""
    if m:
        price = m.group(1).replace(" ", "").replace(",", ".")
    return customer, price


def winner_and_price_multi(text):
    m = search(
        r"Победител[её]м аукциона призна[её]тся Участник\s+(.+?)\s*"
        r"\(порядковый номер\s*заявки\s*\d+\)\s*,?\s*"
        r"предложивш\w*\s+наибольшую цену в размере\s+"
        r"([\d\s]+(?:[.,]\d{1,2})?)\s*руб",
        text,
        IGNORECASE,
    )
    if not m:
        return "", ""
    customer = m.group(1).strip()
    price = m.group(2).replace(" ", "").replace(",", ".")
    return customer, price


def second_bid(text, winner_name=""):
    """
    Second place from the protocol phrase
    'Занявший второе место признается Участник ... (порядковый номер заявки N),
    предложивший цену в размере X руб.'
    No such phrase (only one bid) or it cannot be read in full: ("—", "—").
    """
    m = search(SECOND_RE, text, IGNORECASE | DOTALL)
    if not m:
        return DASH, DASH
    name = sub(r"\s+", " ", m.group("name")).strip(" ,.;:")
    price = sub(r"\s+", "", m.group("price")).replace(",", ".").strip(".")
    if not name or not price:
        return DASH, DASH
    return name, price


def failed_auction_start_price(text):
    """Read item 5 starting contract price for case 1 (no participants)."""
    m = search(
        r"(?:^|\n)\s*5\.\s*Начальная\s*\(минимальная\)\s*цена\s*Договора\s*:\s*"
        r"([\d\s]+(?:[.,]\d{1,2})?)\s*руб",
        text,
        IGNORECASE,
    )
    if not m:
        return ""
    return m.group(1).replace(" ", "").replace(",", ".")


def review_string(number, date):
    if not number or not date:
        return ""
    return f"{number} от {date}"


def load_dates_from_base(base_path, address_col, lot_col, date_col):
    wb = load_workbook(base_path, read_only=True, data_only=True)
    ws = wb.active
    rows = ws.iter_rows(values_only=True)
    header = [str(c).strip() if c is not None else "" for c in next(rows)]
    need = [address_col, lot_col, date_col]
    missing = [c for c in need if c not in header]
    if missing:
        wb.close()
        raise SystemExit(f"Base file must have columns {need}. Missing: {missing}. Found: {header}")
    i_addr = header.index(address_col)
    i_lot = header.index(lot_col)
    i_date = header.index(date_col)
    out = {}
    for row in rows:
        raw = row[i_addr]
        lot = row[i_lot]
        dt = row[i_date]
        if raw is None or lot is None:
            continue
        key = match_key(tidy_address(str(raw)) or str(raw), str(lot).strip())
        if hasattr(dt, "strftime"):
            out[key] = dt.strftime("%d.%m.%Y")
        elif dt:
            out[key] = str(dt)
    wb.close()
    return out


def empty_row():
    return {
        COL_ADDRESS: "",
        COL_CLEAN_ADDRESS: "",
        COL_LOT: "",
        COL_STATUS: "",
        COL_REVIEW: "",
        COL_RESULT: "",
        COL_CUSTOMER: "",
        COL_PRICE: "",
        COL_SECOND_NAME: DASH,
        COL_SECOND_PRICE: DASH,
        "source_file": "",
        "case": "",
        "note": "",
    }


def parse_one(path, dates_from_base):
    row = empty_row()
    row["source_file"] = path.name
    try:
        text = read_text(path)
    except Exception as e:
        row["case"] = "unknown"
        row["note"] = f"не удалось прочитать файл: {type(e).__name__}"
        return row, False
    number = protocol_number(text)
    date = protocol_date(text)
    raw = address(text)
    head, lot, split_ok, split_note = split_addr(raw) if raw else ("", "", False, "no address")
    tidy = tidy_address(head or raw) if (head or raw) else ""
    case = classify(text)
    row[COL_ADDRESS] = raw
    row[COL_CLEAN_ADDRESS] = tidy
    row[COL_LOT] = lot
    row["case"] = case or "unknown"
    if not split_ok:
        row["note"] = split_note
        return row, False
    if not number or not date or not tidy or case == 0:
        row["note"] = "missing field or unknown type"
        return row, False
    row[COL_REVIEW] = review_string(number, date)
    row[COL_STATUS] = STATUS[case]
    if case == 1:
        row[COL_PRICE] = failed_auction_start_price(text)
    if case == 2:
        customer, price = customer_and_price(text)
        if not customer or not price:
            customer, price = winner_and_price_multi(text)
        row[COL_CUSTOMER] = customer
        row[COL_PRICE] = price
        if not customer or not price:
            row["note"] = "Тип 2 (1 покупатель), но цена и имя не извлечены"
            return row, False
        try:
            row[COL_SECOND_NAME], row[COL_SECOND_PRICE] = second_bid(text, customer)
        except Exception:
            row[COL_SECOND_NAME], row[COL_SECOND_PRICE] = DASH, DASH
    if case == 3:
        if dates_from_base:
            key = match_key(tidy, lot)
            auc_date = dates_from_base.get(key, "")
            if auc_date:
                row[COL_RESULT] = review_string(number, auc_date)
            else:
                row["note"] = "Тип 3 (проведение АУК), но доп. данные по лоту не извлечены из таблицы"
    return row, True


def write_excel(ok_rows, bad_rows, out_path):
    cols = [
        COL_ADDRESS,
        COL_CLEAN_ADDRESS,
        COL_LOT,
        COL_STATUS,
        COL_REVIEW,
        COL_RESULT,
        COL_CUSTOMER,
        COL_PRICE,
        COL_SECOND_NAME,
        COL_SECOND_PRICE,
        "source_file",
        "case",
        "note",
    ]
    wb = Workbook()
    ws = wb.active
    ws.title = "updates"
    ws.append(cols)
    for row in ok_rows:
        ws.append([row[c] for c in cols])
    ws2 = wb.create_sheet("needs_review")
    ws2.append(cols)
    for row in bad_rows:
        ws2.append([row[c] for c in cols])
    wb.save(out_path)


def run_job(input_path, out_path, base=None, address_col=COL_CLEAN_ADDRESS, lot_col=COL_LOT, date_col=DATE_COL_DEFAULT, progress=None):
    def say(msg):
        if progress:
            progress(msg)
    say("Ищу файлы…")
    files = find_docx(input_path)
    if not files:
        raise SystemExit("No .docx or .pdf files found.")
    say(f"Найдено файлов: {len(files)}")
    dates_from_base = {}
    if base:
        say("Читаю базу…")
        dates_from_base = load_dates_from_base(base, address_col, lot_col, date_col)
    ok_rows = []
    bad_rows = []
    total = len(files)
    for i, f in enumerate(files, 1):
        say(f"{i}/{total} {f.name}")
        row, ok = parse_one(f, dates_from_base)
        if ok:
            ok_rows.append(row)
        else:
            bad_rows.append(row)
    say("Пишу Excel…")
    write_excel(ok_rows, bad_rows, out_path)
    return len(ok_rows), len(bad_rows)


def main():
    p = ArgumentParser(description="Make a merge Excel from protocol DOCX/PDF files.")
    p.add_argument("input", help="A .docx, a .pdf, a folder, or a .zip")
    p.add_argument("-o", "--out", required=True, help="Output .xlsx path")
    p.add_argument("--base", help="Current database Excel (optional)")
    p.add_argument("--date-col", default=DATE_COL_DEFAULT, help="Date column in --base")
    p.add_argument("--address-col", default=COL_CLEAN_ADDRESS, help="Address column in --base")
    p.add_argument("--lot-col", default=COL_LOT, help="Lot column in --base")
    args = p.parse_args()
    n_ok, n_bad = run_job(
        args.input,
        args.out,
        base=args.base,
        address_col=args.address_col,
        lot_col=args.lot_col,
        date_col=args.date_col,
    )
    print(f"ok: {n_ok} review: {n_bad} -> {args.out}")


def run_gui():
    from tkinter import StringVar, Tk
    from tkinter.filedialog import askdirectory, askopenfilename, asksaveasfilename
    from tkinter.messagebox import showerror, showinfo
    from tkinter.ttk import Button, Entry, Frame, Label
    root = Tk()
    root.title("Разбор протоколов")
    root.resizable(False, False)
    input_var = StringVar()
    out_var = StringVar()
    base_var = StringVar()
    address_var = StringVar(value=COL_CLEAN_ADDRESS)
    lot_var = StringVar(value=COL_LOT)
    date_var = StringVar(value=DATE_COL_DEFAULT)
    def pick_input_file():
        path = askopenfilename(title="Входной файл", filetypes=[("Word / PDF / Zip", "*.docx *.pdf *.zip"), ("Word", "*.docx"), ("PDF", "*.pdf"), ("Zip", "*.zip")])
        if path:
            input_var.set(path)
    def pick_input_folder():
        path = askdirectory(title="Папка с протоколами")
        if path:
            input_var.set(path)
    def pick_out():
        path = asksaveasfilename(title="Куда сохранить Excel", defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if path:
            out_var.set(path)
    def pick_base():
        path = askopenfilename(title="База (Excel)", filetypes=[("Excel", "*.xlsx *.xlsm *.xls")])
        if path:
            base_var.set(path)
    status_var = StringVar(value="Укажите вход и выход, затем «Обработать».")
    busy = {"on": False}
    def say(msg):
        status_var.set(msg)
        root.update_idletasks()
    def go():
        if busy["on"]:
            return
        inp = input_var.get().strip()
        out = out_var.get().strip()
        if not inp or not out:
            showerror("Ошибка", "Нужно указать вход и выход.")
            return
        base = base_var.get().strip() or None
        busy["on"] = True
        run_btn.state(["disabled"])
        root.config(cursor="watch")
        say("Работаю…")
        try:
            n_ok, n_bad = run_job(inp, out, base=base, address_col=address_var.get().strip(), lot_col=lot_var.get().strip(), date_col=date_var.get().strip(), progress=say)
        except (SystemExit, Exception) as e:
            say("Ошибка.")
            showerror("Ошибка", str(e) or type(e).__name__)
            return
        finally:
            busy["on"] = False
            run_btn.state(["!disabled"])
            root.config(cursor="")
        say(f"Готово: ok {n_ok}, на проверку {n_bad}")
        showinfo("Готово", f"ok: {n_ok}\nreview: {n_bad}\n{out}")
    pad = {"padx": 8, "pady": 4}
    frm = Frame(root, padding=12)
    frm.grid()
    Label(frm, text="Вход (docx, pdf, папка или zip)").grid(row=0, column=0, sticky="w", **pad)
    Entry(frm, textvariable=input_var, width=50).grid(row=1, column=0, columnspan=2, sticky="we", **pad)
    Button(frm, text="Файл", command=pick_input_file).grid(row=1, column=2, **pad)
    Button(frm, text="Папка", command=pick_input_folder).grid(row=1, column=3, **pad)
    Label(frm, text="Выход (xlsx)").grid(row=2, column=0, sticky="w", **pad)
    Entry(frm, textvariable=out_var, width=50).grid(row=3, column=0, columnspan=2, sticky="we", **pad)
    Button(frm, text="Обзор", command=pick_out).grid(row=3, column=2, **pad)
    Label(frm, text="База (xlsx, необязательно)").grid(row=4, column=0, sticky="w", **pad)
    Entry(frm, textvariable=base_var, width=50).grid(row=5, column=0, columnspan=2, sticky="we", **pad)
    Button(frm, text="Обзор", command=pick_base).grid(row=5, column=2, **pad)
    Label(frm, text="Столбцы в базе").grid(row=6, column=0, sticky="w", **pad)
    Label(frm, text="Адрес").grid(row=7, column=0, sticky="w", **pad)
    Entry(frm, textvariable=address_var, width=30).grid(row=7, column=1, sticky="w", **pad)
    Label(frm, text="Лот").grid(row=8, column=0, sticky="w", **pad)
    Entry(frm, textvariable=lot_var, width=30).grid(row=8, column=1, sticky="w", **pad)
    Label(frm, text="Дата аукциона").grid(row=9, column=0, sticky="w", **pad)
    Entry(frm, textvariable=date_var, width=30).grid(row=9, column=1, sticky="w", **pad)
    run_btn = Button(frm, text="Обработать", command=go)
    run_btn.grid(row=10, column=0, columnspan=2, sticky="w", padx=8, pady=12)
    Label(frm, textvariable=status_var, wraplength=520).grid(row=11, column=0, columnspan=4, sticky="w", padx=8, pady=(0, 8))
    root.mainloop()


if __name__ == "__main__":
    if len(argv) > 1:
        main()
    else:
        run_gui()