# egrn_to_excel.py
import re, sys
from pathlib import Path
from pypdf import PdfReader
from openpyxl import Workbook

def txt(p):
    t = "\n".join((pg.extract_text() or "") for pg in PdfReader(p).pages)
    return re.sub(r"\s+", " ", t)

def g(pat, t, grp=1):
    m = re.search(pat, t, re.S)
    return m.group(grp).strip() if m else ""

FIELDS = [
    ("Файл", None),
    ("Дата выписки", r"Дата присвоения кадастрового номера:\s*(\d{2}\.\d{2}\.\d{4})"),
    ("Кадастровый номер", r"Кадастровый номер:\s*(\d+:\d+:\d+:\d+)"),
    ("Адрес", r"Адрес:\s*(.*?)\s*Площадь"),
    ("Площадь, м2", r"Площадь, м2:\s*([\d.,]+)"),
    ("Этаж", r"Этаж\s*№\s*(\S+)"),
    ("Вид помещения", r"Вид жилого помещения:\s*(\S+)"),
    ("Кадастровая стоимость", r"Кадастровая стоимость, руб:\s*(.*?)\s*Кадастровые номера иных"),
    ("КН здания", r"расположен объект недвижимости:\s*(\d+:\d+:\d+:\d+)"),
    ("Правообладатель", r"1\.1\s+(.*?),\s*ИНН"),
    ("ИНН", r"ИНН:\s*(\d+)"),
    ("ОГРН", r"ОГРН:\s*(\d+)"),
    ("Вид права", r"права:\s*2\.1\s+(\S+)"),
    ("Номер регистрации", r"(\d+:\d+:\d+:\d+-\d+/\d+/\d{4}-\d+)"),
    ("Дата/время регистрации", r"\d+/\d+/\d{4}-\d+\s+(\d{2}\.\d{2}\.\d{4} \d{2}:\d{2}:\d{2})"),
    ("Документ-основание", r"3\.1\s+(.*?)(?=\s*4\s+Ограничение|$)"),
    ("Обременения", r"обременение объекта недвижимости:\s*(.*?)\s*5\s+Заявленные"),
]

def main(root):
    wb = Workbook(); ws = wb.active; ws.title = "ЕГРН"
    ws.append([f for f, _ in FIELDS])
    for p in sorted(Path(root).rglob("*.pdf")):
        try:
            t = txt(p)
            ws.append([p.name if pat is None else g(pat, t) for _, pat in FIELDS])
        except Exception as e:
            ws.append([p.name, f"ОШИБКА: {e}"])
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = min(
            60, max(len(str(c.value or "")) for c in col) + 2)
    ws.freeze_panes = "A2"
    out = Path(root) / "egrn_summary.xlsx"
    wb.save(out); print("Сохранено:", out, "строк:", ws.max_row - 1)

if __name__ == "__main__":
    root = sys.argv[1] if len(sys.argv) > 1 else input("Папка с выписками: ").strip('" ')
    main(root)
    if len(sys.argv) < 2: input("Enter для выхода")