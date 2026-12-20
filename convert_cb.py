# -*- coding: utf-8 -*-
"""
Конвертер выписок банка в аккуратный .xlsx с умной таблицей.

Принимает файлы .xls (HTML-выгрузка или настоящий Excel) и .xlsx.
Создаёт файл  <имя>_оформлен.xlsx  рядом с исходным.
"""
import os
import re
import sys
import warnings
from datetime import datetime

import openpyxl
from html.parser import HTMLParser
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.cell import WriteOnlyCell
from openpyxl.worksheet.cell_range import MultiCellRange
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.table import Table, TableStyleInfo

# ---------- оформление ----------
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(name="Arial", size=10, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Arial", size=10)
BOLD_FONT = Font(name="Arial", size=10, bold=True)
TITLE_FONT = Font(name="Arial", size=12, bold=True, color="1F4E78")
INFO_FONT = Font(name="Arial", size=10, color="404040")
TOTAL_BORDER = Border(top=Side(style="thin", color="1F4E78"))

MONEY_FORMAT = "#,##0.00"
DATE_FORMAT = "dd.mm.yyyy hh:mm"
DATE_FORMATS = ("%d.%m.%Y %H:%M:%S", "%d.%m.%Y %H:%M", "%d.%m.%Y",
                "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y")
MONEY_PREFIXES = ("Оборот", "Сумма", "Остаток")


# ---------- утилиты ----------
def clean(value):
    """Приводит значение к строке без лишних пробелов и неразрывных пробелов."""
    if value is None:
        return ""
    text = str(value).replace("\xa0", " ")
    return re.sub(r"\s+", " ", text).strip()


def is_empty(value):
    return clean(value) == ""


def to_money(value):
    if is_empty(value):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    try:
        return float(clean(value).replace(" ", "").replace(",", "."))
    except ValueError:
        return clean(value)


def to_date(value):
    if isinstance(value, datetime):
        return value
    text = clean(value)
    if not text:
        return None
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            pass
    return text


def to_text(value):
    if is_empty(value):
        return None
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, int):
        return str(value)
    return clean(value)


def column_kind(header):
    if header == "Дата":
        return "date"
    if header.startswith(MONEY_PREFIXES):
        return "money"
    return "text"


# ---------- чтение ----------
def read_rows(path):
    """Возвращает все строки файла как списки значений."""
    with open(path, "rb") as f:
        raw = f.read()

    # Современный .xlsx (zip) — определяем по содержимому, а не по имени файла
    if raw[:2] == b"PK":
        import io
        wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True)
        ws = wb.worksheets[0]
        return [list(row) for row in ws.iter_rows(values_only=True)]

    # Настоящий двоичный Excel (.xls) — читаем через xlrd
    if raw[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        import xlrd
        book = xlrd.open_workbook(file_contents=raw)
        sh = book.sheet_by_index(0)
        rows = []
        for r in range(sh.nrows):
            row = []
            for c in range(sh.ncols):
                cell = sh.cell(r, c)
                v = cell.value
                if cell.ctype == xlrd.XL_CELL_DATE:
                    v = xlrd.xldate.xldate_as_datetime(v, book.datemode)
                elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK,
                                    xlrd.XL_CELL_ERROR):
                    v = None
                row.append(v)
            rows.append(row)
        return rows

    # Текстовая выгрузка (колонки через Tab / ; / ,) под видом Excel
    if raw.lstrip(b"\xef\xbb\xbf \t\r\n")[:1] != b"<":
        return _read_delimited(raw)

    # HTML-выгрузка, сохранённая как .xls (самый частый случай)
    text = None
    for enc in ("utf-8", "cp1251"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = raw.decode("cp1251", errors="replace")
    del raw  # освобождаем память: дальше нужен только текст

    return _parse_html_rows(text)


def _read_delimited(raw):
    """Читает текстовую выгрузку (Tab / ; / ,), кодировка utf-8 или windows-1251."""
    import csv
    import io
    if raw.startswith(b"\xef\xbb\xbf"):
        raw = raw[3:]
    try:
        text = raw.decode("utf-8")
    except UnicodeDecodeError:
        text = raw.decode("cp1251", errors="replace")
    delim = "\t"
    for line in text.splitlines()[:60]:
        if line.lstrip('" ').startswith("Дата"):
            counts = {d: line.count(d) for d in ("\t", ";", ",")}
            best = max(counts, key=counts.get)
            if counts[best] >= 5:
                delim = best
            break
    return [list(r) for r in csv.reader(io.StringIO(text, newline=""),
                                        delimiter=delim, quotechar='"')]


_VOID_TAGS = {"br", "hr", "img", "input", "meta", "link", "col", "area", "base", "wbr"}


class _RowCollector(HTMLParser):
    """Потоковый разбор HTML-таблицы без построения дерева (экономит память:
    файл на десятки мегабайт не раздувается в гигабайт, как с BeautifulSoup).
    Поведение то же: берём все строки <tr>, ячейки <td>/<th>, учитываем
    colspan и пропускаем скрытые элементы (display:none / mso-hide:all)."""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.rows = []
        self._row = None
        self._cell = None
        self._span = 1
        self._hidden_tag = None
        self._hidden_depth = 0
        self._buf = []

    def _commit_text(self):
        # текстовый узел = всё между двумя тегами; режем пробелы по краям узла
        if self._buf:
            piece = "".join(self._buf).strip()
            self._buf = []
            if piece and self._cell is not None and self._hidden_tag is None:
                self._cell.append(piece)

    def _flush_cell(self):
        if self._cell is not None and self._row is not None:
            self._row.append(" ".join(self._cell))
            self._row.extend([""] * (self._span - 1))
        self._cell = None

    def _flush_row(self):
        # строка заголовка у банка бывает не закрыта </tr> — сохраняем её
        # в момент, когда начинается следующая
        self._flush_cell()
        if self._row is not None:
            self.rows.append(self._row)
        self._row = None

    def handle_starttag(self, tag, attrs):
        self._commit_text()
        if self._hidden_tag is not None:
            if tag == self._hidden_tag:
                self._hidden_depth += 1
            return
        style = dict(attrs).get("style")
        if style:
            st = style.replace(" ", "").lower()
            if ("display:none" in st or "mso-hide:all" in st) and tag not in _VOID_TAGS:
                self._hidden_tag, self._hidden_depth = tag, 1
                return
        if tag == "tr":
            self._flush_row()
            self._row = []
        elif tag in ("td", "th"):
            self._flush_cell()
            try:
                self._span = max(1, int(dict(attrs).get("colspan", 1) or 1))
            except ValueError:
                self._span = 1
            self._cell = []

    def handle_endtag(self, tag):
        self._commit_text()
        if self._hidden_tag is not None:
            if tag == self._hidden_tag:
                self._hidden_depth -= 1
                if self._hidden_depth == 0:
                    self._hidden_tag = None
            return
        if tag in ("td", "th"):
            self._flush_cell()
        elif tag in ("tr", "thead", "tbody", "table"):
            self._flush_row()

    def handle_data(self, data):
        if self._hidden_tag is None and self._cell is not None:
            self._buf.append(data)


def _parse_html_rows(text):
    parser = _RowCollector()
    step = 1 << 20  # подаём по 1 МБ, чтобы не копировать весь файл целиком
    for i in range(0, len(text), step):
        parser.feed(text[i:i + step])
    parser.close()
    parser._commit_text()
    parser._flush_row()
    return parser.rows


# ---------- разбор структуры отчёта ----------
KNOWN_WORDS = ("Счет", "ИНН", "Наименование", "№ док-та", "Оп", "МФО",
               "Оборот Дебет", "Оборот Кредит", "Назначение платежа")


def normalize_header(name):
    """
    Если в заголовке склеено несколько названий колонок
    («Счет ИНН Наименование ...»), оставляем первое: «Счет».
    """
    hits = sum(1 for w in KNOWN_WORDS if w in name)
    if hits >= 2:
        return name.split()[0]
    return name


def unique_names(names):
    """Делает имена колонок уникальными: ИНН, ИНН (2) и т. д."""
    seen, result = {}, []
    for i, name in enumerate(names, 1):
        name = name or f"Колонка {i}"
        if name in seen:
            seen[name] += 1
            name = f"{name} ({seen[name]})"
        else:
            seen[name] = 1
        result.append(name)
    return result


def fix_account_values(header, rows):
    """В колонке «Счет» оставляем только номер счёта (первое число в ячейке)."""
    if "Счет" not in header:
        return rows
    i = header.index("Счет")
    fixed = []
    for row in rows:
        row = list(row)
        value = clean(row[i])
        m = re.match(r"(\d{10,})", value)
        if m:
            row[i] = m.group(1)
        fixed.append(row)
    return fixed


def split_account_column(header, rows):
    """
    В HTML-выгрузке колонка «Cчет/ИНН» содержит: «счёт/ИНН/наименование».
    Разбиваем её на три отдельные колонки: Счет, ИНН, Наименование.
    """
    for i, name in enumerate(header):
        if re.fullmatch(r"[CС]чет\s*/\s*ИНН", name):
            new_header = header[:i] + ["Счет", "ИНН", "Наименование"] + header[i + 1:]
            new_rows = []
            for row in rows:
                parts = [p.strip() for p in clean(row[i]).split("/", 2)] if not is_empty(row[i]) else []
                parts += [""] * (3 - len(parts))
                new_rows.append(row[:i] + parts[:3] + row[i + 1:])
            return new_header, new_rows
    return header, rows


def split_report(rows):
    """Делит отчёт на: строки шапки (meta), заголовки колонок и данные."""
    header_idx = None
    for i, row in enumerate(rows):
        if row and clean(row[0]) == "Дата":
            header_idx = i
            break
    if header_idx is None:
        raise ValueError("не найдена строка заголовков (ячейка «Дата»)")

    # Шапка: непустые строки над таблицей
    meta = []
    for row in rows[:header_idx]:
        line = "   ".join(clean(v) for v in row if not is_empty(v))
        if line:
            meta.append(line)

    # Заголовки: убираем пустые хвостовые колонки
    raw_header = [normalize_header(clean(h)) for h in rows[header_idx]]
    width = max(i for i, h in enumerate(raw_header, 1) if h) if any(raw_header) else 0
    header = raw_header[:width]

    # Данные: строки без содержимого пропускаем
    data, footer = [], []
    for row in rows[header_idx + 1:]:
        values = list(row[:width]) + [None] * (width - len(row))
        if all(is_empty(v) for v in values):
            continue
        if clean(values[0]).lower().startswith("итог"):
            footer.append(values)  # итоговые строки банка выносим из таблицы
            continue
        data.append(values)

    if not data:
        raise ValueError("в отчёте нет строк с данными")
    return meta, header, data, footer


# ---------- запись ----------
def build(out_path, meta, header, data, footer):
    """Пишет оформленный .xlsx потоковым способом (write_only): строки не
    накапливаются в памяти, поэтому выписки на десятки тысяч строк не
    «роняют» бесплатный сервер. Внешний вид и формулы — те же.
    Примечание: список data при этом преобразуется «на месте»."""
    kinds = [column_kind(h) for h in header]
    ncol = len(header)
    last_col = get_column_letter(ncol)

    # Преобразуем значения один раз и заодно считаем ширину текстовых колонок
    longest = [len(h) for h in header]
    for i, values in enumerate(data):
        new = []
        for c, (value, kind) in enumerate(zip(values, kinds)):
            if kind == "money":
                value = to_money(value)
            elif kind == "date":
                value = to_date(value)
            else:
                value = to_text(value)
                n = len(value) if value else 0
                if n > longest[c]:
                    longest[c] = n
            new.append(value)
        data[i] = new

    widths = []
    for c, kind in enumerate(kinds):
        if kind in ("date", "money"):
            widths.append(18)
        else:
            widths.append(min(max(12, longest[c] + 2), 60))

    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("Выписка")
    ws.sheet_view.showGridLines = False

    header_row = len(meta) + 2          # шапка + пустая строка
    first = header_row + 1
    last = first + len(data) - 1
    total_row = last + 1

    # Свойства листа задаём ДО записи строк (требование потокового режима)
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.row_dimensions[header_row].height = 30
    ws.freeze_panes = f"A{first}"
    ws.print_title_rows = f"{header_row}:{header_row}"
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    # Шапка отчёта (строки объединяются на всю ширину таблицы)
    merges = []
    for i, line in enumerate(meta, start=1):
        cell = WriteOnlyCell(ws, value=line)
        cell.font = TITLE_FONT if (i == 1 or "Сведения" in line) else INFO_FONT
        cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.append([cell])
        if ncol > 1:
            merges.append(f"A{i}:{last_col}{i}")
    if merges:
        ws.merged_cells = MultiCellRange(merges)
    ws.append([])  # пустая строка перед таблицей

    # Заголовки
    head_cells = []
    for name in header:
        cell = WriteOnlyCell(ws, value=name)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        head_cells.append(cell)
    ws.append(head_cells)

    # Данные
    wrap_text_cols = [k == "text" and w >= 60 for k, w in zip(kinds, widths)]
    for values in data:
        row = []
        for c, (value, kind) in enumerate(zip(values, kinds)):
            cell = WriteOnlyCell(ws, value=value)
            cell.font = BODY_FONT
            if kind == "money":
                cell.number_format = MONEY_FORMAT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif kind == "date":
                cell.number_format = DATE_FORMAT
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif wrap_text_cols[c]:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            row.append(cell)
        ws.append(row)

    # Умная таблица (фильтры, полосы, автоматическое расширение)
    table = Table(displayName="Vypiska", ref=f"A{header_row}:{last_col}{last}")
    table._initialise_columns()  # в потоковом режиме имена колонок задаём вручную
    for col, name in zip(table.tableColumns, header):
        col.name = str(name)
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2", showRowStripes=True, showColumnStripes=False
    )
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")  # предупреждение о ручных колонках — мы их задали
        ws.add_table(table)

    # Строка «Итого» под таблицей. SUBTOTAL считает только видимые строки,
    # поэтому итог меняется при фильтрации.
    total_cells = []
    for c, kind in enumerate(kinds, 1):
        cell = WriteOnlyCell(ws)
        if c == 1:
            cell.value = "Итого по видимым строкам"
            cell.font = BOLD_FONT
        if kind == "money":
            col = get_column_letter(c)
            cell.value = f"=SUBTOTAL(9,{col}{first}:{col}{last})"
            cell.font = BOLD_FONT
            cell.number_format = MONEY_FORMAT
            cell.alignment = Alignment(horizontal="right", vertical="center")
        cell.border = TOTAL_BORDER
        total_cells.append(cell)
    ws.append(total_cells)

    # Итоговые строки самого банка (как есть, с суммами)
    for values in footer:
        row = [None] * ncol
        first_cell = WriteOnlyCell(ws, value=clean(values[0]))
        first_cell.font = BOLD_FONT
        row[0] = first_cell
        for c, kind in enumerate(kinds, 1):
            if kind == "money" and c - 1 < len(values):
                cell = WriteOnlyCell(ws, value=to_money(values[c - 1]))
                cell.font = BOLD_FONT
                cell.number_format = MONEY_FORMAT
                cell.alignment = Alignment(horizontal="right", vertical="center")
                row[c - 1] = cell
        ws.append(row)

    wb.save(out_path)


# ---------- запуск ----------
def convert(path, out_dir=None):
    """Оформляет файл. Результат кладёт рядом с исходным или в out_dir."""
    rows = read_rows(path)
    meta, header, data, footer = split_report(rows)
    del rows
    n_data = len(data)
    header, combined = split_account_column(header, data + footer)
    del data, footer
    combined = fix_account_values(header, combined)
    data, footer = combined[:n_data], combined[n_data:]
    del combined
    header = unique_names(header)
    base, _ = os.path.splitext(path)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
        base = os.path.join(out_dir, os.path.basename(base))
    out = base + "_оформлен.xlsx"
    build(out, meta, header, data, footer)
    return out, n_data


def main():
    files = sys.argv[1:]
    if not files:
        print("Перетащите файл .xls или .xlsx на convert.bat")
        input("Нажмите Enter для выхода...")
        return
    for path in files:
        try:
            out, count = convert(path)
            print(f"Готово: {out}  (строк: {count})")
        except Exception as exc:
            print(f"Ошибка с файлом {path}: {exc}")


if __name__ == "__main__":
    main()