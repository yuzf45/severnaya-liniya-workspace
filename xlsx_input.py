import re
import zlib
from dataclasses import fields
from datetime import date, datetime, time, timedelta
from decimal import Decimal, InvalidOperation
from io import BytesIO
from posixpath import normpath
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from data_io import DataError, MIB, TABLES, TASK_COLUMNS, workspace_from_rows


NS = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
REL_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
MAX_XML_SIZE = 64 * MIB
CELL_REF = re.compile(r"([A-Z]+)[1-9][0-9]*")

COLUMNS = {
    "projects": {
        "code": "Код проекта",
        "name": "Название проекта",
        "owner_code": "Код владельца",
        "start_date": "Начало",
        "end_date": "Завершение",
        "status": "Статус",
        "goal": "Цель проекта",
    },
    "employees": {
        "code": "Код сотрудника",
        "full_name": "ФИО",
        "position": "Должность",
        "department": "Подразделение",
    },
    "tasks": TASK_COLUMNS,
    "meetings": {
        "code": "Код встречи",
        "project_code": "Код проекта",
        "title": "Тема встречи",
        "day": "Дата",
        "start_time": "Начало",
        "end_time": "Окончание",
        "participant_codes": "Коды участников",
        "location": "Место",
        "status": "Статус",
        "agenda": "Повестка",
    },
}

REQUIRED = {
    "projects": ("code", "name", "owner_code"),
    "employees": ("code", "full_name"),
    "tasks": ("code", "project_code", "title", "assignee_code", "status", "planned_date", "due_at"),
    "meetings": ("code", "project_code", "title", "day", "start_time", "end_time", "participant_codes"),
}


class WorkbookParts:
    def __init__(self, archive):
        self.archive = archive
        self.size = 0

    def xml(self, name):
        item = self.archive.getinfo(name)
        self.size += item.file_size
        if self.size > MAX_XML_SIZE:
            raise DataError("Таблица XLSX слишком велика для обработки.")
        return ET.fromstring(self.archive.read(item))


def cell_text(element):
    return "".join(node.text or "" for node in element.findall(".//s:t", NS))


def cell_value(cell, shared):
    cell_type = cell.get("t", "n")
    if cell_type == "inlineStr":
        return cell_text(cell)
    value = cell.findtext("s:v", None, NS)
    if value is None:
        if cell.find("s:f", NS) is not None:
            raise DataError("У формулы в ячейке нет сохранённого значения.")
        return None
    if cell_type == "s":
        index = int(value)
        if index < 0:
            raise DataError("Некорректная ссылка на строку XLSX.")
        return shared[index]
    if cell_type == "e":
        raise DataError("Ячейка содержит ошибку Excel.")
    if cell_type == "n":
        number = Decimal(value)
        if not number.is_finite():
            raise DataError("Ячейка содержит некорректное число.")
        return number
    return value


def row_cells(row):
    result = {}
    for cell in row.findall("s:c", NS):
        match = CELL_REF.fullmatch(cell.get("r", ""))
        if not match or match[1] in result:
            raise DataError("В листе есть неверный или повторяющийся адрес ячейки.")
        result[match[1]] = cell
    return result


def read_excel_date(value, mac_epoch, allow_time=False):
    if isinstance(value, Decimal):
        if value < 0 or value >= 3_000_000 or (not mac_epoch and int(value) == 60):
            raise DataError("Некорректная дата Excel.")
        if not allow_time and value != int(value):
            raise DataError("Ожидается дата без времени.")
        if mac_epoch:
            origin = datetime(1904, 1, 1)
        else:
            origin = datetime(1899, 12, 31) if value < 60 else datetime(1899, 12, 30)
        moment = origin + timedelta(days=float(value))
        return moment.isoformat() if value != int(value) else moment.date().isoformat()

    value = str(value).strip()
    try:
        return date.fromisoformat(value).isoformat()
    except ValueError:
        pass
    for pattern in ("%d.%m.%Y", "%d.%m.%Y %H:%M", "%d.%m.%Y %H:%M:%S"):
        try:
            moment = datetime.strptime(value, pattern)
        except ValueError:
            continue
        if pattern == "%d.%m.%Y" or (not allow_time and moment.time() == time()):
            return moment.date().isoformat()
        if allow_time:
            return moment.isoformat()
    if "T" in value or " " in value:
        try:
            moment = datetime.fromisoformat(value)
            if moment.tzinfo is None:
                if allow_time:
                    return moment.isoformat()
                if moment.time() == time():
                    return moment.date().isoformat()
        except ValueError:
            pass
    raise DataError("Некорректная дата. Используйте дату Excel или ДД.ММ.ГГГГ.")


def read_excel_time(value):
    if isinstance(value, Decimal) and 0 <= value < 1:
        offset = timedelta(days=float(value))
        if offset < timedelta(days=1):
            return (datetime(2000, 1, 1) + offset).time()
    elif isinstance(value, str) and ":" in value:
        try:
            parsed = time.fromisoformat(value.strip())
            if parsed.tzinfo is None:
                return parsed
        except ValueError:
            pass
    raise DataError("Некорректное время встречи. Используйте время Excel или ЧЧ:ММ.")


def normalize(field, value, mac_epoch):
    annotation = field.type
    blank = value is None or value == ""
    if annotation is str:
        return "" if blank else str(value)
    if annotation == (str | None):
        return None if blank else str(value)
    if annotation == (tuple[str, ...]):
        return [] if blank else [item.strip() for item in str(value).split(";")]
    if blank:
        return None
    if annotation == (float | None):
        return float(str(value).replace(",", "."))
    return read_excel_date(value, mac_epoch, allow_time=annotation == (date | datetime | None))


def meeting_datetime(values, key, mac_epoch):
    day = date.fromisoformat(read_excel_date(values.get("day"), mac_epoch))
    clock = read_excel_time(values.get(key))
    return datetime.combine(day, clock).isoformat()


def table_rows(root, key, shared, mac_epoch):
    title, model = TABLES[key]
    rows = iter(root.findall("s:sheetData/s:row", NS))
    headers = next(rows, None)
    header_names = {label: name for name, label in COLUMNS[key].items()}
    used = {}
    if headers is not None:
        for column, cell in row_cells(headers).items():
            name = header_names.get(str(cell_value(cell, shared) or "").strip())
            if name is not None:
                if name in used.values():
                    raise DataError(f"Лист «{title}»: заголовок «{COLUMNS[key][name]}» повторяется.")
                used[column] = name
    missing = [COLUMNS[key][name] for name in REQUIRED[key] if name not in used.values()]
    if missing:
        raise DataError(f"Лист «{title}»: нет столбцов {', '.join(missing)}.")

    model_fields = fields(model)
    output = []
    for line, row in enumerate(rows, start=2):
        try:
            values = {
                used[column]: cell_value(cell, shared)
                for column, cell in row_cells(row).items()
                if column in used
            }
            if all(value is None or value == "" for value in values.values()):
                continue
            record = {}
            for field in model_fields:
                try:
                    if field.name in ("starts_at", "ends_at"):
                        clock_field = "start_time" if field.name == "starts_at" else "end_time"
                        record[field.name] = meeting_datetime(values, clock_field, mac_epoch)
                    else:
                        record[field.name] = normalize(field, values.get(field.name), mac_epoch)
                except (ValueError, OverflowError) as error:
                    label = COLUMNS[key].get(field.name, "Дата и время встречи")
                    explanation = str(error) if isinstance(error, DataError) else "некорректное значение."
                    raise DataError(f"«{label}»: {explanation}") from error
            output.append(record)
        except DataError as error:
            raise DataError(f"Лист «{title}», строка {row.get('r', line)}. {error}") from error
    return output


def read_workbook(data):
    try:
        with ZipFile(BytesIO(data)) as archive:
            names = archive.namelist()
            if len(names) != len(set(names)):
                raise DataError("В XLSX повторяются внутренние имена файлов.")
            parts = WorkbookParts(archive)
            workbook = parts.xml("xl/workbook.xml")
            properties = workbook.find("s:workbookPr", NS)
            mac_epoch = properties is not None and properties.get("date1904") in ("1", "true")
            relationships = parts.xml("xl/_rels/workbook.xml.rels")
            targets = {
                item.attrib["Id"]: item.attrib["Target"]
                for item in relationships
                if item.get("Type", "").endswith("/worksheet") and item.get("TargetMode") != "External"
            }
            sheets = workbook.findall("s:sheets/s:sheet", NS)
            titles = {title for title, _ in TABLES.values()}
            if len(sheets) != len(titles) or {sheet.get("name") for sheet in sheets} != titles:
                raise DataError("Нужны ровно четыре листа: «Задачи», «Встречи», «Проекты», «Сотрудники».")
            locations = {}
            for sheet in sheets:
                target = targets[sheet.attrib[REL_ID]]
                name = normpath(target.lstrip("/") if target.startswith("/") else f"xl/{target}")
                if not name.startswith("xl/") or name in locations.values():
                    raise DataError("Некорректная ссылка на лист XLSX.")
                locations[sheet.attrib["name"]] = name
            shared = []
            if "xl/sharedStrings.xml" in names:
                shared = [cell_text(item) for item in parts.xml("xl/sharedStrings.xml").findall("s:si", NS)]
            tables = {
                key: table_rows(parts.xml(locations[title]), key, shared, mac_epoch)
                for key, (title, _) in TABLES.items()
            }
        return workspace_from_rows(tables)
    except DataError:
        raise
    except (BadZipFile, ET.ParseError, IndexError, KeyError, ValueError, InvalidOperation,
            OSError, RuntimeError, OverflowError, zlib.error, NotImplementedError) as error:
        raise DataError("Не удалось прочитать XLSX. Проверьте формат и целостность файла.") from error
