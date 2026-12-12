import csv
import json
import math
import zlib
from dataclasses import asdict, fields, replace
from datetime import date, datetime
from io import BytesIO, StringIO
from pathlib import PurePath
from zipfile import ZIP_DEFLATED, ZIP_STORED, BadZipFile, ZipFile

from models import Document, DocumentLink, Employee, Meeting, Project, Settings, Task, TIMEZONES, Workspace


MIB = 1024 * 1024
MATERIAL_FILE_LIMIT = 5 * MIB
MATERIAL_TOTAL_LIMIT = 20 * MIB
MANIFEST_LIMIT = 32 * MIB
ARCHIVE_LIMIT = 64 * MIB
MATERIAL_EXTENSIONS = {".docx", ".txt"}

TABLES = {
    "projects": ("Проекты", Project),
    "employees": ("Сотрудники", Employee),
    "tasks": ("Задачи", Task),
    "meetings": ("Встречи", Meeting),
}

TASK_COLUMNS = {
    "code": "Код задачи",
    "project_code": "Код проекта",
    "title": "Название задачи",
    "assignee_code": "Код ответственного",
    "status": "Статус",
    "priority": "Приоритет",
    "planned_date": "Дата плана",
    "started_at": "Начало работы",
    "planned_hours": "План, ч",
    "due_at": "Срок",
    "completed_date": "Дата завершения",
    "comment": "Комментарий",
}

CODE_FIELDS = {"code", "project_code", "owner_code", "assignee_code"}
REQUIRED_TEXT_FIELDS = {"name", "title", "full_name"}
FIELD_LABELS = TASK_COLUMNS | {
    "code": "Код",
    "name": "Название проекта",
    "owner_code": "Код владельца",
    "start_date": "Начало проекта",
    "end_date": "Завершение проекта",
    "goal": "Цель проекта",
    "full_name": "ФИО",
    "position": "Должность",
    "department": "Подразделение",
    "title": "Тема встречи",
    "starts_at": "Начало встречи",
    "ends_at": "Окончание встречи",
    "participant_codes": "Коды участников",
    "location": "Место",
    "agenda": "Повестка",
}


class DataError(ValueError):
    """An input error that can be shown in the cabinet."""


def code(value):
    if not isinstance(value, str) or not value or any(
        char.isspace() or not char.isprintable() for char in value
    ):
        raise DataError("Код должен быть непустой строкой без пробелов.")
    return value


def read_value(model, field, value):
    name = field.name
    annotation = field.type
    if name in CODE_FIELDS:
        return None if value is None and annotation == (str | None) else code(value)
    if name == "participant_codes":
        if not isinstance(value, list):
            raise DataError("Коды участников должны быть списком.")
        participants = tuple(code(item) for item in value)
        if len(set(participants)) != len(participants):
            raise DataError("Коды участников повторяются.")
        return participants
    if annotation is str:
        required = name in REQUIRED_TEXT_FIELDS or (model is Task and name == "status")
        if not isinstance(value, str) or (required and not value.strip()):
            raise DataError("Нужно текстовое значение.")
        return value
    if annotation == (float | None):
        if value is None:
            return None
        if type(value) not in (int, float) or not math.isfinite(value) or value < 0:
            raise DataError("Введите неотрицательное число.")
        return float(value)
    if value is None and annotation is not datetime:
        return None
    if not isinstance(value, str):
        raise DataError("Неверный формат даты или времени.")
    try:
        has_time = "T" in value or " " in value
        if annotation is datetime or (annotation == (date | datetime | None) and has_time):
            if has_time:
                moment = datetime.fromisoformat(value)
                if moment.tzinfo is None:
                    return moment
        else:
            return date.fromisoformat(value)
    except ValueError:
        pass
    raise DataError("Неверный формат даты или времени.")


def read_record(model, raw):
    model_fields = fields(model)
    if not isinstance(raw, dict) or set(raw) != {field.name for field in model_fields}:
        raise DataError("Неверный набор полей записи.")
    values = {}
    for field in model_fields:
        try:
            values[field.name] = read_value(model, field, raw[field.name])
        except (DataError, OverflowError) as error:
            labels = TASK_COLUMNS if model is Task else FIELD_LABELS
            raise DataError(f"Поле «{labels[field.name]}». {error}") from error
    return model(**values)


def workspace_from_rows(tables):
    workspace = Workspace()
    for key, (title, model) in TABLES.items():
        rows = tables[key]
        if not isinstance(rows, list):
            raise DataError(f"«{title}» должно содержать список записей.")
        records = getattr(workspace, key)
        for line, raw in enumerate(rows, start=1):
            try:
                record = read_record(model, raw)
                if record.code in records:
                    raise DataError(f"Повторяется код {record.code}.")
            except DataError as error:
                raise DataError(f"«{title}», запись {line}. {error}") from error
            records[record.code] = record

    for project in workspace.projects.values():
        check_reference(project.code, project.owner_code, workspace.employees, "сотрудник")
        if project.start_date and project.end_date and project.end_date < project.start_date:
            raise DataError(f"Проект {project.code}: завершение раньше начала.")
    for task in workspace.tasks.values():
        check_reference(task.code, task.project_code, workspace.projects, "проект")
        check_reference(task.code, task.assignee_code, workspace.employees, "сотрудник")
    for meeting in workspace.meetings.values():
        check_reference(meeting.code, meeting.project_code, workspace.projects, "проект")
        if meeting.ends_at <= meeting.starts_at:
            raise DataError(f"Встреча {meeting.code}: окончание должно быть позже начала.")
        for participant in meeting.participant_codes:
            check_reference(meeting.code, participant, workspace.employees, "участник")
    return workspace


def check_reference(record_code, reference, records, kind):
    if reference is not None and reference not in records:
        raise DataError(f"Запись {record_code}: не найден {kind} {reference}.")


def validate_material_name(filename):
    if (
        not isinstance(filename, str)
        or not filename
        or not filename.isprintable()
        or any(separator in filename for separator in ("/", "\\", ":"))
        or PurePath(filename).suffix.lower() not in MATERIAL_EXTENSIONS
    ):
        raise DataError("У файла должно быть обычное имя с расширением DOCX или TXT.")


def check_material_sizes(sizes):
    if any(size > MATERIAL_FILE_LIMIT for size in sizes):
        raise DataError("Материал превышает 5 МБ.")
    if sum(sizes) > MATERIAL_TOTAL_LIMIT:
        raise DataError("Общий размер материалов превышает 20 МБ.")


def target_collections(workspace):
    return {"project": workspace.projects, "task": workspace.tasks, "meeting": workspace.meetings}


def replace_tables(current, incoming):
    targets = target_collections(incoming)
    links = [
        link for link in current.document_links
        if link.record_code in targets[link.record_type]
    ]
    retained = {link.document_filename for link in links if link.record_type == "project"}
    return replace(
        incoming,
        settings=current.settings,
        documents={name: doc for name, doc in current.documents.items() if name in retained},
        document_links=[link for link in links if link.document_filename in retained],
    )


def isoformat(value):
    if isinstance(value, (date, datetime)):
        return value.isoformat()
    raise TypeError("Ожидалась дата.")


def tasks_csv(tasks):
    buffer = StringIO(newline="")
    writer = csv.writer(buffer, delimiter=";")
    writer.writerow(TASK_COLUMNS.values())
    for task in tasks:
        row = asdict(task)
        writer.writerow(
            isoformat(row[key]) if isinstance(row[key], (date, datetime)) else row[key]
            for key in TASK_COLUMNS
        )
    return buffer.getvalue().encode("utf-8-sig")


def make_backup(workspace):
    manifest = {
        "version": 1,
        "settings": asdict(workspace.settings),
        "documents": [
            {"filename": document.filename, "title": document.title}
            for document in workspace.documents.values()
        ],
        "document_links": [asdict(link) for link in workspace.document_links],
        **{key: [asdict(record) for record in getattr(workspace, key).values()] for key in TABLES},
    }
    manifest_data = json.dumps(manifest, ensure_ascii=False, default=isoformat).encode("utf-8")
    if len(manifest_data) > MANIFEST_LIMIT:
        raise DataError("Список записей превышает допустимый размер резервной копии.")
    output = BytesIO()
    with ZipFile(output, "w", compression=ZIP_DEFLATED) as archive:
        archive.writestr("workspace.json", manifest_data)
        for document in workspace.documents.values():
            archive.writestr(f"materials/{document.filename}", document.content)
    if output.tell() > ARCHIVE_LIMIT:
        raise DataError("Размер резервной копии превышает допустимый предел.")
    return output.getvalue()


def unique_json_object(pairs):
    result = dict(pairs)
    if len(result) != len(pairs):
        raise DataError("В описании архива есть повторяющиеся поля.")
    return result


def read_settings(value):
    if not isinstance(value, dict) or set(value) != {"coordinator_name", "timezone"}:
        raise DataError("Неверная структура настроек.")
    name, timezone = value["coordinator_name"], value["timezone"]
    if not isinstance(name, str) or len(name) > 80:
        raise DataError("Некорректное имя координатора.")
    if not isinstance(timezone, str) or timezone not in TIMEZONES:
        raise DataError("Неизвестный часовой пояс.")
    return Settings(name, timezone)


def read_documents(workspace, manifest, archive, members):
    documents, links = manifest["documents"], manifest["document_links"]
    if not isinstance(documents, list) or not isinstance(links, list):
        raise DataError("Некорректный список материалов или связей.")
    attachments = {}
    for item in documents:
        if not isinstance(item, dict) or set(item) != {"filename", "title"}:
            raise DataError("Некорректная запись материала.")
        name, title = item["filename"], item["title"]
        validate_material_name(name)
        if name in attachments or not isinstance(title, str):
            raise DataError(f"Некорректная или повторная запись материала «{name}».")
        attachments[name] = title

    entries = {name: f"materials/{name}" for name in attachments}
    if members.keys() != {"workspace.json", *entries.values()}:
        raise DataError("Состав ZIP не соответствует списку материалов.")
    check_material_sizes([members[entry].file_size for entry in entries.values()])

    for name, entry in entries.items():
        workspace.documents[name] = Document(name, attachments[name], archive.read(entry))

    targets = target_collections(workspace)
    seen = set()
    with_project = set()
    for item in links:
        if not isinstance(item, dict) or set(item) != {"document_filename", "record_type", "record_code"}:
            raise DataError("Некорректное описание связи материала.")
        name, kind, reference = item["document_filename"], item["record_type"], item["record_code"]
        if (
            not isinstance(name, str) or name not in workspace.documents
            or not isinstance(kind, str) or kind not in targets
            or code(reference) not in targets[kind]
        ):
            raise DataError("Связь указывает на отсутствующий документ или запись.")
        link = DocumentLink(name, kind, reference)
        if link in seen:
            raise DataError("Обнаружена повторяющаяся связь материала.")
        workspace.document_links.append(link)
        seen.add(link)
        if kind == "project":
            with_project.add(name)
    if workspace.documents.keys() != with_project:
        raise DataError("Каждый материал должен быть связан с проектом.")


def read_backup(data):
    if len(data) > ARCHIVE_LIMIT:
        raise DataError("Резервная копия превышает 64 МБ.")
    try:
        with ZipFile(BytesIO(data)) as archive:
            infos = archive.infolist()
            members = {member.filename: member for member in infos}
            if len(members) != len(infos) or "workspace.json" not in members:
                raise DataError("В ZIP отсутствует описание кабинета или повторяются имена записей.")
            if any(
                member.flag_bits & 1 or member.compress_type not in (ZIP_STORED, ZIP_DEFLATED)
                for member in infos
            ):
                raise DataError("В архиве используется шифрование или неподдерживаемое сжатие.")
            if members["workspace.json"].file_size > MANIFEST_LIMIT:
                raise DataError("Описание кабинета в ZIP слишком велико.")
            manifest = json.loads(archive.read("workspace.json").decode("utf-8"), object_pairs_hook=unique_json_object)
            keys = {"version", "settings", "documents", "document_links", *TABLES}
            if not isinstance(manifest, dict) or set(manifest) != keys:
                raise DataError("Неверная структура описания кабинета.")
            if type(manifest["version"]) is not int or manifest["version"] != 1:
                raise DataError("Версия резервной копии не поддерживается.")
            workspace = workspace_from_rows(manifest)
            workspace.settings = read_settings(manifest["settings"])
            read_documents(workspace, manifest, archive, members)
            return workspace
    except DataError:
        raise
    except (BadZipFile, OSError, RuntimeError, ValueError, RecursionError, zlib.error) as error:
        raise DataError("Не удалось прочитать ZIP или описание кабинета повреждено.") from error
