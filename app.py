from collections import defaultdict
from dataclasses import replace
from datetime import date, datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import streamlit as st

from data_io import (
    ARCHIVE_LIMIT,
    MATERIAL_EXTENSIONS,
    MATERIAL_FILE_LIMIT,
    MATERIAL_TOTAL_LIMIT,
    MIB,
    DataError,
    check_material_sizes,
    make_backup,
    read_backup,
    replace_tables,
    tasks_csv,
    validate_material_name,
)
from models import Document, DocumentLink, Settings, TIMEZONES, Workspace
from xlsx_input import read_workbook


SECTIONS = (
    "Задачи",
    "Календарь",
    "Материалы",
    "Обзор",
    "Отчёты",
    "Резервная копия",
)

SUBTITLES = {
    "Задачи": "Рабочий план, ответственные и сроки по проектам.",
    "Календарь": "Встречи команды по дням выбранной недели.",
    "Материалы": "Оригиналы документов по проектам.",
    "Обзор": "Показатели по задачам в текущей выборке.",
    "Отчёты": "Выгрузка задач с текущими фильтрами.",
    "Резервная копия": "План, встречи, настройки и материалы сеанса в одном архиве.",
}

BACKUP_GUIDANCE = (
    "Перед выходом скачайте резервную копию. При следующем посещении загрузите её. "
    "Автосохранения между посещениями нет"
)
DEFAULT_REVIEW_DATE = date(2026, 11, 9)


def save_settings() -> None:
    st.session_state.workspace.settings = Settings(
        coordinator_name=st.session_state.coordinator_name.strip(),
        timezone=st.session_state.work_timezone,
    )
    st.session_state.settings_saved = True


def sidebar(settings: Settings) -> str:
    with st.sidebar:
        with st.container(key="brand"):
            st.markdown("**Северная линия**")
            st.caption("Рабочий кабинет")

        section = st.radio(
            "Разделы кабинета",
            SECTIONS,
            index=SECTIONS.index("Обзор"),
            key="section",
            label_visibility="collapsed",
            width="stretch",
        )

        st.divider()
        st.caption("Часовой пояс")
        st.markdown(f"**{TIMEZONES[settings.timezone]}** · {settings.timezone}")
        with st.expander("Настройки"):
            with st.form("settings", border=False):
                st.text_input(
                    "Имя координатора",
                    value=settings.coordinator_name,
                    key="coordinator_name",
                    max_chars=80,
                )
                st.selectbox(
                    "Часовой пояс",
                    tuple(TIMEZONES),
                    index=tuple(TIMEZONES).index(settings.timezone),
                    format_func=TIMEZONES.__getitem__,
                    key="work_timezone",
                )
                st.form_submit_button("Сохранить", on_click=save_settings, width="stretch")
            if st.session_state.pop("settings_saved", False):
                st.success("Настройки сохранены в сеансе.")
    return section


def page_header(title: str, subtitle: str, settings: Settings) -> None:
    with st.container(key="page-heading"):
        if settings.coordinator_name:
            heading, profile = st.columns([4, 1], vertical_alignment="center")
            with profile:
                st.text(settings.coordinator_name)
                st.caption("Координатор проектов")
        else:
            heading = st.container()
        with heading:
            st.title(title)
            st.caption(subtitle)


def upload_key(kind):
    return f"{kind}_upload_{st.session_state.get(f'{kind}_revision', 0)}"


def reset_upload(kind):
    revision = f"{kind}_revision"
    st.session_state[revision] = st.session_state.get(revision, 0) + 1
    st.session_state.pop(f"{kind}_review", None)


def reviewed_upload(kind, upload, read):
    key = f"{kind}_review"
    if upload is None:
        st.session_state.pop(key, None)
        return None
    cached = st.session_state.get(key)
    if cached is None or cached[0] != upload.file_id:
        try:
            cached = (upload.file_id, read(upload.getvalue()), None)
        except DataError as error:
            cached = (upload.file_id, None, str(error))
        st.session_state[key] = cached
    _, candidate, error = cached
    if error:
        st.error(error)
    return candidate


def finish_change(notice):
    st.session_state.notice = notice
    st.rerun()


def workspace_counts(workspace):
    return (
        f"Проекты ({len(workspace.projects)}), сотрудники ({len(workspace.employees)}), "
        f"задачи ({len(workspace.tasks)}), встречи ({len(workspace.meetings)})."
    )


def workbook_import(workspace):
    with st.expander("Загрузка плана XLSX", expanded=not workspace.tasks):
        uploaded = st.file_uploader("Рабочий план", type=["xlsx"], key=upload_key("workbook"))
        candidate = reviewed_upload("workbook", uploaded, read_workbook)
        if candidate is None:
            return
        st.success(f"Проверка пройдена. {workspace_counts(candidate)}")
        replacement = replace_tables(workspace, candidate)
        st.caption("Подтверждение заменит проекты, сотрудников, задачи и встречи текущего сеанса.")
        if removed := len(workspace.documents) - len(replacement.documents):
            st.warning(f"Материалы исчезнувших проектов будут удалены из сеанса ({removed}).")
        if st.button("Подтвердить замену из XLSX", type="primary"):
            st.session_state.workspace = replacement
            reset_upload("workbook")
            finish_change("Рабочий план загружен.")


def remember_widget(widget_key, state_key):
    st.session_state[state_key] = st.session_state[widget_key]


def filter_widget(label, key, all_label, labels):
    widget_key = f"_{key}"
    value = st.session_state.get(key, "")
    if value not in labels:
        value = ""
        st.session_state[key] = value
    if st.session_state.get(widget_key) != value:
        st.session_state[widget_key] = value
    return st.selectbox(
        label,
        ["", *labels],
        index=None,
        key=widget_key,
        format_func=lambda item: labels.get(item, all_label),
        on_change=remember_widget,
        args=(widget_key, key),
    )


def project_labels(workspace):
    return {code: f"{project.name} · {code}" for code, project in workspace.projects.items()}


def task_selection(workspace):
    with st.container(key="task-filters"):
        project_column, employee_column = st.columns(2)
        with project_column:
            project = filter_widget("Проект", "project_filter", "Все проекты", project_labels(workspace))
        with employee_column:
            labels = {
                code: f"{employee.full_name} · {code}" for code, employee in workspace.employees.items()
            }
            employee = filter_widget("Сотрудник", "employee_filter", "Все сотрудники", labels)
    return [
        task for task in workspace.tasks.values()
        if (not project or task.project_code == project)
        and (not employee or task.assignee_code == employee)
    ]


def fmt_date(value):
    return value.strftime("%d.%m.%Y") if value is not None else ""


def task_page(workspace):
    workbook_import(workspace)
    tasks = task_selection(workspace)
    if not tasks:
        st.info("По выбранным фильтрам задач нет." if workspace.tasks else "Загрузите рабочий план, чтобы увидеть задачи.")
        return
    st.dataframe(
        [
            {
                "Код": task.code,
                "Задача": task.title,
                "Статус": task.status,
                "Срок": fmt_date(task.due_at),
                "Проект": workspace.projects[task.project_code].name,
                "Ответственный": (
                    workspace.employees[task.assignee_code].full_name if task.assignee_code else ""
                ),
            }
            for task in tasks
        ],
        hide_index=True,
        width="stretch",
    )
    by_code = {task.code: task for task in tasks}
    chosen = st.selectbox(
        "Задача для изменения",
        by_code,
        index=None,
        placeholder="Выберите задачу",
        format_func=lambda code: f"{code} · {by_code[code].title}",
    )
    if chosen is None:
        return
    task = by_code[chosen]
    options = sorted({"В работе", "Выполнена", "Отменена", *(item.status for item in workspace.tasks.values())})
    with st.form(f"task_status_{chosen}"):
        status = st.selectbox("Статус", options, index=options.index(task.status))
        if st.form_submit_button("Сохранить статус", type="primary"):
            workspace.tasks[chosen] = replace(task, status=status)
            finish_change(f"Статус задачи {chosen} сохранён.")


def calendar_page(workspace):
    today = datetime.now(ZoneInfo(workspace.settings.timezone)).date()
    initial = min((item.starts_at.date() for item in workspace.meetings.values()), default=today)
    selected = st.date_input("Любой день недели", initial, format="DD.MM.YYYY")
    monday = selected - timedelta(days=selected.weekday())
    sunday = monday + timedelta(days=min(6, (date.max - monday).days))
    st.caption(f"Неделя {fmt_date(monday)} – {fmt_date(sunday)}")
    groups = defaultdict(list)
    for meeting in sorted(workspace.meetings.values(), key=lambda item: item.starts_at):
        day = meeting.starts_at.date()
        if monday <= day <= sunday:
            groups[day].append(meeting)
    if not groups:
        st.info("На выбранной неделе встреч нет." if workspace.meetings else "Загрузите рабочий план, чтобы увидеть встречи.")
    for day, meetings in groups.items():
        with st.container(border=True):
            st.subheader(fmt_date(day))
            for meeting in meetings:
                period = f"{meeting.starts_at:%H:%M} – {meeting.ends_at:%H:%M}"
                st.text(f"{period} · {meeting.title} · {meeting.code}")
                names = [workspace.employees[code].full_name for code in meeting.participant_codes]
                st.text(", ".join(names) if names else "Участники не указаны")


def add_materials(workspace, files, project):
    names = set(workspace.documents)
    sizes = [len(document.content) for document in workspace.documents.values()]
    for file in files:
        validate_material_name(file.name)
        if file.name in names:
            raise DataError(f"Материал с именем «{file.name}» уже есть в сеансе.")
        names.add(file.name)
        sizes.append(file.size)
    check_material_sizes(sizes)
    documents = [Document(file.name, content=file.getvalue()) for file in files]
    workspace.documents.update({doc.filename: doc for doc in documents})
    workspace.document_links.extend(DocumentLink(doc.filename, "project", project) for doc in documents)


def materials_page(workspace):
    labels = project_labels(workspace)
    if not labels:
        st.info("Сначала загрузите рабочий план с проектами в разделе «Задачи».")
        return
    with st.expander("Загрузка материалов", expanded=not workspace.documents):
        project = st.selectbox("Проект для новых материалов", labels, format_func=labels.__getitem__)
        files = st.file_uploader(
            "Файлы DOCX или TXT",
            type=sorted(MATERIAL_EXTENSIONS),
            accept_multiple_files=True,
            max_upload_size=MATERIAL_FILE_LIMIT // MIB,
            key=upload_key("materials"),
        )
        used = sum(len(doc.content) for doc in workspace.documents.values()) / MIB
        st.caption(f"До 5 МБ на файл. Использовано {used:.2f} из {MATERIAL_TOTAL_LIMIT // MIB} МБ.")
        if st.button("Добавить материалы", type="primary", disabled=not files):
            try:
                add_materials(workspace, files, project)
            except DataError as error:
                st.error(str(error))
            else:
                reset_upload("materials")
                finish_change(f"Материалы добавлены ({len(files)}).")
    if not workspace.documents:
        st.info("В сеансе пока нет материалов.")
    projects_by_document = defaultdict(list)
    for link in workspace.document_links:
        if link.record_type == "project":
            projects_by_document[link.document_filename].append(labels[link.record_code])
    for document in workspace.documents.values():
        with st.container(border=True):
            st.text(document.filename)
            st.text(", ".join(projects_by_document[document.filename]))
            st.download_button(
                "Скачать оригинал",
                document.content,
                file_name=document.filename,
                mime="application/octet-stream",
                on_click="ignore",
                key=f"original_{document.filename}",
            )


def overview_page(workspace):
    tasks = task_selection(workspace)
    control = st.date_input(
        "Контрольная дата",
        value=st.session_state.get("review_date", DEFAULT_REVIEW_DATE),
        format="DD.MM.YYYY",
        key="_review_date",
        on_change=remember_widget,
        args=("_review_date", "review_date"),
    )
    completed = 0
    overdue = 0
    for task in tasks:
        status = task.status.strip().casefold()
        if status == "выполнена":
            completed += 1
        elif status != "отменена" and task.due_at is not None:
            deadline = task.due_at.date() if isinstance(task.due_at, datetime) else task.due_at
            overdue += deadline < control
    with st.container(key="overview-metrics"):
        for column, label, value in zip(
            st.columns(3),
            ("Всего задач", "Выполнено", "Просрочено"),
            (len(tasks), completed, overdue),
        ):
            with column, st.container(border=True):
                st.metric(label, value)
    if not tasks:
        st.caption("В текущей выборке задач нет.")


def report_page(workspace):
    tasks = task_selection(workspace)
    st.caption(f"Строк в выгрузке ({len(tasks)}).")
    st.download_button(
        "Скачать CSV",
        tasks_csv(tasks),
        file_name="Задачи.csv",
        mime="text/csv; charset=utf-8",
        on_click="ignore",
    )


def backup_page(workspace):
    try:
        backup_data = make_backup(workspace)
    except DataError as error:
        st.error(str(error))
    else:
        st.download_button(
            "Скачать резервную копию",
            backup_data,
            file_name="Рабочий_кабинет.zip",
            mime="application/zip",
            on_click="ignore",
        )
    st.divider()
    uploaded = st.file_uploader(
        "Резервная копия для восстановления",
        type=["zip"],
        max_upload_size=ARCHIVE_LIMIT // MIB,
        key=upload_key("backup"),
    )
    candidate = reviewed_upload("backup", uploaded, read_backup)
    if candidate is None:
        return
    st.success(f"Проверка пройдена. {workspace_counts(candidate)} Материалы ({len(candidate.documents)}).")
    st.caption("Подтверждение заменит все данные, материалы и настройки текущего сеанса.")
    if st.button("Подтвердить замену из ZIP", type="primary"):
        st.session_state.workspace = candidate
        st.session_state.reset_settings_widgets = True
        reset_upload("backup")
        finish_change("Кабинет восстановлен из резервной копии.")


def main() -> None:
    st.set_page_config(page_title="Рабочий кабинет · Северная линия", layout="wide")
    st.html(Path(__file__).with_name("styles.css"))
    if "workspace" not in st.session_state:
        st.session_state.workspace = Workspace()
    if st.session_state.pop("reset_settings_widgets", False):
        st.session_state.pop("coordinator_name", None)
        st.session_state.pop("work_timezone", None)

    workspace = st.session_state.workspace
    section = sidebar(workspace.settings)
    title = "Обзор проектов и задач" if section == "Обзор" else section
    page_header(title, SUBTITLES[section], workspace.settings)
    with st.container(key="backup-reminder"):
        st.info(BACKUP_GUIDANCE)
    if notice := st.session_state.pop("notice", None):
        st.success(notice)
    pages = {
        "Задачи": task_page,
        "Календарь": calendar_page,
        "Материалы": materials_page,
        "Обзор": overview_page,
        "Отчёты": report_page,
        "Резервная копия": backup_page,
    }
    pages[section](workspace)


if __name__ == "__main__":
    main()
