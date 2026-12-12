"""Records keep the codes they receive from the source materials."""

from dataclasses import dataclass, field
from datetime import date, datetime
from typing import Literal


TIMEZONES = {
    "Europe/Minsk": "Минск",
    "Europe/Moscow": "Москва",
    "Asia/Yekaterinburg": "Екатеринбург",
    "Asia/Novosibirsk": "Новосибирск",
    "Asia/Irkutsk": "Иркутск",
    "Asia/Vladivostok": "Владивосток",
    "UTC": "UTC",
}


@dataclass(frozen=True)
class Employee:
    code: str
    full_name: str
    position: str = ""
    department: str = ""


@dataclass(frozen=True)
class Project:
    code: str
    name: str
    owner_code: str | None = None
    start_date: date | None = None
    end_date: date | None = None
    status: str = ""
    goal: str = ""


@dataclass(frozen=True)
class Task:
    code: str
    project_code: str
    title: str
    assignee_code: str | None = None
    status: str = ""
    priority: str = ""
    planned_date: date | None = None
    started_at: date | datetime | None = None
    planned_hours: float | None = None
    due_at: date | datetime | None = None
    completed_date: date | None = None
    comment: str = ""


@dataclass(frozen=True)
class Meeting:
    code: str
    project_code: str
    title: str
    starts_at: datetime
    ends_at: datetime
    participant_codes: tuple[str, ...] = ()
    location: str = ""
    status: str = ""
    agenda: str = ""


@dataclass(frozen=True)
class Document:
    filename: str
    title: str = ""
    content: bytes = b""


@dataclass(frozen=True)
class DocumentLink:
    document_filename: str
    record_type: Literal["project", "task", "meeting"]
    record_code: str


@dataclass(frozen=True)
class Settings:
    coordinator_name: str = ""
    timezone: str = "Europe/Minsk"


@dataclass
class Workspace:
    """Records indexed by their source codes, and documents by filename."""

    settings: Settings = field(default_factory=Settings)
    projects: dict[str, Project] = field(default_factory=dict)
    employees: dict[str, Employee] = field(default_factory=dict)
    tasks: dict[str, Task] = field(default_factory=dict)
    meetings: dict[str, Meeting] = field(default_factory=dict)
    documents: dict[str, Document] = field(default_factory=dict)
    document_links: list[DocumentLink] = field(default_factory=list)
