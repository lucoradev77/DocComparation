"""Modelli dati condivisi tra i motori di confronto e la GUI."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime, timezone
from enum import Enum
from pathlib import Path
from typing import Optional


class DiffKind(str, Enum):
    EQUAL = "equal"
    INSERT = "insert"
    DELETE = "delete"
    REPLACE = "replace"


class OutputMode(str, Enum):
    THIRD_FILE = "third_file"
    MODIFY_SECOND = "modify_second"


@dataclass
class DiffItem:
    """Rappresenta una singola variazione rilevata tra origine e modificato."""

    index: int
    kind: DiffKind
    location: str  # es. "Paragrafo 3", "Pagina 2", "Foglio1!B4", "Riga 12"
    old_text: str = ""
    new_text: str = ""
    custom_comment: str = ""


@dataclass
class CompareOptions:
    """Opzioni di confronto ed esportazione."""

    author: str = "DocComparator"
    timestamp: datetime = field(default_factory=lambda: datetime.now(timezone.utc))
    enable_track_changes: bool = True
    add_auto_comments: bool = False
    global_comment: str = ""
    output_mode: OutputMode = OutputMode.THIRD_FILE
    backup_second_file: bool = True
    ignore_whitespace: bool = False


@dataclass
class DiffResult:
    """Risultato completo del confronto tra due file."""

    source_path: Path
    modified_path: Path
    file_type: str  # "docx", "pdf", "txt", "xlsx"
    items: list[DiffItem] = field(default_factory=list)
    summary: str = ""

    @property
    def has_changes(self) -> bool:
        return any(item.kind != DiffKind.EQUAL for item in self.items)

    @property
    def change_items(self) -> list[DiffItem]:
        return [item for item in self.items if item.kind != DiffKind.EQUAL]

    def stats(self) -> dict[str, int]:
        counts = {"insert": 0, "delete": 0, "replace": 0}
        for item in self.items:
            if item.kind.value in counts:
                counts[item.kind.value] += 1
        return counts
