"""Utilità di diffing a livello di token/parole e righe."""

from __future__ import annotations

import difflib
import re
from dataclasses import dataclass
from typing import Iterable

from .models import DiffKind

_TOKEN_RE = re.compile(r"\S+\s*|\s+")


@dataclass
class TokenOp:
    kind: DiffKind
    old_text: str
    new_text: str


def tokenize_words(text: str) -> list[str]:
    """Divide il testo preservando gli spazi attaccati alle parole per un diff pulito in Word."""
    if not text:
        return []
    return _TOKEN_RE.findall(text)


def diff_words(old_text: str, new_text: str, ignore_whitespace: bool = False) -> list[TokenOp]:
    """Calcola il diff a livello di parole/token tra due stringhe."""
    if ignore_whitespace:
        old_cmp = " ".join(old_text.split())
        new_cmp = " ".join(new_text.split())
        if old_cmp == new_cmp:
            return [TokenOp(DiffKind.EQUAL, new_text, new_text)]

    old_tokens = tokenize_words(old_text)
    new_tokens = tokenize_words(new_text)
    matcher = difflib.SequenceMatcher(None, old_tokens, new_tokens, autojunk=False)
    ops: list[TokenOp] = []
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        old_seg = "".join(old_tokens[i1:i2])
        new_seg = "".join(new_tokens[j1:j2])
        if tag == "equal":
            ops.append(TokenOp(DiffKind.EQUAL, old_seg, new_seg))
        elif tag == "insert":
            ops.append(TokenOp(DiffKind.INSERT, "", new_seg))
        elif tag == "delete":
            ops.append(TokenOp(DiffKind.DELETE, old_seg, ""))
        elif tag == "replace":
            # In OOXML una sostituzione è una cancellazione seguita da un inserimento
            if old_seg:
                ops.append(TokenOp(DiffKind.DELETE, old_seg, ""))
            if new_seg:
                ops.append(TokenOp(DiffKind.INSERT, "", new_seg))
    return ops


def diff_sequences(old_items: list[str], new_items: list[str]) -> list[tuple[str, int, int, int, int]]:
    """Wrapper su SequenceMatcher per sequenze di paragrafi o righe."""
    matcher = difflib.SequenceMatcher(None, old_items, new_items, autojunk=False)
    return matcher.get_opcodes()


def make_default_output_path(
    modified_path,
    suffix: str = "_confronto",
    new_ext: str | None = None,
):
    """Genera un percorso di output per il 3° file accanto al file modificato."""
    from pathlib import Path

    p = Path(modified_path)
    ext = new_ext if new_ext is not None else p.suffix
    return p.with_name(f"{p.stem}{suffix}{ext}")
