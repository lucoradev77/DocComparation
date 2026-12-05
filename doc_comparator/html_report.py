"""Generatore di report HTML autonomo per qualsiasi confronto (DOCX, PDF, TXT, XLSX)."""

from __future__ import annotations

import html
from pathlib import Path
from typing import Optional

from .diff_utils import diff_words, make_default_output_path
from .models import CompareOptions, DiffKind, DiffResult


def _render_inline_diff_html(old_text: str, new_text: str, kind: DiffKind) -> str:
    if kind == DiffKind.INSERT:
        return f"<ins>{html.escape(new_text)}</ins>"
    if kind == DiffKind.DELETE:
        return f"<del>{html.escape(old_text)}</del>"
    parts = []
    for op in diff_words(old_text, new_text):
        if op.kind == DiffKind.EQUAL:
            parts.append(html.escape(op.new_text))
        elif op.kind == DiffKind.DELETE:
            parts.append(f"<del>{html.escape(op.old_text)}</del>")
        elif op.kind == DiffKind.INSERT:
            parts.append(f"<ins>{html.escape(op.new_text)}</ins>")
    return "".join(parts)


def export_html_report(
    diff_result: DiffResult,
    output_path: Optional[str | Path] = None,
    options: Optional[CompareOptions] = None,
    custom_comments_by_location: Optional[dict[str, str]] = None,
) -> Path:
    """Esporta un report HTML con evidenziazione inline e commenti."""
    opts = options or CompareOptions()
    target = (
        Path(output_path)
        if output_path
        else make_default_output_path(diff_result.modified_path, "_report_diff", ".html")
    )
    custom_map = custom_comments_by_location or {}
    stats = diff_result.stats()

    rows_html: list[str] = []
    for item in diff_result.change_items:
        badge_cls = f"badge-{item.kind.value}"
        inline = _render_inline_diff_html(item.old_text, item.new_text, item.kind)
        note = item.custom_comment.strip() or custom_map.get(item.location, "").strip()
        note_html = f"<div class='note'>💬 {html.escape(note)}</div>" if note else ""
        rows_html.append(
            f"""
            <tr>
                <td class="loc">{html.escape(item.location)}</td>
                <td><span class="badge {badge_cls}">{html.escape(item.kind.value.upper())}</span></td>
                <td class="diff">{inline}{note_html}</td>
            </tr>
            """
        )

    global_note_html = ""
    if opts.global_comment.strip():
        global_note_html = f"<div class='global-note'><strong>Nota generale ({html.escape(opts.author)}):</strong> {html.escape(opts.global_comment)}</div>"

    body_rows = "\n".join(rows_html) if rows_html else '<tr><td colspan="3">Nessuna differenza rilevata.</td></tr>'

    doc_html = f"""<!DOCTYPE html>
<html lang="it">
<head>
<meta charset="utf-8">
<title>Report Confronto - {html.escape(diff_result.modified_path.name)}</title>
<style>
  body {{ font-family: Segoe UI, Arial, sans-serif; margin: 28px; color: #1f2937; background: #f9fafb; }}
  h1 {{ font-size: 20px; margin-bottom: 6px; }}
  .meta {{ color: #4b5563; font-size: 13px; margin-bottom: 16px; }}
  .stats {{ display: flex; gap: 12px; margin-bottom: 16px; }}
  .stat {{ background: #fff; border: 1px solid #e5e7eb; border-radius: 6px; padding: 8px 14px; font-size: 13px; }}
  .global-note {{ background: #fef3c7; border-left: 4px solid #f59e0b; padding: 10px 14px; margin-bottom: 16px; border-radius: 4px; }}
  table {{ width: 100%; border-collapse: collapse; background: #fff; border: 1px solid #e5e7eb; }}
  th, td {{ text-align: left; padding: 10px 12px; border-bottom: 1px solid #e5e7eb; vertical-align: top; font-size: 13px; }}
  th {{ background: #f3f4f6; font-weight: 600; }}
  .loc {{ width: 180px; font-weight: 600; color: #374151; }}
  .badge {{ display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 11px; font-weight: 600; }}
  .badge-insert {{ background: #dcfce7; color: #166534; }}
  .badge-delete {{ background: #fee2e2; color: #991b1b; }}
  .badge-replace {{ background: #fef3c7; color: #92400e; }}
  ins {{ background: #bbf7d0; text-decoration: none; padding: 0 2px; border-radius: 2px; }}
  del {{ background: #fecaca; text-decoration: line-through; padding: 0 2px; border-radius: 2px; }}
  .note {{ margin-top: 6px; font-size: 12px; color: #92400e; background: #fffbeb; padding: 4px 8px; border-radius: 4px; }}
</style>
</head>
<body>
  <h1>Confronto Documenti</h1>
  <div class="meta">
    <strong>Origine:</strong> {html.escape(str(diff_result.source_path))}<br>
    <strong>Modificato:</strong> {html.escape(str(diff_result.modified_path))}
  </div>
  <div class="stats">
    <div class="stat">Aggiunte: <strong>{stats['insert']}</strong></div>
    <div class="stat">Eliminazioni: <strong>{stats['delete']}</strong></div>
    <div class="stat">Modifiche: <strong>{stats['replace']}</strong></div>
  </div>
  {global_note_html}
  <table>
    <thead>
      <tr><th>Posizione</th><th>Tipo</th><th>Dettaglio variazione</th></tr>
    </thead>
    <tbody>
      {body_rows}
    </tbody>
  </table>
</body>
</html>
"""
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(doc_html, encoding="utf-8")
    return target
