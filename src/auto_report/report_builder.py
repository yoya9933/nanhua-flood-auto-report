"""Module 4d: Render report_template.docx via docxtpl + InlineImage and export PDF via Word COM."""
from __future__ import annotations

import json
import re
import subprocess
from pathlib import Path
from typing import Any

from docx import Document
from docx.shared import Cm
from docxtpl import DocxTemplate, InlineImage

from .build_template import REPORT_TEMPLATE_PATH, build_report_template
from .config import FIGURES_DIR, OUTPUT_DIR, TEMPLATES_DIR

OUTPUT_DOCX_NAME = "防汛檢討報告_自動產出.docx"
OUTPUT_PDF_NAME = "防汛檢討報告_自動產出.pdf"
REMOVE_MARKER = "__REMOVE_FIG_SLOT__"

FIGURE_FILE_MAP: dict[str, str] = {
    "fig_1_1": "fig1_1.png",
    "fig_1_2": "fig1_2.png",
    "fig_2_1": "fig2_1.png",
    "fig_2_2": "fig2_2.png",
    **{f"fig_3_{i}": f"fig3_{i}.png" for i in range(1, 9)},
    "fig_3_9": "fig1_2.png",
    **{f"fig_3_{i}": f"fig3_{i}.png" for i in range(10, 16)},
    "fig_3_16": "fig3_16_sop.png",
}


def _cleanup_missing_figures(docx_path: Path) -> None:
    """Remove empty figure slot paragraphs and their immediately following captions."""
    doc = Document(str(docx_path))
    paras = list(doc.paragraphs)
    cap_re = re.compile(r"^圖\s*\d+-\d+\b")
    to_remove = []
    for idx, p in enumerate(paras):
        if REMOVE_MARKER in p.text:
            to_remove.append(p)
            if idx + 1 < len(paras) and cap_re.match(paras[idx + 1].text.strip()):
                to_remove.append(paras[idx + 1])
    for p in to_remove:
        parent = p._element.getparent()
        if parent is not None:
            parent.remove(p._element)
    if to_remove:
        doc.save(str(docx_path))


def _sanitize_tables_for_custom_event(docx_path: Path, summary: dict[str, Any]) -> None:
    """Replace 0822-specific rows in tables 0..3 with current-event placeholders when not 0822."""
    if summary.get("is_reference_0822", True):
        return
    doc = Document(str(docx_path))
    span = f"{summary.get('event_start_zh', '')} 至 {summary.get('event_end_zh', '')}"
    replacements = [
        [span, f"本區間無專案應變簡報紀錄（累計雨量 {summary.get('catchment_rainfall_mm', 0)} 毫米）"],
        [span, f"本區間無專案簡報紀錄（總入流 {summary.get('inflow_volume_mcm', 0)} 萬立方公尺）"],
        [span, "本區間未執行即時逕流預測模式", f"最大入流 {summary.get('max_inflow_cms', 0)} cms"],
        [span, span, f"未匯入簡報策略紀錄；期間最大防淤放水 {summary.get('max_silt_flushing_cms', 0)} cms"],
    ]
    for tbl, new_row in zip(doc.tables, replacements):
        while len(tbl.rows) > 2:
            tbl._tbl.remove(tbl.rows[-1]._tr)
        if len(tbl.rows) == 2:
            for c_idx, val in enumerate(new_row):
                if c_idx < len(tbl.rows[1].cells):
                    tbl.rows[1].cells[c_idx].text = val
    doc.save(str(docx_path))


def export_pdf_via_word_com(docx_path: Path, pdf_path: Path, timeout_sec: int = 30) -> bool:
    """Export DOCX to PDF via Word COM ExportAsFixedFormat(..., 17). Returns True on success."""
    ps_script = (
        "$ErrorActionPreference = 'Stop'\n"
        f"$src = '{str(docx_path.resolve()).replace(chr(39), chr(39)*2)}'\n"
        f"$dst = '{str(pdf_path.resolve()).replace(chr(39), chr(39)*2)}'\n"
        "$word = $null\n"
        "try {\n"
        "  $word = New-Object -ComObject Word.Application\n"
        "  $word.Visible = $false\n"
        "  $word.DisplayAlerts = 0\n"
        "  $doc = $word.Documents.Open($src, $false, $true)\n"
        "  $doc.ExportAsFixedFormat($dst, 17)\n"
        "  $doc.Close($false)\n"
        "} finally {\n"
        "  if ($word) { $word.Quit() }\n"
        "}\n"
    )
    try:
        res = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_script],
            capture_output=True,
            text=True,
            timeout=timeout_sec,
        )
        return res.returncode == 0 and pdf_path.exists()
    except subprocess.TimeoutExpired:
        subprocess.run(
            ["powershell", "-NoProfile", "-Command", "Stop-Process -Name WINWORD -Force -ErrorAction SilentlyContinue"],
            capture_output=True,
        )
        return False


def build_report(
    summary: dict[str, Any] | None = None,
    template_path: Path = REPORT_TEMPLATE_PATH,
    figures_dir: Path = FIGURES_DIR,
    out_dir: Path = OUTPUT_DIR,
    docx_name: str = OUTPUT_DOCX_NAME,
    pdf_name: str = OUTPUT_PDF_NAME,
    export_pdf: bool = True,
) -> tuple[Path, Path | None]:
    """Render DOCX report and optionally export PDF."""
    if not template_path.exists():
        build_report_template(out_path=template_path)

    if summary is None:
        summary_path = out_dir / "event_summary.json"
        if not summary_path.exists():
            raise FileNotFoundError(f"Missing {summary_path}; run stats.py first.")
        summary = json.loads(summary_path.read_text(encoding="utf-8"))

    context: dict[str, Any] = dict(summary)
    if "guanshan_peak_ppm" in context and "guanshan_peak_ppm_fmt" not in context:
        val = context["guanshan_peak_ppm"]
        context["guanshan_peak_ppm_fmt"] = f"{int(val):,}" if isinstance(val, (int, float)) else str(val)

    tpl = DocxTemplate(str(template_path))
    static_dir = TEMPLATES_DIR / "static"
    for key, fname in FIGURE_FILE_MAP.items():
        fig_path = figures_dir / fname
        if not fig_path.exists():
            alt_path = static_dir / fname
            if alt_path.exists():
                fig_path = alt_path
        if fig_path.exists():
            width_cm = 14.5 if key in ("fig_1_2", "fig_3_9", "fig_3_1") else (13.0 if key == "fig_3_16" else 14.0)
            context[key] = InlineImage(tpl, str(fig_path), width=Cm(width_cm))
        else:
            context[key] = REMOVE_MARKER

    out_dir.mkdir(parents=True, exist_ok=True)
    out_docx = out_dir / docx_name
    tpl.render(context)
    tpl.save(str(out_docx))
    _cleanup_missing_figures(out_docx)
    _sanitize_tables_for_custom_event(out_docx, summary)

    out_pdf: Path | None = None
    if export_pdf:
        pdf_candidate = out_dir / pdf_name
        if export_pdf_via_word_com(out_docx, pdf_candidate):
            out_pdf = pdf_candidate
    return out_docx, out_pdf


if __name__ == "__main__":
    docx_p, pdf_p = build_report()
    print(f"DOCX: {docx_p} ({docx_p.stat().st_size} bytes)")
    if pdf_p is not None:
        print(f"PDF:  {pdf_p} ({pdf_p.stat().st_size} bytes)")
    else:
        print("PDF export skipped or timed out (Word COM unavailable/hung).")
