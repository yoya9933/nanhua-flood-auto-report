"""Module 4d: Render report_template.docx via docxtpl + InlineImage and export PDF via Word COM."""
from __future__ import annotations

import json
import subprocess
from pathlib import Path
from typing import Any

from docx.shared import Cm
from docxtpl import DocxTemplate, InlineImage

from .build_template import REPORT_TEMPLATE_PATH, build_report_template
from .config import FIGURES_DIR, OUTPUT_DIR

OUTPUT_DOCX_NAME = "防汛檢討報告_自動產出.docx"
OUTPUT_PDF_NAME = "防汛檢討報告_自動產出.pdf"

FIGURE_FILE_MAP: dict[str, str] = {
    "fig_1_2": "fig1_2.png",
    "fig_2_1": "fig2_1.png",
    "fig_2_2": "fig2_2.png",
    **{f"fig_3_{i}": f"fig3_{i}.png" for i in range(1, 9)},
    "fig_3_9": "fig1_2.png",
    **{f"fig_3_{i}": f"fig3_{i}.png" for i in range(10, 16)},
}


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
        context["guanshan_peak_ppm_fmt"] = f"{int(context['guanshan_peak_ppm']):,}"

    tpl = DocxTemplate(str(template_path))
    for key, fname in FIGURE_FILE_MAP.items():
        fig_path = figures_dir / fname
        if not fig_path.exists():
            raise FileNotFoundError(f"Missing figure: {fig_path}")
        width_cm = 14.5 if key in ("fig_1_2", "fig_3_9", "fig_3_1") else 14.0
        context[key] = InlineImage(tpl, str(fig_path), width=Cm(width_cm))

    out_dir.mkdir(parents=True, exist_ok=True)
    out_docx = out_dir / OUTPUT_DOCX_NAME
    tpl.render(context)
    tpl.save(str(out_docx))

    out_pdf: Path | None = None
    if export_pdf:
        pdf_candidate = out_dir / OUTPUT_PDF_NAME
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
