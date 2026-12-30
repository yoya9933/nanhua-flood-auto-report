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

from .build_template import REPORT_TEMPLATE_PATH, TOC_PLACEHOLDER, _set_run_font, build_report_template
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
    """Replace 0822-specific rows in 3-column Table 1-1 and Table 2-1 when not 0822."""
    if summary.get("is_reference_0822", True):
        return
    doc = Document(str(docx_path))
    start_zh = str(summary.get("event_start_zh", ""))
    end_zh = str(summary.get("event_end_zh", ""))
    replacements = [
        [
            start_zh,
            f"至 {end_zh}",
            f"本區間無專案應變簡報紀錄（累計雨量 {summary.get('catchment_rainfall_mm', 0)} 毫米，總入流 {summary.get('inflow_volume_mcm', 0)} 萬立方公尺）",
        ],
        [
            start_zh,
            f"至 {end_zh}",
            f"本區間未匯入簡報策略紀錄（最大入流 {summary.get('max_inflow_cms', 0)} cms，最大防淤放水 {summary.get('max_silt_flushing_cms', 0)} cms）",
        ],
    ]
    for tbl, new_row in zip(doc.tables, replacements):
        while len(tbl.rows) > 2:
            tbl._tbl.remove(tbl.rows[-1]._tr)
        if len(tbl.rows) == 2:
            for c_idx, val in enumerate(new_row):
                if c_idx < len(tbl.rows[1].cells):
                    cell = tbl.rows[1].cells[c_idx]
                    p = cell.paragraphs[0]
                    p.text = ""
                    run = p.add_run(val)
                    _set_run_font(run, size_pt=11, bold=False)
    doc.save(str(docx_path))


def export_pdf_via_word_com(docx_path: Path, pdf_path: Path, timeout_sec: int = 60) -> bool:
    """Populate TOC with exact section-page numbers, save DOCX, and export PDF via Word COM."""
    marker_escaped = TOC_PLACEHOLDER.replace("'", "''")
    ps_script = (
        "$ErrorActionPreference = 'Stop'\n"
        f"$src = '{str(docx_path.resolve()).replace(chr(39), chr(39)*2)}'\n"
        f"$dst = '{str(pdf_path.resolve()).replace(chr(39), chr(39)*2)}'\n"
        "$word = $null\n"
        "try {\n"
        "  $word = New-Object -ComObject Word.Application\n"
        "  $word.Visible = $false\n"
        "  $word.DisplayAlerts = 0\n"
        "  $doc = $word.Documents.Open($src, $false, $false)\n"
        "  $doc.Fields.Update() | Out-Null\n"
        "  $doc.Repaginate()\n"
        "  $prefixes = @{ 1 = '目-'; 2 = '1-'; 3 = '2-'; 4 = '3-'; 5 = '4-' }\n"
        "  $tocEntries = @()\n"
        "  $tocPara = $null\n"
        "  foreach ($p in $doc.Paragraphs) {\n"
        "    $txt = $p.Range.Text.Trim()\n"
        f"    if ($txt -eq '{marker_escaped}') {{ $tocPara = $p; continue }}\n"
        "    $lvl = [int]$p.OutlineLevel\n"
        "    if ($lvl -ge 1 -and $lvl -le 3 -and $txt.Length -gt 0) {\n"
        "      $secIdx = [int]$p.Range.Information(2)\n"
        "      $pgInSec = [int]$p.Range.Information(1)\n"
        "      $pre = if ($prefixes.ContainsKey($secIdx)) { $prefixes[$secIdx] } else { \"$secIdx-\" }\n"
        "      $tocEntries += [PSCustomObject]@{ Text = $txt; Page = \"$pre$pgInSec\"; Level = $lvl }\n"
        "    }\n"
        "  }\n"
        "  if ($tocPara -ne $null -and $tocEntries.Count -gt 0) {\n"
        "    $rng = $tocPara.Range\n"
        "    $rng.Collapse(1) | Out-Null\n"
        "    foreach ($entry in $tocEntries) {\n"
        "      $lineRng = $rng.Duplicate\n"
        "      $lineRng.Text = \"$($entry.Text)`t$($entry.Page)`r\"\n"
        "      $pFmt = $lineRng.ParagraphFormat\n"
        "      $pFmt.TabStops.ClearAll()\n"
        "      $pFmt.TabStops.Add(415.56, 2, 1) | Out-Null\n"
        "      $pFmt.SpaceBefore = 2\n"
        "      $pFmt.SpaceAfter = 2\n"
        "      $pFmt.LineSpacingRule = 0\n"
        "      $pFmt.FirstLineIndent = 0\n"
        "      if ($entry.Level -eq 1) { $pFmt.LeftIndent = 0; $lineRng.Font.Bold = 1 }\n"
        "      elseif ($entry.Level -eq 2) { $pFmt.LeftIndent = 20; $lineRng.Font.Bold = 0 }\n"
        "      else { $pFmt.LeftIndent = 40; $lineRng.Font.Bold = 0 }\n"
        "      $lineRng.Font.Size = 12\n"
        "      $lineRng.Font.NameAscii = 'Times New Roman'\n"
        "      $lineRng.Font.NameOther = 'Times New Roman'\n"
        "      $lineRng.Font.NameFarEast = '標楷體'\n"
        "      $rng.Start = $lineRng.End\n"
        "      $rng.Collapse(1) | Out-Null\n"
        "    }\n"
        "    $tocPara.Range.Delete() | Out-Null\n"
        "  }\n"
        "  $doc.Fields.Update() | Out-Null\n"
        "  $doc.Repaginate()\n"
        "  $doc.Save()\n"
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


def _inject_narrative_defaults(context: dict[str, Any]) -> None:
    """Ensure all template narrative keys exist even for custom date windows."""
    context.setdefault(
        "ch3_turbidity_hist_desc",
        "就歷年不同時期（2014年~2026年）南化水庫進流量與濁度變化關係進行比較（圖3-4、圖3-5），"
        "顯示隨近年集水區邊坡穩定與降雨型態改變，相同進流量條件下之濁度反應具有明顯特徵差異。",
    )
    context.setdefault(
        "ch3_guanshan_desc",
        "進一步比對上游雨量站雨量與關山水位站水位變化關係（圖3-6），以及南化水庫大壩與關山水位計監測濁度歷線（圖3-7），"
        "上游強降雨引致關山站水位上升與濁度變化，可作為防淤隧道提前開啟之預警參考依據。",
    )
    context.setdefault(
        "ch3_dam_turbidity_desc",
        "比較事件期間南化水庫壩址濁度、溢流堰濁度及防淤隧道放流濁度變化情形（圖3-8），"
        "檢視異重流排砂操作之水質演變特性。",
    )
    if "ch4_p3" not in context:
        if context.get("has_sediment", False):
            context["ch4_p3"] = (
                "3. 經量化檢核，本次事件總入庫泥砂量為 63.36 萬噸、總排砂量達 30.89 萬噸，排砂比達 48.75%，"
                "顯示現行防淤隧道操作策略流程能有效排除異重流高含砂水流、減緩庫容淤積。"
            )
        else:
            context["ch4_p3"] = (
                "3. 本事件區間未匯入專案泥砂濃度觀測與排砂績效統計，後續可依標準作業流程持續追蹤庫區濁度與排砂操作成效。"
            )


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
    _inject_narrative_defaults(context)

    tpl = DocxTemplate(str(template_path))
    static_dir = TEMPLATES_DIR / "static"
    is_ref_0822 = bool(summary.get("is_reference_0822", True))

    for key, fname in FIGURE_FILE_MAP.items():
        fig_path = figures_dir / fname
        if not fig_path.exists():
            if key == "fig_1_1":
                if is_ref_0822 and (static_dir / "fig1_1_0822.png").exists():
                    fig_path = static_dir / "fig1_1_0822.png"
            else:
                alt_path = static_dir / fname
                if alt_path.exists():
                    fig_path = alt_path
        if fig_path.exists():
            width_cm = (
                11.0
                if key == "fig_1_1"
                else (13.8 if key == "fig_3_1" else (14.0 if key == "fig_3_16" else 14.2))
            )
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
