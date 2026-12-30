"""Build the official base Word document and Jinja2 docxtpl template.

Generates:
1. ``auto_report/templates/base_report.docx`` (official A4 multi-section layout,
   標楷體 + Times New Roman typography, gray-header tables, section footers).
2. ``auto_report/templates/report_template.docx`` (Jinja2-templated ``docxtpl``
   source with dynamic text, stats, tables, and image placeholders).
"""

from __future__ import annotations

import shutil
from pathlib import Path
from typing import Iterable

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image, ImageDraw

from auto_report.config import TEMPLATES_DIR

BASE_REPORT_PATH = TEMPLATES_DIR / "base_report.docx"
REPORT_TEMPLATE_PATH = TEMPLATES_DIR / "report_template.docx"
STATIC_DIR = TEMPLATES_DIR / "static"
TOC_PLACEHOLDER = "[[TOC_ENTRIES]]"

# Figures mapped in the template: (placeholder_key, caption_prefix, caption_title, width_cm)
TEMPLATE_FIGURES: list[tuple[str, str, str, float]] = [
    ("fig_1_1", "圖 1-1", "中央氣象署 {{ event_name }}事件總結", 14.2),
    ("fig_1_2", "圖 1-2", "{{ event_name }}事件期間南化水庫水位及操作歷線圖", 14.2),
    ("fig_2_1", "圖 2-1", "{{ event_name }}事件南化水庫各雨量站觀測雨量與預報雨量比較圖", 14.2),
    ("fig_2_2", "圖 2-2", "{{ event_name }}事件期間水庫進流量比較圖", 14.2),
    ("fig_3_1", "圖 3-1", "南化水庫集水區與鄰近氣象站分佈圖", 13.8),
    ("fig_3_2", "圖 3-2", "{{ event_name }}事件雨量站網平均時雨量分析", 14.2),
    ("fig_3_3", "圖 3-3", "TANK 模式降雨-逕流模擬結果比較", 14.2),
    ("fig_3_4", "圖 3-4", "不同時期南化水庫進流量與濁度變化關係", 14.2),
    ("fig_3_5", "圖 3-5", "不同時期濁度與總累積入流量變化關係", 14.2),
    ("fig_3_6", "圖 3-6", "{{ event_name }}事件上游雨量站雨量與關山站水位變化比較", 14.2),
    ("fig_3_7", "圖 3-7", "南化水庫大壩與關山水位計監測濁度歷線圖", 14.2),
    ("fig_3_8", "圖 3-8", "南化水庫壩址濁度、溢流及防淤隧道濁度比較圖", 14.2),
    ("fig_3_9", "圖 3-9", "{{ event_name }}事件期間南化水庫水位及操作歷線圖", 14.2),
    ("fig_3_10", "圖 3-10", "南化水庫於事件期間進水流量與高屏堰放流量百分比比較", 14.2),
    ("fig_3_11", "圖 3-11", "防淤隧道排放體積濃度與水庫水位歷線比較", 14.2),
    ("fig_3_12", "圖 3-12", "溢流堰排放體積濃度與水庫水位歷線比較", 14.2),
    ("fig_3_13", "圖 3-13", "防淤隧道與溢流堰排放體積濃度比較", 14.2),
    ("fig_3_14", "圖 3-14", "防淤隧道與溢流堰排放累積總排砂量比較", 14.2),
    ("fig_3_15", "圖 3-15", "防淤隧道與溢流堰單位時間排砂量歷線比較", 14.2),
    ("fig_3_16", "圖 3-16", "南化水庫防淤隧道操作策略流程圖", 14.0),
]

CONTENT_WIDTH_CM = 21.0 - 3.17 * 2  # 14.66 cm


def _set_run_font(
    run,
    font_name: str = "標楷體",
    ascii_font: str = "Times New Roman",
    size_pt: float = 14,
    bold: bool = False,
) -> None:
    """Apply East Asian (標楷體) + Latin (Times New Roman) font and size to a run."""
    run.font.name = ascii_font
    run.font.size = Pt(size_pt)
    run.font.color.rgb = RGBColor(0, 0, 0)
    run.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), ascii_font)
    rFonts.set(qn("w:hAnsi"), ascii_font)
    rFonts.set(qn("w:cs"), ascii_font)
    rFonts.set(qn("w:eastAsia"), font_name)


def _configure_styles(doc: Document) -> None:
    """Configure Normal and Heading 1..3 styles to match the official PDF spec."""
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(14)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    rFonts.set(qn("w:cs"), "Times New Roman")
    rFonts.set(qn("w:eastAsia"), "標楷體")

    heading_specs = [
        ("Heading 1", WD_ALIGN_PARAGRAPH.CENTER, 16, True, 0, 10, 0.0),
        ("Heading 2", WD_ALIGN_PARAGRAPH.LEFT, 14, False, 8, 6, 0.0),
        ("Heading 3", WD_ALIGN_PARAGRAPH.LEFT, 14, False, 6, 4, 1.0),
    ]
    for style_name, align, size_pt, bold, sb, sa, left_cm in heading_specs:
        st = doc.styles[style_name]
        st.font.name = "Times New Roman"
        st.font.size = Pt(size_pt)
        st.font.color.rgb = RGBColor(0, 0, 0)
        st.font.bold = bold
        st_rPr = st.element.get_or_add_rPr()
        st_rFonts = st_rPr.find(qn("w:rFonts"))
        if st_rFonts is None:
            st_rFonts = OxmlElement("w:rFonts")
            st_rPr.insert(0, st_rFonts)
        st_rFonts.set(qn("w:ascii"), "Times New Roman")
        st_rFonts.set(qn("w:hAnsi"), "Times New Roman")
        st_rFonts.set(qn("w:cs"), "Times New Roman")
        st_rFonts.set(qn("w:eastAsia"), "標楷體")
        pf = st.paragraph_format
        pf.alignment = align
        pf.space_before = Pt(sb)
        pf.space_after = Pt(sa)
        pf.left_indent = Cm(left_cm)
        pf.keep_with_next = True


def _configure_section(section, prefix: str, restart_numbering: bool = True) -> None:
    """Set A4 page size, official margins, and unlinked centered section footer."""
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3.17)
    section.right_margin = Cm(3.17)
    section.header_distance = Cm(1.5)
    section.footer_distance = Cm(1.5)

    if restart_numbering:
        sectPr = section._sectPr
        pgNumType = sectPr.find(qn("w:pgNumType"))
        if pgNumType is None:
            pgNumType = OxmlElement("w:pgNumType")
            sectPr.append(pgNumType)
        pgNumType.set(qn("w:start"), "1")

    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.text = ""
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)

    r_pre = p.add_run(prefix)
    _set_run_font(r_pre, size_pt=11, bold=False)

    # Word PAGE field: <w:fldSimple w:instr=" PAGE "/>
    r_begin = p.add_run()
    _set_run_font(r_begin, size_pt=11, bold=False)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    r_begin._element.append(fld_begin)

    r_instr = p.add_run()
    _set_run_font(r_instr, size_pt=11, bold=False)
    instr_text = OxmlElement("w:instrText")
    instr_text.set(qn("xml:space"), "preserve")
    instr_text.text = " PAGE "
    r_instr._element.append(instr_text)

    r_sep = p.add_run()
    _set_run_font(r_sep, size_pt=11, bold=False)
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r_sep._element.append(fld_sep)

    r_val = p.add_run("1")
    _set_run_font(r_val, size_pt=11, bold=False)

    r_end = p.add_run()
    _set_run_font(r_end, size_pt=11, bold=False)
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r_end._element.append(fld_end)


def _add_heading(doc: Document, text: str, level: int) -> None:
    """Add Heading 1/2/3 with explicit run font formatting."""
    p = doc.add_paragraph(style=f"Heading {level}")
    size_pt = 16 if level == 1 else 14
    bold = level == 1
    run = p.add_run(text)
    _set_run_font(run, size_pt=size_pt, bold=bold)


def _add_body_paragraph(
    doc: Document,
    text: str,
    *,
    first_line_cm: float = 1.0,
    left_indent_cm: float = 0.0,
    space_before: float = 0,
    space_after: float = 4,
    line_spacing: float = 1.5,
    size_pt: float = 14,
    align: WD_ALIGN_PARAGRAPH = WD_ALIGN_PARAGRAPH.JUSTIFY,
    bold: bool = False,
):
    """Add an official body or numbered-list paragraph."""
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.left_indent = Cm(left_indent_cm)
    pf.first_line_indent = Cm(first_line_cm)
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line_spacing
    run = p.add_run(text)
    _set_run_font(run, size_pt=size_pt, bold=bold)
    return p


def _add_caption_paragraph(
    doc: Document,
    prefix: str,
    title: str,
    *,
    is_table: bool = False,
):
    """Add centered 12 pt caption with bold prefix + two spaces + regular title."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(6 if is_table else 2)
    pf.space_after = Pt(4 if is_table else 8)
    pf.keep_with_next = is_table

    r_pre = p.add_run(prefix)
    _set_run_font(r_pre, size_pt=12, bold=True)
    r_title = p.add_run(f"  {title}")
    _set_run_font(r_title, size_pt=12, bold=False)
    return p


def _set_cell_margins(cell, top_dxa: int = 80, bottom_dxa: int = 80, left_dxa: int = 100, right_dxa: int = 100) -> None:
    """Set table cell padding (default 4 pt top/bottom, 5 pt left/right)."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = tcPr.find(qn("w:tcMar"))
    if tcMar is None:
        tcMar = OxmlElement("w:tcMar")
        tcPr.append(tcMar)
    for side, val in (("top", top_dxa), ("bottom", bottom_dxa), ("left", left_dxa), ("right", right_dxa)):
        el = tcMar.find(qn(f"w:{side}"))
        if el is None:
            el = OxmlElement(f"w:{side}")
            tcMar.append(el)
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")


def _set_cell_shading(cell, fill_hex: str = "D9D9D9") -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def _set_cell_borders(cell, *, bottom_sz: int | None = None) -> None:
    if bottom_sz is None:
        return
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(bottom_sz))
    bottom.set(qn("w:space"), "0")
    bottom.set(qn("w:color"), "000000")
    tcBorders.append(bottom)


def _apply_table_borders(table) -> None:
    """Apply thick outer borders (1.5 pt = sz 12) and thin inner grid (0.5 pt = sz 4)."""
    tblPr = table._tbl.tblPr
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        '<w:left w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        '<w:right w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        "</w:tblBorders>"
    )
    tblPr.append(borders)


def _add_official_table(
    doc: Document,
    headers: list[str],
    rows: Iterable[Iterable[str]],
    col_widths_cm: list[float],
    *,
    merge_header_0_1: bool = False,
    col_alignments: list[WD_ALIGN_PARAGRAPH] | None = None,
) -> None:
    """Create an official gray-header table (11 pt cell text, centered vertically)."""
    rows_list = [list(r) for r in rows]
    table = doc.add_table(rows=1 + len(rows_list), cols=len(col_widths_cm))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _apply_table_borders(table)

    # Header row
    hdr_row = table.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))

    for idx, text in enumerate(headers):
        cell = hdr_row.cells[idx]
        cell.width = Cm(col_widths_cm[idx])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_margins(cell)
        _set_cell_shading(cell, "D9D9D9")
        _set_cell_borders(cell, bottom_sz=8)
        p = cell.paragraphs[0]
        p.text = ""
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        if not (merge_header_0_1 and idx == 1):
            run = p.add_run(text)
            _set_run_font(run, size_pt=11, bold=True)

    if merge_header_0_1 and len(col_widths_cm) >= 2:
        merged = hdr_row.cells[0].merge(hdr_row.cells[1])
        merged.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_margins(merged)
        _set_cell_shading(merged, "D9D9D9")
        _set_cell_borders(merged, bottom_sz=8)
        p = merged.paragraphs[0]
        p.text = ""
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(headers[0])
        _set_run_font(run, size_pt=11, bold=True)

    # Data rows
    for r_idx, row_vals in enumerate(rows_list):
        row = table.rows[r_idx + 1]
        for c_idx, val in enumerate(row_vals):
            cell = row.cells[c_idx]
            cell.width = Cm(col_widths_cm[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _set_cell_margins(cell)
            p = cell.paragraphs[0]
            p.text = ""
            if col_alignments and c_idx < len(col_alignments):
                p.alignment = col_alignments[c_idx]
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == len(col_widths_cm) - 1 else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15
            run = p.add_run(str(val))
            _set_run_font(run, size_pt=11, bold=False)


def _ensure_dummy_png(path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    if not path.exists():
        img = Image.new("RGB", (600, 320), (240, 244, 248))
        draw = ImageDraw.Draw(img)
        draw.rectangle([(4, 4), (595, 315)], outline=(120, 140, 165), width=2)
        draw.text((220, 150), "Figure Placeholder", fill=(60, 80, 100))
        img.save(path)
    return path


def _add_figure_slot(
    doc: Document,
    prefix: str,
    title: str,
    width_cm: float,
    dummy_png: Path,
) -> None:
    """Add centered image paragraph (keep_with_next) followed by official caption."""
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(dummy_png), width=Cm(width_cm))
    _add_caption_paragraph(doc, prefix, title, is_table=False)


def build_base_report_docx(out_path: Path = BASE_REPORT_PATH) -> Path:
    """Create the clean official-format base Word document (`base_report.docx`)."""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    dummy_png = _ensure_dummy_png(TEMPLATES_DIR / "_dummy_fig.png")

    doc = Document()
    _configure_styles(doc)

    # ── Section 0: 目錄 (TOC) ───────────────────────────────────────────
    _configure_section(doc.sections[0], prefix="目-", restart_numbering=True)
    p_toc_title = doc.add_paragraph()
    p_toc_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_toc_title.paragraph_format.space_before = Pt(0)
    p_toc_title.paragraph_format.space_after = Pt(14)
    r_toc = p_toc_title.add_run("目  錄")
    _set_run_font(r_toc, size_pt=18, bold=True)

    p_toc_marker = doc.add_paragraph()
    p_toc_marker.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r_marker = p_toc_marker.add_run(TOC_PLACEHOLDER)
    _set_run_font(r_marker, size_pt=12, bold=False)

    # ── Section 1: 第一章 事件歷程說明 ───────────────────────────────────
    sec1 = doc.add_section(WD_SECTION.NEW_PAGE)
    _configure_section(sec1, prefix="1-", restart_numbering=True)

    _add_heading(doc, "第一章  事件歷程說明", level=1)
    _add_heading(doc, "一、豪雨動態", level=2)
    _add_body_paragraph(
        doc,
        "2026年08月21日起受低壓帶及西南風偏強影響，臺灣中南部地區出現明顯對流降雨，"
        "本署南區水資源分署自08月21日08時30分起針對南化水庫啟動防汛應變作業，持續監控集水區降雨與水庫入流量變化。",
    )
    _add_body_paragraph(
        doc,
        "依據中央氣象署降雨觀測資料顯示，本次降雨主要集中於08月22日至08月24日，"
        "南部山區累積降雨量顯著，並於08月23日夜間至08月24日清晨達到降雨高峰，如圖1-1所示。",
    )
    _add_body_paragraph(
        doc,
        "受持續強降雨影響，南化水庫於08月22日起進流量迅速攀升，高屏堰亦因旗山溪濁度偏高啟動減供及備援調度機制，"
        "南化水庫配合進行防淤隧道啟閉與溢洪道調節性放水操作，以兼顧防洪安全與減淤效益。",
    )
    _add_body_paragraph(
        doc,
        "至08月26日起隨低壓帶遠離及西南風減弱，降雨趨緩，水庫進流量逐步回落，"
        "各設施運轉恢復正常，南區水資源分署於08月26日12時解除防汛應變作業。",
    )

    _add_figure_slot(doc, "圖 1-1", "中央氣象署 0822 低壓帶與西南風事件總結", 14.2, dummy_png)

    _add_heading(doc, "二、事件協勤歷程", level=2)
    _add_body_paragraph(
        doc,
        "本次事件應變期間，各單位依防汛應變作業程序進行水庫水位調控、防淤隧道操作及水質濁度監測，"
        "相關重要歷程彙整如表1-1所示，水庫水位及進出水流量操作歷線如圖1-2所示。",
    )

    _add_caption_paragraph(doc, "表 1-1", "0822 低壓帶與西南風事件防汛應變協勤歷程表", is_table=True)
    t1_rows = [
        ("8/21", "08:30", "南水分署成立防汛應變小組，密切監視南化水庫集水區雨量與水情動態。"),
        ("8/22", "13:00", "南化水庫入流量增加，防淤隧道啟動試放及排砂調節操作。"),
        ("8/23", "18:00", "受西南風偏強強對流影響，集水區降雨增強，防淤隧道維持全開排砂。"),
        ("8/24", "06:00", "進流量達事件峰值 675.00 cms，水庫水位最高達 EL. 180.67 m。"),
        ("8/25", "12:00", "降雨逐步趨緩，水庫進流量及出流量漸次下降，視濁度調整放流。"),
        ("8/26", "12:00", "水情回穩，結束防汛應變協勤作業，轉入常態監測。"),
    ]
    _add_official_table(
        doc,
        headers=["時間", "", "事件協勤歷程"],
        rows=t1_rows,
        col_widths_cm=[1.7, 1.7, 11.26],
        merge_header_0_1=True,
        col_alignments=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT],
    )

    _add_figure_slot(doc, "圖 1-2", "0822 低壓帶與西南風事件期間南化水庫水位及操作歷線圖", 14.2, dummy_png)

    # ── Section 2: 第二章 降雨量與進流量觀測與預報檢核 ───────────────────
    sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
    _configure_section(sec2, prefix="2-", restart_numbering=True)

    _add_heading(doc, "第二章  降雨量與進流量觀測與預報檢核", level=1)
    _add_heading(doc, "一、庫區降雨量與進流量預報與觀測檢核", level=2)
    _add_body_paragraph(
        doc,
        "於本次事件應變期間，南區水資源分署共召開多次防汛應變檢討會議，"
        "並依據中央氣象署與雷達回波預報資料進行南化水庫集水區未來72小時降雨量及進流量預報檢核，"
        "各場次簡報應變及預報比對結果如表2-1所示。",
    )

    _add_caption_paragraph(doc, "表 2-1", "0822 低壓帶與西南風事件水情應變檢討及預報比對表", is_table=True)
    t2_rows = [
        ("8/21", "09:00", "第1次水情應變簡報：預報未來72小時累積雨量呈漸增趨勢，建議預控水位於EL. 180.0 m以下。"),
        ("8/22", "14:00", "第2次水情應變簡報：實測時雨量持續增加，修正進流量預報峰值並加強防淤隧道排砂操作。"),
        ("8/24", "09:00", "第3次水情應變簡報：實際入流量峰值達 675.00 cms，檢核QPESUMS_WRF預報與實測時間差。"),
    ]
    _add_official_table(
        doc,
        headers=["時間", "", "事件協勤歷程"],
        rows=t2_rows,
        col_widths_cm=[1.7, 1.7, 11.26],
        merge_header_0_1=True,
        col_alignments=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT],
    )

    _add_body_paragraph(
        doc,
        "將南化水庫集水區各雨量站觀測雨量與預報雨量比對（圖2-1），"
        "以及實際進流量與預報進流量比較（圖2-2），就預報準確度與應變作為檢討如下：",
    )
    ch2_items = [
        "(一) 降雨量預報時間落差：QPESUMS_WRF 預報對主要降雨帶移入時程掌握大致相符，惟峰值發生時間與實測仍有約 3~6 小時之時間偏移。",
        "(二) 降雨量級低估與高估檢核：集水區累積實測平均雨量於主降雨期表現較強，部分時段實測時雨量高於模式預報值，顯示強對流胞尺度降雨仍具高度不確定性。",
        "(三) 集水區空間降雨不均：表湖與平坑等上游測站雨勢明顯大於大壩周邊測站，空間分布差異影響逕流匯集時間。",
        "(四) 進流量峰值比對：實際最大進流量為 675.00 cms，整體洪峰反應迅速，與前期預報趨勢一致但峰值較高。",
        "(五) 總入流體積檢核：事件期間總累積入流量達 59,759,880 m³，須滾動修正預報參數以提升中長期調度參考價值。",
        "(六) 減洪與調度時機評估：透過提前啟閉防淤隧道及維持適當操作水位，有效降低洪峰期間溢洪道洩洪壓力。",
        "(七) 後續改進建議：建議持續結合雷達回波外推與水文模式進行短延時滾動修正，縮短強降雨預警反應時間。",
    ]
    for item in ch2_items:
        _add_body_paragraph(doc, item, first_line_cm=-0.8, left_indent_cm=1.2)

    _add_figure_slot(doc, "圖 2-1", "0822 低壓帶與西南風事件南化水庫各雨量站觀測雨量與預報雨量比較圖", 14.2, dummy_png)
    _add_figure_slot(doc, "圖 2-2", "0822 低壓帶與西南風事件期間水庫進流量比較圖", 14.2, dummy_png)

    # ── Section 3: 第三章 水庫操作歷程檢討 ────────────────────────────────
    sec3 = doc.add_section(WD_SECTION.NEW_PAGE)
    _configure_section(sec3, prefix="3-", restart_numbering=True)

    _add_heading(doc, "第三章  水庫操作歷程檢討", level=1)
    _add_heading(doc, "一、降雨特性與降雨逕流關係分析", level=2)
    _add_body_paragraph(
        doc,
        "南化水庫集水區主要參考雨量站包含平坑、大條埔、大竹坑、南化大壩、表湖、甲仙、北寮及菜瓜坪等測站，"
        "其空間分布情形如圖3-1所示。",
    )
    _add_figure_slot(doc, "圖 3-1", "南化水庫集水區與鄰近氣象站分佈圖", 13.8, dummy_png)

    _add_body_paragraph(
        doc,
        "本次事件分析期間（2026-08-21 至 2026-08-26），集水區站網平均累積降雨量達 422.90 mm，"
        "其中單站最大累積雨量為表湖站 530.50 mm，最大時雨量則出現於南化大壩站 73.50 mm/hr，"
        "各站網平均時雨量演變情形如圖3-2所示。",
    )
    _add_figure_slot(doc, "圖 3-2", "0822 低壓帶與西南風事件雨量站網平均時雨量分析", 14.2, dummy_png)

    _add_body_paragraph(
        doc,
        "採用 TANK 降雨-逕流模式模擬本次事件入流歷線，並與水庫實際進流量比對（圖3-3），"
        "結果顯示模擬洪峰發生時間與實際進流量趨勢高度吻合，能有效反映集水區前濕土壤飽和後之快速產流特性。",
    )
    _add_figure_slot(doc, "圖 3-3", "TANK 模式降雨-逕流模擬結果比較", 14.2, dummy_png)

    _add_heading(doc, "二、水庫進流濁度變化分析", level=2)
    _add_body_paragraph(
        doc,
        "就歷年不同時期（2014年~2026年）南化水庫進流量與濁度變化關係進行比較（圖3-4、圖3-5），"
        "顯示隨近年集水區邊坡穩定與降雨型態改變，相同進流量條件下之濁度反應具有明顯特徵差異。",
    )
    _add_figure_slot(doc, "圖 3-4", "不同時期南化水庫進流量與濁度變化關係", 14.2, dummy_png)
    _add_figure_slot(doc, "圖 3-5", "不同時期濁度與總累積入流量變化關係", 14.2, dummy_png)

    _add_body_paragraph(
        doc,
        "進一步比對上游雨量站雨量與關山水位站水位變化關係（圖3-6），以及南化水庫大壩與關山水位計監測濁度歷線（圖3-7），"
        "顯示上游強降雨引致關山站水位快速上升後，高濁度入流約於數小時內抵達庫區，提供防淤隧道提前開啟之關鍵預警依據。",
    )
    _add_figure_slot(doc, "圖 3-6", "0822 低壓帶與西南風事件上游雨量站雨量與關山站水位變化比較", 14.2, dummy_png)
    _add_figure_slot(doc, "圖 3-7", "南化水庫大壩與關山水位計監測濁度歷線圖", 14.2, dummy_png)

    _add_body_paragraph(
        doc,
        "比較事件期間南化水庫壩址濁度、溢流堰濁度及防淤隧道放流濁度變化情形（圖3-8），"
        "防淤隧道出口濁度明顯高於溢流堰表層濁度，充分展現底層異重流排砂之高效率特性。",
    )
    _add_figure_slot(doc, "圖 3-8", "南化水庫壩址濁度、溢流及防淤隧道濁度比較圖", 14.2, dummy_png)

    _add_heading(doc, "三、水庫放流及排砂操作檢討", level=2)
    _add_body_paragraph(
        doc,
        "本次事件期間水庫水位最高達 EL. 180.67 m，最大進流量 675.00 cms、最大總出流量 677.12 cms；"
        "事件期間防淤隧道總放流量為 24,578,640 m³，占總出流量 57.68%，水庫水位及各設施操作歷線如圖3-9所示。",
    )
    _add_figure_slot(doc, "圖 3-9", "0822 低壓帶與西南風事件期間南化水庫水位及操作歷線圖", 14.2, dummy_png)

    _add_body_paragraph(
        doc,
        "為因應高屏堰原水濁度飆升減供期間之南部地區民生用水需求，南化水庫配合進行進水流量與高屏堰放流量調度比較（圖3-10），"
        "在確保防洪安全前提下維持穩定支援供水。",
    )
    _add_figure_slot(doc, "圖 3-10", "南化水庫於事件期間進水流量與高屏堰放流量百分比比較", 14.2, dummy_png)

    _add_body_paragraph(
        doc,
        "針對排砂效益進行量化評估：防淤隧道與溢流堰排放體積濃度及水庫水位歷線比較分別如圖3-11至圖3-13所示；"
        "累積總排砂量與單位時間排砂量歷線比較如圖3-14及圖3-15所示。"
        "統計本次事件總入庫泥砂量為 63.36 萬噸，總排砂量為 30.89 萬噸，整體排砂比（效率）達 48.75%，"
        "有效減少水庫庫容淤積並維持防淤隧道操作策略之高效執行（圖3-16）。",
    )
    _add_figure_slot(doc, "圖 3-11", "防淤隧道排放體積濃度與水庫水位歷線比較", 14.2, dummy_png)
    _add_figure_slot(doc, "圖 3-12", "溢流堰排放體積濃度與水庫水位歷線比較", 14.2, dummy_png)
    _add_figure_slot(doc, "圖 3-13", "防淤隧道與溢流堰排放體積濃度比較", 14.2, dummy_png)
    _add_figure_slot(doc, "圖 3-14", "防淤隧道與溢流堰排放累積總排砂量比較", 14.2, dummy_png)
    _add_figure_slot(doc, "圖 3-15", "防淤隧道與溢流堰單位時間排砂量歷線比較", 14.2, dummy_png)
    _add_figure_slot(doc, "圖 3-16", "南化水庫防淤隧道操作策略流程圖", 14.0, dummy_png)

    # ── Section 4: 第四章 結論與建議 ─────────────────────────────────────
    sec4 = doc.add_section(WD_SECTION.NEW_PAGE)
    _configure_section(sec4, prefix="4-", restart_numbering=True)

    _add_heading(doc, "第四章  結論與建議", level=1)
    ch4_items = [
        "1. 本次事件期間（2026-08-21 至 2026-08-26），集水區站網平均累積降雨量為 422.90 mm，總入流量達 59,759,880 m³，進流量峰值為 675.00 cms，整體洪水延時與降雨中心集中於 08月23日至08月24日。",
        "2. 水庫防淤隧道於高濁度入流抵達前即時開啟並維持高效率底層排砂，事件期間防淤隧道總放流量達 24,578,640 m³（占總出流量 57.68%），兼顧水庫防洪安全與高屏堰減供期間之跨區備援供水。",
        "3. 經量化檢核，本次事件總入庫泥砂量為 63.36 萬噸、總排砂量達 30.89 萬噸，排砂比達 48.75%，顯示現行防淤隧道操作策略流程能有效排除異重流高含砂水流、減緩庫容淤積。",
        "4. 建議後續防汛應變持續強化雷達定量降雨預報（QPESUMS_WRF）與集水區上游關山站即時水位/濁度連線預警整合，並於每次豪雨事件後依本標準流程自動產製檢討報表與排砂績效檢核。",
    ]
    for item in ch4_items:
        _add_body_paragraph(doc, item, first_line_cm=-0.8, left_indent_cm=1.2)

    doc.save(out_path)
    return out_path


# Mapping of exact static text fragments in base_report.docx -> Jinja2 placeholders
STAT_REPLACEMENTS: list[tuple[str, str]] = [
    (
        "2026年08月21日起受低壓帶及西南風偏強影響，臺灣中南部地區出現明顯對流降雨，"
        "本署南區水資源分署自08月21日08時30分起針對南化水庫啟動防汛應變作業，持續監控集水區降雨與水庫入流量變化。",
        "{{ weather_intro_p1 }}",
    ),
    (
        "依據中央氣象署降雨觀測資料顯示，本次降雨主要集中於08月22日至08月24日，"
        "南部山區累積降雨量顯著，並於08月23日夜間至08月24日清晨達到降雨高峰，如圖1-1所示。",
        "{{ weather_intro_p2 }}",
    ),
    (
        "受持續強降雨影響，南化水庫於08月22日起進流量迅速攀升，高屏堰亦因旗山溪濁度偏高啟動減供及備援調度機制，"
        "南化水庫配合進行防淤隧道啟閉與溢洪道調節性放水操作，以兼顧防洪安全與減淤效益。",
        "{{ weather_intro_p3 }}",
    ),
    (
        "至08月26日起隨低壓帶遠離及西南風減弱，降雨趨緩，水庫進流量逐步回落，"
        "各設施運轉恢復正常，南區水資源分署於08月26日12時解除防汛應變作業。",
        "{{ weather_intro_p4 }}",
    ),
    ("中央氣象署 0822 低壓帶與西南風事件總結", "中央氣象署 {{ event_name }}事件總結"),
    ("0822 低壓帶與西南風事件防汛應變協勤歷程表", "{{ event_name }}事件防汛應變協勤歷程表"),
    (
        "0822 低壓帶與西南風事件期間南化水庫水位及操作歷線圖",
        "{{ event_name }}事件期間南化水庫水位及操作歷線圖",
    ),
    ("0822 低壓帶與西南風事件水情應變檢討及預報比對表", "{{ event_name }}事件水情應變檢討及預報比對表"),
    (
        "0822 低壓帶與西南風事件南化水庫各雨量站觀測雨量與預報雨量比較圖",
        "{{ event_name }}事件南化水庫各雨量站觀測雨量與預報雨量比較圖",
    ),
    ("0822 低壓帶與西南風事件期間水庫進流量比較圖", "{{ event_name }}事件期間水庫進流量比較圖"),
    ("0822 低壓帶與西南風事件雨量站網平均時雨量分析", "{{ event_name }}事件雨量站網平均時雨量分析"),
    (
        "0822 低壓帶與西南風事件上游雨量站雨量與關山站水位變化比較",
        "{{ event_name }}事件上游雨量站雨量與關山站水位變化比較",
    ),
    (
        "於本次事件應變期間，南區水資源分署共召開多次防汛應變檢討會議，"
        "並依據中央氣象署與雷達回波預報資料進行南化水庫集水區未來72小時降雨量及進流量預報檢核，"
        "各場次簡報應變及預報比對結果如表2-1所示。",
        "{{ briefing_note }}",
    ),
    ("675.00 cms", "{{ max_inflow_cms }} cms"),
    ("180.67 m", "{{ max_water_level_m }} m"),
    ("59,759,880 m³", "{{ inflow_volume_mcm }} 萬立方公尺"),
    ("677.12 cms", "{{ max_outflow_cms }}"),
    ("24,578,640 m³", "{{ tunnel_outflow_m3 }}"),
    ("57.68%", "{{ tunnel_outflow_pct }}"),
    ("2026-08-21 至 2026-08-26", "{{ event_start_zh }} 至 {{ event_end_zh }}"),
    ("422.90 mm", "{{ avg_rain_mm }}"),
    ("表湖站 530.50 mm", "{{ max_station_rain_desc }}"),
    ("南化大壩站 73.50 mm/hr", "{{ max_hourly_rain_desc }}"),
    ("63.36 萬噸", "{{ sediment_inflow_10kt }}"),
    ("30.89 萬噸", "{{ sediment_outflow_10kt }}"),
    ("48.75%", "{{ sediment_efficiency_pct }}"),
    (
        "結果顯示模擬洪峰發生時間與實際進流量趨勢高度吻合，能有效反映集水區前濕土壤飽和後之快速產流特性。",
        "{{ ch3_runoff_desc }}",
    ),
    (
        "本次事件分析期間（{{ event_start_zh }} 至 {{ event_end_zh }}），集水區站網平均累積降雨量達 {{ avg_rain_mm }}，"
        "其中單站最大累積雨量為{{ max_station_rain_desc }}，最大時雨量則出現於{{ max_hourly_rain_desc }}，"
        "各站網平均時雨量演變情形如圖3-2所示。",
        "{{ rain_trend_note }}",
    ),
    (
        "南化水庫集水區主要參考雨量站包含平坑、大條埔、大竹坑、南化大壩、表湖、甲仙、北寮及菜瓜坪等測站，"
        "其空間分布情形如圖3-1所示。",
        "{{ ch3_spatial_desc }}",
    ),
    (
        "就歷年不同時期（2014年~2026年）南化水庫進流量與濁度變化關係進行比較（圖3-4、圖3-5），"
        "顯示隨近年集水區邊坡穩定與降雨型態改變，相同進流量條件下之濁度反應具有明顯特徵差異。",
        "{{ ch3_turbidity_hist_desc }}",
    ),
    (
        "進一步比對上游雨量站雨量與關山水位站水位變化關係（圖3-6），以及南化水庫大壩與關山水位計監測濁度歷線（圖3-7），"
        "顯示上游強降雨引致關山站水位快速上升後，高濁度入流約於數小時內抵達庫區，提供防淤隧道提前開啟之關鍵預警依據。",
        "{{ ch3_guanshan_desc }}",
    ),
    (
        "比較事件期間南化水庫壩址濁度、溢流堰濁度及防淤隧道放流濁度變化情形（圖3-8），"
        "防淤隧道出口濁度明顯高於溢流堰表層濁度，充分展現底層異重流排砂之高效率特性。",
        "{{ ch3_dam_turbidity_desc }}",
    ),
    (
        "本次事件期間水庫水位最高達 EL. {{ max_level_m }}，最大進流量 {{ max_inflow_cms }}、最大總出流量 {{ max_outflow_cms }}；"
        "事件期間防淤隧道總放流量為 {{ tunnel_outflow_m3 }}，占總出流量 {{ tunnel_outflow_pct }}，水庫水位及各設施操作歷線如圖3-9所示。",
        "{{ silt_operation_desc }}",
    ),
    (
        "為因應高屏堰原水濁度飆升減供期間之南部地區民生用水需求，南化水庫配合進行進水流量與高屏堰放流量調度比較（圖3-10），"
        "在確保防洪安全前提下維持穩定支援供水。",
        "{{ outflow_share_desc }}",
    ),
    (
        "針對排砂效益進行量化評估：防淤隧道與溢流堰排放體積濃度及水庫水位歷線比較分別如圖3-11至圖3-13所示；"
        "累積總排砂量與單位時間排砂量歷線比較如圖3-14及圖3-15所示。"
        "統計本次事件總入庫泥砂量為 {{ sediment_inflow_10kt }}，總排砂量為 {{ sediment_outflow_10kt }}，整體排砂比（效率）達 {{ sediment_efficiency_pct }}，"
        "有效減少水庫庫容淤積並維持防淤隧道操作策略之高效執行（圖3-16）。",
        "{{ ch3_sediment_desc }}",
    ),
    (
        "1. 本次事件期間（{{ event_start_zh }} 至 {{ event_end_zh }}），集水區站網平均累積降雨量為 {{ avg_rain_mm }}，總入流量達 {{ total_inflow_m3 }}，進流量峰值為 {{ max_inflow_cms }}，整體洪水延時與降雨中心集中於 08月23日至08月24日。",
        "{{ ch4_p1 }}",
    ),
    (
        "2. 水庫防淤隧道於高濁度入流抵達前即時開啟並維持高效率底層排砂，事件期間防淤隧道總放流量達 {{ tunnel_outflow_m3 }}（占總出流量 {{ tunnel_outflow_pct }}），兼顧水庫防洪安全與高屏堰減供期間之跨區備援供水。",
        "{{ ch4_p2 }}",
    ),
    (
        "3. 經量化檢核，本次事件總入庫泥砂量為 {{ sediment_inflow_10kt }}、總排砂量達 {{ sediment_outflow_10kt }}，排砂比達 {{ sediment_efficiency_pct }}，顯示現行防淤隧道操作策略流程能有效排除異重流高含砂水流、減緩庫容淤積。",
        "{{ ch4_p3 }}",
    ),
    (
        "4. 建議後續防汛應變持續強化雷達定量降雨預報（QPESUMS_WRF）與集水區上游關山站即時水位/濁度連線預警整合，並於每次豪雨事件後依本標準流程自動產製檢討報表與排砂績效檢核。",
        "{{ ch4_p4 }}",
    ),
]


def _replace_text_preserving_format(paragraphs, replacements: list[tuple[str, str]]) -> None:
    """Replace static text in paragraphs while preserving run formatting."""
    for p in paragraphs:
        # First try per-run replacement so mixed-format paragraphs (e.g. bold caption prefix + regular title) stay intact
        for r in p.runs:
            rt = r.text
            for old, new in replacements:
                if old in rt:
                    rt = rt.replace(old, new)
            if rt != r.text:
                r.text = rt

        full_text = p.text
        updated = full_text
        for old, new in replacements:
            if old in updated:
                updated = updated.replace(old, new)
        if updated != full_text and p.runs:
            p.runs[0].text = updated
            for r in p.runs[1:]:
                r.text = ""


def build_report_template(
    base_path: Path = BASE_REPORT_PATH,
    out_path: Path = REPORT_TEMPLATE_PATH,
) -> Path:
    """Convert ``base_report.docx`` into ``report_template.docx`` with Jinja2 tags."""
    if not base_path.exists():
        build_base_report_docx(base_path)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(base_path, out_path)
    doc = Document(out_path)

    _replace_text_preserving_format(doc.paragraphs, STAT_REPLACEMENTS)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                _replace_text_preserving_format(cell.paragraphs, STAT_REPLACEMENTS)

    # Replace each dummy picture paragraph with `{{ fig_X_Y }}` directly above its caption
    fig_lookup = {prefix: key for key, prefix, _, _ in TEMPLATE_FIGURES}
    paragraphs = doc.paragraphs
    for idx in range(1, len(paragraphs)):
        cap_text = paragraphs[idx].text.strip()
        matched_key = None
        for prefix, key in fig_lookup.items():
            if cap_text.startswith(prefix + " ") or cap_text.startswith(prefix + "　"):
                matched_key = key
                break
        if matched_key:
            img_p = paragraphs[idx - 1]
            for r in list(img_p.runs):
                img_p._element.remove(r._element)
            r = img_p.add_run(f"{{{{ {matched_key} }}}}")
            _set_run_font(r, size_pt=12)

    doc.save(out_path)
    return out_path


def main() -> None:
    base = build_base_report_docx()
    tpl = build_report_template(base_path=base)
    print(f"Generated base_report: {base}")
    print(f"Generated report_template: {tpl}")


if __name__ == "__main__":
    main()
