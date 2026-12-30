"""Module 4c: Build reusable Jinja2 template report_template.docx from base_report.docx."""
from __future__ import annotations

import io
import re
import struct
import zlib
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from .config import BASE_DIR

TEMPLATES_DIR = Path(__file__).resolve().parent / "templates"
BASE_REPORT_PATH = TEMPLATES_DIR / "base_report.docx"
REPORT_TEMPLATE_PATH = TEMPLATES_DIR / "report_template.docx"

def _make_dummy_png() -> bytes:
    def _chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    ihdr = _chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 6, 0, 0, 0))
    idat = _chunk(b"IDAT", zlib.compress(b"\x00\xff\xff\xff\xff"))
    iend = _chunk(b"IEND", b"")
    return b"\x89PNG\r\n\x1a\n" + ihdr + idat + iend


_DUMMY_PNG = _make_dummy_png()

# Figures to replace with {{ fig_X_Y }} (leaving 圖 1-1 and 圖 3-16 intact)
TEMPLATE_FIGURES = {
    (1, 2): "fig_1_2",
    (2, 1): "fig_2_1",
    (2, 2): "fig_2_2",
    **{(3, i): f"fig_3_{i}" for i in range(1, 16)},
}


def _set_run_font(run, font_name: str = "標楷體", size_pt: float = 12, bold: bool = False) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), font_name)


def _add_styled_paragraph(
    doc: Document,
    text: str = "",
    size_pt: float = 12,
    bold: bool = False,
    align: WD_ALIGN_PARAGRAPH | None = None,
    space_before: float = 3,
    space_after: float = 4,
    first_line_indent_cm: float = 0.0,
):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = 1.25
    if first_line_indent_cm:
        pf.first_line_indent = Cm(first_line_indent_cm)
    if text:
        run = p.add_run(text)
        _set_run_font(run, size_pt=size_pt, bold=bold)
    return p


def _add_table(doc: Document, headers: list[str], rows: list[list[str]], col_widths_cm: list[float] | None = None) -> None:
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    for j, h in enumerate(headers):
        cell = table.rows[0].cells[j]
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        _set_run_font(r, size_pt=10.5, bold=True)
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:fill"), "D9E2F3")
        tcPr.append(shd)
        if col_widths_cm:
            cell.width = Cm(col_widths_cm[j])

    for i, row_data in enumerate(rows, start=1):
        for j, val in enumerate(row_data):
            cell = table.rows[i].cells[j]
            cell.text = ""
            p = cell.paragraphs[0]
            r = p.add_run(val)
            _set_run_font(r, size_pt=10)
            if col_widths_cm:
                cell.width = Cm(col_widths_cm[j])


def _add_figure_slot(doc: Document, caption: str, with_dummy_image: bool = True) -> None:
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(2)
    if with_dummy_image:
        run = p_img.add_run()
        run.add_picture(io.BytesIO(_DUMMY_PNG), width=Cm(14))
    else:
        r = p_img.add_run("（請參閱原報告附圖）")
        _set_run_font(r, size_pt=10.5)
        r.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    _add_styled_paragraph(
        doc, caption, size_pt=11, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=2, space_after=8
    )


def build_base_report_docx(out_path: Path = BASE_REPORT_PATH) -> Path:
    """Create a clean structured base_report.docx matching the 0822 flood review report."""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()

    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(2.2)
        sec.bottom_margin = Cm(2.2)
        sec.left_margin = Cm(2.5)
        sec.right_margin = Cm(2.5)

    # Title
    _add_styled_paragraph(
        doc,
        "115年「0822低壓帶與西南風」事件防汛檢討報告",
        size_pt=18,
        bold=True,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before=12,
        space_after=14,
    )

    # Chapter 1
    _add_styled_paragraph(doc, "第一章 事件歷程說明", size_pt=15, bold=True, space_before=10, space_after=6)
    _add_styled_paragraph(doc, "一、豪雨動態", size_pt=13, bold=True, space_before=6, space_after=4)
    _add_styled_paragraph(
        doc,
        "115 年 8 月下旬臺灣處於一個大範圍的季風低壓帶（季風槽）內，環境大氣結構極不穩定，隨著太平洋上數個低壓系統及颱風（如沙德爾等）的發展與移動，順勢牽引低壓帶南側強盛的暖濕西南風源源不絕地往臺灣輸送水氣，中央氣象署（後稱氣象署）於民國 115 年 8 月 22 日 17 時，正式發布「0822 低壓帶及西南風豪雨事件」劇烈豪雨作業。另，原位於臺灣西南部的局地低氣壓，於 8 月 23 日傍晚進一步增強並被氣象署升格為熱帶性低氣壓（位於嘉義至臺南近海），更加劇了南部地區的偏強西南風與對流發展。",
        first_line_indent_cm=0.85,
    )
    _add_styled_paragraph(
        doc,
        "低壓帶外圍的強東南風（強風軸）也在此時往臺灣東半部靠近，形成兩側夾擊，導致中南部及東半部迎來「降雨紫爆」的最高峰。8 月 23 日至 24 日為本次事件降雨最顯著階段，第 24 號熱帶性低氣壓、低壓帶與偏強西南風共同影響，強降雨核心集中於臺南、高雄及屏東，並擴及嘉義、臺東及花蓮山區；其中高雄一度達超大豪雨等級，臺南、屏東及花蓮部分地區達大豪雨等級。連續強降雨造成中南部多處積淹水、道路及邊坡災情，中央災害應變中心於 8 月 24 日提升為二級開設。至 8 月 25 日西南風及低壓帶影響逐漸減弱，主要雨勢開始緩和，惟因前期累積雨量甚高、土壤含水量已接近飽和，南部及東部山區仍具有土石流、崩塌及溪水暴漲風險，後續防災作業並銜接沙德爾颱風整備。",
        first_line_indent_cm=0.85,
    )
    _add_styled_paragraph(
        doc,
        "氣象署於 0822 低壓帶與西南風事件期間，對南水分署轄區發布共 9 次豪雨以上特報，其中包含 2 次豪雨特報、2 次大豪雨特報、5 次超大豪雨特報。",
        first_line_indent_cm=0.85,
    )
    _add_styled_paragraph(
        doc,
        "本次 0822 低壓帶及偏強西南風事件受低壓帶、西南風及旺盛對流系統影響，南部地區連續數日出現豪大雨，除具有持續性降雨特性外，亦伴隨短延時強降雨，氣象署事件總結雨量分布圖如圖 1-1。",
        first_line_indent_cm=0.85,
    )
    _add_figure_slot(doc, "圖 1-1 中央氣象署 0822 低壓帶與西南風事件總結", with_dummy_image=False)

    _add_styled_paragraph(doc, "二、應變狀態", size_pt=13, bold=True, space_before=8, space_after=4)
    _add_styled_paragraph(doc, "因應此次事件，本計畫提供簡報相關時程彙整如表 1-1 所示。", first_line_indent_cm=0.85)
    _add_styled_paragraph(doc, "表 1-1 事件協勤歷程狀態", size_pt=11, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    t1_rows = [
        ["8月21日 08時 週五", "計畫團隊提供水情研判簡報(1)"],
        ["8月22日 06時 週六", "計畫團隊提供水情研判簡報(2)"],
        ["8月22日 16時 週六", "計畫團隊提供水情研判簡報(3)"],
        ["8月22日 17時 週六", "氣象署發布「0822低壓帶及西南風豪雨事件」劇烈豪雨作業"],
        ["8月23日 07時 週日", "計畫團隊提供水情研判簡報(4)"],
        ["8月24日 12時 週一", "中央災害應變中心提升為二級開設"],
        ["8月24日 20時 週一", "氣象署發布回復一般常態性作業"],
        ["8月25日 08時 週二", "計畫團隊提供水情研判簡報(5)"],
        ["8月26日 07時 週三", "計畫團隊提供水情研判簡報(6)"],
    ]
    _add_table(doc, ["時間", "事件協勤歷程"], t1_rows, [5.0, 11.0])

    _add_styled_paragraph(doc, "三、南化水庫水位歷程", size_pt=13, bold=True, space_before=8, space_after=4)
    _add_styled_paragraph(
        doc,
        "統計前述 0822 低壓帶與西南風事件影響期間，自 8 月 21 日 1 時至 8 月 26 日 24 時止，南化水庫集水區內之累計總降雨量為 684 毫米。水庫之蓄水量自 8 月 21 日 1 時之 8,139.21 萬立方公尺(水位為標高 179.91 公尺)，至 8 月 26 日 24 時蓄水量為 8,037.31 萬立方公尺(水位為標高 179.69 公尺)，蓄水變化量為-101.90 萬立方公尺。因 0822 低壓帶與西南風事件帶來顯著降雨，因此管理單位積極開啟防淤隧道；另水庫供應南化淨水場及支援高雄之供水量，在 8 月 21 日 1 時至 8 月 26 日 24 時，溢流、防淤隧道放水、供應南化淨水場與支援高雄供水量等水量體積各為 1,154、8,085、397 與 239 萬立方公尺，合計為 9,875 萬立方公尺。圖 1-2 所示為逐時之水庫集水區降雨、水庫進水流量、放水流量與水庫水位歷線。",
        first_line_indent_cm=0.85,
    )
    _add_figure_slot(doc, "圖 1-2 0822 低壓帶與西南風事件期間南化水庫水位及操作歷線圖")

    # Chapter 2
    _add_styled_paragraph(doc, "第二章 水情資訊統計及分析", size_pt=15, bold=True, space_before=12, space_after=6)
    _add_styled_paragraph(doc, "一、事件期間各項分析簡報與時間", size_pt=13, bold=True, space_before=6, space_after=4)
    _add_styled_paragraph(
        doc,
        "本次事件於 8 月 21 日至 8 月 26 日提供簡報共計 6 次，內容包含：各國颱風路徑研判、歷史相似路徑颱風之雨量、預估轄區水庫降雨堰壩預報資訊、降雨趨勢研判、綜合研判分析及水庫運轉建議、水庫排砂運轉策略分析等。降雨情勢與研判簡報提供時間如表 2-1。",
        first_line_indent_cm=0.85,
    )
    _add_styled_paragraph(doc, "表 2-1 0822 低壓帶與西南風事件提供之研判資料及時間表", size_pt=11, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    _add_table(doc, ["時間", "事件協勤歷程"], t1_rows, [5.0, 11.0])

    _add_styled_paragraph(doc, "二、降雨預報產品", size_pt=13, bold=True, space_before=8, space_after=4)
    _add_styled_paragraph(
        doc,
        "水情簡報資訊提供之降雨預報產品包含 QPESUMS_QPF、QPESUMS_WRF、GFS 及 ECMWF，說明如下：",
        first_line_indent_cm=0.85,
    )
    for item in [
        "(一) QPEplus(Quantitative Precipitation Estimation and Segregation Using Multiple Sensors）：中央氣象署-新一代劇烈天氣監測系統。",
        "(二) QPF(Quantitative Precipitation Forecast)：氣象署官方網頁定量降水預報。",
        "(三) WRF(Weather Research and Forecasting)：氣象署中尺度數值天氣預報模式。",
        "(四) QPESUMS_WRF：第 1 小時 QPESUMS，第 2 小時至第 72 小時為 WRF 之組合產品。",
        "(五) QPESUMS_QPF：第 1 小時 QPESUMS，第 2 小時至第 24 小時為 QPF 之組合產品。",
        "(六) GFS(Global Forecast System)：美國國家海洋和大氣管理局(NOAA)的全球預報系統模型。",
        "(七) ECMWF(European Centre for Medium-Range Weather Forecasts)：歐洲的全球中尺度預報模型。",
    ]:
        _add_styled_paragraph(doc, item, first_line_indent_cm=0.4)

    _add_styled_paragraph(doc, "三、降雨趨勢分析", size_pt=13, bold=True, space_before=8, space_after=4)
    _add_styled_paragraph(
        doc,
        "圖 2-1 分別為本事件期間各時間點未來 72 小時預報降雨與實際發生累積雨量比對，以及未來 72 小時預報降雨誤差比對過程。圖 2-1 中紅色線段為各時間點 QPESUMS+WRF 模式所建議之未來 3 日降雨量，黑色圓圈則為本計畫提供簡報時刻時所提供之 QPESUMS+WRF 模式預報雨量，對比藍色線段則為各時間點上後續未來 3 日的實際總降雨量。預報成果顯示在事件初期模式預報尚稱具有參考性，然在事件中末期，雖然 QPESUMS+WRF 模式表現仍優異於美國 GFS 與歐洲 EC 模式，但各模式均顯著低估降雨，推論原因為西南氣流或西南風的方位與風速的些微偏差，對於空間上降雨熱區的變化即非常顯著，亦因此造成預報困難。圖 2-2 所示為 6 小時預報雨量與實際 6 小時累積雨量之比對，在事件後期仍有低估降雨的情況。但對於降雨發生時間仍有所掌握。",
        first_line_indent_cm=0.85,
    )
    _add_figure_slot(doc, "圖 2-1 事件期間各時間點未來 72 小時預報降雨與實際累積雨量比對")
    _add_figure_slot(doc, "圖 2-2 事件期間各時間點未來 6 小時預報降雨與實際累積雨量比對")

    # Chapter 3
    _add_styled_paragraph(doc, "第三章 應變作為分析與建議", size_pt=15, bold=True, space_before=12, space_after=6)
    _add_styled_paragraph(doc, "一、水庫入庫流量趨勢分析", size_pt=13, bold=True, space_before=6, space_after=4)
    _add_styled_paragraph(
        doc,
        "本次事件期間，依南化水庫集水區內之各雨量站觀測雨量計算(8/21 01:00~ 8/26 24:00)，水庫集水區平均總降雨量為 684 毫米，圖 3-1 所示為事件期間之總雨量空間分佈圖，可知降雨中心集中在水庫中游東南側，應為西南風之吹拂所造成降雨。",
        first_line_indent_cm=0.85,
    )
    _add_figure_slot(doc, "圖 3-1 事件期間南化水庫總雨量空間分佈圖")
    _add_styled_paragraph(
        doc,
        "8/21 01:00~ 8/26 24:00 期間南化水庫觀測本流入流總體積為 9,768 萬立方公尺，扣除降雨發生前水庫進水流量(視為基流)後，依據前述總雨量計算之逕流係數約 1.28。圖 3-2 所示為事件期間之逐時降雨與水庫進水流量歷線圖，圖中亦展示本計畫使用降雨逕流模式依據觀測雨量的模擬逕流量，顯示模擬效率係數約有 0.92，觀測與模擬洪峰流量分別為 676 與 621 秒立方公尺，觀測與模擬之洪峰發生時間各為 8月 24 日 7 時與 6 時，洪峰流量誤差約 55 秒立方公尺，誤差百分比約 8％，顯示趨勢上的模擬成效良好。",
        first_line_indent_cm=0.85,
    )
    _add_figure_slot(doc, "圖 3-2 事件期間南化水庫降雨與進流歷線圖")
    _add_styled_paragraph(
        doc,
        "配合主辦單位之需求，本計畫團隊於各簡報提供時刻均依據即時預測之未來降雨，進一步預測水庫未來進水流量過程，並提供運轉建議。於前述時間所預測之未來水庫進水流量歷線如圖 3-3 至圖 3-8 所示，各項預測資料綜整於表 3-1。可知預報過程中的主要不確定來源為對未來降雨難以精準掌握，故須採滾動檢討方式，逐時段依據即時觀測及預報資訊來更新運轉決策。",
        first_line_indent_cm=0.85,
    )
    _add_styled_paragraph(doc, "表 3-1 各即時時刻針對南化水庫集水區之逕流量預測結果", size_pt=11, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    t31_rows = [
        ["8 月 21 日 08時", "預估未來3日總降雨量：469毫米 (WRF模式)，預測未來洪峰：225 cms (8/23日6時)", "468 毫米；676 cms (8/24 7時)"],
        ["8 月 22 日 06時", "預估未來3日總降雨量：331毫米 (WRF模式)，預測未來洪峰：542 cms (8/24日23時)", "547 毫米；676 cms (8/24 7時)"],
        ["8 月 22 日 16時", "預估未來3日總降雨量：472毫米 (WRF模式)，預測未來洪峰：598 cms (8/25日12時)", "540 毫米；676 cms (8/24 7時)"],
        ["8 月 23 日 06時", "預估未來3日總降雨量：409毫米 (WRF模式)，預測未來洪峰：318 cms (8/25日8時)", "525 毫米；676 cms (8/24 7時)"],
        ["8 月 25 日 07時", "預估未來3日總降雨量：53毫米 (WRF模式)，預測未來洪峰：676 cms (8/24日7時)", "169 毫米；676 cms (8/24 7時)"],
        ["8 月 26 日 07時", "預估未來3日總降雨量：134毫米 (WRF模式)，預測未來洪峰：676 cms (8/24日7時)", "169 毫米；676 cms (8/24 7時)"],
    ]
    _add_table(doc, ["即時時刻", "預測依據與成果", "實際值"], t31_rows, [3.0, 8.5, 4.5])

    for fig_no, cap in [
        (3, "圖 3-3 0821 8 時之水庫集水區降雨逕流模擬與預測結果"),
        (4, "圖 3-4 0822 6 時之水庫集水區降雨逕流模擬與預測結果"),
        (5, "圖 3-5 0822 16 時之水庫集水區降雨逕流模擬與預測結果"),
        (6, "圖 3-6 0823 06 時之水庫集水區降雨逕流模擬與預測結果"),
        (7, "圖 3-7 0825 7 時之水庫集水區降雨逕流模擬與預測結果"),
        (8, "圖 3-8 0826 7 時之水庫集水區降雨逕流模擬與預測結果"),
    ]:
        _add_figure_slot(doc, cap)

    _add_styled_paragraph(doc, "二、水庫運轉決策建議", size_pt=13, bold=True, space_before=8, space_after=4)
    _add_styled_paragraph(doc, "(一)水庫實際運轉過程", size_pt=12, bold=True, space_before=4, space_after=4)
    _add_styled_paragraph(
        doc,
        "統計前述影響期間，自 8 月 21 日 1 時至 8 月 26 日 24 時止，南化水庫集水區內之累計總降雨量為 684 毫米。水庫之蓄水量自 8 月 21 日 1 時之 8,139.21 萬立方公尺(水位為標高 179.91 公尺)，至 8 月 26 日 24 時蓄水量為 8,037.31 萬立方公尺(水位為標高 179.69 公尺)，蓄水變化量為-101.90 萬立方公尺。因 0822 低壓帶與西南風事件帶來顯著降雨，因此管理單位積極開啟防淤隧道；另水庫供應南化淨水場及支援高雄之供水量，在 8 月 21 日 1 時至 8 月 26 日 24 時間溢流、防淤隧道放水、供應南化淨水場與支援高雄供水量等水量體積各為 1,154、8,085、397 與 239 萬立方公尺，合計為 9,875 萬立方公尺。",
        first_line_indent_cm=0.85,
    )
    _add_styled_paragraph(
        doc,
        "本場事件決策之防淤隧道開啟時機，因洪水發生前，水庫水位已近滿水位，又 8 月 21 日晚間～22 日凌晨間均遭逢顯著降雨，因此決策於 8 月 22 日 10 時開啟防淤隧道，實際運轉亦如建議，於當日 10 時開始放水，並至 15 時提升至 200cms，隨後至 8 月 29 日 14 時關閉，事件結束期間均維持防淤隧道開啟，最大放水流量為 550 cms，水庫水位則調控介於標高 179.62～180.66 公尺之間。",
        first_line_indent_cm=0.85,
    )
    _add_styled_paragraph(
        doc,
        "因積極開啟防淤隧道放水，因此大幅降低溢洪道溢流量，僅佔總放流河道水量之 11.7%；另 81.8%放流均係由防淤隧道放出。圖 3-9 所示為逐時之水庫集水區降雨、水庫進水流量、放水流量與水庫水位歷線，亦可觀察出防淤隧道即時機動隨入流量增減而調控放水之過程。",
        first_line_indent_cm=0.85,
    )
    _add_figure_slot(doc, "圖 3-9 0822 低壓帶與西南風事件期間南化水庫水位及操作歷線圖")

    _add_styled_paragraph(doc, "(二)洪水期間水庫運轉建議與檢討", size_pt=12, bold=True, space_before=8, space_after=4)
    _add_styled_paragraph(
        doc,
        "本計畫團隊於各簡報時刻均依據即時預測之未來水庫進水流量過程，提供運轉建議。於前述時間所預測之未來水庫運轉建議如圖 3-10 至圖 3-15 所示，各項運轉建議資料綜整於表 3-2。整體而言所建議策略均符合實際的集水區降雨與水庫進水情況。",
        first_line_indent_cm=0.85,
    )
    _add_styled_paragraph(doc, "表 3-2 各時間之南化水庫未來運轉策略建議", size_pt=11, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    t32_rows = [
        ["8月21日 08時", "8月21日 08時", "1.預估未來總降雨量：469 mm；2.預測未來洪峰：225 cms (8/23 06時)；3.建議策略：預期8/22 08時水庫水位將超過標高180公尺並引發自由溢流；建議滾動檢討，目前預報操作時機為8/23。"],
        ["8月22日 06時", "8月22日 06時", "1.預估未來總降雨量：331 mm；2.預測未來洪峰：542 cms (8/24 23時)；3.建議策略：水庫水位已超過標高180公尺並引發自由溢流；本日已具有開啟防淤隧道條件，另波顯著入流與排砂時機為8/24。"],
        ["8月22日 16時", "8月22日 15時", "1.預估未來總降雨量：472 mm；2.預測未來洪峰：598 cms (8/25 12時)；3.建議策略：維持目前放水流量200 cms直至水庫水位調節至標高180公尺，後續視入流量滾動檢討。"],
        ["8月23日 07時", "8月23日 06時", "1.預估未來總降雨量：409 mm；2.預測未來洪峰：318 cms (8/25 08時)；3.建議策略：8/23-24間可維持水位於標高180公尺間，預計8/24晚間至8/25凌晨間需要再加大放水，最大需至300 cms。"],
        ["8月25日 08時", "8月25日 07時", "1.預估未來總降雨量：53 mm；2.預測未來洪峰：676 cms (8/24 07時)；3.建議策略：今日至下午降雨仍會持續，可維持500 cms直至水位降至低於180El.m；8/26晚間至8/27是降雨空檔。"],
        ["8月26日 07時", "8月26日 06時", "1.預估未來總降雨量：134 mm；2.預測未來洪峰：676 cms (8/24 07時)；3.建議策略：本日流量介於50~100cms間，若於本日12時關閉防淤隧道閘門，估計21時將重新自由溢流。"],
    ]
    _add_table(doc, ["簡報提供時間", "決策分析時間", "預測依據與成果"], t32_rows, [2.8, 2.8, 10.4])

    for cap in [
        "圖 3-10 8 月 21 日 8 時之水庫未來運轉策略建議",
        "圖 3-11 8 月 22 日 6 時之水庫未來運轉策略建議",
        "圖 3-12 8 月 22 日 16 時之水庫未來運轉策略建議",
        "圖 3-13 8 月 23 日 6 時之水庫未來運轉策略建議",
        "圖 3-14 8 月 25 日 7 時之水庫未來運轉策略建議",
        "圖 3-15 8 月 26 日 07 時之水庫未來運轉策略建議",
    ]:
        _add_figure_slot(doc, cap)

    _add_styled_paragraph(doc, "三、水庫入砂濃度與排砂條件檢核", size_pt=13, bold=True, space_before=8, space_after=4)
    _add_styled_paragraph(
        doc,
        "參考計畫共同投標之陽明交通大學團隊之觀測成果，關山九號橋站於 8 月 21 日 1 時初始觀測濃度即超過 1 萬 ppm，且維持至 8 月 21 日 16 時前均超過 1 萬 ppm。最高濃度達 13,861 ppm。",
        first_line_indent_cm=0.85,
    )
    _add_styled_paragraph(
        doc,
        "圖 3-16 所示為本計畫與前期參考降雨、蓄水、泥砂濃度等條件下所綜合建議之排砂操作決策流程，因歷年洪水事件於防淤隧道入口前的 H13 浮台觀測濃度若能超過 4,000 ppm，顯示洪水尺度足夠因此後續濃度會逐漸攀升，以此推論關山九號橋處濃度應超過 8,000 ppm，再由泥砂濃度與河道流量，以及河道流量與水位間的率定關係，擬定可以開啟排砂的門檻為關山九號橋河道水位超過標高 189.8 公尺。綜觀本事件期間的關山九號橋相關資料，於 8/21 日 1 時起關山九號橋濃度(11448 ppm)、關山橋水位則於 8/23 日 6 時(189.8)即達到門檻，南化水庫總入流量於 8/23 下午 13 時亦逐漸提昇超過每秒 300 立方公尺。研判在前述時段關山九號橋址處之濃度均應有達成圖 3-16 的條件，本計畫亦均有即時通報主辦單位。",
        first_line_indent_cm=0.85,
    )
    _add_figure_slot(doc, "圖 3-16 防淤隧道啟動放水標準作業程序", with_dummy_image=False)

    # Chapter 4
    _add_styled_paragraph(doc, "第四章 事件總結", size_pt=15, bold=True, space_before=12, space_after=6)
    _add_styled_paragraph(
        doc,
        "1. 彙整降雨預報資訊，顯示在事件初期模式預報尚具有參考性，然在事件中末期，雖然 QPESUMS+WRF 模式表現仍優異於美國 GFS 與歐洲 EC 模式，但各模式於多數時間均顯著低估降雨，推論原因為西南氣流或西南風的方位與風速的些微偏差，對於空間上降雨熱區的變化即非常顯著，亦因此造成預報困難。但預報模式對於降雨發生時間仍有所掌握。",
        first_line_indent_cm=0.4,
    )
    _add_styled_paragraph(
        doc,
        "2. 8/21 01:00~ 8/26 24:00 期間南化水庫觀測本流入流總體積為 9,768 萬立方公尺，扣除降雨發生前水庫進水流量(視為基流)後，依據前述總雨量計算之逕流係數約 1.28。本計畫使用降雨逕流模式依據觀測雨量的模擬逕流量，顯示模擬效率係數約有 0.92，觀測與模擬洪峰流量分別為 676 與 621 秒立方公尺，觀測與模擬之洪峰發生時間各為 8 月 24 日 7 時與 6 時，洪峰流量誤差約 55 秒立方公尺，誤差百分比約 8％，顯示趨勢上的模擬成效良好。",
        first_line_indent_cm=0.4,
    )
    _add_styled_paragraph(
        doc,
        "3. 水庫之蓄水量自 8 月 21 日 1 時之 8,139.21 萬立方公尺(水位為標高 179.91 公尺)，至 8 月 26 日 24 時蓄水量為 8,037.31 萬立方公尺(水位為標高 179.69 公尺)，蓄水變化量為-101.90 萬立方公尺。因 0822 低壓帶與西南風事件帶來顯著降雨，因此管理單位積極開啟防淤隧道；另水庫供應南化淨水場及支援高雄之供水量，在 8 月 21 日 1 時至 8 月 26 日 24 時間溢流、防淤隧道放水、供應南化淨水場與支援高雄供水量等水量體積各為 1,154、8,085、397 與 239 萬立方公尺，合計為 9,875 萬立方公尺。",
        first_line_indent_cm=0.4,
    )
    _add_styled_paragraph(
        doc,
        "4. 因積極開啟防淤隧道放水，因此大幅降低溢洪道溢流量，僅佔總放流河道水量之 11.7%；另 81.8%放流均係由防淤隧道放出，除了儘量排除入庫泥砂外，對於壩前取水口含砂濃度之控制亦得宜。",
        first_line_indent_cm=0.4,
    )

    doc.save(out_path)
    return out_path


def _has_picture(paragraph) -> bool:
    xml = paragraph._element.xml
    return ("<w:drawing" in xml) or ("<w:pict" in xml) or ("<v:imagedata" in xml)


def _replace_paragraph_text(paragraph, new_text: str) -> None:
    if not paragraph.runs:
        paragraph.add_run(new_text)
        return
    paragraph.runs[0].text = new_text
    for r in paragraph.runs[1:]:
        r.text = ""


# Exact text-level Jinja2 substitutions for numeric stats in Ch 1, Ch 3, Ch 4
STAT_REPLACEMENTS: list[tuple[str, str]] = [
    ("累計總降雨量為 684 毫米", "累計總降雨量為 {{ catchment_rainfall_mm }} 毫米"),
    ("平均總降雨量為 684 毫米", "平均總降雨量為 {{ catchment_rainfall_mm }} 毫米"),
    ("8,139.21 萬立方公尺", "{{ initial_storage_mcm }} 萬立方公尺"),
    ("179.91 公尺", "{{ initial_water_level_m }} 公尺"),
    ("8,037.31 萬立方公尺", "{{ final_storage_mcm }} 萬立方公尺"),
    ("179.69 公尺", "{{ final_water_level_m }} 公尺"),
    ("-101.90 萬立方公尺", "{{ storage_change_mcm }} 萬立方公尺"),
    ("1,154、8,085、397 與 239 萬立方公尺", "{{ spillway_volume_mcm }}、{{ silt_flushing_volume_mcm }}、{{ tap_water_volume_mcm }} 與 {{ maopu_volume_mcm }} 萬立方公尺"),
    ("合計為 9,875 萬立方公尺", "合計為 {{ total_outflow_volume_mcm }} 萬立方公尺"),
    ("入流總體積為 9,768 萬立方公尺", "入流總體積為 {{ inflow_volume_mcm }} 萬立方公尺"),
    ("模擬效率係數約有 0.92", "模擬效率係數約有 {{ nse }}"),
    ("分別為 676 與 621 秒立方公尺", "分別為 {{ obs_peak_cms }} 與 {{ sim_peak_cms }} 秒立方公尺"),
    ("各為 8 月 24 日 7 時與 6 時", "各為 {{ obs_peak_time }}與 {{ sim_peak_hour_only }}"),
    ("各為 8月 24 日 7 時與 6 時", "各為 {{ obs_peak_time }}與 {{ sim_peak_hour_only }}"),
    ("誤差約 55 秒立方公尺", "誤差約 {{ peak_error_cms }} 秒立方公尺"),
    ("誤差百分比約 8％", "誤差百分比約 {{ peak_error_pct }}％"),
    ("最大放水流量為 550 cms", "最大放水流量為 {{ max_silt_flushing_cms }} cms"),
    ("標高 179.62～180.66 公尺", "標高 {{ min_water_level_m }}～{{ max_water_level_m }} 公尺"),
    ("11.7%", "{{ spillway_share_pct }}%"),
    ("81.8%", "{{ silt_flushing_share_pct }}%"),
    ("最高濃度達 13,861 ppm", "最高濃度達 {{ guanshan_peak_ppm_fmt }} ppm"),
    ("關山九號橋濃度(11448 ppm)", "關山九號橋濃度({{ guanshan_initial_ppm }} ppm)"),
]


def build_report_template(
    base_path: Path = BASE_REPORT_PATH,
    out_path: Path = REPORT_TEMPLATE_PATH,
) -> Path:
    """Convert base_report.docx into Jinja2 template report_template.docx."""
    if not base_path.exists():
        build_base_report_docx(base_path)

    doc = Document(base_path)
    paras = doc.paragraphs

    # 1. Replace picture paragraphs above 圖 1-2, 圖 2-1, 圖 2-2, 圖 3-1..圖 3-15
    fig_re = re.compile(r"^圖\s*(\d+)-(\d+)\b")
    replaced_figs: list[str] = []
    for idx, p in enumerate(paras):
        m = fig_re.match(p.text.strip())
        if not m:
            continue
        key = (int(m.group(1)), int(m.group(2)))
        if key not in TEMPLATE_FIGURES:
            continue
        tag = TEMPLATE_FIGURES[key]
        # Walk backwards up to 3 paragraphs to find the picture paragraph
        for back in range(1, min(4, idx + 1)):
            prev_p = paras[idx - back]
            if _has_picture(prev_p):
                _replace_paragraph_text(prev_p, f"{{{{ {tag} }}}}")
                prev_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                replaced_figs.append(tag)
                break

    # 2. Replace key numeric stats in paragraphs
    replaced_stats = 0
    for p in paras:
        txt = p.text
        new_txt = txt
        for old, new in STAT_REPLACEMENTS:
            if old in new_txt:
                new_txt = new_txt.replace(old, new)
        if new_txt != txt:
            _replace_paragraph_text(p, new_txt)
            replaced_stats += 1

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    print(f"Template saved: {out_path} (figures={len(replaced_figs)}, stat_paras={replaced_stats})")
    return out_path


if __name__ == "__main__":
    build_base_report_docx()
    build_report_template()
