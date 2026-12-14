# -*- coding: utf-8 -*-
"""Zero-popup automated visual QA renderer for .hwpx files.

Reads Contents/header.xml + Contents/section0.xml + BinData/* from any .hwpx,
renders an exact 1:1 A4 CSS Paged Media mirror via headless Edge -> PDF -> PNG
(150 DPI), and outputs page_01.png, page_02.png, ... with zero COM popups.
"""
import base64
import html
import os
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

import fitz
from playwright.sync_api import sync_playwright

NS = {
    "hh": "http://www.hancom.co.kr/hwpml/2011/head",
    "hp": "http://www.hancom.co.kr/hwpml/2011/paragraph",
    "hc": "http://www.hancom.co.kr/hwpml/2011/core",
}


def _css_border(el):
    if el is None:
        return "none"
    tp = el.attrib.get("type", "NONE").upper()
    if tp == "NONE":
        return "none"
    w = el.attrib.get("width", "0.12 mm").replace(" ", "")
    col = el.attrib.get("color", "#000000")
    style = "double" if "DOUBLE" in tp else "solid"
    if style == "double":
        return f"2.2px double {col}"
    return f"{w} {style} {col}"


def hwpx_to_html(hwpx_path: str) -> str:
    with zipfile.ZipFile(hwpx_path) as z:
        hdr = ET.fromstring(z.read("Contents/header.xml"))
        sec = ET.fromstring(z.read("Contents/section0.xml"))
        bins = {}
        for name in z.namelist():
            if name.startswith("BinData/"):
                stem = Path(name).stem
                bins[stem] = base64.b64encode(z.read(name)).decode("ascii")

    # Fonts
    fonts = {}
    for f in hdr.findall(".//hh:fontface[@lang='HANGUL']/hh:font", NS):
        fonts[f.attrib["id"]] = f.attrib["face"]

    # CharProps
    cprops = {}
    for cp in hdr.findall(".//hh:charPr", NS):
        cid = cp.attrib["id"]
        pt = int(cp.attrib.get("height", "1000")) / 100.0
        col = cp.attrib.get("textColor", "#000000")
        fr = cp.find("hh:fontRef", NS)
        h_face = fonts.get(fr.attrib.get("hangul", "0"), "휴먼명조") if fr is not None else "휴먼명조"
        l_face = fonts.get(fr.attrib.get("latin", "0"), h_face) if fr is not None else h_face
        sp_el = cp.find("hh:spacing", NS)
        sp = int(sp_el.attrib.get("hangul", "0")) if sp_el is not None else 0
        bold = cp.find("hh:bold", NS) is not None
        cprops[cid] = {
            "pt": pt,
            "col": col,
            "font": f"'{h_face}', '{l_face}', 'Malgun Gothic', serif",
            "sp": sp,
            "bold": bold,
        }

    # BorderFills
    bfills = {}
    for bf in hdr.findall(".//hh:borderFill", NS):
        bid = bf.attrib["id"]
        wb = bf.find(".//hc:winBrush", NS)
        bg = wb.attrib.get("faceColor", "transparent") if wb is not None else "transparent"
        if bg == "none":
            bg = "transparent"
        bfills[bid] = (
            f"border-left:{_css_border(bf.find('hh:leftBorder', NS))};"
            f"border-right:{_css_border(bf.find('hh:rightBorder', NS))};"
            f"border-top:{_css_border(bf.find('hh:topBorder', NS))};"
            f"border-bottom:{_css_border(bf.find('hh:bottomBorder', NS))};"
            f"background:{bg};"
        )

    # ParaProps
    pprops = {}
    for pr in hdr.findall(".//hh:paraPr", NS):
        pid = pr.attrib["id"]
        al_el = pr.find("hh:align", NS)
        al = al_el.attrib.get("horizontal", "LEFT").upper() if al_el is not None else "LEFT"
        css_al = {"LEFT": "left", "CENTER": "center", "RIGHT": "right", "JUSTIFY": "justify"}.get(al, "left")
        bs = pr.find("hh:breakSetting", NS)
        kwn = (bs is not None and bs.attrib.get("keepWithNext") == "1")
        bnl = bs.attrib.get("breakNonLatinWord", "KEEP_WORD").upper() if bs is not None else "KEEP_WORD"
        wb_css = "keep-all" if bnl == "KEEP_WORD" else "normal"
        case = pr.find(".//hp:case", NS)
        mg = case.find("hh:margin", NS) if case is not None else pr.find(".//hh:margin", NS)
        ls_el = case.find("hh:lineSpacing", NS) if case is not None else pr.find(".//hh:lineSpacing", NS)
        ls = int(ls_el.attrib.get("value", "160")) if ls_el is not None else 160
        ind = int(mg.find("hc:intent", NS).attrib.get("value", "0")) if (mg is not None and mg.find("hc:intent", NS) is not None) else 0
        lft = int(mg.find("hc:left", NS).attrib.get("value", "0")) if (mg is not None and mg.find("hc:left", NS) is not None) else 0
        # HWPUNIT: 100 = 1pt
        pprops[pid] = {
            "align": css_al,
            "ls": ls,
            "left_pt": lft / 100.0,
            "ind_pt": ind / 100.0,
            "kwn": kwn,
            "wb": wb_css,
        }

    # Page margins
    pm = sec.find(".//hp:pagePr/hp:margin", NS)
    m_l = int(pm.attrib.get("left", "5669")) / 283.465 if pm is not None else 20.0
    m_r = int(pm.attrib.get("right", "5669")) / 283.465 if pm is not None else 20.0
    m_t = int(pm.attrib.get("top", "4252")) / 283.465 if pm is not None else 15.0
    m_b = (int(pm.attrib.get("bottom", "2835")) + int(pm.attrib.get("footer", "2835"))) / 283.465 if pm is not None else 20.0

    def render_p(p_el, in_cell=False):
        pid = p_el.attrib.get("paraPrIDRef", "0")
        pp = pprops.get(pid, {"align": "left", "ls": 160, "left_pt": 0, "ind_pt": 0, "kwn": False})
        pb = p_el.attrib.get("pageBreak") == "1"

        # Check if this paragraph wraps a table or picture
        tbl = p_el.find(".//hp:tbl", NS)
        if tbl is not None:
            return render_tbl(tbl, pb)
        pic = p_el.find(".//hp:pic", NS)
        if pic is not None:
            img_el = pic.find(".//hc:img", NS)
            bid = img_el.attrib.get("binaryItemIDRef", "") if img_el is not None else ""
            b64 = bins.get(bid, "")
            if b64:
                return f'<div style="text-align:center;margin:4pt 0;{"page-break-before:always;" if pb else ""}"><img src="data:image/png;base64,{b64}" style="width:100%;height:auto;display:block;"/></div>'
            return ""

        spans = []
        max_pt = 10.0
        has_text = False
        for run in p_el.findall("hp:run", NS):
            cid = run.attrib.get("charPrIDRef", "0")
            cp = cprops.get(cid, {"pt": 10.0, "col": "#000", "font": "serif", "sp": 0, "bold": False})
            txt = "".join(t.text or "" for t in run.findall("hp:t", NS))
            if txt:
                has_text = True
            if cp["pt"] > max_pt or not has_text:
                max_pt = cp["pt"]
            if txt:
                ls_em = cp["sp"] * 0.008
                fw = "700" if cp["bold"] else "400"
                esc = html.escape(txt).replace("  ", "&nbsp;&nbsp;")
                spans.append(
                    f'<span style="font-family:{cp["font"]};font-size:{cp["pt"]}pt;color:{cp["col"]};'
                    f'font-weight:{fw};letter-spacing:{ls_em:.3f}em;">{esc}</span>'
                )

        # Hanging indent CSS
        pad_l = pp["left_pt"] + (abs(pp["ind_pt"]) if pp["ind_pt"] < 0 else 0)
        t_ind = pp["ind_pt"]
        kwn_css = "break-after:avoid;page-break-after:avoid;" if pp["kwn"] else ""
        pb_css = "break-before:page;page-break-before:always;" if pb else ""
        lh = pp["ls"] / 100.0
        if not has_text:
            # Empty gap paragraph
            h_pt = max(1.0, max_pt * lh * 0.85)
            return f'<div style="height:{h_pt:.1f}pt;{kwn_css}{pb_css}"></div>'
        return (
            f'<p style="margin:0;padding-left:{pad_l:.1f}pt;text-indent:{t_ind:.1f}pt;'
            f'text-align:{pp["align"]};line-height:{lh:.2f};word-break:{pp.get("wb", "normal")};{kwn_css}{pb_css}">'
            f'{"".join(spans)}</p>'
        )

    def render_tbl(tbl, pb=False):
        pb_mode = tbl.attrib.get("pageBreak", "CELL").upper()
        avoid_split = "break-inside:avoid;page-break-inside:avoid;" if pb_mode == "NONE" else ""
        pb_css = "break-before:page;page-break-before:always;" if pb else ""
        rows_html = []
        for tr in tbl.findall("hp:tr", NS):
            tds = []
            for tc in tr.findall("hp:tc", NS):
                bfid = tc.attrib.get("borderFillIDRef", "1")
                cs = tc.find("hp:cellSpan", NS)
                colspan = int(cs.attrib.get("colSpan", "1")) if cs is not None else 1
                rowspan = int(cs.attrib.get("rowSpan", "1")) if cs is not None else 1
                sz = tc.find("hp:cellSz", NS)
                w_mm = int(sz.attrib.get("width", "10000")) / 283.465 if sz is not None else 30.0
                cm = tc.find("hp:cellMargin", NS)
                pt_t = int(cm.attrib.get("top", "200")) / 100.0 if cm is not None else 2.0
                pt_b = int(cm.attrib.get("bottom", "200")) / 100.0 if cm is not None else 2.0
                pt_l = int(cm.attrib.get("left", "300")) / 100.0 if cm is not None else 3.0
                pt_r = int(cm.attrib.get("right", "300")) / 100.0 if cm is not None else 3.0
                inner = "".join(render_p(p, in_cell=True) for p in tc.findall(".//hp:subList/hp:p", NS))
                tds.append(
                    f'<td colspan="{colspan}" rowspan="{rowspan}" '
                    f'style="width:{w_mm:.2f}mm;{bfills.get(bfid, "")}'
                    f'padding:{pt_t:.1f}pt {pt_r:.1f}pt {pt_b:.1f}pt {pt_l:.1f}pt;vertical-align:middle;">'
                    f'{inner}</td>'
                )
            rows_html.append(f"<tr>{''.join(tds)}</tr>")
        return (
            f'<table style="width:100%;border-collapse:collapse;table-layout:fixed;margin:2pt 0;{avoid_split}{pb_css}">'
            f'{"".join(rows_html)}</table>'
        )

    body_parts = [render_p(p) for p in sec.findall("./hp:p", NS)]
    return f"""<!doctype html>
<html lang="ko"><head><meta charset="utf-8"><style>
@page {{
  size: A4;
  margin: {m_t:.1f}mm {m_r:.1f}mm {m_b:.1f}mm {m_l:.1f}mm;
  @bottom-center {{ content: "- " counter(page) " -"; font-family: '휴먼명조', serif; font-size: 10pt; }}
}}
* {{ box-sizing: border-box; }}
body {{ margin: 0; padding: 0; background: #fff; color: #000; word-break: keep-all; }}
</style></head><body>{"".join(body_parts)}</body></html>"""


def render_hwpx_visual_qa(hwpx_path: str, out_dir: str, dpi: int = 130):
    os.makedirs(out_dir, exist_ok=True)
    html_str = hwpx_to_html(hwpx_path)
    html_p = os.path.join(out_dir, "_preview.html")
    pdf_p = os.path.join(out_dir, "_preview.pdf")
    Path(html_p).write_text(html_str, encoding="utf-8")

    with sync_playwright() as p:
        browser = p.chromium.launch(channel="msedge", headless=True)
        page = browser.new_page()
        page.goto("file:///" + os.path.abspath(html_p).replace("\\", "/"), wait_until="load")
        page.pdf(path=pdf_p, format="A4", print_background=True, prefer_css_page_size=True)
        browser.close()

    doc = fitz.open(pdf_p)
    pngs = []
    for idx, pg in enumerate(doc, 1):
        pix = pg.get_pixmap(dpi=dpi)
        png_p = os.path.join(out_dir, f"page_{idx:02d}.png")
        pix.save(png_p)
        pngs.append(png_p)
    doc.close()
    print(f"OK visual-qa: {len(pngs)} pages rendered -> {out_dir}")
    for pp in pngs:
        print("  PAGE:", pp)
    return pngs


if __name__ == "__main__":
    if len(sys.argv) < 3:
        sys.exit("Usage: python hwpx_visual_qa.py <input.hwpx> <out_dir>")
    render_hwpx_visual_qa(sys.argv[1], sys.argv[2])
