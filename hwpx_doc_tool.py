#!/usr/bin/env python3
"""
웹(Claude / Gemini) · Windows · macOS · Linux 공용 순수 Python 표준 라이브러리 HWPX(KS X 6101) 생성·검증 CLI.
외부 패키지(pywin32, PIL, lxml) 및 한컴오피스 COM 없이 100% 표준 라이브러리(zipfile, xml, struct, re)만으로
[기관명] 5종 원형 서식(plan / result / meeting / official / press)의 .hwpx 파일을 직접 생성한다.

사용법:
  python hwpx_doc_tool.py from-md <초안.md> <결과.hwpx> --style <plan|result|meeting|official|press>
  python hwpx_doc_tool.py check <문서.hwpx> [--draft]
"""
import argparse
import io
import re
import struct
import sys
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime
from pathlib import Path

NS_DECL = (
    'xmlns:ha="http://www.hancom.co.kr/hwpml/2011/app" '
    'xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" '
    'xmlns:hp10="http://www.hancom.co.kr/hwpml/2016/paragraph" '
    'xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section" '
    'xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core" '
    'xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head" '
    'xmlns:hhs="http://www.hancom.co.kr/hwpml/2011/history" '
    'xmlns:hm="http://www.hancom.co.kr/hwpml/2011/master-page" '
    'xmlns:hpf="http://www.hancom.co.kr/schema/2011/hpf" '
    'xmlns:dc="http://purl.org/dc/elements/1.1/" '
    'xmlns:opf="http://www.idpf.org/2007/opf/" '
    'xmlns:hwpunitchar="http://www.hancom.co.kr/hwpml/2016/HwpUnitChar" '
    'xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0"'
)

BODY_W = 48190  # 170.0mm (A4 59528 - 좌우 여백 5669*2 정확 일치)

# 폰트 테이블 (전 언어 슬롯 통일 ID)
# 0: 함초롬바탕(TTF), 1: 휴먼명조(TTF), 2: HY울릉도M(TTF), 3: HY헤드라인M(TTF),
# 4: 한양중고딕(HFT), 5: 맑은 고딕(TTF), 6: HCI Poppy(HFT), 7: 한양신명조(HFT)
FONTS = [
    ("0", "함초롬바탕", "TTF"),
    ("1", "휴먼명조", "TTF"),
    ("2", "HY울릉도M", "TTF"),
    ("3", "HY헤드라인M", "TTF"),
    ("4", "한양중고딕", "HFT"),
    ("5", "맑은 고딕", "TTF"),
    ("6", "HCI Poppy", "HFT"),
    ("7", "한양신명조", "HFT"),
]


def _xesc(s: str) -> str:
    return (
        s.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _strip_md(s: str) -> str:
    s = re.sub(r"\*\*(.+?)\*\*", r"\1", s)
    s = re.sub(r"`([^`]+)`", r"\1", s)
    return s.strip()


def _png_size(data: bytes):
    """순수 표준 라이브러리로 PNG 픽셀 크기(w, h) 추출."""
    if len(data) >= 24 and data[:8] == b"\x89PNG\r\n\x1a\n":
        return struct.unpack(">II", data[16:24])
    return 1200, 600


def _build_fontfaces_xml() -> str:
    langs = ("HANGUL", "LATIN", "HANJA", "JAPANESE", "OTHER", "SYMBOL", "USER")
    parts = [f'<hh:fontfaces itemCnt="{len(langs)}">']
    for lang in langs:
        parts.append(f'<hh:fontface lang="{lang}" fontCnt="{len(FONTS)}">')
        for fid, fname, ftype in FONTS:
            parts.append(
                f'<hh:font id="{fid}" face="{fname}" type="{ftype}" isEmbedded="0">'
                '<hh:typeInfo familyType="FCAT_MYUNGJO" weight="6" proportion="4" contrast="0" '
                'strokeVariation="1" armStyle="1" letterform="1" midline="1" xHeight="1"/>'
                "</hh:font>"
            )
        parts.append("</hh:fontface>")
    parts.append("</hh:fontfaces>")
    return "".join(parts)


_NUM_CELL = re.compile(r"^[△▲▼+\-−]?\s*[\d][\d,]*(?:\.\d+)?\s*(?:%p|%|건|명|개소|개|원|천 원|백만 원|억 원|배|회|일|점)?\s*[↑↓]?$")
_TILDE = re.compile(r"(?<=[\d.)’'\]])(\s*)[~～](?=\s*[\d’'\[(])")


def _fix_tilde_lines(lines):
    """날짜·수치 사이 물결(~, ～)을 공문 표기 '∼'(U+223C)로. ``` 코드 블록 안은 건드리지 않음."""
    out, fence = [], False
    for ln in lines:
        if ln.strip().startswith("```"):
            fence = not fence
        out.append(ln if fence else _TILDE.sub(lambda m: m.group(1) + "∼", ln))
    return out


def _bf_xml(bf_id: int, left=("NONE", "0.1 mm", "#000000"), right=("NONE", "0.1 mm", "#000000"),
            top=("NONE", "0.1 mm", "#000000"), bottom=("NONE", "0.1 mm", "#000000"), fill: str = None) -> str:
    fill_xml = ""
    if fill:
        fill_xml = f'<hc:fillBrush><hc:winBrush faceColor="{fill}" hatchColor="#999999" alpha="0"/></hc:fillBrush>'
    return (
        f'<hh:borderFill id="{bf_id}" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0">'
        '<hh:slash type="NONE" Crooked="0" isCounter="0"/>'
        '<hh:backSlash type="NONE" Crooked="0" isCounter="0"/>'
        f'<hh:leftBorder type="{left[0]}" width="{left[1]}" color="{left[2]}"/>'
        f'<hh:rightBorder type="{right[0]}" width="{right[1]}" color="{right[2]}"/>'
        f'<hh:topBorder type="{top[0]}" width="{top[1]}" color="{top[2]}"/>'
        f'<hh:bottomBorder type="{bottom[0]}" width="{bottom[1]}" color="{bottom[2]}"/>'
        '<hh:diagonal type="SOLID" width="0.1 mm" color="#000000"/>'
        f"{fill_xml}</hh:borderFill>"
    )


def _build_borderfills_xml():
    """공단 표·제목박스·요약박스·시행공문·보도자료 전용 BorderFill 일괄 생성."""
    N = ("NONE", "0.1 mm", "#000000")
    S1 = ("SOLID", "0.12 mm", "#000000")
    S4 = ("SOLID", "0.4 mm", "#000000")
    S7N = ("SOLID", "0.7 mm", "#1F3A5F")
    DB = ("DOUBLE_SLIM", "0.7 mm", "#000000")
    G = "#F2F2F2"
    HI = "#F8FAFC"

    specs = [
        ("none", N, N, N, N, None),               # 1
        ("plain", N, N, N, N, "none"),            # 2
        ("tbl_frame", N, N, N, N, None),          # 3
        # 공단 원형 3행 제목박스 (상단 이중 장식선 - 흰 배경 제목 - 하단 이중 장식선)
        ("title_top", N, N, ("SOLID", "0.7 mm", "#1F3A5F"), ("SOLID", "0.12 mm", "#94A3B8"), "#F4F7FA"),
        ("title_mid", N, N, N, N, "#FFFFFF"),
        ("title_bot", N, N, ("SOLID", "0.12 mm", "#94A3B8"), ("SOLID", "0.7 mm", "#1F3A5F"), "#F4F7FA"),
        # 1단 헤더 (상 0.4mm, 하 이중선 0.7mm, #F2F2F2)
        ("h_l", N, S1, S4, DB, G),
        ("h_m", S1, S1, S4, DB, G),
        ("h_r", S1, N, S4, DB, G),
        # 2단 헤더 윗줄 (상 0.4mm, 하 0.12mm, #F2F2F2)
        ("ht_l", N, S1, S4, S1, G),
        ("ht_m", S1, S1, S4, S1, G),
        ("ht_r", S1, N, S4, S1, G),
        # 2단 헤더 아랫줄 (상 0.12mm, 하 이중선 0.7mm, #F2F2F2)
        ("hb_l", N, S1, S1, DB, G),
        ("hb_m", S1, S1, S1, DB, G),
        ("hb_r", S1, N, S1, DB, G),
        # 데이터 첫 행 (상 이중선 0.7mm, 하 0.12mm)
        ("r1_l", N, S1, DB, S1, None),
        ("r1_m", S1, S1, DB, S1, None),
        ("r1_r", S1, N, DB, S1, None),
        ("r1h_l", N, S1, DB, S1, HI),
        ("r1h_m", S1, S1, DB, S1, HI),
        ("r1h_r", S1, N, DB, S1, HI),
        # 데이터 중간 행 (상 0.12mm, 하 0.12mm)
        ("d_l", N, S1, S1, S1, None),
        ("d_m", S1, S1, S1, S1, None),
        ("d_r", S1, N, S1, S1, None),
        ("dh_l", N, S1, S1, S1, HI),
        ("dh_m", S1, S1, S1, S1, HI),
        ("dh_r", S1, N, S1, S1, HI),
        # 데이터 마지막 행 (상 0.12mm, 하 0.4mm)
        ("l_l", N, S1, S1, S4, None),
        ("l_m", S1, S1, S1, S4, None),
        ("l_r", S1, N, S1, S4, None),
        ("lh_l", N, S1, S1, S4, HI),
        ("lh_m", S1, S1, S1, S4, HI),
        ("lh_r", S1, N, S1, S4, HI),
        # 데이터 단일 행 (상 이중선 0.7mm, 하 0.4mm)
        ("o_l", N, S1, DB, S4, None),
        ("o_m", S1, S1, DB, S4, None),
        ("o_r", S1, N, DB, S4, None),
        # ◈ 요약 박스
        ("box", ("SOLID", "0.25 mm", "#64748B"), ("SOLID", "0.25 mm", "#64748B"),
         ("SOLID", "0.25 mm", "#64748B"), ("SOLID", "0.25 mm", "#64748B"), "#F8FAFC"),
        # 붙임 헤더
        ("att_l", ("SOLID", "0.4 mm", "#1F3A5F"), ("SOLID", "0.12 mm", "#1F3A5F"),
         ("SOLID", "0.4 mm", "#1F3A5F"), ("SOLID", "0.4 mm", "#1F3A5F"), "#EDF2F7"),
        ("att_r", ("SOLID", "0.12 mm", "#1F3A5F"), ("SOLID", "0.4 mm", "#1F3A5F"),
         ("SOLID", "0.4 mm", "#1F3A5F"), ("SOLID", "0.4 mm", "#1F3A5F"), "#FFFFFF"),
        # 시행공문 전용
        ("off_div", N, N, N, S7N, None),
        ("off_appr", N, N, ("SOLID", "0.12 mm", "#94A3B8"), ("SOLID", "0.12 mm", "#94A3B8"), None),
        ("off_foot", N, N, ("SOLID", "0.4 mm", "#475569"), N, "#F8F9FA"),
        # 보도자료 전용
        ("pr_badge", ("SOLID", "0.4 mm", "#0072B5"), ("SOLID", "0.12 mm", "#0072B5"),
         ("SOLID", "0.4 mm", "#0072B5"), ("SOLID", "0.4 mm", "#0072B5"), "#0072B5"),
        ("pr_lbl", ("SOLID", "0.12 mm", "#CBD5E1"), ("SOLID", "0.12 mm", "#CBD5E1"),
         ("SOLID", "0.12 mm", "#CBD5E1"), ("SOLID", "0.12 mm", "#CBD5E1"), "#EFF5FA"),
        ("pr_val", ("SOLID", "0.12 mm", "#CBD5E1"), ("SOLID", "0.12 mm", "#CBD5E1"),
         ("SOLID", "0.12 mm", "#CBD5E1"), ("SOLID", "0.12 mm", "#CBD5E1"), "#FFFFFF"),
        ("pr_hl", N, N, ("SOLID", "0.5 mm", "#1F3A5F"), ("SOLID", "0.5 mm", "#1F3A5F"), "#F8FAFC"),
        # 한글 네이티브 시각 개체 (HwpAssistant 스타일: 여백·연한 톤·흰 본문·깔끔한 대비)
        ("vo_hdr", ("SOLID", "0.25 mm", "#1F4E79"), ("SOLID", "0.25 mm", "#1F4E79"),
         ("SOLID", "0.25 mm", "#1F4E79"), ("SOLID", "0.25 mm", "#1F4E79"), "#1F4E79"),
        ("vo_hdr_soft", ("SOLID", "0.25 mm", "#94A3B8"), ("SOLID", "0.25 mm", "#94A3B8"),
         ("SOLID", "0.25 mm", "#94A3B8"), ("SOLID", "0.25 mm", "#94A3B8"), "#EDF2F8"),
        ("vo_hdr_g", ("SOLID", "0.25 mm", "#94A3B8"), ("SOLID", "0.25 mm", "#94A3B8"),
         ("SOLID", "0.25 mm", "#94A3B8"), ("SOLID", "0.25 mm", "#94A3B8"), "#EAECEF"),
        ("vo_body", ("SOLID", "0.2 mm", "#94A3B8"), ("SOLID", "0.2 mm", "#94A3B8"),
         N, ("SOLID", "0.2 mm", "#94A3B8"), "#FFFFFF"),
        ("vo_body_hi", ("SOLID", "0.25 mm", "#1F4E79"), ("SOLID", "0.25 mm", "#1F4E79"),
         N, ("SOLID", "0.25 mm", "#1F4E79"), "#F5F8FC"),
        ("vo_gan_cell", ("SOLID", "0.12 mm", "#CBD5E1"), ("SOLID", "0.12 mm", "#CBD5E1"),
         ("SOLID", "0.12 mm", "#CBD5E1"), ("SOLID", "0.12 mm", "#CBD5E1"), "#FFFFFF"),
    ]
    bf_ids = {}
    out = [f'<hh:borderFills itemCnt="{len(specs)}">']
    for idx, (k, l, r, t, b, fl) in enumerate(specs, 1):
        bf_ids[k] = str(idx)
        out.append(_bf_xml(idx, l, r, t, b, fl))
    out.append("</hh:borderFills>")
    return "".join(out), bf_ids


def _charpr_xml(cid: int, height: int, h_font: str, l_font: str = None, s_font: str = None,
                bold: bool = False, spacing: int = 0, color: str = "#000000", kerning: int = 0,
                ratio: int = 100) -> str:
    lf = l_font or h_font
    sf = s_font or h_font
    b_tag = "<hh:bold/>" if bold else ""
    return (
        f'<hh:charPr id="{cid}" height="{height}" textColor="{color}" shadeColor="none" '
        f'useFontSpace="0" useKerning="{kerning}" symMark="NONE" borderFillIDRef="2">'
        f'<hh:fontRef hangul="{h_font}" latin="{lf}" hanja="{h_font}" japanese="{h_font}" '
        f'other="{h_font}" symbol="{sf}" user="{h_font}"/>'
        f'<hh:ratio hangul="{ratio}" latin="{ratio}" hanja="{ratio}" japanese="{ratio}" other="{ratio}" symbol="{ratio}" user="{ratio}"/>'
        f'<hh:spacing hangul="{spacing}" latin="{spacing}" hanja="{spacing}" japanese="{spacing}" '
        f'other="{spacing}" symbol="{spacing}" user="{spacing}"/>'
        '<hh:relSz hangul="100" latin="100" hanja="100" japanese="100" other="100" symbol="100" user="100"/>'
        '<hh:offset hangul="0" latin="0" hanja="0" japanese="0" other="0" symbol="0" user="0"/>'
        f"{b_tag}"
        '<hh:underline type="NONE" shape="SOLID" color="#000000"/>'
        '<hh:strikeout shape="NONE" color="#000000"/>'
        '<hh:outline type="NONE"/>'
        '<hh:shadow type="NONE" color="#C0C0C0" offsetX="10" offsetY="10"/>'
        "</hh:charPr>"
    )


def _build_charprops_xml(style: str):
    body_h = 1200 if style == "official" else (1300 if style == "press" else 1500)
    sub_h = body_h - 200
    note_h = 1100 if style == "official" else (1150 if style == "press" else 1300)
    specs = [
        ("default", 1000, "0", None, None, False, 0, "#000000", 0, 100),
        ("title", 2000, "3", None, None, False, 0, "#000000", 0, 100),           # HY헤드라인M 20pt
        ("h1", 1500, "2", None, None, False, 0, "#000000", 0, 100),              # HY울릉도M 15pt
        ("body", body_h, "1", "6", "7", False, -2, "#000000", 1, 100),           # 휴먼명조+HCI Poppy+한양신명조
        ("h2_b", body_h, "1", "6", "7", True, -2, "#000000", 1, 100),            # 굵은 본문
        ("sub", sub_h, "1", "6", "7", False, -2, "#000000", 1, 100),             # … 부연 2pt 축소
        ("note", note_h, "4", None, None, False, -2, "#000000", 0, 100),         # 한양중고딕 13pt (요약박스/주석)
        ("note_b", note_h, "4", None, None, True, -2, "#000000", 0, 100),        # 한양중고딕 13pt 굵게
        ("tbl_h", 1100, "5", None, None, True, 0, "#000000", 0, 100),            # 맑은 고딕 11pt 굵게
        ("tbl_b", 1100, "5", None, None, False, 0, "#000000", 0, 100),           # 맑은 고딕 11pt
        ("gap_sm", 500, "1", "6", "7", False, 0, "#000000", 0, 100),             # 5pt 작은 빈줄
        ("gap_lg", 1200, "1", "6", "7", False, 0, "#000000", 0, 100),            # 12pt 큰 빈줄
        ("off_org", 2000, "3", None, None, False, 0, "#1F3A5F", 0, 100),         # 시행공문 기관명
        ("off_sign", 1800, "1", "6", "7", True, 0, "#000000", 0, 100),           # 발신명의
        ("off_appr", 950, "5", None, None, False, 0, "#222222", 0, 100),         # 결재선
        ("off_foot", 900, "5", None, None, False, 0, "#444444", 0, 100),         # 하단 기관정보
        ("pr_badge_t", 1800, "3", None, None, False, 0, "#FFFFFF", 0, 100),      # 보도자료 배너
        ("pr_badge_s", 950, "5", None, None, False, 0, "#E0F2FE", 0, 100),       # 보도자료 기관명
        ("pr_hl_t", 1700, "3", None, None, False, 0, "#0F294A", 0, 100),         # 보도자료 헤드라인
        ("pr_meta_b", 950, "5", None, None, True, 0, "#1F3A5F", 0, 100),         # 보도자료 메타 라벨
        ("pr_meta_n", 950, "5", None, None, False, 0, "#1E293B", 0, 100),        # 보도자료 메타 값
        # 한줄 맞춤 자동 자간 압축 (1~3단어 삐져나옴 방지)
        ("body_t1", body_h, "1", "6", "7", False, -5, "#000000", 1, 98),
        ("h2_b_t1", body_h, "1", "6", "7", True, -5, "#000000", 1, 98),
        ("sub_t1", sub_h, "1", "6", "7", False, -5, "#000000", 1, 98),
        ("body_t2", body_h, "1", "6", "7", False, -8, "#000000", 1, 95),
        ("h2_b_t2", body_h, "1", "6", "7", True, -8, "#000000", 1, 95),
        ("sub_t2", sub_h, "1", "6", "7", False, -8, "#000000", 1, 95),
        # 네이티브 시각 개체용 글자 스타일
        ("vo_wh", 1100, "5", None, None, True, 0, "#FFFFFF", 0, 100),            # 딥네이비 헤더 흰색 굵게
        ("vo_dk", 1100, "5", None, None, True, 0, "#0F294A", 0, 100),            # 연한 헤더 진한 먹네이비 굵게
        ("vo_bd", 1050, "5", None, None, False, 0, "#1E293B", 0, 100),           # 카드 본문
        ("vo_ar", 1200, "5", None, None, True, 0, "#64748B", 0, 100),            # 화살표 ▶ / ▼ (은은한 슬레이트)
        ("vo_dot", 1100, "5", None, None, True, 0, "#1F4E79", 0, 100),           # 간트 ● 마커
        ("sec_anc", 100, "1", "6", "7", False, 0, "#000000", 0, 100),            # 1pt 섹션 앵커(상단 여백 15mm 정확 일치)
    ]
    cs_ids = {}
    out = [f'<hh:charProperties itemCnt="{len(specs)}">']
    for idx, (k, ht, hf, lf, sf, b, sp, col, kn, rt) in enumerate(specs):
        cs_ids[k] = str(idx)
        out.append(_charpr_xml(idx, ht, hf, lf, sf, b, sp, col, kn, rt))
    out.append("</hh:charProperties>")
    return "".join(out), cs_ids


def _parapr_xml(pid: int, align: str = "JUSTIFY", left: int = 0, indent: int = 0, ls: int = 160,
                kwn: int = 0, break_nonlatin: str = "BREAK_WORD") -> str:
    # HWPX <hp:case HwpUnitChar> uses 1pt=100 HWPUNIT (half of HWPML's 1pt=200 <hp:default> scale)
    margin_huc = (
        f'<hh:margin><hc:intent value="{indent // 2}" unit="HWPUNIT"/>'
        f'<hc:left value="{left // 2}" unit="HWPUNIT"/><hc:right value="0" unit="HWPUNIT"/>'
        '<hc:prev value="0" unit="HWPUNIT"/><hc:next value="0" unit="HWPUNIT"/></hh:margin>'
        f'<hh:lineSpacing type="PERCENT" value="{ls}" unit="HWPUNIT"/>'
    )
    margin_def = (
        f'<hh:margin><hc:intent value="{indent}" unit="HWPUNIT"/>'
        f'<hc:left value="{left}" unit="HWPUNIT"/><hc:right value="0" unit="HWPUNIT"/>'
        '<hc:prev value="0" unit="HWPUNIT"/><hc:next value="0" unit="HWPUNIT"/></hh:margin>'
        f'<hh:lineSpacing type="PERCENT" value="{ls}" unit="HWPUNIT"/>'
    )
    return (
        f'<hh:paraPr id="{pid}" tabPrIDRef="0" condense="0" fontLineHeight="0" snapToGrid="1" '
        'suppressLineNumbers="0" checked="0" textDir="LTR">'
        f'<hh:align horizontal="{align}" vertical="BASELINE"/>'
        '<hh:heading type="NONE" idRef="0" level="0"/>'
        f'<hh:breakSetting breakLatinWord="KEEP_WORD" breakNonLatinWord="{break_nonlatin}" '
        f'widowOrphan="0" keepWithNext="{kwn}" keepLines="0" pageBreakBefore="0" lineWrap="BREAK"/>'
        '<hh:autoSpacing eAsianEng="0" eAsianNum="0"/>'
        f'<hp:switch><hp:case hp:required-namespace="http://www.hancom.co.kr/hwpml/2016/HwpUnitChar">{margin_huc}</hp:case>'
        f'<hp:default>{margin_def}</hp:default></hp:switch>'
        '<hh:border borderFillIDRef="2" offsetLeft="0" offsetRight="0" offsetTop="0" offsetBottom="0" connect="0" ignoreMargin="0"/>'
        "</hh:paraPr>"
    )


def _build_paraprops_xml(style: str):
    h2_ind = -3400 if style == "official" else (-4000 if style == "press" else -5400)
    h3_l, h3_ind = (2000, -1800) if style == "official" else ((2200, -1800) if style == "press" else (3000, -2200))
    att_l, att_ind = (5600, -1800) if style == "official" else ((6100, -2000) if style == "press" else (7000, -2200))
    specs = [
        ("default", "JUSTIFY", 0, 0, 180, 0, "BREAK_WORD"),
        ("h1", "JUSTIFY", 0, -4400, 180, 1, "BREAK_WORD"),
        ("h2", "JUSTIFY", 0, h2_ind, 180, 0, "BREAK_WORD"),
        ("h2_kwn", "JUSTIFY", 0, h2_ind, 180, 1, "BREAK_WORD"),
        ("h3", "JUSTIFY", h3_l, h3_ind, 180, 0, "BREAK_WORD"),
        ("att_sub", "JUSTIFY", att_l, att_ind, 180, 0, "BREAK_WORD"),
        ("note", "LEFT", 0, -5800, 180, 0, "KEEP_WORD"),
        ("gap", "JUSTIFY", 0, 0, 100, 0, "BREAK_WORD"),
        ("center", "CENTER", 0, 0, 180, 0, "KEEP_WORD"),
        ("plain", "JUSTIFY", 0, 0, 180, 0, "BREAK_WORD"),
        ("tbl_c", "CENTER", 0, 0, 160, 0, "KEEP_WORD"),
        ("tbl_l", "LEFT", 0, 0, 160, 0, "KEEP_WORD"),
        ("tbl_r", "RIGHT", 0, 0, 160, 0, "KEEP_WORD"),
        ("cap_c", "CENTER", 0, 0, 180, 1, "KEEP_WORD"),
        ("cap_r", "RIGHT", 0, 0, 180, 1, "KEEP_WORD"),
        ("tbl_li", "LEFT", 0, -1600, 160, 0, "KEEP_WORD"),
        ("tbl_li2", "LEFT", 1600, -1600, 160, 0, "KEEP_WORD"),
        ("box_in", "JUSTIFY", 0, 0, 160, 0, "BREAK_WORD"),
        ("box_li", "JUSTIFY", 1000, -1800, 160, 0, "BREAK_WORD"),
    ]
    ps_ids = {}
    out = [f'<hh:paraProperties itemCnt="{len(specs)}">']
    for idx, (k, al, l, ind, ls, kwn, bnl) in enumerate(specs):
        ps_ids[k] = str(idx)
        out.append(_parapr_xml(idx, al, l, ind, ls, kwn, bnl))
    out.append("</hh:paraProperties>")
    return "".join(out), ps_ids


def _build_header_xml(style: str):
    ff_xml = _build_fontfaces_xml()
    bf_xml, BF = _build_borderfills_xml()
    cs_xml, CS = _build_charprops_xml(style)
    ps_xml, PS = _build_paraprops_xml(style)
    xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>'
        f'<hh:head {NS_DECL} version="1.5" secCnt="1">'
        '<hh:beginNum page="1" footnote="1" endnote="1" pic="1" tbl="1" equation="1"/>'
        "<hh:refList>"
        f"{ff_xml}{bf_xml}{cs_xml}"
        '<hh:tabProperties itemCnt="1"><hh:tabPr id="0" autoTabLeft="0" autoTabRight="0"/></hh:tabProperties>'
        '<hh:numberings itemCnt="1"><hh:numbering id="1" start="0">'
        '<hh:paraHead start="1" level="1" align="LEFT" useInstWidth="1" autoIndent="1" widthAdjust="0" textOffsetType="PERCENT" textOffset="50" numFormat="DIGIT" charPrIDRef="4294967295" checkable="0">^1.</hh:paraHead>'
        "</hh:numbering></hh:numberings>"
        f"{ps_xml}"
        '<hh:styles itemCnt="1"><hh:style id="0" type="PARA" name="바탕글" engName="Normal" paraPrIDRef="0" charPrIDRef="0" nextStyleIDRef="0" langID="1042" lockForm="0"/></hh:styles>'
        "</hh:refList>"
        '<hh:compatibleDocument targetProgram="HWP201X"><hh:layoutCompatibility/></hh:compatibleDocument>'
        '<hh:docOption><hh:linkinfo path="" pageInherit="0" footnoteInherit="0"/></hh:docOption>'
        '<hh:trackchageConfig flags="56"/>'
        "</hh:head>"
    )
    return xml, BF, CS, PS


def _parse_md_table(lines, start_idx):
    raw = []
    i = start_idx
    while i < len(lines) and lines[i].strip().startswith("|"):
        raw.append(lines[i].strip())
        i += 1
    if len(raw) < 2:
        return None, start_idx + 1

    def split_row(r):
        return [c.strip() for c in r.strip().strip("|").split("|")]

    headers = [_strip_md(c) for c in split_row(raw[0])]
    sep = split_row(raw[1])
    aligns = []
    for s in sep:
        s = s.strip()
        if s.startswith(":") and s.endswith(":"):
            aligns.append("C")
        elif s.endswith(":"):
            aligns.append("R")
        else:
            aligns.append("A")   # 콜론 없음 → 아래에서 내용 보고 정함
    while len(aligns) < len(headers):
        aligns.append("C")
    rows = []
    hi_rows = set()
    for ri, rline in enumerate(raw[2:]):
        cells = split_row(rline)
        while len(cells) < len(headers):
            cells.append("")
        cells = cells[: len(headers)]
        if any(k in _strip_md(cells[0]) for k in ("합계", "총계", "증감", "월평균", "소계")):
            hi_rows.add(ri)
        rows.append(cells)
    # 콜론 없는 열: 칸이 모두 수치(4,200 · 27.0 · 5.3%p · △12)면 오른쪽, 아니면 왼쪽
    for ci, al in enumerate(aligns):
        if al != "A":
            continue
        vals = [_strip_md(r[ci]).strip() for r in rows if ci < len(r) and _strip_md(r[ci]).strip() not in ("", "^^", "<<", "-")]
        aligns[ci] = "R" if vals and all(_NUM_CELL.match(v) for v in vals) else "L"
    return (headers, rows, aligns, hi_rows), i


def cmd_from_md(args):
    style = args.style
    header_xml, BF, CS, PS = _build_header_xml(style)

    uid = [1000]

    def next_id():
        uid[0] += 1
        return str(uid[0])

    z_ord = [0]

    def next_z():
        z_ord[0] += 1
        return str(z_ord[0])

    def parse_inline_bold(cs_norm, cs_bold, text):
        text = re.sub(r"`([^`]+)`", r"\1", text)
        parts = []
        pos = 0
        for m in re.finditer(r"\*\*(.+?)\*\*", text):
            if m.start() > pos:
                parts.append((cs_norm, text[pos : m.start()]))
            parts.append((cs_bold, m.group(1)))
            pos = m.end()
        if pos < len(text):
            parts.append((cs_norm, text[pos:]))
        return parts or [(cs_norm, text)]

    def split_ellipsis(cs_main, text):
        m_el = re.search(r"(\s*(?:…|\.{3}).*)$", text)
        if not m_el:
            return parse_inline_bold(cs_main, CS["h2_b"], text)
        head = text[: m_el.start()]
        tail = _strip_md(m_el.group(1))
        out = []
        if head:
            out.extend(parse_inline_bold(cs_main, CS["h2_b"], head))
        out.append((CS["sub"], tail))
        return out

    def mk_p(ps_id, chunks, page_break=False, first_sec=False):
        sec_pr = ""
        if first_sec:
            sec_pr = (
                '<hp:secPr id="" textDirection="HORIZONTAL" spaceColumns="1134" tabStop="8000" '
                'tabStopVal="4000" tabStopUnit="HWPUNIT" outlineShapeIDRef="1" memoShapeIDRef="0" '
                'textVerticalWidthHead="0" masterPageCnt="0">'
                '<hp:grid lineGrid="0" charGrid="0" wonggojiFormat="0"/>'
                '<hp:startNum pageStartsOn="BOTH" page="0" pic="0" tbl="0" equation="0"/>'
                '<hp:visibility hideFirstHeader="0" hideFirstFooter="0" hideFirstMasterPage="0" '
                'border="SHOW_ALL" fill="SHOW_ALL" hideFirstPageNum="0" hideFirstEmptyLine="0" showLineNumber="0"/>'
                '<hp:lineNumberShape restartType="0" countBy="0" distance="0" startNumber="0"/>'
                '<hp:pagePr landscape="WIDELY" width="59528" height="84188" gutterType="LEFT_ONLY">'
                '<hp:margin header="2835" footer="2835" gutter="0" left="5669" right="5669" top="4252" bottom="2835"/>'
                "</hp:pagePr>"
                '<hp:footNotePr><hp:autoNumFormat type="DIGIT" userChar="" prefixChar="" suffixChar=")" supscript="0"/>'
                '<hp:noteLine length="-1" type="SOLID" width="0.12 mm" color="#000000"/>'
                '<hp:noteSpacing betweenNotes="283" belowLine="567" aboveLine="850"/>'
                '<hp:numbering type="CONTINUOUS" newNum="1"/><hp:placement place="EACH_COLUMN" beneathText="0"/></hp:footNotePr>'
                '<hp:endNotePr><hp:autoNumFormat type="DIGIT" userChar="" prefixChar="" suffixChar=")" supscript="0"/>'
                '<hp:noteLine length="14692344" type="SOLID" width="0.12 mm" color="#000000"/>'
                '<hp:noteSpacing betweenNotes="0" belowLine="567" aboveLine="850"/>'
                '<hp:numbering type="CONTINUOUS" newNum="1"/><hp:placement place="END_OF_DOCUMENT" beneathText="0"/></hp:endNotePr>'
                '<hp:pageBorderFill type="BOTH" borderFillIDRef="1" textBorder="PAPER" headerInside="0" footerInside="0" fillArea="PAPER">'
                '<hp:offset left="1417" right="1417" top="1417" bottom="1417"/></hp:pageBorderFill>'
                "</hp:secPr>"
                '<hp:ctrl><hp:colPr id="" type="NEWSPAPER" layout="LEFT" colCount="1" sameSz="1" sameGap="0"/></hp:ctrl>'
                + ("" if style == "official" else '<hp:ctrl><hp:pageNum pos="BOTTOM_CENTER" formatType="DIGIT" sideChar="-"/></hp:ctrl>')
            )
        runs = []
        for idx, (cs_id, txt) in enumerate(chunks):
            prefix = sec_pr if (first_sec and idx == 0) else ""
            clean_txt = re.sub(r"`([^`]+)`", r"\1", txt) if txt else ""
            t_xml = f"<hp:t>{_xesc(clean_txt)}</hp:t>" if clean_txt else "<hp:t/>"
            runs.append(f'<hp:run charPrIDRef="{cs_id}">{prefix}{t_xml}</hp:run>')
        if not runs and first_sec:
            runs.append(f'<hp:run charPrIDRef="0">{sec_pr}<hp:t/></hp:run>')
        pb = "1" if page_break else "0"
        return f'<hp:p id="{next_id()}" paraPrIDRef="{ps_id}" styleIDRef="0" pageBreak="{pb}" columnBreak="0" merged="0">{"".join(runs)}</hp:p>'

    def mk_gap(large=False):
        return mk_p(PS["gap"], [(CS["gap_lg"] if large else CS["gap_sm"], "")])

    def mk_cell_xml(ci, ri, w, h, bf_id, paras_xml, cspan=1, rspan=1, is_hdr=False, pad=(340, 510)):
        hdr_a = "1" if is_hdr else "0"
        return (
            f'<hp:tc name="" header="{hdr_a}" hasMargin="1" protect="0" editable="0" dirty="0" borderFillIDRef="{bf_id}">'
            '<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" '
            'linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">'
            f'{"".join(paras_xml)}</hp:subList>'
            f'<hp:cellAddr colAddr="{ci}" rowAddr="{ri}"/>'
            f'<hp:cellSpan colSpan="{cspan}" rowSpan="{rspan}"/>'
            f'<hp:cellSz width="{w}" height="{h}"/>'
            f'<hp:cellMargin left="{pad[1]}" right="{pad[1]}" top="{pad[0]}" bottom="{pad[0]}"/>'
            "</hp:tc>"
        )

    def wrap_tbl_p(n_rows, n_cols, rows_xml, total_w=BODY_W, total_h=3600, repeat_hdr=False, page_break=False):
        tid = next_id()
        z = next_z()
        rh = "1" if repeat_hdr else "0"
        pb = "1" if page_break else "0"
        pb_mode = "CELL" if n_rows > 5 else "NONE"
        tbl = (
            f'<hp:tbl id="{tid}" zOrder="{z}" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" '
            f'textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="{pb_mode}" repeatHeader="{rh}" '
            f'rowCnt="{n_rows}" colCnt="{n_cols}" cellSpacing="0" borderFillIDRef="{BF["tbl_frame"]}" noAdjust="0">'
            f'<hp:sz width="{total_w}" widthRelTo="ABSOLUTE" height="{total_h}" heightRelTo="ABSOLUTE" protect="0"/>'
            '<hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" '
            'vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/>'
            '<hp:outMargin left="0" right="0" top="141" bottom="141"/>'
            '<hp:inMargin left="510" right="510" top="340" bottom="340"/>'
            f'{"".join(rows_xml)}</hp:tbl>'
        )
        return (
            f'<hp:p id="{next_id()}" paraPrIDRef="{PS["center"]}" styleIDRef="0" pageBreak="{pb}" columnBreak="0" merged="0">'
            f'<hp:run charPrIDRef="{CS["tbl_b"]}">{tbl}<hp:t/></hp:run></hp:p>'
        )

    def mk_title_header(title_txt, meta_kv):
        if style == "official":
            wl, wr = 5200, BODY_W - 5200
            rows = [
                "<hp:tr>" + mk_cell_xml(0, 0, BODY_W, 1800, BF["none"], [mk_p(PS["tbl_c"], [(CS["off_org"], "[기 관 명]")])], cspan=2, pad=(240, 100)) + "</hp:tr>",
                "<hp:tr>" + mk_cell_xml(0, 1, wl, 1300, BF["none"], [mk_p(PS["tbl_l"], [(CS["h2_b"], "수  신")])], pad=(140, 160))
                + mk_cell_xml(1, 1, wr, 1300, BF["none"], [mk_p(PS["tbl_l"], [(CS["body"], meta_kv.get("수신", "[수신자 입력]"))])], pad=(140, 160)) + "</hp:tr>",
                "<hp:tr>" + mk_cell_xml(0, 2, wl, 1200, BF["none"], [mk_p(PS["tbl_l"], [(CS["h2_b"], "(경유)")])], pad=(120, 160))
                + mk_cell_xml(1, 2, wr, 1200, BF["none"], [mk_p(PS["tbl_l"], [(CS["body"], meta_kv.get("경유", ""))])], pad=(120, 160)) + "</hp:tr>",
                "<hp:tr>" + mk_cell_xml(0, 3, wl, 1500, BF["off_div"], [mk_p(PS["tbl_l"], [(CS["h2_b"], "제  목")])], pad=(200, 160))
                + mk_cell_xml(1, 3, wr, 1500, BF["off_div"], [mk_p(PS["tbl_l"], [(CS["h2_b"], title_txt)])], pad=(200, 160)) + "</hp:tr>",
            ]
            return wrap_tbl_p(4, 2, rows, BODY_W, 5800)
        if style == "press":
            w0, w1 = 12800, 7400
            w2 = BODY_W - w0 - w1
            rows = [
                "<hp:tr>"
                + mk_cell_xml(0, 0, w0, 3600, BF["pr_badge"], [mk_p(PS["tbl_c"], [(CS["pr_badge_t"], "보 도 자 료")]), mk_p(PS["tbl_c"], [(CS["pr_badge_s"], "[기관명]")])], rspan=3, pad=(180, 120))
                + mk_cell_xml(1, 0, w1, 1200, BF["pr_lbl"], [mk_p(PS["tbl_c"], [(CS["pr_meta_b"], "보도 시점")])], pad=(150, 200))
                + mk_cell_xml(2, 0, w2, 1200, BF["pr_val"], [mk_p(PS["tbl_l"], [(CS["pr_meta_n"], meta_kv.get("보도시점", "배포 즉시 보도 가능  (배포일: [’26. 0. 0.])"))])], pad=(150, 220))
                + "</hp:tr>",
                "<hp:tr>"
                + mk_cell_xml(1, 1, w1, 1200, BF["pr_lbl"], [mk_p(PS["tbl_c"], [(CS["pr_meta_b"], "담당 · 매수")])], pad=(150, 200))
                + mk_cell_xml(2, 1, w2, 1200, BF["pr_val"], [mk_p(PS["tbl_l"], [(CS["pr_meta_n"], meta_kv.get("담당", "[기관명] [소관부서]  /  총 [0]쪽"))])], pad=(150, 220))
                + "</hp:tr>",
                "<hp:tr>"
                + mk_cell_xml(1, 2, w1, 1200, BF["pr_lbl"], [mk_p(PS["tbl_c"], [(CS["pr_meta_b"], "문 의 처")])], pad=(150, 200))
                + mk_cell_xml(2, 2, w2, 1200, BF["pr_val"], [mk_p(PS["tbl_l"], [(CS["pr_meta_n"], meta_kv.get("문의", "[부장 ○○○ / 팀장 ○○○]  ☎ 000-000-0000  /  [이메일@기관도메인]"))])], pad=(150, 220))
                + "</hp:tr>",
                "<hp:tr>"
                + mk_cell_xml(0, 3, BODY_W, 2400, BF["pr_hl"], [mk_p(PS["tbl_c"], [(CS["pr_hl_t"], title_txt)])], cspan=3, pad=(280, 280))
                + "</hp:tr>",
            ]
            return wrap_tbl_p(4, 3, rows, BODY_W, 6000)
        # 기본 보고서형 (plan / result / meeting): 공단 원형 3행 장식선 + HY헤드라인M 20pt 제목 박스
        rows = [
            "<hp:tr>" + mk_cell_xml(0, 0, BODY_W, 240, BF["title_top"], [mk_p(PS["gap"], [(CS["gap_sm"], "")])], pad=(40, 100)) + "</hp:tr>",
            "<hp:tr>" + mk_cell_xml(0, 1, BODY_W, 2400, BF["title_mid"], [mk_p(PS["tbl_c"], [(CS["title"], title_txt)])], pad=(300, 340)) + "</hp:tr>",
            "<hp:tr>" + mk_cell_xml(0, 2, BODY_W, 240, BF["title_bot"], [mk_p(PS["gap"], [(CS["gap_sm"], "")])], pad=(40, 100)) + "</hp:tr>",
        ]
        return wrap_tbl_p(3, 1, rows, BODY_W, 2880)

    def mk_table_xml(headers, rows_data, aligns, hi_rows):
        n_cols = len(headers)
        n_rows = 1 + len(rows_data)
        all_rows = [headers] + rows_data

        def _vlen(s):
            if s.strip() in ("<<", "^^"):
                return 0.0
            pts = re.split(r"<br\s*/?>", _strip_md(s), flags=re.I)
            best = 0.0
            for pt in pts:
                w = sum(1.0 if ord(ch) > 127 else 0.55 for ch in pt.strip())
                if w > best:
                    best = w
            return best

        weights = []
        for c in range(n_cols):
            hw = _vlen(headers[c])
            dws = [_vlen(r[c]) for r in rows_data if _vlen(r[c]) > 0]
            mx = max(dws, default=hw)
            avg = (sum(dws) / len(dws)) if dws else hw
            floor_w = min(max(hw + 1.8, 4.5), 13.0)
            eff = max(floor_w, min(mx * 0.72 + avg * 0.28, 42.0))
            if c == 0 and mx <= 8.5:
                eff = min(eff, max(floor_w, mx + 1.8))
            weights.append(eff + 1.5)
        sw = sum(weights)
        widths = [int(BODY_W * w / sw) for w in weights]
        widths[-1] = BODY_W - sum(widths[:-1])

        n_hdr = 2 if (n_rows >= 3 and (any(c.strip() == "<<" for c in headers) or any(c.strip() == "^^" for c in all_rows[1]))) else 1
        skip = [[False] * n_cols for _ in range(n_rows)]
        cspan = [[1] * n_cols for _ in range(n_rows)]
        rspan = [[1] * n_cols for _ in range(n_rows)]
        for ri in range(n_rows):
            for ci in range(n_cols):
                v = all_rows[ri][ci].strip()
                if v == "<<" and ci > 0:
                    skip[ri][ci] = True
                    tc = ci - 1
                    while tc > 0 and skip[ri][tc]:
                        tc -= 1
                    if not skip[ri][tc]:
                        cspan[ri][tc] += 1
                elif v == "^^" and ri > 0:
                    skip[ri][ci] = True
                    tr = ri - 1
                    while tr > 0 and skip[tr][ci]:
                        tr -= 1
                    if not skip[tr][ci]:
                        rspan[tr][ci] += 1

        rows_xml = []
        for ri, rvals in enumerate(all_rows):
            is_h = ri < n_hdr
            is_r1 = ri == n_hdr
            is_hi = (ri >= n_hdr) and ((ri - 1) in hi_rows)
            cells_xml = []
            for ci, val in enumerate(rvals):
                if skip[ri][ci]:
                    continue
                cs_n, rs_n = cspan[ri][ci], rspan[ri][ci]
                end_ri, end_ci = ri + rs_n - 1, ci + cs_n - 1
                is_last_cell = end_ri == n_rows - 1
                if is_h:
                    if ri == 0 and end_ri == n_hdr - 1:
                        pfx = "h"
                    elif ri == 0:
                        pfx = "ht"
                    elif end_ri == n_hdr - 1:
                        pfx = "hb"
                    else:
                        pfx = "dh"
                elif is_r1 and is_last_cell:
                    pfx = "o"
                elif is_r1:
                    pfx = "r1h" if is_hi else "r1"
                elif is_last_cell:
                    pfx = "lh" if is_hi else "l"
                else:
                    pfx = "dh" if is_hi else "d"
                pos = "l" if ci == 0 else ("r" if end_ci == n_cols - 1 else "m")
                bf_id = BF[f"{pfx}_{pos}"]
                cw = sum(widths[ci : end_ci + 1])

                base_ps = PS["tbl_c"] if is_h else (PS["tbl_c"] if aligns[ci] == "C" else (PS["tbl_r"] if aligns[ci] == "R" else PS["tbl_l"]))
                paras = []
                for raw_ln in re.split(r"<br\s*/?>", val, flags=re.I):
                    is_sub = bool(re.match(r"^\s{2,}(?:[-·•○※]\s)", raw_ln))
                    ln = raw_ln.strip()
                    ln_ps = base_ps
                    if not is_h and aligns[ci] == "L":
                        if is_sub:
                            ln_ps = PS["tbl_li2"]
                        elif re.match(r"^(?:[-·•○※]\s)", ln):
                            ln_ps = PS["tbl_li"]
                    chunks = [(CS["tbl_h"], _strip_md(ln))] if (is_h or is_hi) else parse_inline_bold(CS["tbl_b"], CS["tbl_h"], ln)
                    paras.append(mk_p(ln_ps, chunks))
                cells_xml.append(mk_cell_xml(ci, ri, cw, 1800 * rs_n, bf_id, paras, cspan=cs_n, rspan=rs_n, is_hdr=is_h))
            rows_xml.append("<hp:tr>" + "".join(cells_xml) + "</hp:tr>")
        return wrap_tbl_p(n_rows, n_cols, rows_xml, BODY_W, 1800 * n_rows, repeat_hdr=True)

    def mk_box_xml(lines_txt):
        paras = []
        for li, lt in enumerate(lines_txt):
            if li == 0:
                t0 = _strip_md(lt)
                pfx = "◈ " if not t0.startswith("◈") else ""
                paras.append(mk_p(PS["box_in"], [(CS["note_b"], pfx + t0)]))
            else:
                m_bul = re.match(r"^([-·•○※]\s+)(.*)$", lt)
                if m_bul:
                    bpfx, rest = m_bul.group(1), m_bul.group(2).strip()
                    m_kw = re.match(r"^(?:\*\*)?(\([^)]+\))(?:\*\*)?\s*(.*)$", rest)
                    if m_kw:
                        ch = [(CS["note"], bpfx), (CS["note_b"], m_kw.group(1) + (" " if m_kw.group(2) else ""))]
                        if m_kw.group(2):
                            ch.extend(parse_inline_bold(CS["note"], CS["note_b"], m_kw.group(2)))
                        paras.append(mk_p(PS["box_li"], ch))
                    else:
                        paras.append(mk_p(PS["box_li"], parse_inline_bold(CS["note"], CS["note_b"], lt)))
                else:
                    m_kw = re.match(r"^(?:\*\*)?(\([^)]+\))(?:\*\*)?\s*(.*)$", lt)
                    if m_kw:
                        ch = [(CS["note_b"], m_kw.group(1) + (" " if m_kw.group(2) else ""))]
                        if m_kw.group(2):
                            ch.extend(parse_inline_bold(CS["note"], CS["note_b"], m_kw.group(2)))
                        paras.append(mk_p(PS["box_in"], ch))
                    else:
                        paras.append(mk_p(PS["box_in"], parse_inline_bold(CS["note"], CS["note_b"], lt)))
        row = "<hp:tr>" + mk_cell_xml(0, 0, BODY_W, 2200, BF["box"], paras, pad=(220, 420)) + "</hp:tr>"
        return wrap_tbl_p(1, 1, [row], BODY_W, 2200)

    def mk_attach_xml(label, title):
        w0 = 8600
        row = (
            "<hp:tr>"
            + mk_cell_xml(0, 0, w0, 2200, BF["att_l"], [mk_p(PS["tbl_c"], [(CS["h1"], label)])], pad=(180, 240))
            + mk_cell_xml(1, 0, BODY_W - w0, 2200, BF["att_r"], [mk_p(PS["tbl_l"], [(CS["h1"], title)])], pad=(180, 280))
            + "</hp:tr>"
        )
        return wrap_tbl_p(1, 2, [row], BODY_W, 2200, page_break=True)

    def auto_tighten_chunks(chunks, cap):
        """일관된 타이포그래피 유지(장평 100%, 자간 -2 통일 — 줄별 제멋대로 압축 금지)."""
        return chunks

    def _split_kv(item_s):
        if ":" in item_s:
            k, v = item_s.split(":", 1)
            return _strip_md(k).strip(), _strip_md(v).strip()
        if "：" in item_s:
            k, v = item_s.split("：", 1)
            return _strip_md(k).strip(), _strip_md(v).strip()
        return _strip_md(item_s).strip(), ""

    def mk_flow_xml(raw_s):
        """[흐름] / [로드맵]: HwpAssistant 스타일 — 연한 슬레이트블루 헤더 + 흰 본문 + 깔끔한 ▶."""
        sep = ">" if ">" in raw_s else "|"
        items = [_split_kv(x) for x in raw_s.split(sep) if x.strip()]
        if not items:
            return ""
        n = len(items)
        arr_w = 1600
        card_w = (BODY_W - arr_w * (n - 1)) // n
        n_cols = 2 * n - 1
        r0, r1 = [], []
        for idx, (title_k, desc_v) in enumerate(items):
            ci = idx * 2
            cw = card_w if idx < n - 1 else (BODY_W - arr_w * (n - 1) - card_w * (n - 1))
            r0.append(mk_cell_xml(ci, 0, cw, 1500, BF["vo_hdr_soft"], [mk_p(PS["tbl_c"], [(CS["vo_dk"], title_k)])], pad=(160, 140)))
            b_paras = [mk_p(PS["tbl_c"], [(CS["vo_bd"], ln.strip())]) for ln in re.split(r"[;\n]|<br\s*/?>", desc_v) if ln.strip()] or [mk_p(PS["tbl_c"], [(CS["vo_bd"], "")])]
            r1.append(mk_cell_xml(ci, 1, cw, 2100, BF["vo_body"], b_paras, pad=(180, 160)))
            if idx < n - 1:
                r0.append(mk_cell_xml(ci + 1, 0, arr_w, 3600, BF["none"], [mk_p(PS["tbl_c"], [(CS["vo_ar"], "▶")])], rspan=2, pad=(40, 20)))
        return wrap_tbl_p(2, n_cols, ["<hp:tr>" + "".join(r0) + "</hp:tr>", "<hp:tr>" + "".join(r1) + "</hp:tr>"], BODY_W, 3600)

    def mk_gantt_xml(raw_s):
        """[간트]: HwpAssistant 스타일 — 추진 과제 | 기간 | 월(분기) 열 + 네이비 ● 마커."""
        entries = []
        is_quarter = "분기" in raw_s
        for part in [x.strip() for x in raw_s.split("|") if x.strip()]:
            m = re.match(r"^(.*?)\s*\(\s*(\d{1,2})\s*(?:[~∼\-]\s*(\d{1,2}))?\s*(월|분기)?\s*\)\s*$", part)
            if m:
                t_name = _strip_md(m.group(1)).strip()
                s_n = int(m.group(2))
                e_n = int(m.group(3)) if m.group(3) else s_n
                u_txt = m.group(4) or ("분기" if is_quarter else "월")
                p_lbl = f"{s_n}{u_txt}" if s_n == e_n else f"{s_n}∼{e_n}{u_txt}"
                entries.append((t_name, p_lbl, min(s_n, e_n), max(s_n, e_n)))
            else:
                entries.append((_strip_md(part), "", 1, 1))
        if not entries:
            return ""
        mn = min(e[2] for e in entries)
        mx = max(e[3] for e in entries)
        if is_quarter:
            cols = list(range(1, 5))
            unit_sfx = "분기"
        else:
            lo = 1 if mn <= 6 and mx <= 6 else (7 if mn >= 7 else 1)
            hi = 6 if mx <= 6 else 12
            cols = list(range(lo, hi + 1))
            unit_sfx = "월"
        n_time = len(cols)
        task_w = int(BODY_W * 0.34)
        per_w = int(BODY_W * 0.14)
        slot_w = (BODY_W - task_w - per_w) // n_time
        hdr_cells = [
            mk_cell_xml(0, 0, task_w, 1500, BF["h_l"], [mk_p(PS["tbl_c"], [(CS["tbl_h"], "추진 과제")])], is_hdr=True, pad=(150, 180)),
            mk_cell_xml(1, 0, per_w, 1500, BF["h_m"], [mk_p(PS["tbl_c"], [(CS["tbl_h"], "기간")])], is_hdr=True, pad=(150, 100)),
        ]
        for ti, cnum in enumerate(cols):
            cw = slot_w if ti < n_time - 1 else (BODY_W - task_w - per_w - slot_w * (n_time - 1))
            bf_h = BF["h_r"] if ti == n_time - 1 else BF["h_m"]
            hdr_cells.append(mk_cell_xml(ti + 2, 0, cw, 1500, bf_h, [mk_p(PS["tbl_c"], [(CS["tbl_h"], f"{cnum}{unit_sfx}")])], is_hdr=True, pad=(140, 60)))
        rows_xml = ["<hp:tr>" + "".join(hdr_cells) + "</hp:tr>"]
        for ri, (t_name, p_lbl, s_n, e_n) in enumerate(entries, 1):
            is_last = ri == len(entries)
            bf_l = BF["o_l"] if (ri == 1 and is_last) else (BF["r1_l"] if ri == 1 else (BF["l_l"] if is_last else BF["d_l"]))
            bf_m = BF["o_m"] if (ri == 1 and is_last) else (BF["r1_m"] if ri == 1 else (BF["l_m"] if is_last else BF["d_m"]))
            bf_r = BF["o_r"] if (ri == 1 and is_last) else (BF["r1_r"] if ri == 1 else (BF["l_r"] if is_last else BF["d_r"]))
            rcells = [
                mk_cell_xml(0, ri, task_w, 1350, bf_l, [mk_p(PS["tbl_l"], [(CS["tbl_b"], t_name)])], pad=(130, 180)),
                mk_cell_xml(1, ri, per_w, 1350, bf_m, [mk_p(PS["tbl_c"], [(CS["tbl_b"], p_lbl)])], pad=(130, 80)),
            ]
            for ti, cnum in enumerate(cols):
                cw = slot_w if ti < n_time - 1 else (BODY_W - task_w - per_w - slot_w * (n_time - 1))
                active = s_n <= cnum <= e_n
                bf_c = bf_r if ti == n_time - 1 else bf_m
                rcells.append(mk_cell_xml(ti + 2, ri, cw, 1350, bf_c, [mk_p(PS["tbl_c"], [(CS["vo_dot"], "●") if active else (CS["tbl_b"], "")])], pad=(110, 40)))
            rows_xml.append("<hp:tr>" + "".join(rcells) + "</hp:tr>")
        return wrap_tbl_p(1 + len(entries), 2 + n_time, rows_xml, BODY_W, 1500 + 1350 * len(entries), repeat_hdr=True)

    def mk_compare_xml(raw_s):
        """[비교]: HwpAssistant 스타일 — 좌측 연회색 현행(흰 본문) ▶ 우측 딥네이비 개선(연블루 본문)."""
        parts = [x.strip() for x in raw_s.split("|") if x.strip()]
        if len(parts) < 2:
            return ""
        lk, lv = _split_kv(parts[0])
        rk, rv = _split_kv(parts[1])
        arr_w = 2200
        side_w = (BODY_W - arr_w) // 2
        r_w = BODY_W - arr_w - side_w
        l_paras = [mk_p(PS["tbl_li"], [(CS["vo_bd"], "- " + x.strip())]) for x in re.split(r"[;\n]|<br\s*/?>", lv) if x.strip()] or [mk_p(PS["tbl_l"], [(CS["vo_bd"], "")])]
        r_paras = [mk_p(PS["tbl_li"], [(CS["vo_bd"], "- " + x.strip())]) for x in re.split(r"[;\n]|<br\s*/?>", rv) if x.strip()] or [mk_p(PS["tbl_l"], [(CS["vo_bd"], "")])]
        row0 = "<hp:tr>" + mk_cell_xml(0, 0, side_w, 1500, BF["vo_hdr_g"], [mk_p(PS["tbl_c"], [(CS["vo_dk"], lk or "현행 (AS-IS)")])], pad=(150, 180)) \
               + mk_cell_xml(1, 0, arr_w, 3800, BF["none"], [mk_p(PS["tbl_c"], [(CS["vo_ar"], "▶")])], rspan=2, pad=(40, 20)) \
               + mk_cell_xml(2, 0, r_w, 1500, BF["vo_hdr"], [mk_p(PS["tbl_c"], [(CS["vo_wh"], rk or "개선 (TO-BE)")])], pad=(150, 180)) + "</hp:tr>"
        row1 = "<hp:tr>" + mk_cell_xml(0, 1, side_w, 2300, BF["vo_body"], l_paras, pad=(180, 220)) \
               + mk_cell_xml(2, 1, r_w, 2300, BF["vo_body_hi"], r_paras, pad=(180, 220)) + "</hp:tr>"
        return wrap_tbl_p(2, 3, [row0, row1], BODY_W, 3800)

    def mk_org_xml(raw_s):
        """[체계]: HwpAssistant 스타일 — 상단 총괄 바 + ▼ 연결행 + 여백 분리된 하위 역할 카드."""
        items = [_split_kv(x) for x in raw_s.split("|") if x.strip()]
        if len(items) < 2:
            return mk_flow_xml(raw_s)
        top_k, top_v = items[0]
        subs = items[1:]
        n = len(subs)
        gap_w = 1400
        n_cols = 2 * n - 1
        card_w = (BODY_W - gap_w * (n - 1)) // n
        top_txt = f"{top_k}  |  {top_v}" if top_v else top_k
        row0 = "<hp:tr>" + mk_cell_xml(0, 0, BODY_W, 1600, BF["vo_hdr"], [mk_p(PS["tbl_c"], [(CS["vo_wh"], top_txt)])], cspan=n_cols, pad=(160, 200)) + "</hp:tr>"
        row_arr = "<hp:tr>" + mk_cell_xml(0, 1, BODY_W, 900, BF["none"], [mk_p(PS["tbl_c"], [(CS["vo_ar"], "▼")])], cspan=n_cols, pad=(40, 40)) + "</hp:tr>"
        r2, r3 = [], []
        for idx, (sk, sv) in enumerate(subs):
            ci = idx * 2
            cw = card_w if idx < n - 1 else (BODY_W - gap_w * (n - 1) - card_w * (n - 1))
            r2.append(mk_cell_xml(ci, 2, cw, 1450, BF["vo_hdr_soft"], [mk_p(PS["tbl_c"], [(CS["vo_dk"], sk)])], pad=(140, 140)))
            s_paras = [mk_p(PS["tbl_c"], [(CS["vo_bd"], ln.strip())]) for ln in re.split(r"[;\n]|<br\s*/?>", sv) if ln.strip()] or [mk_p(PS["tbl_c"], [(CS["vo_bd"], "")])]
            r3.append(mk_cell_xml(ci, 3, cw, 1950, BF["vo_body"], s_paras, pad=(160, 140)))
            if idx < n - 1:
                r2.append(mk_cell_xml(ci + 1, 2, gap_w, 3400, BF["none"], [mk_p(PS["tbl_c"], [(CS["vo_bd"], "")])], rspan=2, pad=(20, 20)))
        return wrap_tbl_p(4, n_cols, [row0, row_arr, "<hp:tr>" + "".join(r2) + "</hp:tr>", "<hp:tr>" + "".join(r3) + "</hp:tr>"], BODY_W, 5900)

    bin_items = []  # list of (img_id, filename, png_bytes)

    def mk_pic_xml(png_path: Path):
        data = png_path.read_bytes()
        pw, ph = _png_size(data)
        img_id = f"image{len(bin_items) + 1}"
        fname = f"{img_id}.png"
        bin_items.append((img_id, fname, data))
        w_hwp = BODY_W
        h_hwp = max(1200, int(w_hwp * ph / max(pw, 1)))
        dim_w, dim_h = pw * 75, ph * 75
        pid = next_id()
        inst = str(400000000 + int(pid))
        z = next_z()
        pic = (
            f'<hp:pic id="{pid}" zOrder="{z}" numberingType="PICTURE" textWrap="TOP_AND_BOTTOM" '
            f'textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" href="" groupLevel="0" instid="{inst}" reverse="0">'
            '<hp:offset x="0" y="0"/>'
            f'<hp:orgSz width="{w_hwp}" height="{h_hwp}"/>'
            f'<hp:curSz width="{w_hwp}" height="{h_hwp}"/>'
            '<hp:flip horizontal="0" vertical="0"/>'
            f'<hp:rotationInfo angle="0" centerX="{w_hwp // 2}" centerY="{h_hwp // 2}" rotateimage="1"/>'
            '<hp:renderingInfo>'
            '<hc:transMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/>'
            '<hc:scaMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/>'
            '<hc:rotMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/>'
            "</hp:renderingInfo>"
            f'<hc:img binaryItemIDRef="{img_id}" bright="0" contrast="0" effect="REAL_PIC" alpha="0"/>'
            f'<hp:imgRect><hc:pt0 x="0" y="0"/><hc:pt1 x="{w_hwp}" y="0"/><hc:pt2 x="{w_hwp}" y="{h_hwp}"/><hc:pt3 x="0" y="{h_hwp}"/></hp:imgRect>'
            f'<hp:imgClip left="0" right="{dim_w}" top="0" bottom="{dim_h}"/>'
            '<hp:inMargin left="0" right="0" top="0" bottom="0"/>'
            f'<hp:imgDim dimwidth="{dim_w}" dimheight="{dim_h}"/>'
            "<hp:effects/>"
            f'<hp:sz width="{w_hwp}" widthRelTo="ABSOLUTE" height="{h_hwp}" heightRelTo="ABSOLUTE" protect="0"/>'
            '<hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" '
            'vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/>'
            '<hp:outMargin left="0" right="0" top="141" bottom="141"/>'
            "</hp:pic>"
        )
        return (
            f'<hp:p id="{next_id()}" paraPrIDRef="{PS["center"]}" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
            f'<hp:run charPrIDRef="{CS["body"]}">{pic}<hp:t/></hp:run></hp:p>'
        )

    # 마크다운 파싱
    md_lines = _fix_tilde_lines(Path(args.src).read_text(encoding="utf-8").splitlines())
    title_txt = "제목 없음"
    meta_kv = {}
    body_xmls = []
    last_kind = "title"

    PAGE_H = 68500  # A4 가용 본문 높이(HWPUNIT, 여백·쪽번호 제외 안전 여유 반영)
    cur_y = [6200]  # 상단 제목박스 반영 초기값
    pending_pb = [False]

    def _est_lines(txt, cap):
        v = sum(1.0 if ord(c) > 127 else 0.55 for c in _strip_md(txt))
        return max(1, int((v + cap - 0.01) // cap))

    def _est_section_h(start_idx):
        """현재 ## □부터 다음 ## 전까지의 대략 높이(HWPUNIT) 추정 — 1쪽 끝 잘림 방지용."""
        h = 3600
        j = start_idx + 1
        while j < len(md_lines):
            t = md_lines[j].strip()
            if not t or t == "---":
                j += 1
                continue
            if t.startswith("## ") or t in ("[쪽나눔]", "---page---"):
                break
            if t.startswith("### ") or t.startswith("○"):
                h += 1000 + 2700 * _est_lines(t, 31.5)
            elif t.startswith("- "):
                h += 2600 * _est_lines(t, 29.0)
            elif t.startswith("※"):
                h += 2340 * _est_lines(t, 36.0)
            elif t.startswith("> "):
                h += 2400
            elif t.startswith("|"):
                if not re.match(r"^\|[\s:\-|]+\|$", t):
                    brs = len(re.findall(r"<br\s*/?>", t, flags=re.I))
                    h += 2350 + 1600 * brs
            elif re.match(r"^\[(흐름|로드맵|간트|비교|체계)\]", t):
                h += 5500
            else:
                h += 2200
            j += 1
        return h

    def add_gap(large=False):
        nonlocal last_kind
        if last_kind not in ("gap", "title"):
            body_xmls.append(mk_gap(large))
            cur_y[0] += 1800 if large else 1000
            last_kind = "gap"

    i = 0
    while i < len(md_lines):
        s = md_lines[i].strip()
        if not s or s == "---":
            i += 1
            continue
        if s in ("[쪽나눔]", "---page---"):
            pending_pb[0] = True
            cur_y[0] = 0
            last_kind = "title"
            i += 1
            continue
        m_meta = re.match(r"^@(수신|경유|보도시점|담당|문의)\s*[:：]\s*(.*)$", s)
        if m_meta:
            meta_kv[m_meta.group(1)] = _strip_md(m_meta.group(2))
            i += 1
            continue
        if s.startswith("# ") and not s.startswith("## "):
            title_txt = _strip_md(s[2:])
            i += 1
            continue
        m_att = re.match(r"^##\s*\[?(붙임\s*\d*)\]?\s*(.*)$", s)
        if m_att:
            body_xmls.append(mk_attach_xml(m_att.group(1).replace(" ", ""), _strip_md(m_att.group(2))))
            body_xmls.append(mk_gap(False))
            cur_y[0] = 5000
            pending_pb[0] = False
            last_kind = "gap"
            i += 1
            continue
        if s.startswith("## "):
            h1_txt = re.sub(r"^□\s*", "", _strip_md(s[3:])).strip()
            h1_txt = re.sub(r"^\d+\.\s*", "", h1_txt).strip()
            do_pb = pending_pb[0]
            pending_pb[0] = False
            if do_pb:
                cur_y[0] = 3600
                body_xmls.append(mk_p(PS["h1"], [(CS["h1"], f"□ {h1_txt}")], page_break=True))
            else:
                add_gap(large=True)
                cur_y[0] += 3600
                body_xmls.append(mk_p(PS["h1"], [(CS["h1"], f"□ {h1_txt}")]))
            body_xmls.append(mk_p(PS["h1"], [(CS["gap_sm"], "")]))
            last_kind = "gap"
            i += 1
            continue
        if s.startswith("### ") or s.startswith("○"):
            if last_kind not in ("gap", "title"):
                add_gap(large=False)
            txt = re.sub(r"^○\s*", "", re.sub(r"^###\s*", "", s)).strip()
            m_kw = re.match(r"^(?:\*\*)?(\([^)]+\))(?:\*\*)?\s*(.*)$", txt)
            if m_kw:
                chunks = [(CS["body"], " ○ "), (CS["h2_b"], m_kw.group(1) + (" " if m_kw.group(2) else ""))]
                if m_kw.group(2):
                    chunks.extend(split_ellipsis(CS["body"], m_kw.group(2)))
            else:
                chunks = [(CS["body"], " ○ ")] + split_ellipsis(CS["body"], txt)
            nxt_s = next((md_lines[j].strip() for j in range(i + 1, len(md_lines)) if md_lines[j].strip()), "")
            has_child = bool(re.match(r"^(?:-\s|※|\||[<〈]\s*(?:표|그림)|[\(\[]\s*단위|\[(?:흐름|로드맵|간트|비교|체계)\])", nxt_s)) and not re.match(r"^-\s*\*\*\(", nxt_s)
            body_xmls.append(mk_p(PS["h2_kwn"] if has_child else PS["h2"], auto_tighten_chunks(chunks, 31.5)))
            cur_y[0] += 2700 * _est_lines(txt, 31.5)
            last_kind = "h2"
            i += 1
            continue
        m_vo = re.match(r"^\[(흐름|로드맵|간트|비교|체계)\]\s*(.+)$", s)
        if m_vo:
            vkind, vbody = m_vo.group(1), m_vo.group(2).strip()
            add_gap(large=False)
            vo_xml = (
                mk_flow_xml(vbody) if vkind in ("흐름", "로드맵")
                else (mk_gantt_xml(vbody) if vkind == "간트"
                      else (mk_compare_xml(vbody) if vkind == "비교" else mk_org_xml(vbody)))
            )
            if vo_xml:
                body_xmls.append(vo_xml)
                last_kind = "table"
            i += 1
            continue
        m_img = re.match(r"^!\[([^\]]*)\]\(([^)]+)\)$", s)
        if m_img:
            img_p = Path(m_img.group(2).strip())
            if not img_p.is_absolute():
                img_p = (Path(args.src).resolve().parent / img_p).resolve()
            if img_p.exists():
                add_gap(large=False)
                body_xmls.append(mk_pic_xml(img_p))
                last_kind = "table"
            i += 1
            continue
        if s.startswith("> "):
            box_lines = []
            while i < len(md_lines) and md_lines[i].strip().startswith("> "):
                box_lines.append(md_lines[i].strip()[2:].strip())
                i += 1
            if last_kind != "gap":
                body_xmls.append(mk_gap(False))
                cur_y[0] += 1000
            body_xmls.append(mk_box_xml(box_lines))
            cur_y[0] += 2000 + 2200 * len(box_lines)
            body_xmls.append(mk_gap(False))
            cur_y[0] += 1000
            last_kind = "gap"
            continue
        if re.match(r"^[<〈]\s*(?:표|그림)\s*[^>〉]+[>〉]", s):
            add_gap(large=False)
            body_xmls.append(mk_p(PS["cap_c"], [(CS["tbl_h"], _strip_md(s))]))
            last_kind = "caption"
            i += 1
            continue
        if re.match(r"^[\(\[]\s*단위\s*[:：].+[\)\]]$", s):
            body_xmls.append(mk_p(PS["cap_r"], [(CS["tbl_b"], _strip_md(s))]))
            last_kind = "caption"
            i += 1
            continue
        if s.startswith("|"):
            parsed, next_i = _parse_md_table(md_lines, i)
            if parsed:
                if last_kind not in ("gap", "title", "caption"):
                    add_gap(large=False)
                body_xmls.append(mk_table_xml(*parsed))
                t_rows = 1 + len(parsed[1])
                cur_y[0] += 2500 * t_rows
                last_kind = "table"
                i = next_i
                continue
        m_note = re.match(r"^(?:-\s*)?※\s*(.*)$", s)
        if m_note:
            body_xmls.append(mk_p(PS["note"], [(CS["note"], "   ※ " + _strip_md(m_note.group(1)))]))
            cur_y[0] += 2340 * _est_lines(m_note.group(1), 36.0)
            last_kind = "note"
            i += 1
            continue
        if s.startswith("- "):
            inner = s[2:].strip()
            m_bkw = re.match(r"^\*\*(\([^)]+\))\*\*\s*(.*)$", inner)
            m_skw = re.match(r"^(\([^)]+\))\s*(.*)$", inner)
            if m_bkw:
                add_gap(large=False)
                chunks = [(CS["body"], " ○ "), (CS["h2_b"], m_bkw.group(1) + " ")] + split_ellipsis(CS["body"], m_bkw.group(2))
                body_xmls.append(mk_p(PS["h2"], auto_tighten_chunks(chunks, 31.5)))
                cur_y[0] += 2700 * _est_lines(inner, 31.5)
                last_kind = "h2"
            elif m_skw:
                chunks = [(CS["body"], "- "), (CS["h2_b"], m_skw.group(1) + " ")] + split_ellipsis(CS["body"], m_skw.group(2))
                body_xmls.append(mk_p(PS["h3"], auto_tighten_chunks(chunks, 29.0)))
                cur_y[0] += 2600 * _est_lines(inner, 29.0)
                last_kind = "h3"
            else:
                chunks = [(CS["body"], "- ")] + split_ellipsis(CS["body"], inner)
                body_xmls.append(mk_p(PS["h3"], auto_tighten_chunks(chunks, 29.0)))
                cur_y[0] += 2600 * _est_lines(inner, 29.0)
                last_kind = "h3"
            i += 1
            continue
        if re.match(r"^붙임\s+", s):
            add_gap(large=False)
            att_line = re.sub(r"\s+끝\.$", "  끝.", re.sub(r"^붙임\s+", "붙임  ", s))
            body_xmls.append(mk_p(PS["h2"], split_ellipsis(CS["body"], att_line)))
            last_kind = "attach_list"
            i += 1
            continue
        if last_kind == "attach_list" and re.match(r"^\d+\.\s", s):
            att_sub = re.sub(r"\s+끝\.$", "  끝.", s)
            body_xmls.append(mk_p(PS["att_sub"], split_ellipsis(CS["body"], att_sub)))
            last_kind = "attach_list"
            i += 1
            continue
        if re.match(r"^(?:\d+\.\s|[가-하]\.\s)", s):
            if re.match(r"^\d+\.\s", s):
                add_gap(large=False)
            ps_k = PS["h3"] if re.match(r"^[가-하]\.\s", s) else PS["h2"]
            body_xmls.append(mk_p(ps_k, split_ellipsis(CS["body"], re.sub(r"\s+끝\.$", "  끝.", s))))
            last_kind = "h2"
            i += 1
            continue
        if s.startswith("▪ "):
            add_gap(large=False)
            body_xmls.append(mk_p(PS["plain"], [(CS["h2_b"], _strip_md(s))]))
            last_kind = "h2"
            i += 1
            continue
        if last_kind not in ("gap", "title", "h2", "caption"):
            add_gap(large=False)
        body_xmls.append(mk_p(PS["plain"], parse_inline_bold(CS["body"], CS["h2_b"], s)))
        last_kind = "body"
        i += 1

    # 시행공문 결문 자동 부착
    if style == "official":
        body_xmls.append(mk_gap(True))
        body_xmls.append(mk_p(PS["center"], [(CS["off_sign"], "[발 신 명 의 (기 관 장)]")]))
        body_xmls.append(mk_gap(False))
        f_rows = [
            "<hp:tr>" + mk_cell_xml(0, 0, BODY_W, 1400, BF["off_appr"], [
                mk_p(PS["tbl_l"], [(CS["off_appr"], "기안자  [직급 성명]            검토자  [직급 성명]            결재권자  [직위 성명]")]),
                mk_p(PS["tbl_l"], [(CS["off_appr"], "협조자")]),
            ], pad=(150, 220)) + "</hp:tr>",
            "<hp:tr>" + mk_cell_xml(0, 1, BODY_W, 1800, BF["off_foot"], [
                mk_p(PS["tbl_l"], [(CS["off_foot"], "시행  [부서명-0000]  ([’26. 0. 0.])    /    접수                  (              )")]),
                mk_p(PS["tbl_l"], [(CS["off_foot"], "우 [00000]  [기관 도로명주소]   /   https://[기관홈페이지]")]),
                mk_p(PS["tbl_l"], [(CS["off_foot"], "전화번호  000-000-0000   /   팩스번호  000-000-0000   /   [이메일@기관도메인]   /   공개구분  공개")]),
            ], pad=(150, 220)) + "</hp:tr>",
        ]
        body_xmls.append(wrap_tbl_p(2, 1, f_rows, BODY_W, 3200))

    # 섹션 조립 (첫 문단에 secPr 포함)
    first_p = mk_p(PS["gap"], [(CS["sec_anc"], "")], first_sec=True)
    title_block = mk_title_header(title_txt, meta_kv)
    section0_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>'
        f"<hs:sec {NS_DECL}>{first_p}{title_block}{''.join(body_xmls)}</hs:sec>"
    )

    now_iso = datetime.now().strftime("%Y-%m-%dT%H:%M:%SZ")
    manifest_bins = "".join(
        f'<opf:item id="{iid}" href="BinData/{fn}" media-type="image/png" isEmbeded="1"/>'
        for iid, fn, _ in bin_items
    )
    content_hpf = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>'
        f'<opf:package {NS_DECL} version="" unique-identifier="" id="">'
        f'<opf:metadata><opf:title>{_xesc(title_txt)}</opf:title><opf:language>ko</opf:language>'
        f'<opf:meta name="CreatedDate" content="text">{now_iso}</opf:meta>'
        f'<opf:meta name="ModifiedDate" content="text">{now_iso}</opf:meta></opf:metadata>'
        '<opf:manifest>'
        '<opf:item id="header" href="Contents/header.xml" media-type="application/xml"/>'
        '<opf:item id="section0" href="Contents/section0.xml" media-type="application/xml"/>'
        '<opf:item id="settings" href="settings.xml" media-type="application/xml"/>'
        f"{manifest_bins}</opf:manifest>"
        '<opf:spine><opf:itemref idref="header" linear="yes"/><opf:itemref idref="section0" linear="yes"/></opf:spine>'
        "</opf:package>"
    )
    version_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>'
        '<hv:HCFVersion xmlns:hv="http://www.hancom.co.kr/hwpml/2011/version" '
        'tagetApplication="WORDPROCESSOR" major="5" minor="1" micro="1" buildNumber="0" os="1" '
        'xmlVersion="1.5" application="Hancom Office Hangul" appVersion="13, 0, 0, 1408 WIN32LEWindows_10"/>'
    )
    container_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>'
        '<ocf:container xmlns:ocf="urn:oasis:names:tc:opendocument:xmlns:container" xmlns:hpf="http://www.hancom.co.kr/schema/2011/hpf">'
        '<ocf:rootfiles><ocf:rootfile full-path="Contents/content.hpf" media-type="application/hwpml-package+xml"/></ocf:rootfiles>'
        "</ocf:container>"
    )
    manifest_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>'
        '<odf:manifest xmlns:odf="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>'
    )
    settings_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>'
        '<ha:HWPApplicationSetting xmlns:ha="http://www.hancom.co.kr/hwpml/2011/app" '
        'xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0">'
        '<ha:CaretPosition listIDRef="0" paraIDRef="0" pos="0"/></ha:HWPApplicationSetting>'
    )

    out_path = Path(args.dst).resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        # KS X 6101 규칙: mimetype은 반드시 비압축(STORED) 첫 엔트리
        zf.writestr("mimetype", "application/hwp+zip", compress_type=zipfile.ZIP_STORED)
        zf.writestr("version.xml", version_xml.encode("utf-8"))
        zf.writestr("settings.xml", settings_xml.encode("utf-8"))
        zf.writestr("META-INF/container.xml", container_xml.encode("utf-8"))
        zf.writestr("META-INF/manifest.xml", manifest_xml.encode("utf-8"))
        zf.writestr("Contents/content.hpf", content_hpf.encode("utf-8"))
        zf.writestr("Contents/header.xml", header_xml.encode("utf-8"))
        zf.writestr("Contents/section0.xml", section0_xml.encode("utf-8"))
        for _, fn, data in bin_items:
            zf.writestr(f"BinData/{fn}", data, compress_type=zipfile.ZIP_STORED)

    print(f"OK build-hwpx: {out_path} ({out_path.stat().st_size:,} bytes, style={style}, images={len(bin_items)})")


def cmd_check(args):
    """순수 Python 표준 라이브러리 기반 .hwpx 표기·문체·구조 자동 점검."""
    hp = Path(args.src).resolve()
    if not hp.exists():
        sys.exit(f"오류: 파일을 찾을 수 없습니다: {hp}")
    with zipfile.ZipFile(hp, "r") as zf:
        sec_root = ET.fromstring(zf.read("Contents/section0.xml"))

    issues = []
    infos = []
    draft_slots = []
    is_draft = getattr(args, "draft", False)
    buzzwords = ("체급", "투트랙", "패러다임", "퀀텀점프", "전방위적", "시너지 극대화", "획기적 도약")

    ns_p = "{http://www.hancom.co.kr/hwpml/2011/paragraph}"
    non_empty = 0
    for i, p in enumerate(list(sec_root)):
        txt = "".join(t.text or "" for t in p.iter(f"{ns_p}t")).strip()
        if not txt:
            continue
        non_empty += 1
        if is_draft:
            for dm in re.findall(r"\[[^\]]{2,35}\]", txt):
                if any(k in dm for k in (":", "입력", "확인", "예산", "일정", "부서", "대상", "기관", "00", "추후")):
                    draft_slots.append(dm)
            if re.search(r"TBD|XXX|\?\?\?", txt):
                issues.append(f"P[{i:03d}] 비표준 미완성 표시 남음: {txt[:50]}")
        else:
            if re.search(r"○○|TBD|XXX|\?\?\?", txt):
                issues.append(f"P[{i:03d}] 미완성 표시 남음: {txt[:50]}")
        if re.search(r"20\d{2}-\d{1,2}-\d{1,2}", txt):
            issues.append(f"P[{i:03d}] 하이픈 날짜 표기 발견: {txt[:50]}")
        if re.match(r"^[□○\-]\s", txt) and re.search(r"(?:합니다|입니다|됩니다|습니다)\.?$", txt):
            issues.append(f"P[{i:03d}] 개조식 줄에 서술형 어미 혼입: {txt[:50]}")
        if re.search(r"(?<!\d)\d{5,}(?:건|명|원|회|개)", txt):
            issues.append(f"P[{i:03d}] 천 단위 쉼표 누락 의심: {txt[:50]}")
        for bw in buzzwords:
            if bw in txt:
                issues.append(f"P[{i:03d}] PT 금지어('{bw}') 발견: {txt[:50]}")
        if p.find(f".//{ns_p}tbl") is None and (txt.count("·") + txt.count("․")) >= 4:
            issues.append(f"P[{i:03d}] 중점(·) 과다 나열: {txt[:50]}")
        if re.match(r"^□\s*\d+\.\s*", txt):
            issues.append(f"P[{i:03d}] □ 뒤 숫자 번호 중복 금지: {txt[:50]}")

    if is_draft and draft_slots:
        uniq = list(dict.fromkeys(draft_slots))
        infos.append(f"초안 작성자 입력·확정 필요 항목 ({len(uniq)}건): " + ", ".join(uniq[:12]) + (" ..." if len(uniq) > 12 else ""))
    if not issues:
        print(f"OK check-hwpx: 문제 0건 (총 {non_empty}개 비어 있지 않은 문단 점검)")
    else:
        print(f"WARN check-hwpx: 점검 항목 {len(issues)}건 발견")
        for it in issues:
            print(" -", it)
    for inf in infos:
        print(" [INFO]", inf)


def main():
    ap = argparse.ArgumentParser(description="웹/크로스플랫폼 공용 순수 Python HWPX(KS X 6101) 생성·점검 CLI")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p1 = sub.add_parser("from-md", help="마크다운 -> 공단 표준 .hwpx 생성 (Windows/COM 불필요)")
    p1.add_argument("src", help="입력 마크다운(.md)")
    p1.add_argument("dst", help="출력 한글(.hwpx)")
    p1.add_argument("--style", choices=["result", "plan", "meeting", "official", "press"], default="plan")
    p1.set_defaults(func=cmd_from_md)

    p2 = sub.add_parser("check", help=".hwpx 표기·문체·초안 슬롯 점검")
    p2.add_argument("src", help="점검할 .hwpx")
    p2.add_argument("--draft", action="store_true")
    p2.set_defaults(func=cmd_check)

    args = ap.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
