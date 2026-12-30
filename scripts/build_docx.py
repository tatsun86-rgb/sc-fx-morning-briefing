#!/usr/bin/env python3
"""
Standard Chartered HK TS Morning FX Briefing — Detailed Institutional DOCX Generator
Optimized for direct upload into Google NotebookLM / Gemini to design executive PowerPoint decks,
and cleanly formatted for direct reading in Microsoft Word / Google Docs.

Usage:
  python3 build_docx.py --market market_data.json --analysis analysis.json --out ts_fx_briefing_YYYYMMDD.docx
"""
import argparse, io, json, os, re, sys
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

# ---------------------------------------------------------------------------
# Brand Palette (Warm Ivory Editorial — Standard Chartered Internal)
# ---------------------------------------------------------------------------
HEX_PETROL    = "1F4E5F"
HEX_PETROL_BG = "E8F1F4"
HEX_INK       = "181A1F"
HEX_BODY      = "2B2D33"
HEX_MUTED     = "56585C"
HEX_IVORY     = "FAF9F5"
HEX_SURF      = "F4F3EE"
HEX_ZEBRA     = "F9F8F4"
HEX_BORDER    = "D8D4C8"
HEX_POS       = "2B6E52"
HEX_POS_BG    = "EBF5F0"
HEX_NEG       = "B42318"
HEX_NEG_BG    = "FCECEB"
HEX_AMBER     = "9A6700"
HEX_AMBER_BG  = "FDF7E7"

C_PETROL = RGBColor(0x1F, 0x4E, 0x5F)
C_INK    = RGBColor(0x18, 0x1A, 0x1F)
C_BODY   = RGBColor(0x2B, 0x2D, 0x33)
C_MUTED  = RGBColor(0x56, 0x58, 0x5C)
C_POS    = RGBColor(0x2B, 0x6E, 0x52)
C_NEG    = RGBColor(0xB4, 0x23, 0x18)
C_AMBER  = RGBColor(0x9A, 0x67, 0x00)
C_WHITE  = RGBColor(0xFF, 0xFF, 0xFF)

FONT_MAIN = "Microsoft JhengHei"

PAIR_META = {
    "DXY":  {"pair": "DXY 美元指數", "zh": "美元指數", "inv": False},
    "EUR":  {"pair": "EUR/USD",     "zh": "歐元",     "inv": False},
    "GBP":  {"pair": "GBP/USD",     "zh": "英鎊",     "inv": False},
    "JPY":  {"pair": "USD/JPY",     "zh": "日圓",     "inv": True},
    "AUD":  {"pair": "AUD/USD",     "zh": "澳元",     "inv": False},
    "NZD":  {"pair": "NZD/USD",     "zh": "紐元",     "inv": False},
    "CAD":  {"pair": "USD/CAD",     "zh": "加元",     "inv": True},
    "CHF":  {"pair": "USD/CHF",     "zh": "瑞郎",     "inv": True},
    "SGD":  {"pair": "USD/SGD",     "zh": "坡元",     "inv": True},
    "CNH":  {"pair": "USD/CNH",     "zh": "離岸人幣", "inv": True},
    "Gold": {"pair": "XAU/USD 黃金", "zh": "黃金",     "inv": False},
    "WTI":  {"pair": "WTI 原油",     "zh": "WTI 原油", "inv": False},
}

FORBIDDEN_TERMS = [
    "Branch Manager", "DCI", "Accumulator", "Decumulator", "ELN",
    "雙貨幣", "累沽", "累購", "WhatsApp", "WeChat", "微信", "FX option"
]

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def load_pil_font(size, bold=False):
    candidates = (
        ["/usr/share/fonts/opentype/noto/NotoSerifCJK-Bold.ttc",
         "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
         "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"]
        if bold else
        ["/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
         "/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc"]
    )
    for fp in candidates:
        if os.path.exists(fp):
            try:
                return ImageFont.truetype(fp, size)
            except Exception:
                pass
    return ImageFont.load_default()

def strip_md(text):
    return re.sub(r"\*\*([^*]+)\*\*", r"\1", str(text or ""))

def fmt_pct(v):
    if v is None:
        return "--"
    return f"{'+' if v > 0 else ''}{v:.2f}%"

def get_asset_market(market, key):
    if key == "DXY":
        return (market.get("anchors") or {}).get("DXY") or {}
    if key in ("Gold", "WTI"):
        return (market.get("commodities") or {}).get(key) or {}
    return (market.get("fx") or {}).get(key) or {}

def calc_implied_12m(key, spot, t12m_str):
    if spot is None or not t12m_str:
        return None
    m = re.search(r"[0-9][0-9,.]*", str(t12m_str))
    if not m:
        return None
    num = float(m.group(0).replace(",", ""))
    if not num:
        return None
    meta = PAIR_META.get(key) or {}
    pct = ((spot - num) / num * 100.0) if meta.get("inv") else ((num - spot) / spot * 100.0)
    pref = (meta.get("zh", "") + " ") if meta.get("inv") else ""
    return pct, f"{pref}{'+' if pct > 0 else ''}{pct:.1f}%"

def get_sc_direction(key, stance_text):
    st = strip_md(stance_text)
    if key == "DXY": return "中線回落", HEX_NEG_BG, C_NEG
    if key == "WTI": return "看淡油價", HEX_NEG_BG, C_NEG
    if key == "Gold" or "中性" in st: return "中性配置", HEX_AMBER_BG, C_AMBER
    if key in ("CHF", "SGD"): return "短穩中升", HEX_PETROL_BG, C_PETROL
    if key == "NZD": return "商品首選", HEX_POS_BG, C_POS
    if "看好" in st or "建設性" in st: return "中線看升", HEX_POS_BG, C_POS
    return "渣打觀點", HEX_PETROL_BG, C_PETROL

# ---------------------------------------------------------------------------
# High-DPI Institutional Charts (PIL)
# ---------------------------------------------------------------------------
def render_hbar_png(leaderboard):
    W, H = 1040, 620
    img = Image.new("RGB", (W, H), (255, 255, 255))
    dr = ImageDraw.Draw(img)
    f_title = load_pil_font(26, bold=True)
    f_sub   = load_pil_font(17, bold=False)
    f_lbl   = load_pil_font(20, bold=True)
    f_val   = load_pil_font(19, bold=True)
    f_axis  = load_pil_font(15, bold=False)

    dr.text((24, 16), "非美 9 隻貨幣 1 日實質升跌幅對比 (%)", fill=(24, 26, 31), font=f_title)
    dr.text((24, 52), "綠條代表相對美元轉強，紅條代表相對美元走弱（已按直盤／間接報價統一換算）", fill=(86, 88, 92), font=f_sub)

    items = leaderboard or []
    vals = [float(x.get("d1_true") or 0.0) for x in items]
    lo = min(min(vals, default=-0.2), -0.15) * 1.25
    hi = max(max(vals, default=0.2), 0.15) * 1.25
    if hi - lo < 0.2:
        lo, hi = -0.25, 0.25

    padL, padR, padT, padB = 108, 128, 96, 48
    plotW = W - padL - padR
    plotH = H - padT - padB
    x_of = lambda v: padL + (v - lo) / (hi - lo) * plotW
    x0 = x_of(0.0)

    for g in range(5):
        gv = lo + (hi - lo) * (g / 4.0)
        gx = x_of(gv)
        dr.line([(gx, padT - 6), (gx, H - padB + 4)], fill=(224, 220, 210), width=2)
        lbl = f"{gv:.2f}%"
        tw = dr.textlength(lbl, font=f_axis)
        dr.text((gx - tw / 2, H - padB + 12), lbl, fill=(86, 88, 92), font=f_axis)
    dr.line([(x0, padT - 6), (x0, H - padB + 4)], fill=(24, 26, 31), width=2)

    n = max(1, len(items))
    rowH = plotH / n
    barH = int(rowH * 0.56)
    for i, it in enumerate(items):
        cy = padT + (i + 0.5) * rowH
        v = float(it.get("d1_true") or 0.0)
        ccy = it.get("ccy", "")
        col = (43, 110, 82) if v >= 0 else (180, 35, 24)
        tw = dr.textlength(ccy, font=f_lbl)
        dr.text((padL - tw - 16, cy - 12), ccy, fill=(24, 26, 31), font=f_lbl)
        xv = x_of(v)
        x1, x2 = (min(x0, xv), max(x0, xv))
        if x2 - x1 < 4:
            x2 = x1 + 4
        dr.rectangle([x1, cy - barH / 2, x2, cy + barH / 2], fill=col)
        vtxt = f"{'+' if v > 0 else ''}{v:.2f}%"
        if v >= 0:
            dr.text((x2 + 10, cy - 11), vtxt, fill=col, font=f_val)
        else:
            vtw = dr.textlength(vtxt, font=f_val)
            dr.text((x1 - vtw - 10, cy - 11), vtxt, fill=col, font=f_val)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf

def render_candlestick_png(md, title_str=""):
    ch = md.get("chart") or {}
    closes = ch.get("c") or []
    dec = int(md.get("dec", 2))
    W, H = 1040, 620
    img = Image.new("RGB", (W, H), (255, 255, 255))
    dr = ImageDraw.Draw(img)
    f_leg = load_pil_font(18, bold=True)
    f_ax  = load_pil_font(16, bold=False)
    f_tag = load_pil_font(17, bold=True)

    if len(closes) < 5:
        dr.text((40, 260), "暫無足夠 6 個月日線數據", fill=(100, 100, 100), font=f_leg)
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        buf.seek(0)
        return buf

    # Top Legend
    lx = 18
    for txt, col in [
        (f"20天線: {md.get('sma20', '--')}", (216, 27, 96)),
        (f"50天線: {md.get('sma50', '--')}", (31, 78, 95)),
        (f"100天線: {md.get('sma100', '--')}", (217, 144, 0)),
        (f"RSI(14): {md.get('rsi14', '--')}", (109, 40, 217)),
    ]:
        dr.ellipse([lx, 17, lx + 13, 30], fill=col)
        dr.text((lx + 18, 12), txt, fill=col, font=f_leg)
        lx += int(dr.textlength(txt, font=f_leg)) + 36

    padL, padR, p1T, p1H, gap, p2H, padB = 16, 114, 46, 375, 20, 140, 38
    p2T = p1T + p1H + gap
    plotW = W - padL - padR
    N = len(closes)
    x_at = lambda i: padL + (i + 0.5) * (plotW / N)

    highs, lows, opens = ch["h"], ch["l"], ch["o"]
    s20, s50, s100, rsi_arr, dates = ch.get("s20", []), ch.get("s50", []), ch.get("s100", []), ch.get("r", []), ch.get("d", [])
    pMin, pMax = min(lows), max(highs)
    for arr in (s20, s50, s100):
        vals = [v for v in arr if v is not None]
        if vals:
            pMin = min(pMin, min(vals))
            pMax = max(pMax, max(vals))
    pad = (pMax - pMin) * 0.07 or 1.0
    pMin -= pad; pMax += pad
    y_p = lambda v: p1T + (pMax - v) / (pMax - pMin) * p1H

    dr.rectangle([padL, p1T, W - padR, p1T + p1H], outline=(222, 218, 208), width=2)
    for g in range(4):
        val = pMin + (pMax - pMin) * (g / 3.0)
        y = y_p(val)
        dr.line([(padL, y), (W - padR, y)], fill=(236, 233, 225), width=1)
        dr.text((W - padR + 8, y - 9), f"{val:.{dec}f}", fill=(86, 88, 92), font=f_ax)

    for lv, col in [(md.get("high20"), (180, 35, 24)), (md.get("low20"), (43, 110, 82))]:
        if lv is not None:
            y = y_p(lv)
            for xx in range(padL, W - padR, 14):
                dr.line([(xx, y), (min(xx + 7, W - padR), y)], fill=col, width=2)

    bw = max(3.0, min(9.0, plotW / N * 0.65))
    for i in range(N):
        x = x_at(i)
        o, h, l, c = opens[i], highs[i], lows[i], closes[i]
        col = (43, 110, 82) if c >= o else (180, 35, 24)
        dr.line([(x, y_p(h)), (x, y_p(l))], fill=col, width=2)
        y1, y2 = min(y_p(o), y_p(c)), max(y_p(o), y_p(c))
        if y2 - y1 < 2:
            y2 = y1 + 2
        dr.rectangle([x - bw / 2, y1, x + bw / 2, y2], fill=col)

    def draw_line(arr, col, y_fn, width=3):
        pts = [(x_at(i), y_fn(v)) for i, v in enumerate(arr) if v is not None]
        if len(pts) >= 2:
            dr.line(pts, fill=col, width=width)

    draw_line(s20, (216, 27, 96), y_p, 2)
    draw_line(s50, (31, 78, 95), y_p, 3)
    draw_line(s100, (217, 144, 0), y_p, 3)

    lastC = closes[-1]
    yL = y_p(lastC)
    sCol = (43, 110, 82) if (md.get("c1") or 0) >= 0 else (180, 35, 24)
    dr.rectangle([W - padR + 2, yL - 13, W - 4, yL + 13], fill=sCol)
    dr.text((W - padR + 7, yL - 10), f"{lastC:.{dec}f}", fill=(255, 255, 255), font=f_tag)

    y_r = lambda v: p2T + (100.0 - v) / 100.0 * p2H
    dr.rectangle([padL, p2T, W - padR, p2T + p2H], fill=(252, 251, 254), outline=(222, 218, 208), width=2)
    dr.rectangle([padL + 1, y_r(70), W - padR - 1, y_r(30)], fill=(244, 240, 252))
    for lv in (70, 30):
        y = y_r(lv)
        for xx in range(padL, W - padR, 12):
            dr.line([(xx, y), (min(xx + 5, W - padR), y)], fill=(161, 161, 170), width=1)
    draw_line(rsi_arr, (109, 40, 217), y_r, 3)
    dr.text((padL + 8, p2T + 5), "RSI(14)", fill=(86, 88, 92), font=f_tag)
    lastR = next((v for v in reversed(rsi_arr) if v is not None), None)
    if lastR is not None:
        yrL = y_r(lastR)
        dr.rectangle([W - padR + 2, yrL - 12, W - 22, yrL + 12], fill=(109, 40, 217))
        dr.text((W - padR + 8, yrL - 9), f"{lastR:.1f}", fill=(255, 255, 255), font=f_tag)

    step = max(1, N // 5)
    for i in range(0, N, step):
        if i < len(dates):
            dt_lbl = dates[i][5:]
            tw = dr.textlength(dt_lbl, font=f_ax)
            dr.text((x_at(i) - tw / 2, H - padB + 7), dt_lbl, fill=(86, 88, 92), font=f_ax)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf

# ---------------------------------------------------------------------------
# python-docx Styling Helpers
# ---------------------------------------------------------------------------
def set_run_font(run, name=FONT_MAIN, size_pt=10, bold=False, color=C_BODY):
    run.font.name = name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), name)
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)

def add_rich_runs(p, text, size_pt=9.5, color=C_BODY, bold_color=C_INK, tag_color=C_PETROL, base_bold=False):
    s = str(text or "")
    pattern = re.compile(r"(【[^】]+】|\*\*[^*]+\*\*)")
    pos = 0
    for m in pattern.finditer(s):
        if m.start() > pos:
            r = p.add_run(s[pos:m.start()])
            set_run_font(r, size_pt=size_pt, bold=base_bold, color=color)
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            set_run_font(r, size_pt=size_pt, bold=True, color=bold_color)
        else:
            r = p.add_run(tok)
            set_run_font(r, size_pt=size_pt, bold=True, color=tag_color)
        pos = m.end()
    if pos < len(s):
        r = p.add_run(s[pos:])
        set_run_font(r, size_pt=size_pt, bold=base_bold, color=color)

def set_cell_shading(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)

def set_cell_margins(cell, top=60, bottom=60, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)

def set_table_borders(table, color=HEX_BORDER, sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

def add_section_heading(doc, num_str, title_str, subtitle_str=""):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    # Add bottom petrol border under H1
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{HEX_PETROL}"/></w:pBdr>')
    p._p.get_or_add_pPr().append(pBdr)
    r_num = p.add_run(f"{num_str}  ")
    set_run_font(r_num, size_pt=13, bold=True, color=C_AMBER)
    r_t = p.add_run(strip_md(title_str))
    set_run_font(r_t, size_pt=14, bold=True, color=C_PETROL)
    # Apply outlineLvl=0 so Word/NotebookLM treats as Heading 1
    ol = parse_xml(f'<w:outlineLvl {nsdecls("w")} w:val="0"/>')
    p._p.get_or_add_pPr().append(ol)
    if subtitle_str:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        ps.paragraph_format.keep_with_next = True
        add_rich_runs(ps, subtitle_str, size_pt=9.2, color=C_MUTED)
    return p

def add_sub_heading(doc, title_str, accent_color=C_PETROL):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(strip_md(title_str))
    set_run_font(r, size_pt=11.2, bold=True, color=accent_color)
    ol = parse_xml(f'<w:outlineLvl {nsdecls("w")} w:val="1"/>')
    p._p.get_or_add_pPr().append(ol)
    return p

def add_callout_box(doc, title_str, lines, bg_hex=HEX_SURF, border_hex=HEX_PETROL, title_color=C_PETROL):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.9)
    set_cell_shading(cell, bg_hex)
    set_cell_margins(cell, top=110, bottom=110, left=160, right=140)
    tcBorders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{border_hex}"/>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'</w:tcBorders>'
    )
    cell._tc.get_or_add_tcPr().append(tcBorders)

    p0 = cell.paragraphs[0]
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after = Pt(4)
    r0 = p0.add_run(strip_md(title_str))
    set_run_font(r0, size_pt=10.5, bold=True, color=title_color)

    for idx, ln in enumerate(lines):
        p = cell.add_paragraph()
        p.paragraph_format.space_before = Pt(1.5)
        p.paragraph_format.space_after = Pt(2 if idx < len(lines) - 1 else 0)
        p.paragraph_format.line_spacing = 1.18
        add_rich_runs(p, ln, size_pt=9.3, color=C_BODY, bold_color=C_INK)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)

def add_styled_table(doc, headers, rows, col_widths=None, right_cols=(), center_cols=(), rich_cols=()):
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Repeat header row on page break
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))

    for ci, h in enumerate(headers):
        cell = tbl.cell(0, ci)
        set_cell_shading(cell, HEX_PETROL)
        set_cell_margins(cell, top=75, bottom=75, left=80, right=80)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        if col_widths:
            cell.width = Inches(col_widths[ci])
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if ci in right_cols else (WD_ALIGN_PARAGRAPH.CENTER if ci in center_cols else WD_ALIGN_PARAGRAPH.LEFT)
        r = p.add_run(h)
        set_run_font(r, size_pt=8.8, bold=True, color=C_WHITE)

    for ri, row in enumerate(rows, start=1):
        # Prevent row split across pages
        rPr = tbl.rows[ri]._tr.get_or_add_trPr()
        rPr.append(OxmlElement("w:cantSplit"))
        bg = "FFFFFF" if ri % 2 == 1 else HEX_ZEBRA
        for ci, val in enumerate(row):
            cell = tbl.cell(ri, ci)
            cell_bg = bg
            txt_color = C_BODY
            is_bold = (ci == 0)
            txt = val
            if isinstance(val, tuple):
                # (text, bg_hex_or_None, color_or_None, bold_bool)
                txt, cbg, ccol, cbold = val
                if cbg: cell_bg = cbg
                if ccol: txt_color = ccol
                is_bold = cbold
            set_cell_shading(cell, cell_bg)
            set_cell_margins(cell, top=60, bottom=60, left=80, right=80)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if col_widths:
                cell.width = Inches(col_widths[ci])
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.12
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if ci in right_cols else (WD_ALIGN_PARAGRAPH.CENTER if ci in center_cols else WD_ALIGN_PARAGRAPH.LEFT)
            if ci in rich_cols:
                add_rich_runs(p, txt, size_pt=8.6, color=txt_color, bold_color=C_INK, base_bold=is_bold)
            else:
                r = p.add_run(strip_md(txt))
                set_run_font(r, size_pt=8.6, bold=is_bold, color=txt_color)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(5)
    return tbl

def add_asset_dossier_block(doc, a, market, tg_items, include_chart=False, badge_prefix=""):
    k = a["key"]
    md = get_asset_market(market, k)
    tg = tg_items.get(k) or {}
    dec = int(md.get("dec", 2))
    spot_val = md.get("spot")
    sp_str = f"USD {spot_val:,.{dec}f}" if (spot_val is not None and k in ("Gold", "WTI")) else (f"{spot_val:.{dec}f}" if spot_val is not None else "--")
    imp = calc_implied_12m(k, spot_val, tg.get("t12m"))
    imp_str = imp[1] if imp else "--"

    hdr_title = f"{badge_prefix}{a.get('title', k)}（{a.get('sc_view_label', '')}）"
    add_sub_heading(doc, hdr_title, accent_color=C_PETROL)

    # Compact market snapshot table
    snap_headers = ["最新現價", "1日 / 5日升跌", "渣打 3M 目標", "渣打 12M 目標 (空間)", "20日高低區間", "均線 / RSI(14) 參考"]
    hi20 = f"{md['high20']:.{dec}f}" if md.get("high20") is not None else "--"
    lo20 = f"{md['low20']:.{dec}f}" if md.get("low20") is not None else "--"
    ma_ref = f"20D {md.get('sma20', '--')} / 50D {md.get('sma50', '--')} / RSI {md.get('rsi14', '--')}"
    snap_row = [(
        (sp_str, HEX_PETROL_BG, C_INK, True),
        f"{fmt_pct(md.get('c1'))} / {fmt_pct(md.get('c5'))}",
        (str(tg.get("t3m", "--")), None, C_PETROL, True),
        (f"{tg.get('t12m', '--')}（{imp_str}）", None, C_POS if (imp and imp[0] > 0) else C_NEG, True),
        f"{lo20} – {hi20}",
        ma_ref,
    )]
    add_styled_table(doc, snap_headers, snap_row, col_widths=[1.05, 1.05, 0.90, 1.35, 1.10, 1.45], center_cols=(0, 1, 2, 3, 4))

    # Optional High-DPI 2-Panel Candlestick Chart
    if include_chart and (md.get("chart") or {}).get("c"):
        cbuf = render_candlestick_png(md, a.get("title", k))
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(2)
        p_img.paragraph_format.space_after = Pt(2)
        p_img.add_run().add_picture(cbuf, width=Inches(6.2))
        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.space_before = Pt(0)
        p_cap.paragraph_format.space_after = Pt(5)
        rc = p_cap.add_run(f"圖表：{a.get('chart_label') or a.get('title', k)}（近 6 個月日線陰陽燭 ＋ 20/50/100 天線 ＋ RSI(14)）")
        set_run_font(rc, size_pt=8.0, color=C_MUTED)

    # Live Event Callout
    if a.get("live_event"):
        add_callout_box(
            doc,
            f"即時新聞焦點：{strip_md(a.get('live_event', ''))}",
            [f"**即時市場影響：**{a.get('live_impact', '')}"],
            bg_hex=HEX_AMBER_BG, border_hex=HEX_AMBER, title_color=C_AMBER
        )

    # 3 Event-Driven RM Selling Points (or Macro FX-Linkage Reference for Commodities)
    is_comm = k in ("Gold", "WTI")
    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(2)
    p_sp.paragraph_format.space_after = Pt(2)
    p_sp.paragraph_format.keep_with_next = True
    r_sp = p_sp.add_run(
        "宏觀焦點與外匯聯動參考（商品資訊僅供參考，不設交易策略）：" if is_comm else "RM 3 大事件驅動銷售重點（純現貨外匯面談／電話溝通話術）："
    )
    set_run_font(r_sp, size_pt=9.5, bold=True, color=C_PETROL)

    for idx, pt_txt in enumerate((a.get("rm_selling_points") or [])[:3], 1):
        pb = doc.add_paragraph()
        pb.paragraph_format.left_indent = Inches(0.22)
        pb.paragraph_format.space_before = Pt(1.5)
        pb.paragraph_format.space_after = Pt(2.5)
        pb.paragraph_format.line_spacing = 1.18
        r_idx = pb.add_run(f"{'重點' if is_comm else '賣點'} {idx}｜")
        set_run_font(r_idx, size_pt=9.2, bold=True, color=C_PETROL)
        add_rich_runs(pb, pt_txt, size_pt=9.2, color=C_BODY, bold_color=C_INK)

    # Dual Strategy (FX ONLY; Gold/WTI macro info only; CNH Long or Wait/Hold only)
    ds = None if is_comm else (a.get("dual_strategy") or {})
    pri, tac = (ds.get("primary") or {}, ds.get("tactical") or {}) if ds else ({}, {})
    if pri or tac:
        ds_rows = []
        for role_lbl, pl in [("主線順勢部署（配合渣打方向）", pri), ("戰術逆向／風險觀望方案", tac)]:
            if not pl:
                continue
            side_u = str(pl.get("side", "")).upper()
            bdg_s = str(pl.get("badge", ""))
            is_wait = side_u in ("WAIT", "HOLD") or "觀望" in bdg_s or "暫緩" in bdg_s
            is_sell = (not is_wait) and (side_u == "SELL" or "SHORT" in bdg_s.upper())
            bg_c = HEX_AMBER_BG if is_wait else (HEX_NEG_BG if is_sell else HEX_POS_BG)
            fg_c = C_AMBER if is_wait else (C_NEG if is_sell else C_POS)
            r_lbl = "風險觀望（人民幣不做空）" if (k == "CNH" and is_wait) else role_lbl
            ds_rows.append((
                (bdg_s, bg_c, fg_c, True),
                r_lbl,
                pl.get("trigger", ""),
                (pl.get("levels", ""), None, C_PETROL, True),
            ))
        add_styled_table(
            doc,
            ["純現貨外匯方向", "策略角色", "事件觸發理據", "參考入場 / 目標 / 止蝕"],
            ds_rows,
            col_widths=[1.25, 1.35, 2.75, 1.55],
            center_cols=(0,),
            rich_cols=(2,)
        )

    # Institutional Consensus + Risk Watch
    views = a.get("card2_views") or []
    for vw in views:
        pv = doc.add_paragraph()
        pv.paragraph_format.left_indent = Inches(0.16)
        pv.paragraph_format.space_before = Pt(1)
        pv.paragraph_format.space_after = Pt(2)
        pv.paragraph_format.line_spacing = 1.15
        add_rich_runs(pv, f"• {vw}", size_pt=8.9, color=C_BODY, bold_color=C_INK)

    if a.get("risk_note"):
        pr = doc.add_paragraph()
        pr.paragraph_format.space_before = Pt(2)
        pr.paragraph_format.space_after = Pt(8)
        pr.paragraph_format.line_spacing = 1.15
        r_rl = pr.add_run("主要風險與關鍵觀察位：")
        set_run_font(r_rl, size_pt=9.0, bold=True, color=C_NEG)
        add_rich_runs(pr, a["risk_note"], size_pt=9.0, color=C_BODY, bold_color=C_INK)

# ---------------------------------------------------------------------------
# Main Document Builder
# ---------------------------------------------------------------------------
def build_docx(market, analysis, out_path):
    # Fail-closed data, calendar, SC official target, FX-only strategy, and No-Short-CNH integrity checks
    req_assets = ["DXY", "EUR", "GBP", "JPY", "AUD", "NZD", "CAD", "CHF", "SGD", "CNH", "Gold", "WTI"]
    for k in req_assets:
        md_k = get_asset_market(market, k)
        ch = (md_k or {}).get("chart") or {}
        cs, hs, ls = ch.get("c") or [], ch.get("h") or [], ch.get("l") or []
        if len(cs) < 60 or len(hs) != len(cs) or len(ls) != len(cs):
            sys.exit(f"DATA_INTEGRITY_ERROR: {k} missing real 6M OHLCV bars from fetch_fx_data.py (got {len(cs)}). Synthetic charts forbidden.")
        real_hl = sum(1 for h, l in zip(hs, ls) if h is not None and l is not None and h > l)
        min_hl = 1 if k == "CNH" else int(len(cs) * 0.5)
        if real_hl < min_hl or len(set(cs)) < 20:
            sys.exit(f"DATA_INTEGRITY_ERROR: {k} OHLCV bars appear flat/synthetic (h>l={real_hl}/{len(cs)}, uniq_c={len(set(cs))}).")

    cal_chk = analysis.get("calendar") or {}
    eng_wk = re.compile(r"\((Mon|Tue|Wed|Thu|Fri|Sat|Sun)\)", re.I)
    past_keys = set()
    for e in (cal_chk.get("past_48_72h") or []):
        t = str(e.get("time", ""))
        if eng_wk.search(t):
            sys.exit(f"CALENDAR_INTEGRITY_ERROR: English weekday forbidden in past_48_72h '{t}' — use Chinese weekday e.g. 12/26(六)")
        past_keys.add((t.strip(), str(e.get("ccy", "")).strip().upper(), str(e.get("event", "")).strip()))
    for e in (cal_chk.get("next_7d") or []):
        t = str(e.get("time", ""))
        if eng_wk.search(t):
            sys.exit(f"CALENDAR_INTEGRITY_ERROR: English weekday forbidden in next_7d '{t}' — use Chinese weekday e.g. 12/31(四)")
        ek = (t.strip(), str(e.get("ccy", "")).strip().upper(), str(e.get("event", "")).strip())
        if ek in past_keys:
            sys.exit(f"CALENDAR_INTEGRITY_ERROR: Released event duplicated in past_48_72h and next_7d: {ek}")

    sc_tg = (((market.get("sc_house_view") or {}).get("targets") or {}).get("items") or {})
    for k in req_assets:
        tg_k = sc_tg.get(k) or {}
        if not tg_k.get("t3m") or not tg_k.get("t12m"):
            sys.exit(f"SC_TARGET_ERROR: Missing official SC 3M/12M target for {k} in market_data.json")
    for a in (analysis.get("assets") or []):
        k = a.get("key")
        if k in sc_tg:
            lbl = str(a.get("sc_view_label", ""))
            t3_raw = re.sub(r"^USD\s*", "", str(sc_tg[k]["t3m"])).strip()
            t12_raw = re.sub(r"^USD\s*", "", str(sc_tg[k]["t12m"])).strip()
            if "3M" in lbl and t3_raw not in lbl:
                sys.exit(f"SC_TARGET_ERROR: {k} sc_view_label '{lbl}' mismatch vs official SC 3M '{sc_tg[k]['t3m']}'")
            if "12M" in lbl and t12_raw not in lbl:
                sys.exit(f"SC_TARGET_ERROR: {k} sc_view_label '{lbl}' mismatch vs official SC 12M '{sc_tg[k]['t12m']}'")

    comm_pat = re.compile(r"\b(WTI|GOLD|XAU|BRENT|OIL)\b|原油|黃金|金價", re.I)
    short_rmb_pat = re.compile(r"(SHORT\s*CN[HY]|SELL\s*CN[HY]|LONG\s*USD\s*/\s*CN[HY]|BUY\s*USD\s*/\s*CN[HY]|沽空人民幣|造淡人民幣|做空人民幣|看空人民幣|沽空離岸人民幣)", re.I)
    for idea in ((analysis.get("cover") or {}).get("top_ideas") or []):
        ak = str(idea.get("asset_key") or "").strip()
        pr = str(idea.get("pair") or "")
        txt_i = f"{idea.get('dir','')} {pr} {idea.get('title','')}"
        if ak in ("Gold", "WTI") or comm_pat.search(pr):
            sys.exit(f"STRATEGY_POLICY_ERROR: Commodity trade forbidden in cover.top_ideas (FX only): {ak} / {pr}")
        if short_rmb_pat.search(txt_i):
            sys.exit(f"STRATEGY_POLICY_ERROR: Shorting RMB/CNH forbidden in cover.top_ideas: {txt_i}")
    for a in (analysis.get("assets") or []):
        if a.get("key") in ("Gold", "WTI") and a.get("dual_strategy"):
            sys.exit(f"STRATEGY_POLICY_ERROR: Commodity asset {a.get('key')} must NOT have dual_strategy trading plans.")
        if a.get("key") == "CNH" and a.get("dual_strategy"):
            for role, pl in (a["dual_strategy"] or {}).items():
                if isinstance(pl, dict) and short_rmb_pat.search(f"{pl.get('badge','')} {pl.get('side','')} {pl.get('trigger','')}"):
                    sys.exit(f"STRATEGY_POLICY_ERROR: Shorting RMB/CNH forbidden in CNH dual_strategy.{role}")

    doc = Document()

    # Page Setup (A4 with balanced editorial margins)
    for sec in doc.sections:
        sec.page_width = Inches(8.27)
        sec.page_height = Inches(11.69)
        sec.top_margin = Inches(0.70)
        sec.bottom_margin = Inches(0.70)
        sec.left_margin = Inches(0.68)
        sec.right_margin = Inches(0.68)

        # Header
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("Standard Chartered HK · 財資專員每日外匯晨會詳細簡報底稿（NotebookLM / Gemini 專用）")
        set_run_font(rh, size_pt=8.0, color=C_MUTED)

        # Footer
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rf = ftr.add_run("Standard Chartered | 僅限內部使用 Strictly for internal use only · 僅限純現貨外幣買賣 (Spot FX)，不構成個人化投資要約。")
        set_run_font(rf, size_pt=8.0, color=C_MUTED)

    ts_hkt = market.get("timestamp_hkt", "")
    cov = analysis.get("cover") or {}
    dn = ((market.get("sc_house_view") or {}).get("daily_navigator") or {})
    tg_meta = (((market.get("sc_house_view") or {}).get("targets") or {}).get("meta") or {})
    tg_items = (((market.get("sc_house_view") or {}).get("targets") or {}).get("items") or {})
    tg_src = str(tg_meta.get("source") or "渣打全球市場展望").replace("SC Global Market Outlook", "渣打全球市場展望")
    assets = analysis.get("assets") or []
    asset_by_key = {a["key"]: a for a in assets}

    # Determine Top 3 FX Focus Assets (FX ONLY — never Gold/WTI)
    focus_keys = []
    for idea in (cov.get("top_ideas") or []):
        k = idea.get("asset_key")
        if k in asset_by_key and k not in ("Gold", "WTI") and k not in focus_keys:
            focus_keys.append(k)
    for fb in ("JPY", "NZD", "EUR", "AUD", "DXY"):
        if len(focus_keys) >= 3:
            break
        if fb in asset_by_key and fb not in focus_keys:
            focus_keys.append(fb)
    focus_keys = focus_keys[:3]
    other_keys = [a["key"] for a in assets if a["key"] not in focus_keys]

    # =========================================================================
    # COVER BANNER + GEMINI / NOTEBOOKLM SLIDE DESIGN BRIEF
    # =========================================================================
    p_top = doc.add_paragraph()
    p_top.paragraph_format.space_before = Pt(0)
    p_top.paragraph_format.space_after = Pt(3)
    r_tag = p_top.add_run("STANDARD CHARTERED HONG KONG · TREASURY SPECIALIST MORNING FX BRIEFING")
    set_run_font(r_tag, size_pt=8.5, bold=True, color=C_AMBER)

    p_h = doc.add_paragraph()
    p_h.paragraph_format.space_before = Pt(2)
    p_h.paragraph_format.space_after = Pt(4)
    r_h = p_h.add_run(strip_md(cov.get("headline", "全球外匯與商品每日晨會深度簡報")))
    set_run_font(r_h, size_pt=19, bold=True, color=C_PETROL)

    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(6)
    p_sub.paragraph_format.line_spacing = 1.22
    add_rich_runs(p_sub, cov.get("subheadline", ""), size_pt=10.0, color=C_BODY, bold_color=C_INK)

    p_meta = doc.add_paragraph()
    p_meta.paragraph_format.space_before = Pt(0)
    p_meta.paragraph_format.space_after = Pt(8)
    rm = p_meta.add_run(
        f"資料基準：{ts_hkt}  ｜  渣打日報：{dn.get('date', '最新')}  ｜  官方 3M/12M 目標：{tg_src}（{tg_meta.get('date', '')}）  ｜  對象：香港客戶經理（RM）內部專用"
    )
    set_run_font(rm, size_pt=8.5, color=C_MUTED)

    # NotebookLM / Gemini Design Brief Callout
    focus_names = "、".join([PAIR_META[k]["pair"] for k in focus_keys])
    add_callout_box(
        doc,
        "【致 Gemini / NotebookLM 簡報設計指引與合規紅線（請嚴格遵循）】",
        [
            "**1. 視覺與排版美學**：請採用 **高端私人銀行編輯雜誌風格（Warm Ivory 暖象牙米白底色 #FAF9F5、深石油藍 #1F4E5F 主色、炭黑字體、琥珀金與翠綠／深紅標籤作點綴）**。版面務求清爽留白、層次分明，善用 KPI 數據卡、橫向條形圖、對比矩陣、雙向策略卡片與因果流程圖，**切忌大段密密麻麻純文字**，每頁控制 3–4 個視覺焦點，並粗體突出關鍵數字與央行決定。",
            "**2. 語言與對象**：全份簡報必須使用 **自然流暢的香港繁體中文**，對象為 **香港渣打銀行客戶經理（RM）內部晨會及面談客戶參考**，語氣專業精煉、以**即時事件與央行博弈故事**為賣點（避免堆砌過多技術指標術語，亦嚴禁出現旅遊／留學／置業換匯等低端零售廢話）。",
            "**3. 嚴格合規紅線（零例外）**：(a) **100% 僅限純現貨外幣買賣（Spot FX）**，絕不可提及任何結構性產品、期權或衍生工具；(b) 所有溝通僅限內部晨會及面對面／電話傾談，絕不可提及任何即時通訊軟件推廣；(c) 所有美元與港元金額一律寫作 **USD / HKD**（切勿使用美元符號）；(d) 每頁底部必須保留頁尾字樣：**Standard Chartered | 僅限內部使用 Strictly for internal use only**。",
            f"**4. 建議 10 頁簡報架構（版本 A 精簡晨會版）**：Slide 1 晨間總覽＋4 大 KPI＋30 秒口播 3 大支柱 → Slide 2 過去 24H 3 大突發事件＋Top 3 Long/Short 策略 → Slide 3 渣打 CIO 官方 3M/12M 目標價速查表 → Slide 4 非美 9 隻貨幣強弱對比圖＋24H 驅動 → **Slide 5–7 今日 3 大焦點單頁（{focus_names}）**，各頁含走勢重點＋3 大事件賣點＋Long/Short 雙向策略 → Slide 8 全球 G8 央行政策矩陣與息差結論 → Slide 9 雙軸重大政經變局與跨資產傳導流程圖 → Slide 10 過去 48–72H 數據覆盤＋未來 7 日 HKT 重點財經日曆。（第六部分另有其餘 9 隻貨幣與商品完整檔案，可視需要加頁或作 RM 現場答問備忘。）",
        ],
        bg_hex=HEX_PETROL_BG, border_hex=HEX_PETROL, title_color=C_PETROL
    )

    # =========================================================================
    # SECTION 1: 晨會總覽、4 大市場錨點 KPI 與 30 秒口播重點（對應 Slide 1）
    # =========================================================================
    add_section_heading(doc, "第一部分", "晨會總覽、4 大市場錨點與 30 秒口播重點", "【建議設計為 Slide 1】上方放置 4 張大字體 KPI 卡片，下方以 3 欄卡片呈現晨會 30 秒必講 3 大支柱。")

    anc = market.get("anchors") or {}
    tr = market.get("us_treasury") or {}
    hk = market.get("hkma") or {}
    cm = market.get("commodities") or {}
    fr = market.get("macro_fred") or {}
    dxy, u10, vix, spx, gld = anc.get("DXY") or {}, anc.get("US10Y") or {}, cm.get("VIX") or {}, cm.get("SP500") or {}, cm.get("Gold") or {}

    kpi_rows = [
        ("DXY 美元指數", f"{dxy.get('spot', 0):.2f}", f"24h {fmt_pct(dxy.get('c1'))} / 5日 {fmt_pct(dxy.get('c5'))}", "**渣打官方 3M 目標 102.70 / 12M 目標 99.50**"),
        ("美國 10Y 名目與實質息", f"{u10.get('spot', 0):.2f}%", f"2s10s {'+' if (tr.get('s2s10_bp') or 0)>=0 else ''}{tr.get('s2s10_bp', '--')} bp", f"2Y **{tr.get('y2', '--')}%** · 10Y TIPS 實質息 **{fr.get('real10y', '--')}%**"),
        ("香港 1M HIBOR 港元拆息", f"{float(hk.get('hibor_1m', 0)):.3f}%", f"金管局 {hk.get('date', '')}", f"隔夜 O/N **{hk.get('hibor_on', '--')}%** · 銀行體系總結餘 **HKD {hk.get('balance_hkd_m', '--')}M**"),
        ("黃金與環球風險情緒", f"USD {gld.get('spot', 0):,.2f}", f"VIX {vix.get('spot', '--')}", f"10Y 通脹預期 BEI **{fr.get('bei10y', '--')}%** · 標普 500 **{int(round(spx.get('spot', 0)))}**"),
    ]
    add_styled_table(doc, ["核心市場錨點", "最新讀數", "短線變動 / 曲線", "關鍵背景與渣打官方基準"], kpi_rows, col_widths=[1.65, 1.15, 1.45, 2.65], right_cols=(1,), rich_cols=(3,))

    pillars = cov.get("rm_briefing_pillars") or [cov.get("rm_briefing_summary", "")]
    add_callout_box(
        doc,
        "🎙️ 今日內部晨會 30 秒口播 3 大支柱（RM 必記核心話術）",
        [f"**重點 0{i}｜**{p}" for i, p in enumerate(pillars[:3], 1)],
        bg_hex=HEX_SURF, border_hex=HEX_PETROL, title_color=C_PETROL
    )

    sc_sum = cov.get("sc_house_summary") or []
    if sc_sum:
        add_sub_heading(doc, f"渣打 CIO 最新日報觀點撮要（{dn.get('date', '最新')}）")
        for b in sc_sum:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.18)
            p.paragraph_format.space_before = Pt(1.5)
            p.paragraph_format.space_after = Pt(2.5)
            p.paragraph_format.line_spacing = 1.18
            add_rich_runs(p, f"• {b}", size_pt=9.2, color=C_BODY, bold_color=C_INK)

    # =========================================================================
    # SECTION 2: 過去 24H 3 大突發事件 ＋ 今日 Top 3 Long / Short 策略（對應 Slide 2）
    # =========================================================================
    add_section_heading(doc, "第二部分", "過去 24 小時 3 大突發催化劑與今日 Top 3 Long / Short 策略", "【建議設計為 Slide 2】上半部 3 張新聞催化劑卡片（可配對應場景視覺元素），下半部 3 張綠／紅雙向策略卡。")

    cats = cov.get("live_catalysts") or []
    cat_rows = []
    for i, cat in enumerate(cats[:3], 1):
        cat_rows.append((
            (f"事件 0{i}\n{cat.get('tag', '')}", HEX_NEG_BG, C_NEG, True),
            (cat.get("ccy", ""), HEX_PETROL_BG, C_PETROL, True),
            f"**{strip_md(cat.get('event', ''))}**\n（建議配圖場景：{cat.get('photo_credit', '')}）",
            cat.get("impact", ""),
        ))
    add_styled_table(doc, ["標籤", "焦點貨幣", "即時突發事件與建議視覺畫面", "即時市場傳導與匯價影響"], cat_rows, col_widths=[0.95, 0.85, 2.55, 2.55], center_cols=(0, 1), rich_cols=(2, 3))

    add_sub_heading(doc, "今日 3 大高勝算雙向（Long / Short）純現貨焦點策略")
    idea_rows = []
    for idea in (cov.get("top_ideas") or [])[:3]:
        is_short = "SHORT" in str(idea.get("dir", "")).upper()
        idea_rows.append((
            (f"{idea.get('dir', '')} {idea.get('pair', '')}", HEX_NEG_BG if is_short else HEX_POS_BG, C_NEG if is_short else C_POS, True),
            idea.get("horizon", ""),
            (strip_md(idea.get("title", "")), None, C_INK, True),
            idea.get("desc", ""),
        ))
    add_styled_table(doc, ["雙向策略方向", "部署週期", "核心交易主題", "事件驅動理據與操作重點"], idea_rows, col_widths=[1.45, 0.85, 1.85, 2.75], center_cols=(0, 1), rich_cols=(3,))

    # =========================================================================
    # SECTION 3: 渣打 CIO 官方 House View 3M / 12M 目標價速查表（對應 Slide 3）
    # =========================================================================
    add_section_heading(doc, "第三部分", f"渣打 CIO 官方 House View 3M / 12M 目標價速查表（{tg_src} {tg_meta.get('date', '')}）", "【建議設計為 Slide 3】全頁清透數據表，以綠／紅／琥珀色標籤突顯「12M 實質升跌空間」與「渣打方向」。")

    order = ["DXY", "EUR", "GBP", "JPY", "AUD", "NZD", "CAD", "CHF", "SGD", "CNH", "Gold", "WTI"]
    sc_rows = []
    for k in order:
        if k not in tg_items:
            continue
        tg = tg_items[k]
        md = get_asset_market(market, k)
        pm = PAIR_META[k]
        dec = int(md.get("dec", 2))
        sp = f"USD {md['spot']:,.{dec}f}" if (md.get("spot") is not None and k in ("Gold", "WTI")) else (f"{md['spot']:.{dec}f}" if md.get("spot") is not None else "--")
        a = asset_by_key.get(k) or {}
        stance_zh = a.get("sc_table_stance") or tg.get("stance", "")
        imp = calc_implied_12m(k, md.get("spot"), tg.get("t12m"))
        dir_lbl, dir_bg, dir_col = get_sc_direction(k, stance_zh)
        imp_cell = (imp[1], None, C_POS if imp[0] > 0 else C_NEG, True) if imp else "--"
        sc_rows.append((
            (pm["pair"], None, C_INK, True),
            sp,
            (str(tg.get("t3m", "--")), None, C_PETROL, True),
            (str(tg.get("t12m", "--")), None, C_PETROL, True),
            imp_cell,
            (dir_lbl, dir_bg, dir_col, True),
            stance_zh,
        ))
    add_styled_table(
        doc,
        ["資產 / 貨幣對", "最新現價", "渣打 3M", "渣打 12M", "12M 空間", "渣打方向", "CIO 核心觀點重點（全繁體中文）"],
        sc_rows,
        col_widths=[1.05, 0.80, 0.68, 0.72, 0.80, 0.70, 2.15],
        right_cols=(1, 2, 3, 4),
        center_cols=(5,),
        rich_cols=(6,)
    )

    # =========================================================================
    # SECTION 4: 非美 9 隻貨幣強弱榜、CFTC 持倉與跨資產脈搏（對應 Slide 4）
    # =========================================================================
    add_section_heading(doc, "第四部分", "非美 9 隻貨幣強弱排行、24H 客觀驅動與跨資產脈搏", "【建議設計為 Slide 4】左側放置橫向升跌幅條形圖，右側放置 9 隻貨幣驅動與 CFTC 持倉精簡表。")

    lb = market.get("leaderboard") or []
    hbar_buf = render_hbar_png(lb)
    p_hb = doc.add_paragraph()
    p_hb.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_hb.paragraph_format.space_before = Pt(2)
    p_hb.paragraph_format.space_after = Pt(2)
    p_hb.add_run().add_picture(hbar_buf, width=Inches(5.8))
    p_hbc = doc.add_paragraph()
    p_hbc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_hbc.paragraph_format.space_before = Pt(0)
    p_hbc.paragraph_format.space_after = Pt(6)
    rhc = p_hbc.add_run("圖表：過去 24 小時非美 9 隻貨幣相對美元實質升跌幅排行（綠＝轉強，紅＝走弱）")
    set_run_font(rhc, size_pt=8.2, color=C_MUTED)

    cot_map = {c.get("ccy"): c.get("net") for c in (market.get("cot") or [])}
    s1_drv = analysis.get("slide1_drivers") or {}
    lb_rows = []
    for it in lb:
        ccy = it.get("ccy", "")
        md = (market.get("fx") or {}).get(ccy) or {}
        dec = int(md.get("dec", 4))
        sp = f"{md['spot']:.{dec}f}" if md.get("spot") is not None else "--"
        d1, d5 = it.get("d1_true"), it.get("d5_true")
        net = cot_map.get(ccy)
        cot_s = f"{'+' if net > 0 else ''}{net:,}" if isinstance(net, (int, float)) else "N/A"
        lb_rows.append((
            (ccy, None, C_INK, True),
            sp,
            (fmt_pct(d1), None, C_POS if (d1 or 0) >= 0 else C_NEG, True),
            (fmt_pct(d5), None, C_POS if (d5 or 0) >= 0 else C_NEG, False),
            cot_s,
            s1_drv.get(ccy, ""),
        ))
    add_styled_table(
        doc,
        ["貨幣", "最新現價", "1日實質", "5日實質", "CFTC 淨倉", "過去 24 小時客觀市場驅動事件"],
        lb_rows,
        col_widths=[0.55, 0.72, 0.68, 0.68, 0.82, 3.45],
        right_cols=(1, 2, 3, 4),
        rich_cols=(5,)
    )

    xm = market.get("cross_macro") or {}
    xm_rows = [
        ("AUD/NZD 澳紐交叉盤", f"{(xm.get('AUDNZD') or {}).get('spot', '--')}", fmt_pct((xm.get('AUDNZD') or {}).get('c1')), "反映澳紐息差預期與紐元相對估值修復"),
        ("布蘭特原油 (Brent)", f"USD {(xm.get('Brent') or {}).get('spot', '--')}", fmt_pct((xm.get('Brent') or {}).get('c1')), "反映環球能源供給與通脹預期"),
        ("日經 225 指數", f"{(xm.get('Nikkei') or {}).get('spot', '--')}", fmt_pct((xm.get('Nikkei') or {}).get('c1')), "東京股匯聯動與日本加息風險偏好指標"),
        ("恒生指數 (HSI)", f"{(xm.get('HSI') or {}).get('spot', '--')}", fmt_pct((xm.get('HSI') or {}).get('c1')), "離岸人民幣與港股風險胃納指標"),
    ]
    add_styled_table(doc, ["跨資產觀察指標", "最新讀數", "24H 變動", "外匯市場參考意義"], xm_rows, col_widths=[1.65, 1.15, 0.90, 3.20], right_cols=(1, 2))

    # =========================================================================
    # SECTION 5: 今日 3 大焦點資產深度 RM 銷售單頁（對應 Slide 5–7）
    # =========================================================================
    doc.add_page_break()
    add_section_heading(
        doc,
        "第五部分",
        f"今日 3 大焦點資產深度 RM 銷售單頁（{focus_names}）",
        "【建議設計為 Slide 5、6、7，每隻資產獨立一頁】左側放走勢摘要與渣打 3M/12M 目標，右側放即時事件＋3 點 RM 銷售話術＋Long/Short 雙向操作卡。"
    )
    for idx_f, fk in enumerate(focus_keys, 1):
        add_asset_dossier_block(doc, asset_by_key[fk], market, tg_items, include_chart=True, badge_prefix=f"【建議 Slide {4 + idx_f} 焦點】")
        if idx_f < len(focus_keys):
            doc.add_page_break()

    # =========================================================================
    # SECTION 6: 其餘 9 隻核心貨幣與商品完整 RM 銷售戰術檔案（可按需加頁或 RM 備查）
    # =========================================================================
    doc.add_page_break()
    add_section_heading(
        doc,
        "第六部分",
        "其餘 9 隻核心貨幣與商品完整 RM 銷售戰術檔案（全資產覆蓋）",
        "【供 RM 現場答問備查，或按分行焦點挑選任意貨幣加入簡報】每隻均提供即時事件、3 點故事化賣點及 Long/Short 雙向純現貨策略。"
    )
    for ok in other_keys:
        add_asset_dossier_block(doc, asset_by_key[ok], market, tg_items, include_chart=False, badge_prefix="")

    # =========================================================================
    # SECTION 7: 全球主要央行政策矩陣與利率分化結論（對應 Slide 8）
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "第七部分", "全球主要央行政策矩陣與利率分化結論", "【建議設計為 Slide 8】上方呈現央行利率立場矩陣表（標色鷹派／按兵不動），下方 3 張卡片歸納資金流向結論。")

    tone_map = {
        "pos":  (HEX_POS_BG, C_POS),
        "neg":  (HEX_NEG_BG, C_NEG),
        "warn": (HEX_AMBER_BG, C_AMBER),
        "info": (HEX_PETROL_BG, C_PETROL),
    }
    cb_rows = []
    for r in (analysis.get("central_banks") or []):
        tbg, tfg = tone_map.get(r.get("stance_tone"), (HEX_SURF, C_MUTED))
        cb_rows.append((
            (r.get("bank", ""), None, C_INK, True),
            (r.get("rate", ""), None, C_INK, True),
            (r.get("stance", ""), tbg, tfg, True),
            r.get("macro_context", ""),
            r.get("pricing", ""),
            r.get("sc_implication", ""),
        ))
    add_styled_table(
        doc,
        ["央行", "現行利率", "近期立場", "最新通脹與經濟脈絡", "市場定價與前瞻", "渣打 CIO 觀點與匯率含義"],
        cb_rows,
        col_widths=[0.95, 0.72, 0.85, 1.48, 1.45, 1.45],
        right_cols=(1,),
        center_cols=(2,),
        rich_cols=(3, 4, 5)
    )

    add_callout_box(
        doc,
        "央行政策分歧與全球資金流向 3 大核心結論",
        [f"**結論 0{i}｜**{c}" for i, c in enumerate((analysis.get("cb_conclusions") or [])[:3], 1)],
        bg_hex=HEX_SURF, border_hex=HEX_PETROL, title_color=C_PETROL
    )

    # =========================================================================
    # SECTION 8: 最熱門重點市場事件深度解構與跨資產傳導（對應 Slide 9）
    # =========================================================================
    ht = analysis.get("hot_topics") or {}
    ht_events = ht.get("events") or []
    geo = analysis.get("geopolitics") or {}
    geo_events = geo.get("events") or []

    if ht_events:
        add_section_heading(
            doc,
            "第八部分",
            ht.get("section_title", "全球焦點事件與地緣動態"),
            ht.get("section_deck", "深度梳理地緣政治與關鍵產業政策變局，拆解跨資產外匯傳導鏈，助客戶經理精準掌握市場脈絡。")
        )
        for idx_e, ev in enumerate(ht_events[:2], 1):
            add_sub_heading(doc, f"焦點事件 0{idx_e}｜{ev.get('pill', '')}：{strip_md(ev.get('title', ''))}（{ev.get('meta', '')}）", accent_color=C_PETROL if idx_e == 1 else C_NEG)
            if ev.get("photo_credit"):
                pc = doc.add_paragraph()
                pc.paragraph_format.space_before = Pt(0)
                pc.paragraph_format.space_after = Pt(2)
                r_pc = pc.add_run(f"配圖場景：{ev['photo_credit']}")
                set_run_font(r_pc, size_pt=8.5, bold=True, color=C_MUTED)
            if ev.get("summary_quote"):
                clean_quote = ev["summary_quote"].replace("【RM 貼市核心結論】", "").strip()
                add_callout_box(doc, "市場核心觀點與溝通要點", [clean_quote], bg_hex=HEX_AMBER_BG, border_hex=HEX_AMBER, title_color=C_AMBER)
            tiers = ev.get("tiers") or {}
            for t_k in ["tier1_facts", "tier2_stakeholders", "tier3_transmission", "tier4_watchlist"]:
                t_obj = tiers.get(t_k) or {}
                if not t_obj:
                    continue
                p_th = doc.add_paragraph()
                p_th.paragraph_format.space_before = Pt(4)
                p_th.paragraph_format.space_after = Pt(2)
                r_th = p_th.add_run(f"【{t_obj.get('label', '')}】{t_obj.get('subtitle', '')}")
                set_run_font(r_th, size_pt=9.5, bold=True, color=C_PETROL)
                for pt in (t_obj.get("points") or []):
                    pb = doc.add_paragraph()
                    pb.paragraph_format.left_indent = Inches(0.18)
                    pb.paragraph_format.space_before = Pt(1.5)
                    pb.paragraph_format.space_after = Pt(2)
                    pb.paragraph_format.line_spacing = 1.16
                    add_rich_runs(pb, f"• {pt}", size_pt=9.1, color=C_BODY, bold_color=C_INK)
            geo_ev = geo_events[idx_e - 1] if idx_e <= len(geo_events) else {}
            imp_list = geo_ev.get("impacts") or []
            if imp_list:
                imp_rows = []
                for j, im in enumerate(imp_list[:3], 1):
                    imp_rows.append((
                        (f"傳導路徑 0{j}", HEX_PETROL_BG if j != 3 else HEX_AMBER_BG, C_PETROL if j != 3 else C_AMBER, True),
                        (strip_md(im.get("title", "")), None, C_INK, True),
                        im.get("text", ""),
                    ))
                add_styled_table(doc, ["傳導階段", "受影響資產 / 貨幣", "跨資產外匯傳導邏輯與 RM 切入點"], imp_rows, col_widths=[1.05, 1.65, 4.20], center_cols=(0,), rich_cols=(2,))
    else:
        add_section_heading(
            doc,
            "第八部分",
            geo.get("section_title", "重大政經事件與跨資產傳導"),
            f"【建議設計為 Slide 9】左右雙欄結構，每欄上方放新聞主題與 3 個關鍵進展，下方以箭咀流程圖展示 3 條資產傳導路徑。{geo.get('section_deck', '')}"
        )
        for idx_e, ev in enumerate((geo.get("events") or [])[:2], 1):
            add_sub_heading(doc, f"主線 0{idx_e}｜{ev.get('pill', '')}：{strip_md(ev.get('title', ''))}（{ev.get('meta', '')}）", accent_color=C_PETROL if idx_e == 1 else C_NEG)
            if ev.get("photo_credit"):
                pc = doc.add_paragraph()
                pc.paragraph_format.space_before = Pt(0)
                pc.paragraph_format.space_after = Pt(3)
                r_pc = pc.add_run(f"建議視覺配圖場景：{ev['photo_credit']}")
                set_run_font(r_pc, size_pt=8.5, bold=True, color=C_MUTED)
            for b in (ev.get("bullets") or [])[:3]:
                pb = doc.add_paragraph()
                pb.paragraph_format.left_indent = Inches(0.18)
                pb.paragraph_format.space_before = Pt(1.5)
                pb.paragraph_format.space_after = Pt(2)
                pb.paragraph_format.line_spacing = 1.16
                add_rich_runs(pb, f"• {b}", size_pt=9.1, color=C_BODY, bold_color=C_INK)
            imp_rows = []
            for j, im in enumerate((ev.get("impacts") or [])[:3], 1):
                imp_rows.append((
                    (f"傳導路徑 0{j}", HEX_PETROL_BG if j != 3 else HEX_AMBER_BG, C_PETROL if j != 3 else C_AMBER, True),
                    (strip_md(im.get("title", "")), None, C_INK, True),
                    im.get("text", ""),
                ))
            add_styled_table(doc, ["傳導階段", "受影響資產 / 貨幣", "跨資產傳導邏輯與 RM 切入點"], imp_rows, col_widths=[1.05, 1.65, 4.20], center_cols=(0,), rich_cols=(2,))

    # =========================================================================
    # SECTION 9: 過去 48–72H 數據覆盤 ＋ 未來 7 日重點財經日曆（對應 Slide 10）
    # =========================================================================
    cal = analysis.get("calendar") or {}
    add_section_heading(doc, "第九部分", "過去 48–72 小時宏觀數據覆盤與未來 7 日財經日曆（HKT）", f"【建議設計為 Slide 10】上下雙表排版，高重要性事件用深紅標籤標示。{cal.get('liquidity_note', '')}")

    add_sub_heading(doc, "一、過去 48–72 小時已公佈重磅宏觀數據覆盤")
    past_rows = []
    for e in (cal.get("past_48_72h") or []):
        hi = e.get("impact") == "高(紅)"
        past_rows.append((
            e.get("time", ""),
            (e.get("ccy", ""), None, C_INK, True),
            (e.get("impact", ""), HEX_NEG_BG if hi else HEX_AMBER_BG, C_NEG if hi else C_AMBER, True),
            (strip_md(e.get("event", "")), None, C_INK, True),
            e.get("values", ""),
            e.get("impact_note", ""),
        ))
    add_styled_table(doc, ["時間 (HKT)", "貨幣", "重要度", "指標 / 事件", "實際 / 預期 / 前值", "市場解讀與匯市反應"], past_rows, col_widths=[0.95, 0.50, 0.62, 1.38, 1.35, 2.10], center_cols=(1, 2), rich_cols=(5,))

    add_sub_heading(doc, "二、未來 7 日重點財經事件日曆（全香港時間 HKT）")
    next_rows = []
    for e in (cal.get("next_7d") or []):
        hi = e.get("impact") == "高(紅)"
        next_rows.append((
            e.get("time", ""),
            (e.get("ccy", ""), None, C_INK, True),
            (e.get("impact", ""), HEX_NEG_BG if hi else HEX_AMBER_BG, C_NEG if hi else C_AMBER, True),
            (strip_md(e.get("event", "")), None, C_INK, True),
            e.get("values", ""),
            e.get("watch_note", ""),
        ))
    add_styled_table(doc, ["時間 (HKT)", "貨幣", "重要度", "焦點數據 / 央行事件", "市場預期 / 前值", "RM 預先部署觀察重點"], next_rows, col_widths=[0.95, 0.50, 0.62, 1.38, 1.35, 2.10], center_cols=(1, 2), rich_cols=(5,))

    # =========================================================================
    # APPENDIX: ONE-CLICK NOTEBOOKLM / GEMINI PROMPT
    # =========================================================================
    add_callout_box(
        doc,
        "📋 附錄：NotebookLM / Gemini 簡報生成專用提示詞（上傳本文件後可直接複製貼上）",
        [
            "「請根據已上傳的渣打香港財資專員每日外匯晨會底稿，設計一份 **10 頁高質感私人銀行編輯風格簡報（16:9 寬螢幕）**，全份使用**香港繁體中文**，對象為**香港銀行客戶經理（RM）內部晨會**。視覺採用 Warm Ivory 暖象牙底色（#FAF9F5）、深石油藍（#1F4E5F）主色與白底卡片，每頁保持充足留白、大字體標示核心數字與方向標籤，多用 KPI 卡片、比較表、條形圖及因果傳導圖，避免大段純文字。請嚴格按照文件內建議的 Slide 1 至 Slide 10 架構編排，所有策略僅限純現貨外幣買賣（Spot FX），切勿提及任何結構性產品、期權或即時通訊軟件，所有美元金額寫作 USD，並於每頁頁尾加上 Standard Chartered | 僅限內部使用 Strictly for internal use only。」"
        ],
        bg_hex=HEX_AMBER_BG, border_hex=HEX_AMBER, title_color=C_AMBER
    )

    # Compliance self-audit across all paragraphs and table cells
    all_text_parts = [p.text for p in doc.paragraphs]
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                all_text_parts.append(cell.text)
    full_text = "\n".join(all_text_parts)

    bad_hits = [w for w in FORBIDDEN_TERMS if re.search(re.escape(w), full_text, re.I)]
    if "$" in full_text:
        bad_hits.append("LITERAL_DOLLAR_SIGN($)")
    if bad_hits:
        print("COMPLIANCE_FAIL:", bad_hits, file=sys.stderr)
        sys.exit(2)

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    doc.save(out_path)
    sz = os.path.getsize(out_path)
    print(f"DOCX_BUILT_OK: {out_path} ({sz:,} bytes) | sections=9+appendix | focus={','.join(focus_keys)} | total_assets={len(assets)} | tables={len(doc.tables)} | compliance=PASS")

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--market", required=True)
    ap.add_argument("--analysis", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    with open(args.market, encoding="utf-8") as f:
        market = json.load(f)
    with open(args.analysis, encoding="utf-8") as f:
        analysis = json.load(f)
    build_docx(market, analysis, args.out)
