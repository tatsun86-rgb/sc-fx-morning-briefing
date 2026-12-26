#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Compile market_data.json + analysis.json into a 10-slide Warm Ivory Editorial PowerPoint (.pptx) for SC HK RM morning briefings (Version A)."""
import argparse, base64, io, json, os, re, ssl, sys, urllib.parse, urllib.request
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

FORBIDDEN = re.compile(r"\b(DCI|Accumulator|Decumulator|ELN|FX\s*Option|WhatsApp|WeChat)\b|雙貨幣|累沽|累購|外匯期權|微信", re.I)
BAD_IMG = re.compile(r"(investinglive\.com|forexlive\.com|og-image|discover-96|neutral-line|fxsstatic\.com/images/i/[A-Z]{6}\.png|\.svg)", re.I)

SSL_CTX = ssl.create_default_context()
SSL_CTX.check_hostname = False
SSL_CTX.verify_mode = ssl.CERT_NONE
HDR_WIKI = {"User-Agent": "SCFXBriefingBot/1.0 (https://example.org; internal research)"}
HDR_WEB = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}

# Palette (Locked Warm Ivory Editorial Light Mode)
C_BG      = RGBColor(0xFA, 0xF9, 0xF5)
C_CARD    = RGBColor(0xFF, 0xFF, 0xFF)
C_SURF    = RGBColor(0xF1, 0xEF, 0xE8)
C_ZEBRA   = RGBColor(0xFC, 0xFB, 0xF7)
C_BORDER  = RGBColor(0xDE, 0xDA, 0xD0)
C_INK     = RGBColor(0x17, 0x18, 0x1A)
C_BODY    = RGBColor(0x2B, 0x2D, 0x30)
C_MUTED   = RGBColor(0x56, 0x58, 0x5C)
C_PETROL  = RGBColor(0x1F, 0x4E, 0x5F)
C_PETROL_BG = RGBColor(0xE6, 0xEF, 0xF2)
C_AMBER   = RGBColor(0xF2, 0xB7, 0x05)
C_AMBER_BG = RGBColor(0xFF, 0xF8, 0xE6)
C_AMBER_BD = RGBColor(0xEC, 0xD6, 0x9D)
C_TERT    = RGBColor(0x78, 0x50, 0x08)
C_POS     = RGBColor(0x2B, 0x6E, 0x52)
C_POS_BG  = RGBColor(0xE7, 0xF3, 0xED)
C_NEG     = RGBColor(0xB4, 0x23, 0x18)
C_NEG_BG  = RGBColor(0xFB, 0xEA, 0xE8)
C_WHITE   = RGBColor(0xFF, 0xFF, 0xFF)

FONT_HEAD = "Microsoft JhengHei"
FONT_BODY = "Microsoft JhengHei"

PAIR_META = {
    "DXY":  {"code": "DXY",     "zh": "美元指數",   "inv": False},
    "EUR":  {"code": "EUR/USD", "zh": "歐元",       "inv": False},
    "GBP":  {"code": "GBP/USD", "zh": "英鎊",       "inv": False},
    "JPY":  {"code": "USD/JPY", "zh": "日圓",       "inv": True},
    "AUD":  {"code": "AUD/USD", "zh": "澳元",       "inv": False},
    "NZD":  {"code": "NZD/USD", "zh": "紐元",       "inv": False},
    "CAD":  {"code": "USD/CAD", "zh": "加元",       "inv": True},
    "CHF":  {"code": "USD/CHF", "zh": "瑞郎",       "inv": True},
    "SGD":  {"code": "USD/SGD", "zh": "星元",       "inv": True},
    "CNH":  {"code": "USD/CNH", "zh": "離岸人民幣", "inv": True},
    "Gold": {"code": "XAU/USD", "zh": "黃金",       "inv": False},
    "WTI":  {"code": "WTI",     "zh": "紐約期油",   "inv": False},
}

THEME_PHOTOS = {
    "ueda": "https://upload.wikimedia.org/wikipedia/commons/b/be/BOJ_governor_Kazuo_Ueda_%28cropped%29.jpg",
    "boj": "https://thumb.wikimedia.org/wikipedia/commons/thumb/3/37/Bank_of_Japan_2010.jpg/960px-Bank_of_Japan_2010.jpg",
    "fed_warsh": "https://thumb.wikimedia.org/wikipedia/commons/thumb/3/3e/Official_portrait_of_Kevin_M._Warsh_%28cropped%292.jpg/960px-Official_portrait_of_Kevin_M._Warsh_%28cropped%292.jpg",
    "us_treasury": "https://thumb.wikimedia.org/wikipedia/commons/thumb/e/eb/U.S._Treasury_Building_and_Albert_Gallatin_Statue.jpg/960px-U.S._Treasury_Building_and_Albert_Gallatin_Statue.jpg",
    "oil_storage": "https://thumb.wikimedia.org/wikipedia/commons/thumb/f/f4/US_Strategic_Petroleum_Reserve.webp/960px-US_Strategic_Petroleum_Reserve.webp",
    "semiconductor": "https://upload.wikimedia.org/wikipedia/commons/f/ff/ICC_2008_Poland_Silicon_Wafer_1_edit.png",
    "pboc": "https://thumb.wikimedia.org/wikipedia/commons/thumb/4/4a/Beijing_PBC_NewHQ.jpg/960px-Beijing_PBC_NewHQ.jpg",
    "ecb_lagarde": "https://thumb.wikimedia.org/wikipedia/commons/thumb/d/d6/Lagarde_ECB_Portrait_2019.jpg/960px-Lagarde_ECB_Portrait_2019.jpg",
    "boe": "https://thumb.wikimedia.org/wikipedia/commons/thumb/7/71/Bank-of-England.jpg/960px-Bank-of-England.jpg",
    "gold": "https://upload.wikimedia.org/wikipedia/commons/6/6d/Us_gold_reserves.png",
    "trade": "https://thumb.wikimedia.org/wikipedia/commons/thumb/1/1c/MAERSK_MC_KINNEY_M%C3%96LLER_%26_MARSEILLE_MAERSK_%2848694054418%29.jpg/960px-MAERSK_MC_KINNEY_M%C3%96LLER_%26_MARSEILLE_MAERSK_%2848694054418%29.jpg",
    "nyse": "https://thumb.wikimedia.org/wikipedia/commons/thumb/7/78/New_York_Stock_Exchange_Facade_2015.jpg/960px-New_York_Stock_Exchange_Facade_2015.jpg",
}

def sanitize(obj):
    if isinstance(obj, str):
        return obj.replace("$", "USD ")
    if isinstance(obj, list):
        return [sanitize(x) for x in obj]
    if isinstance(obj, dict):
        return {k: sanitize(v) for k, v in obj.items()}
    return obj

def strip_md(s):
    return re.sub(r"\*\*(.+?)\*\*", r"\1", str(s or ""))

def get_pil_font(size, bold=False):
    cands = (
        ["/usr/share/fonts/opentype/noto/NotoSerifCJK-Bold.ttc", "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"]
        if bold else
        ["/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"]
    )
    for fp in cands:
        if os.path.exists(fp):
            try:
                return ImageFont.truetype(fp, size)
            except Exception:
                pass
    return ImageFont.load_default()

def fmt_pct(v):
    if v is None:
        return "--"
    n = float(v)
    return f"{'+' if n > 0 else ''}{n:.2f}%"

def get_asset_market(market, key):
    if key == "DXY":
        return (market.get("anchors") or {}).get("DXY") or {}
    if key in ("Gold", "WTI"):
        return (market.get("commodities") or {}).get(key) or {}
    return (market.get("fx") or {}).get(key) or {}

def fetch_photo_bytes(item, target_w=540, target_h=210):
    if not isinstance(item, dict):
        return None
    raw_bytes = None
    uri = item.get("photo_data_uri") or ""
    if uri.startswith("data:image/") and "," in uri:
        try:
            raw_bytes = base64.b64decode(uri.split(",", 1)[1])
        except Exception:
            raw_bytes = None
    if raw_bytes is None:
        urls = []
        pu = (item.get("photo_url") or "").strip()
        if pu and not BAD_IMG.search(pu):
            urls.append(pu)
        th = (item.get("photo_theme") or "").lower().strip()
        if th in THEME_PHOTOS:
            urls.append(THEME_PHOTOS[th])
        for u in urls:
            try:
                hdr = HDR_WIKI if "wikimedia.org" in u else HDR_WEB
                with urllib.request.urlopen(urllib.request.Request(u, headers=hdr), timeout=10, context=SSL_CTX) as r:
                    raw_bytes = r.read()
                if raw_bytes:
                    break
            except Exception:
                pass
    if not raw_bytes:
        return None
    try:
        im = Image.open(io.BytesIO(raw_bytes)).convert("RGB")
        iw, ih = im.size
        tr, ir = target_w / target_h, iw / ih
        if ir > tr:
            nw = int(ih * tr)
            left = (iw - nw) // 2
            im = im.crop((left, 0, left + nw, ih))
        else:
            nh = int(iw / tr)
            top = int((ih - nh) * 0.20)
            im = im.crop((0, top, iw, top + nh))
        im = im.resize((target_w, target_h), Image.Resampling.LANCZOS)
        buf = io.BytesIO()
        im.save(buf, format="JPEG", quality=82, optimize=True)
        buf.seek(0)
        return buf
    except Exception:
        return None

def render_hbar_png(labels, values, title="非美貨幣 1 日實質升跌幅對比 (%)"):
    W, H = 900, 620
    img = Image.new("RGB", (W, H), (255, 255, 255))
    dr = ImageDraw.Draw(img)
    f_title = get_pil_font(24, bold=True)
    f_sub = get_pil_font(16, bold=False)
    f_lbl = get_pil_font(20, bold=True)
    f_val = get_pil_font(18, bold=True)
    f_ax = get_pil_font(15, bold=False)

    dr.text((22, 16), title, fill=(23, 24, 26), font=f_title)
    dr.text((22, 48), "綠條代表相對美元轉強，紅條代表相對美元走弱", fill=(86, 88, 92), font=f_sub)
    if not labels:
        buf = io.BytesIO(); img.save(buf, format="PNG"); buf.seek(0); return buf

    padL, padR, padT, padB = 95, 110, 86, 44
    plotW, plotH = W - padL - padR, H - padT - padB
    has_neg = any(v < 0 for v in values)
    minV = min(-0.15, min(values)) * 1.22 if has_neg else 0.0
    maxV = max(0.15, max(values)) * 1.22
    x_of = lambda v: padL + (v - minV) / (maxV - minV) * plotW
    x0 = x_of(0.0)

    for g in range(5):
        val = minV + (maxV - minV) * (g / 4.0)
        x = x_of(val)
        dr.line([(x, padT), (x, H - padB)], fill=(230, 226, 214), width=2)
        txt = f"{val:.2f}%"
        tw = dr.textlength(txt, font=f_ax)
        dr.text((x - tw / 2, H - padB + 8), txt, fill=(86, 88, 92), font=f_ax)
    dr.line([(x0, padT), (x0, H - padB)], fill=(23, 24, 26), width=2)

    rowH = plotH / len(labels)
    barH = min(34, rowH * 0.56)
    for i, (lb, v) in enumerate(zip(labels, values)):
        yM = padT + (i + 0.5) * rowH
        xV = x_of(v)
        col = (43, 110, 82) if v >= 0 else (180, 35, 24)
        x1, x2 = min(x0, xV), max(x0, xV)
        if x2 - x1 < 4:
            x2 = x1 + 4
        dr.rectangle([x1, yM - barH / 2, x2, yM + barH / 2], fill=col)
        lw = dr.textlength(lb, font=f_lbl)
        dr.text((padL - 12 - lw, yM - 12), lb, fill=(23, 24, 26), font=f_lbl)
        vt = f"{'+' if v > 0 else ''}{v:.2f}%"
        vw = dr.textlength(vt, font=f_val)
        vx = xV + 8 if v >= 0 else xV - 8 - vw
        dr.text((vx, yM - 11), vt, fill=col, font=f_val)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf

def render_candlestick_png(md):
    W, H = 960, 620
    img = Image.new("RGB", (W, H), (255, 255, 255))
    dr = ImageDraw.Draw(img)
    ch = (md or {}).get("chart") or {}
    closes = ch.get("c") or []
    if len(closes) < 5:
        buf = io.BytesIO(); img.save(buf, format="PNG"); buf.seek(0); return buf

    dec = md.get("dec", 2)
    f_ax = get_pil_font(16, bold=False)
    f_tag = get_pil_font(16, bold=True)
    f_leg = get_pil_font(17, bold=True)

    # Top legend strip
    fmt = lambda v: f"{float(v):.{dec}f}" if v is not None else "--"
    lx = 16
    for txt, col in [
        (f"● 20天線: {fmt(md.get('sma20'))}", (216, 27, 96)),
        (f"● 50天線: {fmt(md.get('sma50'))}", (31, 78, 95)),
        (f"● 100天線: {fmt(md.get('sma100'))}", (217, 144, 0)),
        (f"● RSI(14): {md.get('rsi', '--')}", (109, 40, 217)),
    ]:
        dr.text((lx, 10), txt, fill=col, font=f_leg)
        lx += int(dr.textlength(txt, font=f_leg)) + 20

    padL, padR, padT, padB = 14, 108, 42, 34
    plotW = W - padL - padR
    usableH = H - padT - padB - 18
    p1T, p1H = padT, int(usableH * 0.72)
    p2T, p2H = p1T + p1H + 18, usableH - int(usableH * 0.72)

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

    # Grid & right-axis labels
    dr.rectangle([padL, p1T, W - padR, p1T + p1H], outline=(222, 218, 208), width=2)
    for g in range(4):
        val = pMin + (pMax - pMin) * (g / 3.0)
        y = y_p(val)
        dr.line([(padL, y), (W - padR, y)], fill=(236, 233, 225), width=1)
        dr.text((W - padR + 8, y - 9), f"{val:.{dec}f}", fill=(86, 88, 92), font=f_ax)

    # 20D high/low dashed lines
    for lv, col in [(md.get("high20"), (180, 35, 24)), (md.get("low20"), (43, 110, 82))]:
        if lv is not None:
            y = y_p(lv)
            for xx in range(padL, W - padR, 14):
                dr.line([(xx, y), (min(xx + 7, W - padR), y)], fill=col, width=2)

    # Candlesticks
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

    # Last price pill on axis
    lastC = closes[-1]
    yL = y_p(lastC)
    sCol = (43, 110, 82) if (md.get("c1") or 0) >= 0 else (180, 35, 24)
    dr.rectangle([W - padR + 2, yL - 13, W - 4, yL + 13], fill=sCol)
    dr.text((W - padR + 7, yL - 10), f"{lastC:.{dec}f}", fill=(255, 255, 255), font=f_tag)

    # Panel 2: RSI(14)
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
        dr.rectangle([W - padR + 2, yrL - 12, W - 24, yrL + 12], fill=(109, 40, 217))
        dr.text((W - padR + 8, yrL - 9), f"{lastR:.1f}", fill=(255, 255, 255), font=f_tag)

    # Date ticks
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

def add_rect(slide, x, y, w, h, fill=C_CARD, line=C_BORDER, line_pt=0.75, rounded=False):
    st = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(st, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line
        sh.line.width = Pt(line_pt)
    if rounded and sh.adjustments:
        sh.adjustments[0] = 0.04
    return sh

def add_badge(slide, x, y, w, h, text, bg=C_AMBER, fg=C_INK, pt=8.5, bold=True):
    sh = add_rect(slide, x, y, w, h, fill=bg, line=None, rounded=True)
    tf = sh.text_frame
    tf.word_wrap = False
    tf.margin_left = Inches(0.06); tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.01); tf.margin_bottom = Inches(0.01)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = strip_md(text)
    r.font.name = FONT_BODY
    r.font.size = Pt(pt)
    r.font.bold = bold
    r.font.color.rgb = fg
    return sh

def add_rich_runs(p, text, size=10, color=C_BODY, bold_color=C_INK, tag_color=C_PETROL, base_bold=False):
    s = str(text or "")
    # Parse 【tag】 and **bold** into native PowerPoint runs
    pattern = re.compile(r"(【[^】]+】|\*\*[^*]+\*\*)")
    pos = 0
    for m in pattern.finditer(s):
        if m.start() > pos:
            r = p.add_run()
            r.text = s[pos:m.start()]
            r.font.name = FONT_BODY
            r.font.size = Pt(size)
            r.font.bold = base_bold
            r.font.color.rgb = color
        tok = m.group(0)
        r = p.add_run()
        if tok.startswith("**") and tok.endswith("**"):
            r.text = tok[2:-2]
            r.font.bold = True
            r.font.color.rgb = bold_color
        else:
            r.text = tok
            r.font.bold = True
            r.font.color.rgb = tag_color
        r.font.name = FONT_BODY
        r.font.size = Pt(size)
        pos = m.end()
    if pos < len(s):
        r = p.add_run()
        r.text = s[pos:]
        r.font.name = FONT_BODY
        r.font.size = Pt(size)
        r.font.bold = base_bold
        r.font.color.rgb = color

def add_rich_box(slide, x, y, w, h, text, size=10, color=C_BODY, bold_color=C_INK, base_bold=False, align=PP_ALIGN.LEFT, line_spacing=1.18):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.03); tf.margin_right = Inches(0.03)
    tf.margin_top = Inches(0.02); tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = line_spacing
    add_rich_runs(p, text, size=size, color=color, bold_color=bold_color, base_bold=base_bold)
    return tb

def init_slide(prs, pill, section_idx, title, subtitle, ts_hkt, page_num, total_pages=10):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = C_BG

    # Top dossier bar
    add_badge(slide, 0.42, 0.22, 1.58, 0.26, pill, bg=C_AMBER, fg=C_INK, pt=8.5)
    add_rich_box(slide, 2.10, 0.22, 6.2, 0.26, f"資料基準：{ts_hkt}", size=8.5, color=C_MUTED)
    add_badge(slide, 9.15, 0.22, 2.35, 0.26, "Standard Chartered 內部專用", bg=C_PETROL_BG, fg=C_PETROL, pt=7.8)
    add_badge(slide, 11.58, 0.22, 1.33, 0.26, section_idx, bg=C_SURF, fg=C_PETROL, pt=8.5)
    add_rect(slide, 0.42, 0.54, 12.49, 0.02, fill=C_INK, line=None)

    # Slide Title + Deck
    add_rich_box(slide, 0.42, 0.59, 12.49, 0.39, strip_md(title), size=17.5, color=C_INK, base_bold=True)
    if subtitle:
        add_rich_box(slide, 0.42, 0.99, 12.49, 0.39, subtitle, size=9.1, color=C_PETROL, line_spacing=1.10)

    # Bottom compliance footer
    add_rect(slide, 0.42, 7.12, 12.49, 0.015, fill=C_BORDER, line=None)
    add_rich_box(slide, 0.42, 7.16, 10.6, 0.24, "Standard Chartered | 僅限內部使用 Strictly for internal use only · 僅限純現貨外幣買賣 (Spot FX)，不構成個人化投資要約。", size=7.8, color=C_MUTED)
    add_rich_box(slide, 11.75, 7.16, 1.16, 0.24, f"{page_num} / {total_pages}", size=8.5, color=C_PETROL, base_bold=True, align=PP_ALIGN.RIGHT)
    return slide

def set_cell(cell, text, size=8.5, color=C_BODY, bold=False, fill=None, align=PP_ALIGN.LEFT, rich=False):
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.06); cell.margin_right = Inches(0.06)
    cell.margin_top = Inches(0.03); cell.margin_bottom = Inches(0.03)
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = 1.08
    if rich:
        add_rich_runs(p, text, size=size, color=color, bold_color=C_INK, base_bold=bold)
    else:
        r = p.add_run()
        r.text = strip_md(text)
        r.font.name = FONT_BODY
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = color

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

def get_sc_badge_spec(key, stance_text):
    st = strip_md(stance_text)
    if key == "DXY": return "中線回落", C_NEG_BG, C_NEG
    if key == "WTI": return "看淡油價", C_NEG_BG, C_NEG
    if key == "Gold" or "中性" in st: return "中性配置", C_AMBER_BG, C_TERT
    if key in ("CHF", "SGD"): return "短穩中升", C_PETROL_BG, C_PETROL
    if key == "NZD": return "商品首選", C_POS_BG, C_POS
    if "看好" in st or "建設性" in st: return "中線看升", C_POS_BG, C_POS
    return "渣打觀點", C_PETROL_BG, C_PETROL

def build_pptx(market, analysis, out_path):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    ts_hkt = market.get("timestamp_hkt", "")
    cov = analysis.get("cover") or {}
    dn = ((market.get("sc_house_view") or {}).get("daily_navigator") or {})
    tg_meta = (((market.get("sc_house_view") or {}).get("targets") or {}).get("meta") or {})
    tg_items = (((market.get("sc_house_view") or {}).get("targets") or {}).get("items") or {})
    assets = analysis.get("assets") or []
    asset_by_key = {a["key"]: a for a in assets}

    # Pick top 3 focus assets from cover.top_ideas (deduped), fallback JPY/NZD/DXY
    focus_keys = []
    for idea in (cov.get("top_ideas") or []):
        k = idea.get("asset_key")
        if k in asset_by_key and k not in focus_keys:
            focus_keys.append(k)
    for fb in ("JPY", "NZD", "DXY", "Gold", "AUD"):
        if len(focus_keys) >= 3:
            break
        if fb in asset_by_key and fb not in focus_keys:
            focus_keys.append(fb)
    focus_keys = focus_keys[:3]

    # =========================================================================
    # SLIDE 1: 晨間總覽 — 頭條 + 4 大市場錨點 + 晨會 30 秒 3 大重點
    # =========================================================================
    s1 = init_slide(prs, "MARKET BRIEFING", "00 / 晨間總覽", cov.get("headline", "全球外匯與市場動態每日簡報"), cov.get("subheadline", ""), ts_hkt, 1)

    anc = market.get("anchors") or {}
    tr = market.get("us_treasury") or {}
    hk = market.get("hkma") or {}
    cm = market.get("commodities") or {}
    fr = market.get("macro_fred") or {}
    dxy, u10, vix, spx, gld = anc.get("DXY") or {}, anc.get("US10Y") or {}, cm.get("VIX") or {}, cm.get("SP500") or {}, cm.get("Gold") or {}

    kpis = [
        ("DXY 美元指數", f"{dxy.get('spot', 0):.2f}", f"{fmt_pct(dxy.get('c1'))} 24h", f"5日 {fmt_pct(dxy.get('c5'))} · **渣打 3M 102.70 / 12M 99.50**", (dxy.get("c1") or 0) >= 0),
        ("美國 10Y 名目 / 實質息", f"{u10.get('spot', 0):.2f}%", f"2s10s {'+' if (tr.get('s2s10_bp') or 0)>=0 else ''}{tr.get('s2s10_bp', '--')}bp", f"2Y **{tr.get('y2', '--')}%** · 10Y TIPS 實質息 **{fr.get('real10y', '--')}%**", None),
        ("香港 1M HIBOR 拆息", f"{float(hk.get('hibor_1m', 0)):.3f}%", f"金管局 {hk.get('date', '')}", f"隔夜 O/N **{hk.get('hibor_on', '--')}%** · 總結餘 **HKD {hk.get('balance_hkd_m', '--')}M**", None),
        ("黃金與風險情緒", f"USD {gld.get('spot', 0):,.2f}", f"VIX {vix.get('spot', '--')}", f"10Y 通脹預期 **{fr.get('bei10y', '--')}%** · 標普 **{int(round(spx.get('spot', 0)))}**", None),
    ]
    for i, (lbl, val, pill_txt, sub_txt, pos_flag) in enumerate(kpis):
        x = 0.42 + i * 3.16
        add_rect(s1, x, 1.56, 3.01, 1.48, fill=C_CARD, line=C_BORDER, rounded=True)
        add_rect(s1, x, 1.56, 3.01, 0.06, fill=C_PETROL if i % 2 == 0 else C_AMBER, line=None)
        add_rich_box(s1, x + 0.12, 1.68, 1.85, 0.25, lbl, size=9, color=C_MUTED, base_bold=True)
        p_bg, p_fg = (C_POS_BG, C_POS) if pos_flag is True else ((C_NEG_BG, C_NEG) if pos_flag is False else (C_PETROL_BG, C_PETROL))
        add_badge(s1, x + 1.98, 1.67, 0.92, 0.24, pill_txt, bg=p_bg, fg=p_fg, pt=7.8)
        add_rich_box(s1, x + 0.12, 1.98, 2.78, 0.46, val, size=22, color=C_INK, base_bold=True)
        add_rich_box(s1, x + 0.12, 2.52, 2.78, 0.42, sub_txt, size=8.8, color=C_MUTED)

    # Morning 30-sec 3 pillars card
    add_rect(s1, 0.42, 3.24, 12.49, 3.68, fill=C_CARD, line=C_BORDER, rounded=True)
    add_rect(s1, 0.42, 3.24, 0.09, 3.68, fill=C_PETROL, line=None)
    add_badge(s1, 0.65, 3.40, 1.75, 0.28, "🎙️ 晨會 30 秒口播", bg=C_PETROL, fg=C_WHITE, pt=9)
    add_rich_box(s1, 2.52, 3.40, 7.5, 0.28, "今日內部晨會 3 大重點速讀（粗體標示關鍵數字與渣打方向）", size=12, color=C_INK, base_bold=True)
    add_badge(s1, 10.60, 3.40, 2.10, 0.28, f"渣打日報 {dn.get('date', '最新')}", bg=C_SURF, fg=C_PETROL, pt=8.5)
    add_rect(s1, 0.65, 3.78, 12.05, 0.015, fill=C_BORDER, line=None)

    pillars = cov.get("rm_briefing_pillars") or [cov.get("rm_briefing_summary", "")]
    for i, pil in enumerate(pillars[:3]):
        px = 0.65 + i * 4.08
        add_rect(s1, px, 3.96, 3.88, 2.74, fill=C_BG, line=C_BORDER, rounded=True)
        add_badge(s1, px + 0.14, 4.10, 0.48, 0.28, f"0{i+1}", bg=C_PETROL, fg=C_WHITE, pt=10)
        add_rich_box(s1, px + 0.14, 4.48, 3.60, 2.10, pil, size=11.2, color=C_BODY, bold_color=C_INK, line_spacing=1.32)

    # =========================================================================
    # SLIDE 2: 即時 3 大突發事件（配真實相片）+ 今日 Top 3 Long / Short 策略
    # =========================================================================
    s2 = init_slide(prs, "LIVE CATALYSTS", "01 / 事件與策略", "即時突發事件實景與今日 3 大 Long / Short 純現貨焦點", "上半部呈現過去 24 小時核心新聞實景與即時傳導，下半部列出今日最鮮明雙向純現貨部署方向。", ts_hkt, 2)

    cats = cov.get("live_catalysts") or []
    for i, cat in enumerate(cats[:3]):
        cx = 0.42 + i * 4.22
        add_rect(s2, cx, 1.40, 4.05, 3.12, fill=C_AMBER_BG, line=C_AMBER_BD, rounded=True)
        pbuf = fetch_photo_bytes(cat, target_w=540, target_h=210)
        if pbuf:
            s2.shapes.add_picture(pbuf, Inches(cx + 0.02), Inches(1.42), width=Inches(4.01), height=Inches(1.46))
        add_badge(s2, cx + 0.10, 1.50, 1.15, 0.24, cat.get("tag", "即時消息"), bg=C_NEG, fg=C_WHITE, pt=7.8)
        add_badge(s2, cx + 2.76, 1.50, 1.18, 0.24, cat.get("ccy", "FX"), bg=C_PETROL_BG, fg=C_PETROL, pt=7.8)
        if cat.get("photo_credit"):
            add_rich_box(s2, cx + 0.08, 2.66, 3.88, 0.20, cat["photo_credit"], size=6.8, color=C_WHITE, align=PP_ALIGN.RIGHT)
        add_rich_box(s2, cx + 0.12, 2.94, 3.81, 0.68, strip_md(cat.get("event", "")), size=10, color=C_INK, base_bold=True, line_spacing=1.18)
        add_rich_box(s2, cx + 0.12, 3.64, 3.81, 0.80, f"**→ 即時影響：**{cat.get('impact', '')}", size=9.2, color=C_PETROL, bold_color=C_INK, line_spacing=1.18)

    # Bottom Top 3 Long / Short strip
    add_rect(s2, 0.42, 4.68, 12.49, 2.30, fill=C_CARD, line=C_BORDER, rounded=True)
    add_rect(s2, 0.42, 4.68, 0.09, 2.30, fill=C_POS, line=None)
    add_badge(s2, 0.62, 4.80, 1.85, 0.26, "LONG / SHORT 焦點", bg=C_POS, fg=C_WHITE, pt=8.5)
    add_rich_box(s2, 2.58, 4.80, 8.5, 0.26, "今日 3 大高勝算雙向純現貨策略（覆蓋直盤與相對價值交叉盤）", size=11, color=C_INK, base_bold=True)

    for i, idea in enumerate((cov.get("top_ideas") or [])[:3]):
        ix = 0.62 + i * 4.10
        is_short = "SHORT" in str(idea.get("dir", "")).upper()
        add_rect(s2, ix, 5.16, 3.92, 1.68, fill=C_BG, line=C_BORDER, rounded=True)
        add_rect(s2, ix, 5.16, 0.07, 1.68, fill=C_NEG if is_short else C_POS, line=None)
        add_badge(s2, ix + 0.14, 5.26, 2.50, 0.25, f"{idea.get('dir', '')} {idea.get('pair', '')}", bg=C_NEG if is_short else C_POS, fg=C_WHITE, pt=7.4)
        add_badge(s2, ix + 2.70, 5.26, 1.12, 0.25, idea.get("horizon", ""), bg=C_PETROL_BG, fg=C_PETROL, pt=7.2)
        add_rich_box(s2, ix + 0.14, 5.58, 3.66, 0.42, strip_md(idea.get("title", "")), size=9.8, color=C_INK, base_bold=True, line_spacing=1.15)
        add_rich_box(s2, ix + 0.14, 6.02, 3.66, 0.76, idea.get("desc", ""), size=8.9, color=C_BODY, line_spacing=1.18)

    # =========================================================================
    # SLIDE 3: 渣打 CIO 官方 House View 3M / 12M 目標價速查表
    # =========================================================================
    tg_src = str(tg_meta.get("source") or "渣打全球市場展望").replace("SC Global Market Outlook", "渣打全球市場展望")
    s3 = init_slide(prs, "SC HOUSE VIEW", "02 / 官方目標表", f"渣打 CIO 官方 House View 3M / 12M 目標價速查表（{tg_src} {tg_meta.get('date', '')}）", "「12M 空間」已按對應外幣或資產實質升跌方向換算；全繁體中文立場並標粗核心觀點。", ts_hkt, 3)

    order = ["DXY", "EUR", "GBP", "JPY", "AUD", "NZD", "CAD", "CHF", "SGD", "CNH", "Gold", "WTI"]
    rows_data = [k for k in order if k in tg_items]
    tbl_sh = s3.shapes.add_table(len(rows_data) + 1, 7, Inches(0.42), Inches(1.40), Inches(12.49), Inches(5.55))
    tbl = tbl_sh.table
    col_w = [1.85, 1.25, 1.15, 1.15, 1.30, 1.15, 4.64]
    for ci, w in enumerate(col_w):
        tbl.columns[ci].width = Inches(w)

    headers = ["資產 / 貨幣對", "最新現價", "渣打 3M 目標", "渣打 12M 目標", "12M 空間", "渣打方向", "CIO 核心觀點重點"]
    for ci, h in enumerate(headers):
        al = PP_ALIGN.RIGHT if ci in (1, 2, 3, 4) else (PP_ALIGN.CENTER if ci == 5 else PP_ALIGN.LEFT)
        set_cell(tbl.cell(0, ci), h, size=9, color=C_WHITE, bold=True, fill=C_PETROL, align=al)

    for ri, k in enumerate(rows_data, start=1):
        tg = tg_items[k]
        md = get_asset_market(market, k)
        pm = PAIR_META[k]
        dec = md.get("dec", 2)
        sp = f"USD {md['spot']:.{dec}f}" if (md.get("spot") is not None and k in ("Gold", "WTI")) else (f"{md['spot']:.{dec}f}" if md.get("spot") is not None else "--")
        a = asset_by_key.get(k) or {}
        stance_zh = a.get("sc_table_stance") or tg.get("stance", "")
        imp = calc_implied_12m(k, md.get("spot"), tg.get("t12m"))
        bdg_lbl, bdg_bg, bdg_fg = get_sc_badge_spec(k, stance_zh)
        rbg = C_CARD if ri % 2 == 1 else C_ZEBRA

        set_cell(tbl.cell(ri, 0), f"**{pm['code']}** {pm['zh']}", size=8.8, color=C_MUTED, fill=rbg, rich=True)
        set_cell(tbl.cell(ri, 1), sp, size=8.8, color=C_INK, bold=True, fill=rbg, align=PP_ALIGN.RIGHT)
        set_cell(tbl.cell(ri, 2), tg.get("t3m", "--"), size=8.8, color=C_INK, bold=True, fill=C_SURF, align=PP_ALIGN.RIGHT)
        set_cell(tbl.cell(ri, 3), tg.get("t12m", "--"), size=8.8, color=C_PETROL, bold=True, fill=C_PETROL_BG, align=PP_ALIGN.RIGHT)
        if imp:
            set_cell(tbl.cell(ri, 4), imp[1], size=8.6, color=C_POS if imp[0] >= 0 else C_NEG, bold=True, fill=C_POS_BG if imp[0] >= 0 else C_NEG_BG, align=PP_ALIGN.RIGHT)
        else:
            set_cell(tbl.cell(ri, 4), "--", size=8.6, color=C_MUTED, fill=rbg, align=PP_ALIGN.RIGHT)
        set_cell(tbl.cell(ri, 5), bdg_lbl, size=8.3, color=bdg_fg, bold=True, fill=bdg_bg, align=PP_ALIGN.CENTER)
        set_cell(tbl.cell(ri, 6), stance_zh, size=8.6, color=C_BODY, fill=rbg, rich=True)

    # =========================================================================
    # SLIDE 4: 全球九大非美貨幣 24H 實質強弱排行 + 跨資產宏觀晴雨表
    # =========================================================================
    s4 = init_slide(prs, "FX MATRIX", "03 / 匯市強弱", "全球九大非美貨幣實質強弱一覽與跨資產宏觀晴雨表", "已換算間接報價（× -1）反映外幣實質升跌幅；右欄列出過去 24 小時客觀即時事件驅動。", ts_hkt, 4)

    lb = list(market.get("leaderboard") or [])
    lb.sort(key=lambda r: r.get("d1_true", 0), reverse=True)
    drivers = analysis.get("slide1_drivers") or {}

    t4_sh = s4.shapes.add_table(len(lb) + 1, 6, Inches(0.42), Inches(1.42), Inches(7.78), Inches(4.52))
    t4 = t4_sh.table
    for ci, w in enumerate([0.42, 1.15, 0.88, 0.85, 0.85, 3.63]):
        t4.columns[ci].width = Inches(w)
    for ci, h in enumerate(["排", "貨幣", "現價", "1D實質", "5D實質", "過去 24H 即時事件與驅動"]):
        set_cell(t4.cell(0, ci), h, size=8.5, color=C_WHITE, bold=True, fill=C_PETROL, align=PP_ALIGN.RIGHT if ci in (2, 3, 4) else PP_ALIGN.LEFT)
    for ri, r in enumerate(lb, start=1):
        rbg = C_CARD if ri % 2 == 1 else C_ZEBRA
        d1, d5 = r.get("d1_true", 0), r.get("d5_true", 0)
        set_cell(t4.cell(ri, 0), f"#{ri}", size=8.3, color=C_MUTED, bold=True, fill=rbg)
        set_cell(t4.cell(ri, 1), f"**{r['ccy']}** {r['pair']}", size=8.2, color=C_MUTED, fill=rbg, rich=True)
        set_cell(t4.cell(ri, 2), f"{r['spot']:.{r['dec']}f}", size=8.4, color=C_INK, bold=True, fill=rbg, align=PP_ALIGN.RIGHT)
        set_cell(t4.cell(ri, 3), fmt_pct(d1), size=8.3, color=C_POS if d1 >= 0 else C_NEG, bold=True, fill=C_POS_BG if d1 >= 0 else C_NEG_BG, align=PP_ALIGN.RIGHT)
        set_cell(t4.cell(ri, 4), fmt_pct(d5), size=8.3, color=C_POS if d5 >= 0 else C_NEG, bold=True, fill=C_POS_BG if d5 >= 0 else C_NEG_BG, align=PP_ALIGN.RIGHT)
        set_cell(t4.cell(ri, 5), drivers.get(r["ccy"], ""), size=8.2, color=C_BODY, fill=rbg, rich=True)

    # Right bar chart
    add_rect(s4, 8.38, 1.42, 4.53, 4.52, fill=C_CARD, line=C_BORDER, rounded=True)
    hbar_buf = render_hbar_png([r["ccy"] for r in lb], [r.get("d1_true", 0) for r in lb])
    s4.shapes.add_picture(hbar_buf, Inches(8.46), Inches(1.52), width=Inches(4.36), height=Inches(4.30))

    # Bottom 3 compact meta cards (HKD Crosses / CFTC COT / Cross-Asset Macro)
    hkd_str = " ｜ ".join(f"**{k}** {float(v):.4f}" for k, v in (market.get("hkd_crosses") or {}).items())
    cot_str = " ｜ ".join(f"**{c['ccy']}** {'+' if c['net']>=0 else ''}{c['net']:,}" for c in (market.get("cot") or [])[:6])
    xm = market.get("cross_macro") or {}
    xm_parts = []
    if fr.get("real10y") is not None: xm_parts.append(f"**10Y Real** {fr['real10y']:.2f}%")
    if fr.get("bei10y") is not None: xm_parts.append(f"**10Y BEI** {fr['bei10y']:.2f}%")
    if xm.get("AUDNZD"): xm_parts.append(f"**AUD/NZD** {xm['AUDNZD']['spot']:.4f}")
    if xm.get("Brent"): xm_parts.append(f"**Brent** USD {xm['Brent']['spot']:.2f}")
    if xm.get("Nikkei"): xm_parts.append(f"**Nikkei** {xm['Nikkei']['spot']:,.0f}")
    if xm.get("HSI"): xm_parts.append(f"**HSI** {xm['HSI']['spot']:,.0f}")

    for i, (mtitle, mtxt, acc) in enumerate([
        ("港元交叉參考價 (HKD Spot)", hkd_str, C_PETROL),
        ("CFTC 對沖基金直盤淨倉位", cot_str, C_AMBER),
        ("機構跨資產宏觀晴雨表 (美債 TIPS · 跨市場)", " ｜ ".join(xm_parts), C_POS),
    ]):
        mx = 0.42 + i * 4.22
        add_rect(s4, mx, 6.08, 4.05, 0.92, fill=C_CARD, line=C_BORDER, rounded=True)
        add_rect(s4, mx, 6.08, 0.07, 0.92, fill=acc, line=None)
        add_rich_box(s4, mx + 0.14, 6.13, 3.82, 0.24, mtitle, size=8.4, color=C_PETROL, base_bold=True)
        add_rich_box(s4, mx + 0.14, 6.38, 3.82, 0.56, mtxt, size=8.1, color=C_BODY, line_spacing=1.18)

    # =========================================================================
    # SLIDES 5–7: 當日最重點 3 隻焦點資產單頁（真實 2 層 K 線左 + 事件賣點與雙向策略右）
    # =========================================================================
    for idx_f, fkey in enumerate(focus_keys):
        a = asset_by_key[fkey]
        md = get_asset_market(market, fkey)
        tg = tg_items.get(fkey) or {}
        dec = md.get("dec", 2)
        fmt = lambda v: f"{float(v):.{dec}f}" if v is not None else "--"
        pnum = 5 + idx_f
        sf = init_slide(prs, f"FOCUS ASSET 0{idx_f+1}", f"0{4+idx_f} / 焦點單頁", f"今日焦點 #{idx_f+1}：{a.get('title', fkey)} — 事件賣點與雙向純現貨策略", f"渣打官方觀點：{a.get('sc_view_label', '')}", ts_hkt, pnum)

        # Left Panel (Real 2-panel Candlestick Chart + Key Levels)
        add_rect(sf, 0.42, 1.38, 4.82, 5.62, fill=C_CARD, line=C_BORDER, rounded=True)
        add_rich_box(sf, 0.56, 1.48, 2.20, 0.30, a.get("chart_label", fkey), size=12.5, color=C_PETROL, base_bold=True)
        add_rich_box(sf, 0.56, 1.78, 2.20, 0.42, fmt(md.get("spot")), size=22, color=C_INK, base_bold=True)
        c1 = md.get("c1") or 0
        add_badge(sf, 2.95, 1.54, 1.05, 0.26, f"1日 {fmt_pct(c1)}", bg=C_POS_BG if c1 >= 0 else C_NEG_BG, fg=C_POS if c1 >= 0 else C_NEG, pt=8.5)
        add_badge(sf, 4.08, 1.54, 1.02, 0.26, f"5日 {fmt_pct(md.get('c5'))}", bg=C_SURF, fg=C_MUTED, pt=8.2)
        if tg.get("t3m"):
            add_badge(sf, 2.95, 1.88, 1.05, 0.26, f"3M {tg['t3m']}", bg=C_PETROL_BG, fg=C_PETROL, pt=8.2)
        if tg.get("t12m"):
            add_badge(sf, 4.08, 1.88, 1.02, 0.26, f"12M {tg['t12m']}", bg=C_POS_BG, fg=C_POS, pt=8.2)

        ch_buf = render_candlestick_png(md)
        sf.shapes.add_picture(ch_buf, Inches(0.52), Inches(2.26), width=Inches(4.62), height=Inches(3.02))

        # 4 compact reference chips under chart
        chips = [
            (a.get("extra_metric_label", "核心參考"), a.get("extra_metric_val", "--")),
            ("近 20 日高低區間", f"{fmt(md.get('low20'))} – {fmt(md.get('high20'))}"),
            ("上日高低 (PDL–PDH)", f"{fmt(md.get('pdl'))} – {fmt(md.get('pdh'))}"),
            ("RSI(14) 動能", f"{md.get('rsi', '--')}"),
        ]
        for ci, (cl, cv) in enumerate(chips):
            cx = 0.54 + (ci % 2) * 2.34
            cy = 5.38 + (ci // 2) * 0.56
            add_rect(sf, cx, cy, 2.24, 0.48, fill=C_SURF, line=None, rounded=True)
            add_rich_box(sf, cx + 0.08, cy + 0.03, 2.08, 0.18, cl, size=7.5, color=C_MUTED)
            add_rich_box(sf, cx + 0.08, cy + 0.21, 2.08, 0.24, cv, size=9.2, color=C_INK, base_bold=True)

        sr_txt = f"**參考關口：**20日低 {fmt(md.get('low20'))} ｜ S50 {fmt(md.get('sma50'))} ｜ 現價 {fmt(md.get('spot'))} ｜ 20日高 {fmt(md.get('high20'))}"
        add_rich_box(sf, 0.54, 6.54, 4.58, 0.38, sr_txt, size=8.0, color=C_PETROL)

        # Right Panel: Breaking News + 3 Event Selling Points + Two-Way Long/Short Strategy
        rx, rw = 5.42, 7.49
        add_rect(sf, rx, 1.38, rw, 1.12, fill=C_AMBER_BG, line=C_AMBER_BD, rounded=True)
        add_rect(sf, rx, 1.38, 0.08, 1.12, fill=C_NEG, line=None)
        add_rich_box(sf, rx + 0.16, 1.44, 4.6, 0.24, "⚡ 最新消息與即時匯價影響", size=9.8, color=C_NEG, base_bold=True)
        add_badge(sf, rx + rw - 1.72, 1.44, 1.58, 0.24, "即時事件 → 匯價影響", bg=C_NEG_BG, fg=C_NEG, pt=7.8)
        add_rich_box(sf, rx + 0.16, 1.71, rw - 0.26, 0.36, f"**最新消息：**{a.get('live_event', '')}", size=9.0, color=C_BODY, line_spacing=1.12)
        add_rich_box(sf, rx + 0.16, 2.08, rw - 0.26, 0.36, f"**即時影響：**{a.get('live_impact', '')}", size=9.0, color=C_BODY, line_spacing=1.12)

        # 3 Event Selling Points
        add_rect(sf, rx, 2.60, rw, 2.40, fill=C_CARD, line=C_PETROL, line_pt=1.0, rounded=True)
        add_rect(sf, rx, 2.60, 0.08, 2.40, fill=C_POS, line=None)
        add_rich_box(sf, rx + 0.16, 2.67, 4.8, 0.26, "🎯 RM 事件驅動賣點（純現貨 Spot FX）", size=10.5, color=C_POS, base_bold=True)
        add_badge(sf, rx + rw - 2.30, 2.67, 2.16, 0.24, "即時事件 · 央行故事 · 賣客焦點", bg=C_POS_BG, fg=C_POS, pt=7.6)
        for pi, pt_txt in enumerate((a.get("rm_selling_points") or [])[:3]):
            py = 3.00 + pi * 0.64
            add_badge(sf, rx + 0.16, py + 0.03, 0.26, 0.26, str(pi + 1), bg=C_POS, fg=C_WHITE, pt=8.5)
            add_rich_box(sf, rx + 0.48, py, rw - 0.60, 0.62, pt_txt, size=9.1, color=C_BODY, line_spacing=1.16)

        # Dual Long / Short Strategy Card + Risk Strip
        add_rect(sf, rx, 5.10, rw, 1.90, fill=C_CARD, line=C_BORDER, rounded=True)
        add_rich_box(sf, rx + 0.14, 5.16, 4.2, 0.24, "⚖️ 雙向現貨策略（做多 Long / 造淡 Short）", size=9.8, color=C_PETROL, base_bold=True)
        dual = a.get("dual_strategy") or {}
        for di, (pl, role_lbl) in enumerate([(dual.get("primary"), "主策略 (順渣打)"), (dual.get("tactical"), "逆向 / 短線戰術")]):
            if not pl:
                continue
            dx = rx + 0.14 + di * 3.66
            is_s = str(pl.get("side", "")).upper() == "SELL" or "SHORT" in str(pl.get("badge", "")).upper()
            add_rect(sf, dx, 5.46, 3.55, 1.08, fill=C_BG, line=C_BORDER, rounded=True)
            add_rect(sf, dx, 5.46, 0.07, 1.08, fill=C_NEG if is_s else C_POS, line=None)
            add_badge(sf, dx + 0.12, 5.52, 1.48, 0.23, pl.get("badge", "SHORT" if is_s else "LONG"), bg=C_NEG if is_s else C_POS, fg=C_WHITE, pt=7.6)
            add_rich_box(sf, dx + 1.66, 5.52, 1.82, 0.23, role_lbl, size=7.8, color=C_PETROL if di == 0 else C_MUTED, base_bold=True)
            add_rich_box(sf, dx + 0.12, 5.78, 3.35, 0.48, pl.get("trigger", ""), size=8.2, color=C_BODY, line_spacing=1.12)
            add_rich_box(sf, dx + 0.12, 6.28, 3.35, 0.22, pl.get("levels", ""), size=7.8, color=C_PETROL, base_bold=True)

        add_rect(sf, rx + 0.14, 6.60, rw - 0.28, 0.34, fill=C_SURF, line=None, rounded=True)
        add_rect(sf, rx + 0.14, 6.60, 0.06, 0.34, fill=C_TERT, line=None)
        add_rich_box(sf, rx + 0.26, 6.63, rw - 0.44, 0.28, f"**主要風險與關口：**{a.get('risk_note', '')}", size=8.0, color=C_BODY, line_spacing=1.08)

    # =========================================================================
    # SLIDE 8: 全球主要央行政策矩陣與利率分化結論
    # =========================================================================
    s8 = init_slide(prs, "POLICY MATRIX", "07 / 央行矩陣", "全球主要央行利率路徑與息差流向比較", "快速對照各國央行緊縮與寬鬆分化，掌握 2027 首季中線利差主軸。", ts_hkt, 8)

    cbs = (analysis.get("central_banks") or [])[:8]
    t8_sh = s8.shapes.add_table(len(cbs) + 1, 6, Inches(0.42), Inches(1.40), Inches(12.49), Inches(4.02))
    t8 = t8_sh.table
    for ci, w in enumerate([1.75, 1.05, 1.35, 2.75, 2.75, 2.84]):
        t8.columns[ci].width = Inches(w)
    for ci, h in enumerate(["央行", "現行利率", "近期立場", "最新通脹與經濟脈絡", "市場定價與前瞻", "渣打 CIO 觀點與匯率含義"]):
        set_cell(t8.cell(0, ci), h, size=8.5, color=C_WHITE, bold=True, fill=C_PETROL, align=PP_ALIGN.RIGHT if ci == 1 else (PP_ALIGN.CENTER if ci == 2 else PP_ALIGN.LEFT))

    tone_map = {"pos": (C_POS_BG, C_POS), "neg": (C_NEG_BG, C_NEG), "warn": (C_AMBER_BG, C_TERT), "info": (C_PETROL_BG, C_PETROL)}
    for ri, r in enumerate(cbs, start=1):
        rbg = C_CARD if ri % 2 == 1 else C_ZEBRA
        tbg, tfg = tone_map.get(r.get("stance_tone"), (C_SURF, C_MUTED))
        set_cell(t8.cell(ri, 0), r.get("bank", ""), size=8.3, color=C_INK, bold=True, fill=rbg)
        set_cell(t8.cell(ri, 1), r.get("rate", ""), size=8.4, color=C_INK, bold=True, fill=rbg, align=PP_ALIGN.RIGHT)
        set_cell(t8.cell(ri, 2), r.get("stance", ""), size=8.0, color=tfg, bold=True, fill=tbg, align=PP_ALIGN.CENTER)
        set_cell(t8.cell(ri, 3), r.get("macro_context", ""), size=8.0, color=C_BODY, fill=rbg, rich=True)
        set_cell(t8.cell(ri, 4), r.get("pricing", ""), size=8.0, color=C_BODY, fill=rbg, rich=True)
        set_cell(t8.cell(ri, 5), r.get("sc_implication", ""), size=8.0, color=C_BODY, fill=rbg, rich=True)

    # Bottom 3 conclusions strip
    add_rect(s8, 0.42, 5.56, 12.49, 1.44, fill=C_SURF, line=C_BORDER, rounded=True)
    add_rect(s8, 0.42, 5.56, 12.49, 0.04, fill=C_INK, line=None)
    add_rich_box(s8, 0.56, 5.65, 6.0, 0.24, "央行政策分歧與資金流向核心結論", size=9.6, color=C_PETROL, base_bold=True)
    for i, conc in enumerate((analysis.get("cb_conclusions") or [])[:3]):
        cx = 0.56 + i * 4.10
        add_rect(s8, cx, 5.94, 3.96, 0.96, fill=C_CARD, line=C_BORDER, rounded=True)
        add_rich_box(s8, cx + 0.08, 5.98, 3.80, 0.88, conc, size=8.1, color=C_BODY, line_spacing=1.15)

    # =========================================================================
    # SLIDE 9: 雙軸政經變局與跨資產傳導（配 1 對 1 真實新聞相）
    # =========================================================================
    geo = analysis.get("geopolitics") or {}
    s9 = init_slide(prs, "RISK TRANSMISSION", "08 / 重大事件", geo.get("section_title", "重大政經事件與跨資產傳導"), geo.get("section_deck", ""), ts_hkt, 9)

    for idx_e, ev in enumerate((geo.get("events") or [])[:2]):
        ex = 0.42 + idx_e * 6.35
        ew = 6.14
        acc = C_PETROL if idx_e == 0 else C_NEG
        add_rect(s9, ex, 1.40, ew, 5.60, fill=C_CARD, line=C_BORDER, rounded=True)
        add_rect(s9, ex, 1.40, ew, 0.06, fill=acc, line=None)
        add_badge(s9, ex + 0.14, 1.54, 1.70, 0.25, ev.get("pill", f"事件 {idx_e+1}"), bg=acc, fg=C_WHITE, pt=8)
        add_rich_box(s9, ex + 1.92, 1.54, 4.08, 0.25, ev.get("meta", ""), size=8.0, color=C_MUTED, align=PP_ALIGN.RIGHT)
        add_rich_box(s9, ex + 0.14, 1.84, ew - 0.28, 0.44, strip_md(ev.get("title", "")), size=11, color=C_INK, base_bold=True, line_spacing=1.15)

        pbuf = fetch_photo_bytes(ev, target_w=640, target_h=240)
        if pbuf:
            s9.shapes.add_picture(pbuf, Inches(ex + 0.14), Inches(2.34), width=Inches(2.34), height=Inches(1.32))
            if ev.get("photo_credit"):
                add_rich_box(s9, ex + 0.14, 3.68, 2.34, 0.36, f"📷 {ev['photo_credit']}", size=6.6, color=C_MUTED, line_spacing=1.08)
            # Bullets beside photo
            by = 2.30
            for b in (ev.get("bullets") or [])[:3]:
                add_rich_box(s9, ex + 2.58, by, ew - 2.72, 0.60, f"• {b}", size=7.5, color=C_BODY, line_spacing=1.08)
                by += 0.60
        else:
            by = 2.34
            for b in (ev.get("bullets") or [])[:3]:
                add_rich_box(s9, ex + 0.14, by, ew - 0.28, 0.52, f"• {b}", size=8.3, color=C_BODY, line_spacing=1.12)
                by += 0.54

        # 3 Transmission impact strips
        tones = [C_POS, C_PETROL, C_AMBER]
        for j, im in enumerate((ev.get("impacts") or [])[:3]):
            iy = 4.16 + j * 0.92
            add_rect(s9, ex + 0.14, iy, ew - 0.28, 0.84, fill=C_SURF, line=C_BORDER, rounded=True)
            add_rect(s9, ex + 0.14, iy, 0.08, 0.84, fill=tones[j % 3], line=None)
            add_rich_box(s9, ex + 0.28, iy + 0.04, 3.6, 0.24, f"→ {strip_md(im.get('title', ''))}", size=9.0, color=C_INK, base_bold=True)
            add_badge(s9, ex + ew - 1.18, iy + 0.05, 0.94, 0.22, f"傳導 0{j+1}", bg=C_CARD, fg=tones[j % 3], pt=7.4)
            add_rich_box(s9, ex + 0.28, iy + 0.28, ew - 0.52, 0.52, im.get("text", ""), size=8.2, color=C_BODY, line_spacing=1.14)

    # =========================================================================
    # SLIDE 10: 過去 48–72H 數據覆盤 ＋ 未來 7 日關鍵財經日曆 (HKT)
    # =========================================================================
    cal = analysis.get("calendar") or {}
    s10 = init_slide(prs, "DATA & CALENDAR", "09 / 數據與日曆", "重磅宏觀數據覆盤與未來 7 日關鍵財經日曆（HKT）", cal.get("liquidity_note", ""), ts_hkt, 10)

    # Upper table: Past 48-72H
    add_rich_box(s10, 0.42, 1.36, 6.0, 0.24, "過去 48–72 小時已公佈數據覆盤", size=10, color=C_PETROL, base_bold=True)
    past = (cal.get("past_48_72h") or [])[:5]
    tp_sh = s10.shapes.add_table(max(2, len(past) + 1), 6, Inches(0.42), Inches(1.64), Inches(12.49), Inches(2.52))
    tp = tp_sh.table
    for ci, w in enumerate([1.48, 0.65, 0.82, 2.45, 2.75, 4.34]):
        tp.columns[ci].width = Inches(w)
    for ci, h in enumerate(["時間 (HKT)", "貨幣", "重要", "指標 / 事件", "實際 / 預期 / 前值", "市場解讀與匯市反應"]):
        set_cell(tp.cell(0, ci), h, size=8.3, color=C_WHITE, bold=True, fill=C_PETROL, align=PP_ALIGN.CENTER if ci in (1, 2) else PP_ALIGN.LEFT)
    for ri, e in enumerate(past, start=1):
        rbg = C_CARD if ri % 2 == 1 else C_ZEBRA
        hi = e.get("impact") == "高(紅)"
        set_cell(tp.cell(ri, 0), e.get("time", ""), size=8.0, color=C_MUTED, fill=rbg)
        set_cell(tp.cell(ri, 1), e.get("ccy", ""), size=8.2, color=C_INK, bold=True, fill=rbg, align=PP_ALIGN.CENTER)
        set_cell(tp.cell(ri, 2), e.get("impact", ""), size=7.8, color=C_NEG if hi else C_TERT, bold=True, fill=C_NEG_BG if hi else C_AMBER_BG, align=PP_ALIGN.CENTER)
        set_cell(tp.cell(ri, 3), e.get("event", ""), size=8.1, color=C_INK, bold=True, fill=rbg)
        set_cell(tp.cell(ri, 4), e.get("values", ""), size=7.9, color=C_BODY, fill=rbg, rich=True)
        set_cell(tp.cell(ri, 5), e.get("impact_note", ""), size=8.0, color=C_BODY, fill=rbg, rich=True)

    # Lower table: Next 7D
    add_rich_box(s10, 0.42, 4.30, 6.0, 0.24, "未來 7 日關鍵財經日曆與 RM 觀察重點（HKT）", size=10, color=C_NEG, base_bold=True)
    fut = (cal.get("next_7d") or [])[:5]
    tf_sh = s10.shapes.add_table(max(2, len(fut) + 1), 6, Inches(0.42), Inches(4.58), Inches(12.49), Inches(2.40))
    tf_t = tf_sh.table
    for ci, w in enumerate([1.48, 0.65, 0.82, 2.55, 2.65, 4.34]):
        tf_t.columns[ci].width = Inches(w)
    for ci, h in enumerate(["時間 (HKT)", "貨幣", "重要", "事件 / 指標", "預期 / 焦點", "交易桌與 RM 觀察重點"]):
        set_cell(tf_t.cell(0, ci), h, size=8.3, color=C_WHITE, bold=True, fill=C_INK, align=PP_ALIGN.CENTER if ci in (1, 2) else PP_ALIGN.LEFT)
    for ri, e in enumerate(fut, start=1):
        rbg = C_CARD if ri % 2 == 1 else C_ZEBRA
        hi = e.get("impact") == "高(紅)"
        set_cell(tf_t.cell(ri, 0), e.get("time", ""), size=8.0, color=C_MUTED, fill=rbg)
        set_cell(tf_t.cell(ri, 1), e.get("ccy", ""), size=8.2, color=C_INK, bold=True, fill=rbg, align=PP_ALIGN.CENTER)
        set_cell(tf_t.cell(ri, 2), e.get("impact", ""), size=7.8, color=C_NEG if hi else C_TERT, bold=True, fill=C_NEG_BG if hi else C_AMBER_BG, align=PP_ALIGN.CENTER)
        set_cell(tf_t.cell(ri, 3), e.get("event", ""), size=8.1, color=C_INK, bold=True, fill=rbg)
        set_cell(tf_t.cell(ri, 4), e.get("values", ""), size=7.9, color=C_BODY, fill=rbg, rich=True)
        set_cell(tf_t.cell(ri, 5), e.get("watch_note", ""), size=8.0, color=C_BODY, fill=rbg, rich=True)

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    prs.save(out_path)
    return len(prs.slides), focus_keys

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--market", required=True)
    ap.add_argument("--analysis", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()

    with open(args.market, encoding="utf-8") as f:
        market = sanitize(json.load(f))
    with open(args.analysis, encoding="utf-8") as f:
        analysis = sanitize(json.load(f))

    an_str = json.dumps(analysis, ensure_ascii=False)
    m = FORBIDDEN.search(an_str)
    if m:
        sys.exit(f"COMPLIANCE_ERROR: Forbidden term found in analysis.json: {m.group(0)}")
    if "$" in an_str:
        sys.exit("COMPLIANCE_ERROR: Dollar sign found in analysis.json")

    slides, focus_keys = build_pptx(market, analysis, args.out)
    sz = os.path.getsize(args.out)
    print(f"PPTX_BUILT_OK: {args.out} ({sz:,} bytes) | slides={slides} | focus={','.join(focus_keys)} | compliance=PASS")

if __name__ == "__main__":
    main()
