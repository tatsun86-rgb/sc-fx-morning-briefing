#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Compile market_data.json + analysis.json into the locked light-mode SC TS HTML presentation with compliance checks and event-matched offline Base64 wire photo embedding."""
import argparse, base64, io, json, os, re, ssl, sys, urllib.parse, urllib.request

FORBIDDEN = re.compile(r"\b(DCI|Accumulator|Decumulator|ELN|FX\s*Option|WhatsApp|WeChat)\b|雙貨幣|累沽|累購|外匯期權|微信", re.I)
BAD_IMG = re.compile(r"(investinglive\.com|forexlive\.com|og-image|discover-96|neutral-line|fxsstatic\.com/images/i/[A-Z]{6}\.png|\.svg)", re.I)

SSL_CTX = ssl.create_default_context()
SSL_CTX.check_hostname = False
SSL_CTX.verify_mode = ssl.CERT_NONE
HDR_WIKI = {"User-Agent": "SCFXBriefingBot/1.0 (https://example.org; internal market research)"}
HDR_WEB = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}

# High-specificity verified Wikimedia Commons real event/subject photography fallbacks
THEME_PHOTOS = {
    "fed": ("https://image.cnbcfm.com/api/v1/image/108567671-1796847003198-gettyimages-2308477161-AFP_E2239B4.jpeg?v=1796847026&w=1920&h=1080", "美聯儲官員與利率政策記者會 · CNBC / AFP"),
    "fed_warsh": ("https://image.cnbcfm.com/api/v1/image/108567671-1796847003198-gettyimages-2308477161-AFP_E2239B4.jpeg?v=1796847026&w=1920&h=1080", "美聯儲官員與利率政策記者會 · CNBC / AFP"),
    "us_treasury": ("https://thumb.wikimedia.org/wikipedia/commons/thumb/e/eb/U.S._Treasury_Building_and_Albert_Gallatin_Statue.jpg/960px-U.S._Treasury_Building_and_Albert_Gallatin_Statue.jpg", "美國財政部大樓 · Wikimedia Commons"),
    "usd_chart": ("https://cimg.cnyes.cool/prod/news/6709388/l/0e749b0802548190f8ef180bc0edd4e4.jpg", "美元指數與美聯儲官方印章市場走勢 · 鉅亨網"),
    "trading_floor": ("https://image.cnbcfm.com/api/v1/image/107173133-1672756548639-gettyimages-1245889002-AFP_336B2XQ.jpeg?v=1701362786&w=1920&h=1080", "國際外匯與大宗商品多屏交易大廳 · CNBC / AFP"),
    "nyse": ("https://image.cnbcfm.com/api/v1/image/107173133-1672756548639-gettyimages-1245889002-AFP_336B2XQ.jpeg?v=1701362786&w=1920&h=1080", "國際金融市場多屏交易大廳 · CNBC / AFP"),
    "boj": ("https://thumb.wikimedia.org/wikipedia/commons/thumb/3/37/Bank_of_Japan_2010.jpg/960px-Bank_of_Japan_2010.jpg", "日本銀行東京總部實景 · Wikimedia Commons"),
    "tokyo": ("https://thumb.wikimedia.org/wikipedia/commons/thumb/3/37/Bank_of_Japan_2010.jpg/960px-Bank_of_Japan_2010.jpg", "日本銀行東京總部實景 · Wikimedia Commons"),
    "ueda": ("https://upload.wikimedia.org/wikipedia/commons/b/be/BOJ_governor_Kazuo_Ueda_%28cropped%29.jpg", "日銀總裁植田和男 · Wikimedia Commons"),
    "oil": ("https://thumb.wikimedia.org/wikipedia/commons/thumb/8/82/Hellespont_Alhambra-223713_v2.jpg/960px-Hellespont_Alhambra-223713_v2.jpg", "國際超大型原油輪航道實景 · Wikimedia Commons"),
    "oil_storage": ("https://thumb.wikimedia.org/wikipedia/commons/thumb/8/82/Hellespont_Alhambra-223713_v2.jpg/960px-Hellespont_Alhambra-223713_v2.jpg", "國際超大型原油輪航道實景 · Wikimedia Commons"),
    "tanker": ("https://thumb.wikimedia.org/wikipedia/commons/thumb/8/82/Hellespont_Alhambra-223713_v2.jpg/960px-Hellespont_Alhambra-223713_v2.jpg", "國際超大型原油輪航道實景 · Wikimedia Commons"),
    "hormuz": ("https://thumb.wikimedia.org/wikipedia/commons/thumb/8/82/Hellespont_Alhambra-223713_v2.jpg/960px-Hellespont_Alhambra-223713_v2.jpg", "國際超大型原油輪航道實景 · Wikimedia Commons"),
    "oil_rig": ("https://editorial.fxsstatic.com/images/i/West-Texas-Intermediate_3.png", "海上離岸原油開採與航運設施 · FXStreet"),
    "pboc": ("https://thumb.wikimedia.org/wikipedia/commons/thumb/4/4a/Beijing_PBC_NewHQ.jpg/960px-Beijing_PBC_NewHQ.jpg", "中國人民銀行北京總行 · Wikimedia Commons"),
    "cnh": ("https://cimg.cnyes.cool/prod/news/6709026/l/17fe44c77ec83f48ebc2d94d5f3db7cd.jpg", "人民幣中間價與外匯儲備走勢 · 鉅亨網"),
    "ecb_lagarde": ("https://thumb.wikimedia.org/wikipedia/commons/thumb/d/d6/Lagarde_ECB_Portrait_2019.jpg/960px-Lagarde_ECB_Portrait_2019.jpg", "歐洲央行行長拉加德 · Wikimedia Commons"),
    "boe": ("https://thumb.wikimedia.org/wikipedia/commons/thumb/7/71/Bank-of-England.jpg/960px-Bank-of-England.jpg", "英倫銀行倫敦總部 · Wikimedia Commons"),
    "trade": ("https://thumb.wikimedia.org/wikipedia/commons/thumb/1/1c/MAERSK_MC_KINNEY_M%C3%96LLER_%26_MARSEILLE_MAERSK_%2848694054418%29.jpg/960px-MAERSK_MC_KINNEY_M%C3%96LLER_%26_MARSEILLE_MAERSK_%2848694054418%29.jpg", "跨洋貨櫃貿易船隊 · Wikimedia Commons"),
    "port": ("https://thumb.wikimedia.org/wikipedia/commons/thumb/5/52/Aerial_photograph_of_the_Port_of_Miami_Container_Port.jpg/960px-Aerial_photograph_of_the_Port_of_Miami_Container_Port.jpg", "國際貨櫃港口實景 · Wikimedia Commons"),
}

KEYWORD_SYNONYMS = [
    (r"東京|日圓|日銀|日本央行|財務省|干預|植田|JPY|BoJ|Ueda|Tokyo|MOF|Kanda", ["日銀", "日圓", "日本", "東京", "植田", "財務省", "干預", "boj", "yen", "jpy", "tokyo", "ueda", "mof"]),
    (r"伊朗|中東|霍爾木茲|阿曼灣|海灣|紅海|胡塞|油輪|油價|原油|WTI|Brent|OPEC|Iran|Hormuz|Oman|Tanker|Oil|Crude", ["伊朗", "中東", "霍爾木茲", "阿曼灣", "油輪", "油價", "原油", "wti", "oil", "crude", "tanker", "hormuz", "iran", "opec"]),
    (r"美債|聯儲局|美聯儲|FOMC|美元|DXY|Warsh|Powell|Fed|Treasury|債息|加息|降息|會議紀要", ["聯準會", "聯儲", "美聯儲", "美元", "美債", "利率", "加息", "fed", "fomc", "treasury", "dollar", "rates", "warsh", "powell"]),
    (r"中美|美中|貿易|休戰|關稅|人民幣|離岸人民幣|人行|央行|CNH|RMB|PBOC|國務院|PMI|China|tariff|truce", ["美中", "中美", "貿易", "關稅", "中國", "人民幣", "人行", "pmi", "china", "trade", "tariff", "cnh", "rmb", "pboc"]),
    (r"黃金|金價|金庫|XAU|Gold|Bullion", ["黃金", "金價", "gold", "bullion", "xau"]),
    (r"歐元|歐央行|拉加德|ECB|EUR|Euro|Lagarde", ["歐元", "歐洲央行", "ecb", "euro", "lagarde"]),
    (r"英鎊|英倫銀行|BoE|GBP|Pound|Bailey", ["英鎊", "英國", "boe", "pound", "gbp"]),
]

def sanitize(obj):
    if isinstance(obj, str):
        s = re.sub(r"S\$NEER", "S-NEER", obj, flags=re.I)
        return s.replace("$", "USD ")
    if isinstance(obj, list):
        return [sanitize(x) for x in obj]
    if isinstance(obj, dict):
        return {k: sanitize(v) for k, v in obj.items()}
    return obj

def match_live_news_photo(item_text, news_list, used_urls):
    best_u, best_src, best_sc = None, None, 0
    expanded_terms = set()
    for pat, syns in KEYWORD_SYNONYMS:
        if re.search(pat, item_text, re.I):
            expanded_terms.update(syns)
    if not expanded_terms:
        return None, None
    for n in (news_list or []):
        iu = (n.get("image_url") or "").strip()
        if not iu or iu in used_urls or BAD_IMG.search(iu) or "investing.com" in iu or "forexlive.com" in iu:
            continue
        hay = (n.get("title", "") + " " + n.get("body", "")[:300] + " " + " ".join(n.get("tags", []))).lower()
        sc = sum(2 if t in n.get("title", "").lower() else 1 for t in expanded_terms if t in hay)
        if n.get("src") in ("CnYes", "CNBC", "ActionFX", "FXStreetHK", "ING"):
            sc += 1
        if sc > best_sc and sc >= 2:
            best_sc, best_u, best_src = sc, iu, f"{n.get('src')} 即時新聞實景"
    return best_u, best_src

def resolve_wiki_photo(query):
    if not query:
        return None
    try:
        u = "https://en.wikipedia.org/w/api.php?action=query&prop=pageimages&pithumbsize=640&format=json&titles=" + urllib.parse.quote(query)
        with urllib.request.urlopen(urllib.request.Request(u, headers=HDR_WIKI), timeout=8, context=SSL_CTX) as r:
            data = json.loads(r.read().decode("utf-8", "ignore"))
        for p in (data.get("query", {}).get("pages") or {}).values():
            th = p.get("thumbnail") or {}
            if th.get("source") and not BAD_IMG.search(th["source"]):
                return th["source"]
    except Exception:
        pass
    try:
        u = "https://commons.wikimedia.org/w/api.php?action=query&generator=search&gsrnamespace=6&gsrlimit=6&prop=imageinfo&iiprop=url|mime|size&iiurlwidth=640&format=json&gsrsearch=" + urllib.parse.quote(query)
        with urllib.request.urlopen(urllib.request.Request(u, headers=HDR_WIKI), timeout=8, context=SSL_CTX) as r:
            data = json.loads(r.read().decode("utf-8", "ignore"))
        for p in (data.get("query", {}).get("pages") or {}).values():
            ii = (p.get("imageinfo") or [{}])[0]
            if ii.get("mime") == "image/jpeg" and ii.get("thumburl") and (ii.get("width") or 0) > (ii.get("height") or 0):
                return ii["thumburl"]
    except Exception:
        pass
    return None

def fetch_and_compress_b64(url, target_w=540, target_h=220, quality=76):
    if not url or BAD_IMG.search(url):
        return None
    if url.startswith("data:image/"):
        return url
    try:
        from PIL import Image
    except ImportError:
        return None
    hdr = dict(HDR_WIKI if "wikimedia.org" in url else HDR_WEB)
    if "investing.com" in url:
        hdr["Referer"] = "https://hk.investing.com/"
    try:
        with urllib.request.urlopen(urllib.request.Request(url, headers=hdr), timeout=12, context=SSL_CTX) as r:
            raw = r.read()
        im = Image.open(io.BytesIO(raw)).convert("RGB")
        iw, ih = im.size
        tr = target_w / target_h
        ir = iw / ih
        if ir > tr:
            nw = int(ih * tr)
            left = (iw - nw) // 2
            im = im.crop((left, 0, left + nw, ih))
        else:
            nh = int(iw / tr)
            # Top-weighted crop (0.18) preserves faces & subjects cleanly
            top = int((ih - nh) * 0.18)
            im = im.crop((0, top, iw, top + nh))
        im = im.resize((target_w, target_h), Image.Resampling.LANCZOS)
        buf = io.BytesIO()
        im.save(buf, format="JPEG", quality=quality, optimize=True)
        return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode("ascii")
    except Exception:
        return None

def embed_item_photo(item, news_list, used_urls, target_w, target_h, force=False):
    if not isinstance(item, dict):
        return False
    if not force and item.get("photo_data_uri", "").startswith("data:image/") and not item.get("photo_url"):
        return True
    candidates = []
    pu = (item.get("photo_url") or "").strip()
    if pu and not BAD_IMG.search(pu) and "investing.com" not in pu and pu not in used_urls:
        candidates.append((pu, item.get("photo_credit") or "即時新聞實景配圖"))
    item_text = " ".join(str(item.get(k, "")) for k in ("ccy", "event", "impact", "title", "meta"))
    mu, mcredit = match_live_news_photo(item_text, news_list, used_urls)
    if mu:
        candidates.append((mu, item.get("photo_credit") or mcredit))
    if item.get("photo_query"):
        wu = resolve_wiki_photo(item["photo_query"])
        if wu and wu not in used_urls:
            candidates.append((wu, item.get("photo_credit") or "新聞資料圖片"))
    theme = (item.get("photo_theme") or "").lower().strip()
    if theme in THEME_PHOTOS and THEME_PHOTOS[theme][0] not in used_urls:
        candidates.append(THEME_PHOTOS[theme])
    for u, credit in candidates:
        uri = fetch_and_compress_b64(u, target_w=target_w, target_h=target_h)
        if uri:
            used_urls.add(u)
            item["photo_data_uri"] = uri
            if not item.get("photo_credit") or item.get("photo_credit") == "新聞資料圖片":
                item["photo_credit"] = credit
            return True
    return False

def embed_all_photos(analysis, market, force=False):
    count = 0
    used_urls = set()
    news_list = market.get("news") or []
    for cat in (analysis.get("cover", {}).get("live_catalysts") or []):
        if embed_item_photo(cat, news_list, used_urls, target_w=480, target_h=270, force=force):
            count += 1
    for ev in (analysis.get("hot_topics", {}).get("events") or []):
        if embed_item_photo(ev, news_list, used_urls, target_w=720, target_h=400, force=force):
            count += 1
    for ev in (analysis.get("geopolitics", {}).get("events") or []):
        if embed_item_photo(ev, news_list, used_urls, target_w=560, target_h=350, force=force):
            count += 1
    return count

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--market", required=True)
    ap.add_argument("--analysis", required=True)
    ap.add_argument("--template", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--banner", default="")
    ap.add_argument("--force-refresh-photos", action="store_true", help="Force re-fetching photos")
    args = ap.parse_args()

    with open(args.market, encoding="utf-8") as f:
        market = sanitize(json.load(f))
    with open(args.analysis, encoding="utf-8") as f:
        analysis = json.load(f)
    with open(args.template, encoding="utf-8") as f:
        tpl = f.read()

    an_str = json.dumps(analysis, ensure_ascii=False)
    m = FORBIDDEN.search(an_str)
    if m:
        sys.exit(f"COMPLIANCE_ERROR: Forbidden term found in analysis.json: {m.group(0)}")
    if "$" in an_str:
        sys.exit("COMPLIANCE_ERROR: Dollar sign found in analysis.json (use USD/HKD and S-NEER)")

    # Rule 1: Strict real 6M OHLCV verification for all 12 core assets (fail-closed, zero synthetic charts)
    req_assets = ["DXY", "EUR", "GBP", "JPY", "AUD", "NZD", "CAD", "CHF", "SGD", "CNH", "Gold", "WTI"]
    for k in req_assets:
        md = (market.get("anchors") or {}).get("DXY") if k == "DXY" else (
            (market.get("commodities") or {}).get(k) if k in ("Gold", "WTI") else (market.get("fx") or {}).get(k)
        )
        ch = (md or {}).get("chart") or {}
        cs, hs, ls = ch.get("c") or [], ch.get("h") or [], ch.get("l") or []
        if len(cs) < 60 or len(hs) != len(cs) or len(ls) != len(cs):
            sys.exit(f"DATA_INTEGRITY_ERROR: {k} missing real 6M OHLCV bars from fetch_fx_data.py (got {len(cs)} bars). Synthetic charts are strictly forbidden.")
        real_hl = sum(1 for h, l in zip(hs, ls) if h is not None and l is not None and h > l)
        min_hl = 1 if k == "CNH" else int(len(cs) * 0.5)
        if real_hl < min_hl or len(set(cs)) < 20:
            sys.exit(f"DATA_INTEGRITY_ERROR: {k} OHLCV bars appear flat/synthetic (h>l={real_hl}/{len(cs)}, uniq_c={len(set(cs))}).")

    # Rule 2: Calendar strict Chinese weekday & zero past/future duplicate events
    cal = analysis.get("calendar") or {}
    eng_wk = re.compile(r"\((Mon|Tue|Wed|Thu|Fri|Sat|Sun)\)", re.I)
    past_keys = set()
    for e in (cal.get("past_48_72h") or []):
        t = str(e.get("time", ""))
        if eng_wk.search(t):
            sys.exit(f"CALENDAR_INTEGRITY_ERROR: English weekday forbidden in past_48_72h time '{t}' — use Chinese weekday e.g. 12/26(六)")
        past_keys.add((t.strip(), str(e.get("ccy", "")).strip().upper(), str(e.get("event", "")).strip()))
    for e in (cal.get("next_7d") or []):
        t = str(e.get("time", ""))
        if eng_wk.search(t):
            sys.exit(f"CALENDAR_INTEGRITY_ERROR: English weekday forbidden in next_7d time '{t}' — use Chinese weekday e.g. 12/31(四)")
        ek = (t.strip(), str(e.get("ccy", "")).strip().upper(), str(e.get("event", "")).strip())
        if ek in past_keys:
            sys.exit(f"CALENDAR_INTEGRITY_ERROR: Released event duplicated in both past_48_72h and next_7d: {ek}")

    # Rule 3: SC Official 3M/12M targets verbatim presence & alignment check
    sc_tg = (((market.get("sc_house_view") or {}).get("targets") or {}).get("items") or {})
    for k in req_assets:
        tg = sc_tg.get(k) or {}
        if not tg.get("t3m") or not tg.get("t12m"):
            sys.exit(f"SC_TARGET_ERROR: Missing official SC 3M/12M target for {k} in market_data.json")
    for a in (analysis.get("assets") or []):
        k = a.get("key")
        if k in sc_tg:
            lbl = str(a.get("sc_view_label", ""))
            t3_raw = re.sub(r"^USD\s*", "", str(sc_tg[k]["t3m"])).strip()
            t12_raw = re.sub(r"^USD\s*", "", str(sc_tg[k]["t12m"])).strip()
            if "3M" in lbl and t3_raw not in lbl:
                sys.exit(f"SC_TARGET_ERROR: {k} sc_view_label '{lbl}' does not match official SC 3M target '{sc_tg[k]['t3m']}'")
            if "12M" in lbl and t12_raw not in lbl:
                sys.exit(f"SC_TARGET_ERROR: {k} sc_view_label '{lbl}' does not match official SC 12M target '{sc_tg[k]['t12m']}'")

    # Rule 4: FX-Only Strategies (NO Gold / WTI trading strategies — macro reference only)
    comm_pat = re.compile(r"\b(WTI|GOLD|XAU|BRENT|OIL)\b|原油|黃金|金價", re.I)
    for idea in ((analysis.get("cover") or {}).get("top_ideas") or []):
        ak = str(idea.get("asset_key") or "").strip()
        pr = str(idea.get("pair") or "")
        if ak in ("Gold", "WTI") or comm_pat.search(pr):
            sys.exit(f"STRATEGY_POLICY_ERROR: Commodity trade forbidden in cover.top_ideas (FX only): {ak} / {pr}")
    for a in (analysis.get("assets") or []):
        if a.get("key") in ("Gold", "WTI") and a.get("dual_strategy"):
            sys.exit(f"STRATEGY_POLICY_ERROR: Commodity asset {a.get('key')} must NOT have dual_strategy trading plans (macro info only).")

    # Rule 5: NO Short CNH / RMB (人民幣嚴禁做空 — only LONG CNH / SELL USD/CNH or WAIT/HOLD allowed)
    short_rmb_pat = re.compile(r"(SHORT\s*CN[HY]|SELL\s*CN[HY]|LONG\s*USD\s*/\s*CN[HY]|BUY\s*USD\s*/\s*CN[HY]|沽空人民幣|造淡人民幣|做空人民幣|看空人民幣|沽空離岸人民幣)", re.I)
    for idea in ((analysis.get("cover") or {}).get("top_ideas") or []):
        txt_i = f"{idea.get('dir','')} {idea.get('pair','')} {idea.get('title','')}"
        if short_rmb_pat.search(txt_i):
            sys.exit(f"STRATEGY_POLICY_ERROR: Shorting RMB/CNH is strictly forbidden in cover.top_ideas: {txt_i}")
        pair_u = str(idea.get("pair", "")).strip().upper()
        if str(idea.get("asset_key") or "") == "CNH" and "LONG" in str(idea.get("dir", "")).upper() and pair_u.startswith("USD/CNH"):
            sys.exit(f"STRATEGY_POLICY_ERROR: LONG USD/CNH (= short RMB) is strictly forbidden: {txt_i}")
    for a in (analysis.get("assets") or []):
        if a.get("key") == "CNH" and a.get("dual_strategy"):
            for role, pl in (a["dual_strategy"] or {}).items():
                if not isinstance(pl, dict):
                    continue
                chk_s = f"{pl.get('badge','')} {pl.get('side','')} {pl.get('trigger','')}"
                if short_rmb_pat.search(chk_s):
                    sys.exit(f"STRATEGY_POLICY_ERROR: Shorting RMB/CNH forbidden in CNH dual_strategy.{role}: {pl.get('badge','')}")

    # Rule 6: NO media/wire source names in headlines or event titles (標題嚴禁出現新聞來源名)
    media_src_pat = re.compile(
        r"(金十數據|金十数据|金十早餐|金十快訊|金十|華爾街見聞|华尔街见闻|Investing\.com|鉅亨網|钜亨网|FXStreet|ActionFX|CnYes|CNBC)",
        re.I,
    )
    headline_fields = [
        ("cover.headline", (analysis.get("cover") or {}).get("headline", "")),
        ("cover.subheadline", (analysis.get("cover") or {}).get("subheadline", "")),
    ]
    for idx, c in enumerate((analysis.get("cover") or {}).get("live_catalysts") or []):
        headline_fields.append((f"cover.live_catalysts[{idx}].event", c.get("event", "")))
    for idx, ti in enumerate((analysis.get("cover") or {}).get("top_ideas") or []):
        headline_fields.append((f"cover.top_ideas[{idx}].title", ti.get("title", "")))
    for idx, ev in enumerate((analysis.get("hot_topics") or {}).get("events") or []):
        headline_fields.append((f"hot_topics.events[{idx}].title", ev.get("title", "")))
    for idx, ev in enumerate((analysis.get("geopolitics") or {}).get("events") or []):
        headline_fields.append((f"geopolitics.events[{idx}].title", ev.get("title", "")))
    for a in (analysis.get("assets") or []):
        headline_fields.append((f"assets[{a.get('key')}].live_event", a.get("live_event", "")))
    for fld, val in headline_fields:
        mh = media_src_pat.search(str(val or ""))
        if mh:
            sys.exit(f"HEADLINE_SOURCE_FORBIDDEN: Media source '{mh.group(0)}' not allowed in {fld}: {val}")

    # Rule 7: Mandatory substantive Long/Short rationale in dual_strategy for all 10 FX assets
    dir_pat = re.compile(r"\b(LONG|SHORT|BUY|SELL)\b|做多|造淡|買入|沽空|看升|看跌", re.I)
    for a in (analysis.get("assets") or []):
        ak = a.get("key")
        if ak in ("Gold", "WTI"):
            continue
        ds = a.get("dual_strategy") or {}
        if not isinstance(ds, dict) or not ds.get("primary") or not ds.get("tactical"):
            sys.exit(f"STRATEGY_RATIONALE_ERROR: FX asset {ak} must have both dual_strategy.primary and dual_strategy.tactical.")
        for role in ("primary", "tactical"):
            pl = ds.get(role) or {}
            bdg = str(pl.get("badge", "")).strip()
            trg = re.sub(r"\*\*", "", str(pl.get("trigger", ""))).strip()
            is_wait_cnh = (ak == "CNH" and role == "tactical")
            min_len = 18 if is_wait_cnh else 24
            if len(trg) < min_len:
                sys.exit(
                    f"STRATEGY_RATIONALE_ERROR: {ak}.dual_strategy.{role}.trigger is too short ({len(trg)} chars < {min_len}). "
                    f"Must explain concrete macro/event rationale for {'WAIT/HOLD' if is_wait_cnh else 'LONG/SHORT'}, not bare price levels: '{trg}'"
                )
            if not is_wait_cnh and not dir_pat.search(bdg):
                sys.exit(
                    f"STRATEGY_RATIONALE_ERROR: {ak}.dual_strategy.{role}.badge must state clear LONG/SHORT direction (e.g. 'LONG DXY' / 'SHORT EUR/USD'), got: '{bdg}'"
                )

    photo_cnt = embed_all_photos(analysis, market, force=args.force_refresh_photos)
    if photo_cnt > 0:
        try:
            with open(args.analysis, "w", encoding="utf-8") as af:
                json.dump(analysis, af, ensure_ascii=False, indent=2)
        except Exception:
            pass

    mk_json = json.dumps(market, ensure_ascii=False).replace("</", "<\\/")
    an_json = json.dumps(analysis, ensure_ascii=False).replace("</", "<\\/")

    html_out = (
        tpl.replace("__MARKET_DATA_JSON__", mk_json)
           .replace("__ANALYSIS_JSON__", an_json)
           .replace("__HERO_BANNER_DATA_URI__", "")
    )
    assert "#faf9f5" in html_out and "color-scheme: light" in html_out, "Light mode lock missing"
    assert not FORBIDDEN.search(tpl), "Forbidden term in template"

    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    with open(args.out, "w", encoding="utf-8") as f:
        f.write(html_out)

    print(f"BUILT_OK: {args.out} ({len(html_out.encode('utf-8')):,} bytes) | assets={len(analysis.get('assets', []))} | photos={photo_cnt} | compliance=PASS")

if __name__ == "__main__":
    main()
