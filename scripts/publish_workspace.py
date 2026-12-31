#!/usr/bin/env python3
"""
Standard Chartered HK TS Morning FX Briefing — Google Workspace Publisher
Publishes daily outputs to:
  1. Google Drive folder `SC_FX_Morning_Briefing`
  2. Native Google Doc (converted from .docx so NotebookLM imports directly with 0 manual upload)
  3. HTML archive in Drive
  4. Persistent Google Sheet tracker (`SC HK TS FX 每日策略與渣打目標追蹤表`) with 2 tabs:
       - `SC目標與每日快照` (12 assets daily snapshot + SC 3M/12M targets)
       - `Top3策略覆盤戰績` (daily Top 3 Long/Short ideas + live spot track-record updater)
  5. Formatted HTML Gmail Draft ready before 06:30 HKT (safe in unattended scheduled runs)

Usage:
  python3 publish_workspace.py \
    --market market_data.json \
    --analysis analysis.json \
    --docx ts_fx_morning_briefing_YYYYMMDD.docx \
    --html ts_fx_morning_briefing_YYYYMMDD.html \
    --out-manifest workspace_links.json \
    [--live-url https://...] \
    [--canva-url https://...]
"""
import argparse, json, os, re, subprocess, sys, tempfile, time

FOLDER_NAME = "SC_FX_Morning_Briefing"
SHEET_TITLE = "SC HK TS FX 每日策略與渣打目標追蹤表"
TAB_SNAP = "SC目標與每日快照"
TAB_TRACK = "Top3策略覆盤戰績"
DEFAULT_FOLDER_ID = "18f8Bl6_MksBbm43r1w_Sz2ZvxQzbBAl-"
DEFAULT_SHEET_ID = "1jMtHCbyIlFud_Y-TjLW0UPrsyLLMgN_b93iEi20bkno"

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

MEDIA_SOURCE_IN_HEADLINE = re.compile(
    r"(金十數據|金十数据|金十早餐|金十快訊|金十|華爾街見聞|华尔街见闻|Investing\.com|鉅亨網|钜亨网|FXStreet|ActionFX|CnYes|CNBC)",
    re.I,
)

def run_cli(cmd, retries=5, base_sleep=15):
    for attempt in range(1, retries + 1):
        res = subprocess.run(cmd, capture_output=True, text=True)
        if res.returncode == 0:
            return res.stdout.strip()
        err = (res.stderr or "") + "\n" + (res.stdout or "")
        if any(k in err for k in ("RATE_LIMIT_EXCEEDED", "rateLimitExceeded", "429", "Quota exceeded", "backendError", "503")):
            if attempt < retries:
                wait_s = min(65, base_sleep * attempt)
                print(f"[retry {attempt}/{retries}] Rate limit/transient hit on {cmd[0]}; sleeping {wait_s}s...", file=sys.stderr)
                time.sleep(wait_s)
                continue
        raise RuntimeError(f"Command failed ({res.returncode}): {' '.join(cmd)}\n{err.strip()}")

def strip_md(s):
    return re.sub(r"\*\*([^*]+)\*\*", r"\1", str(s or ""))

def md_to_html_bold(s):
    import html as _h
    esc = _h.escape(str(s or ""))
    esc = re.sub(r"\*\*([^*]+)\*\*", r"<strong style='color:#181A1F'>\1</strong>", esc)
    esc = re.sub(r"(【[^】]+】)", r"<strong style='color:#1F4E5F'>\1</strong>", esc)
    return esc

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

def get_sc_dir_label(key, stance_text):
    st = strip_md(stance_text)
    if key == "DXY": return "中線回落"
    if key == "WTI": return "看淡油價"
    if key == "Gold" or "中性" in st: return "中性配置"
    if key in ("CHF", "SGD"): return "短穩中升"
    if key == "NZD": return "商品首選"
    if "看好" in st or "建設性" in st: return "中線看升"
    return "渣打觀點"

def parse_id_from_output(out):
    # Try JSON first
    try:
        j = json.loads(out)
        if isinstance(j, dict):
            for k in ("id", "fileId", "spreadsheetId", "documentId"):
                if j.get(k):
                    return j[k]
        elif isinstance(j, list) and j and isinstance(j[0], dict) and j[0].get("id"):
            return j[0]["id"]
    except Exception:
        pass
    # Regex fallback for ID: ... or /d/<ID>/ or /folders/<ID>
    for pat in (
        r"/document/d/([a-zA-Z0-9_-]{20,})",
        r"/spreadsheets/d/([a-zA-Z0-9_-]{20,})",
        r"/folders/([a-zA-Z0-9_-]{15,})",
        r"/file/d/([a-zA-Z0-9_-]{20,})",
        r"(?:ID|Id|id)[\s:=]+([a-zA-Z0-9_-]{15,})",
    ):
        m = re.search(pat, out)
        if m:
            return m.group(1)
    return None

def ensure_drive_folder():
    if DEFAULT_FOLDER_ID:
        return DEFAULT_FOLDER_ID
    out = run_cli(["gdrive", "readonly", "search", "--name-exact", FOLDER_NAME, "--type", "folder", "--json"])
    items = json.loads(out) if out else []
    for it in items:
        if it.get("name") == FOLDER_NAME and not it.get("trashed"):
            return it["id"]
    out = run_cli(["gdrive", "mutate", "mkdir", FOLDER_NAME, "--json"])
    fid = parse_id_from_output(out)
    if not fid:
        raise RuntimeError(f"Could not parse folder ID from: {out}")
    return fid

def upload_or_update_drive(local_path, target_name, folder_id, mime_type=None):
    # Search existing inside folder
    out = run_cli(["gdrive", "readonly", "search", "--parent-id", folder_id, "--name-exact", target_name, "--json"])
    items = json.loads(out) if out else []
    existing_id = None
    for it in items:
        if not it.get("trashed"):
            existing_id = it.get("id")
            break

    # Copy to temp path with desired exact filename so Drive picks up clean name
    with tempfile.TemporaryDirectory() as td:
        ext = os.path.splitext(local_path)[1]
        clean_file = os.path.join(td, target_name if (not mime_type and target_name.endswith(ext)) else (target_name + ext if mime_type else target_name))
        with open(local_path, "rb") as src, open(clean_file, "wb") as dst:
            dst.write(src.read())

        if existing_id:
            cmd = ["gdrive", "mutate", "update", existing_id, clean_file]
            if mime_type:
                cmd += ["--mime-type", mime_type]
            run_cli(cmd)
            return existing_id
        else:
            cmd = ["gdrive", "mutate", "upload", clean_file, "--parent", folder_id, "--json"]
            if mime_type:
                cmd += ["--mime-type", mime_type]
            uout = run_cli(cmd)
            fid = parse_id_from_output(uout)
            if not fid:
                raise RuntimeError(f"Could not parse uploaded file ID from: {uout}")
            # Ensure exact title without extension for native Google Docs
            if mime_type == "application/vnd.google-apps.document":
                try:
                    run_cli(["gdrive", "mutate", "rename", fid, target_name])
                except Exception:
                    pass
            return fid

def ensure_and_update_sheet(market, analysis, folder_id, date_iso):
    sheet_id = DEFAULT_SHEET_ID or None
    if not sheet_id:
        out = run_cli(["gdrive", "readonly", "search", "--name-exact", SHEET_TITLE, "--type", "spreadsheet", "--json"])
        items = json.loads(out) if out else []
        for it in items:
            if not it.get("trashed"):
                sheet_id = it.get("id")
                break

    newly_created = False
    if not sheet_id:
        cout = run_cli(["gsheets", "mutate", "create", "--title", SHEET_TITLE])
        sheet_id = parse_id_from_output(cout)
        if not sheet_id:
            raise RuntimeError(f"Could not parse spreadsheet ID from: {cout}")
        newly_created = True
        try:
            run_cli(["gdrive", "mutate", "mv", sheet_id, folder_id])
        except Exception as e:
            print(f"[warn] Could not move sheet into folder: {e}", file=sys.stderr)

        # Rename default sheet (id 0) and add second tab
        run_cli(["gsheets", "mutate", "rename-sheet", sheet_id, "--sheet-id", "0", "--title", TAB_SNAP])
        run_cli(["gsheets", "mutate", "add-sheet", sheet_id, "--title", TAB_TRACK])

        # Write headers via batch JSON
        headers_ops = [
            {"op": "write", "range": f"'{TAB_SNAP}'!A1", "data": [[
                "日期", "資產 / 貨幣對", "最新現價", "1日升跌", "5日升跌",
                "渣打 3M 目標", "渣打 12M 目標", "12M 實質空間", "渣打方向", "CIO 核心觀點"
            ]]},
            {"op": "write", "range": f"'{TAB_TRACK}'!A1", "data": [[
                "日期", "方向", "貨幣對", "部署週期", "策略主題",
                "開倉現價", "入場 / 目標 / 止蝕", "最新追蹤現價", "最新表現備註"
            ]]},
        ]
        with tempfile.NamedTemporaryFile("w", suffix=".json", delete=False, encoding="utf-8") as tf:
            json.dump(headers_ops, tf, ensure_ascii=False)
            tf_path = tf.name
        try:
            run_cli(["gsheets", "mutate", "batch", sheet_id, "-f", tf_path])
        finally:
            os.unlink(tf_path)

        # Style headers on both tabs
        slist_out = run_cli(["gsheets", "readonly", "list-sheets", sheet_id, "--json"])
        slist = json.loads(slist_out) if slist_out else []
        for sh in slist:
            sid = str(sh.get("sheetId", sh.get("id", 0)))
            cols = 10 if sh.get("title") == TAB_SNAP else 9
            run_cli([
                "gsheets", "mutate", "format", sheet_id,
                "--sheet-id", sid, "--start-row", "0", "--end-row", "1",
                "--start-col", "0", "--end-col", str(cols),
                "--bold", "--bg-color", "#1F4E5F", "--fg-color", "#FFFFFF", "--align", "CENTER"
            ])
            run_cli(["gsheets", "mutate", "freeze", sheet_id, "--sheet-id", sid, "--rows", "1"])

    # Check if today's date already exists in Tab 1 & Tab 2
    snap_existing = run_cli(["gsheets", "readonly", "read", sheet_id, f"'{TAB_SNAP}'!A1:A500", "--json"])
    snap_dates = {r[0] for r in (json.loads(snap_existing) if snap_existing else []) if r}

    track_existing_raw = run_cli(["gsheets", "readonly", "read", sheet_id, f"'{TAB_TRACK}'!A1:I200", "--json"])
    track_rows = json.loads(track_existing_raw) if track_existing_raw else []
    track_dates = {r[0] for r in track_rows[1:] if r}

    tg_items = (((market.get("sc_house_view") or {}).get("targets") or {}).get("items") or {})
    assets = analysis.get("assets") or []
    asset_by_key = {a["key"]: a for a in assets}
    cov = analysis.get("cover") or {}

    batch_ops = []

    # 1) Append today's 12 asset snapshots if not already logged
    if date_iso not in snap_dates:
        order = ["DXY", "EUR", "GBP", "JPY", "AUD", "NZD", "CAD", "CHF", "SGD", "CNH", "Gold", "WTI"]
        rows1 = []
        for k in order:
            if k not in tg_items:
                continue
            tg = tg_items[k]
            md = get_asset_market(market, k)
            pm = PAIR_META[k]
            dec = int(md.get("dec", 2))
            spot_v = md.get("spot")
            sp = f"USD {spot_v:,.{dec}f}" if (spot_v is not None and k in ("Gold", "WTI")) else (f"{spot_v:.{dec}f}" if spot_v is not None else "--")
            a = asset_by_key.get(k) or {}
            stance_zh = strip_md(a.get("sc_table_stance") or tg.get("stance", ""))
            imp = calc_implied_12m(k, spot_v, tg.get("t12m"))
            rows1.append([
                date_iso, pm["pair"], sp, fmt_pct(md.get("c1")), fmt_pct(md.get("c5")),
                str(tg.get("t3m", "--")), str(tg.get("t12m", "--")),
                imp[1] if imp else "--", get_sc_dir_label(k, stance_zh), stance_zh
            ])
        if rows1:
            batch_ops.append({"op": "append", "range": f"'{TAB_SNAP}'!A1", "data": rows1})

    # 2) Update live spot & performance notes for prior rows in Tab 2
    pair_to_key = {v["pair"]: k for k, v in PAIR_META.items()}
    for ridx, row in enumerate(track_rows[1:], start=2):
        if len(row) < 6:
            continue
        r_date, r_dir, r_pair = row[0], row[1], row[2]
        if r_date == date_iso:
            continue
        # Match primary asset key by earliest position in pair label (avoids matching secondary cross like AUD in 'NZD/USD or AUD/NZD')
        matched_k = None
        best_pos = 10**9
        for k, pm in PAIR_META.items():
            for needle in (pm["pair"], k):
                pos = r_pair.find(needle)
                if pos != -1 and pos < best_pos:
                    best_pos = pos
                    matched_k = k
        if not matched_k:
            continue
        md = get_asset_market(market, matched_k)
        cur_spot = md.get("spot")
        if cur_spot is None:
            continue
        m_num = re.search(r"[0-9][0-9,.]*", str(row[5]))
        if not m_num:
            continue
        entry_val = float(m_num.group(0).replace(",", ""))
        if entry_val <= 0:
            continue
        raw_chg = (cur_spot - entry_val) / entry_val * 100.0
        is_short = "SHORT" in str(r_dir).upper()
        dir_pnl = -raw_chg if is_short else raw_chg
        dec = int(md.get("dec", 2))
        cur_s = f"USD {cur_spot:,.{dec}f}" if matched_k in ("Gold", "WTI") else f"{cur_spot:.{dec}f}"
        note = f"方向{'獲利' if dir_pnl >= 0 else '浮虧'} {'+' if dir_pnl > 0 else ''}{dir_pnl:.2f}%（更新 {date_iso}）"
        batch_ops.append({"op": "write", "range": f"'{TAB_TRACK}'!H{ridx}:I{ridx}", "data": [[cur_s, note]]})

    # 3) Append today's Top 3 Long/Short strategies if not already logged
    if date_iso not in track_dates:
        rows2 = []
        for idea in (cov.get("top_ideas") or [])[:3]:
            ak = idea.get("asset_key", "")
            md = get_asset_market(market, ak)
            dec = int(md.get("dec", 2))
            spot_v = md.get("spot")
            sp = f"USD {spot_v:,.{dec}f}" if (spot_v is not None and ak in ("Gold", "WTI")) else (f"{spot_v:.{dec}f}" if spot_v is not None else "--")
            a = asset_by_key.get(ak) or {}
            pri_lvl = ((a.get("dual_strategy") or {}).get("primary") or {}).get("levels", "--")
            rows2.append([
                date_iso,
                str(idea.get("dir", "")),
                str(idea.get("pair", "")),
                str(idea.get("horizon", "")),
                strip_md(idea.get("title", "")),
                sp,
                strip_md(pri_lvl),
                sp,
                "今日新開倉追蹤"
            ])
        if rows2:
            batch_ops.append({"op": "append", "range": f"'{TAB_TRACK}'!A1", "data": rows2})

    if batch_ops:
        with tempfile.NamedTemporaryFile("w", suffix=".json", delete=False, encoding="utf-8") as tf:
            json.dump(batch_ops, tf, ensure_ascii=False)
            tf_path = tf.name
        try:
            run_cli(["gsheets", "mutate", "batch", sheet_id, "-f", tf_path])
        finally:
            os.unlink(tf_path)

    if newly_created:
        try:
            slist_out = run_cli(["gsheets", "readonly", "list-sheets", sheet_id, "--json"])
            for sh in (json.loads(slist_out) if slist_out else []):
                sid = str(sh.get("sheetId", sh.get("id", 0)))
                cols = 10 if sh.get("title") == TAB_SNAP else 9
                run_cli(["gsheets", "mutate", "autosize", sheet_id, "--sheet-id", sid, "--start-col", "0", "--end-col", str(cols)])
        except Exception:
            pass

    return sheet_id

def get_primary_email():
    out = run_cli(["gmail", "readonly", "sendas"])
    for ln in out.splitlines():
        m = re.search(r"([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,})", ln)
        if m and "true" in ln.lower():
            return m.group(1)
    for ln in out.splitlines():
        m = re.search(r"([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,})", ln)
        if m:
            return m.group(1)
    raise RuntimeError(f"Could not find primary Gmail address from sendas output:\n{out}")

def pick_and_prepare_hero_photo(market, analysis, date_ymd):
    """Select the single most relevant daily FX/macro news photo and save a clean resized local JPEG for inline CID embedding."""
    import urllib.request, ssl
    from io import BytesIO
    try:
        from PIL import Image
    except Exception:
        Image = None

    cov = analysis.get("cover") or {}
    idea_keys = [str(x.get("asset_key", "")).upper() for x in (cov.get("top_ideas") or [])[:3]]
    candidates = []
    for idx, n in enumerate(market.get("news") or []):
        u = str(n.get("image_url") or "").strip()
        if not u or not u.startswith("http") or "investing.com" in u or "forexlive.com" in u:
            continue
        tags = [str(t).upper() for t in (n.get("tags") or [])]
        src = str(n.get("src") or "")
        score = 0
        if idea_keys and idea_keys[0] in tags:
            score += 10
        elif any(k in tags for k in idea_keys[1:]):
            score += 6
        if any(t in tags for t in ("USD", "JPY", "EUR", "GBP", "AUD", "NZD", "CAD", "CHF", "SGD", "CNH")):
            score += 4
        if src in ("CNBC", "CnYes", "ActionFX", "FXStreetHK", "ING"):
            score += 5
        if "_L." in u or "/l/" in u or ".jpeg" in u:
            score += 2
        if "GOLD" in tags or "OIL" in tags:
            score += 2
        candidates.append((score, -idx, u, strip_md(n.get("title", "")), src))

    # Add fallback candidates from live catalysts or verified high-res news
    for cat in (cov.get("live_catalysts") or []):
        pu = str(cat.get("photo_url") or "").strip()
        if pu and pu.startswith("http") and "investing.com" not in pu and "forexlive.com" not in pu:
            candidates.append((8, -999, pu, strip_md(cat.get("event", "")), str(cat.get("photo_credit", "即時外匯焦點"))))

    # Add permanent fallback photo candidate
    candidates.append((1, -9999, "https://image.cnbcfm.com/api/v1/image/108567671-1796847003198-gettyimages-2308477161-AFP_E2239B4.jpeg?v=1796847026&w=1920&h=1080", "美聯儲官員與利率政策記者會", "CNBC / AFP"))

    candidates.sort(reverse=True)
    ctx = ssl.create_default_context()
    ctx.check_hostname = False
    ctx.verify_mode = ssl.CERT_NONE

    for _, _, url, title, src in candidates:
        try:
            hdrs = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/126.0.0.0 Safari/537.36"}
            req = urllib.request.Request(url, headers=hdrs)
            with urllib.request.urlopen(req, timeout=8, context=ctx) as r:
                raw = r.read()
            if len(raw) < 5000:
                continue
            fname = f"fx_focus_{date_ymd}.jpg"
            out_path = os.path.join(tempfile.gettempdir(), fname)
            if Image is not None:
                im = Image.open(BytesIO(raw)).convert("RGB")
                w, h = im.size
                if w < 300 or h < 150:
                    continue
                max_w = 700
                if w > max_w:
                    nh = int(h * (max_w / w))
                    im = im.resize((max_w, nh), Image.LANCZOS)
                im.save(out_path, format="JPEG", quality=84, optimize=True)
            else:
                with open(out_path, "wb") as f:
                    f.write(raw)
            return out_path, fname, title[:90], src
        except Exception:
            continue
    return "", "", "", ""

EXTRA_RECIPIENTS = ["kevintatsun.ho@sc.com"]

def create_gmail_draft(market, analysis, date_iso, links, html_path=""):
    primary_email = get_primary_email()
    recipients = []
    for addr in [*EXTRA_RECIPIENTS, primary_email]:
        a = (addr or "").strip()
        if a and a.lower() not in {x.lower() for x in recipients}:
            recipients.append(a)
    to_email = ", ".join(recipients)
    cov = analysis.get("cover") or {}
    dn = ((market.get("sc_house_view") or {}).get("daily_navigator") or {})
    tg_meta = (((market.get("sc_house_view") or {}).get("targets") or {}).get("meta") or {})
    headline = strip_md(cov.get("headline", "每日外匯晨會簡報"))
    subject = f"[渣打香港 TS 外匯晨會] {date_iso}｜{headline}"
    date_ymd = date_iso.replace("-", "")

    # Select 1 featured daily news photo (embedded inline via CID — zero external URLs)
    hero_path, hero_cid, hero_title, hero_src = pick_and_prepare_hero_photo(market, analysis, date_ymd)
    hero_block = ""
    if hero_path and hero_cid:
        cap = hero_title if hero_title else "當日市場焦點"
        hero_block = (
            '<div style="margin-bottom:16px;border:1px solid #E2DFD5;border-radius:8px;overflow:hidden;background:#FAF9F5;">'
            f'<img src="cid:{hero_cid}" alt="{cap}" style="display:block;width:100%;max-height:320px;object-fit:cover;border:0;" />'
            f'<div style="padding:8px 12px;font-size:12px;color:#56585C;line-height:1.45;">{cap}</div>'
            '</div>'
        )

    pillars = cov.get("rm_briefing_pillars") or [cov.get("rm_briefing_summary", "")]
    pillars_html = "".join(
        f'<li style="margin:6px 0;line-height:1.6;">{md_to_html_bold(p)}</li>'
        for p in pillars[:3]
    )

    ideas_rows_html = ""
    for idea in (cov.get("top_ideas") or [])[:3]:
        is_short = "SHORT" in str(idea.get("dir", "")).upper()
        badge_bg = "#FCECEB" if is_short else "#EBF5F0"
        badge_fg = "#B42318" if is_short else "#2B6E52"
        ideas_rows_html += (
            f'<tr>'
            f'<td style="padding:9px 10px;border-bottom:1px solid #E2DFD5;white-space:nowrap;">'
            f'<span style="background:{badge_bg};color:{badge_fg};padding:3px 8px;border-radius:4px;font-weight:bold;font-size:12px;">'
            f'{strip_md(idea.get("dir", ""))} {strip_md(idea.get("pair", ""))}</span></td>'
            f'<td style="padding:9px 10px;border-bottom:1px solid #E2DFD5;font-weight:bold;color:#181A1F;">{strip_md(idea.get("title", ""))}</td>'
            f'<td style="padding:9px 10px;border-bottom:1px solid #E2DFD5;color:#2B2D33;line-height:1.5;">{md_to_html_bold(idea.get("desc", ""))}</td>'
            f'</tr>'
        )

    body_html = f"""<!DOCTYPE html>
<html><body style="margin:0;padding:18px;background:#FAF9F5;font-family:'Microsoft JhengHei',Arial,sans-serif;color:#2B2D33;">
  <div style="max-width:740px;margin:0 auto;background:#FFFFFF;border:1px solid #D8D4C8;border-radius:10px;overflow:hidden;">
    <div style="background:#0B3B49;padding:18px 22px;color:#FFFFFF;border-bottom:3px solid #C49A45;">
      <div style="font-size:11px;letter-spacing:1px;color:#F0C97A;font-weight:bold;">STANDARD CHARTERED HK · TREASURY SPECIALIST MORNING FX BRIEFING</div>
      <h2 style="margin:6px 0 4px 0;font-size:19px;color:#FFFFFF;">{headline}</h2>
      <div style="font-size:12px;color:#D8E8EE;">資料基準：{market.get('timestamp_hkt','')} ｜ 渣打日報：{dn.get('date','最新')} ｜ 渣打 3M/12M 目標：{tg_meta.get('date','')}</div>
    </div>
    <div style="padding:18px 22px;">
      {hero_block}

      <div style="background:#F4F3EE;border-left:4px solid #B38B3F;padding:12px 16px;border-radius:6px;margin-bottom:18px;">
        <div style="font-weight:bold;color:#0B3B49;font-size:14px;margin-bottom:6px;">🎙️ 晨會 30 秒口播 3 大支柱（RM 內部專用）</div>
        <ol style="margin:0;padding-left:20px;font-size:13.5px;">{pillars_html}</ol>
      </div>

      <div style="font-weight:bold;color:#0B3B49;font-size:14px;margin-bottom:8px;">🎯 今日 Top 3 純現貨外匯策略焦點</div>
      <table style="width:100%;border-collapse:collapse;font-size:13px;border:1px solid #E2DFD5;margin-bottom:18px;">
        <thead>
          <tr style="background:#0B3B49;color:#FFFFFF;">
            <th style="padding:8px 10px;text-align:left;">方向 / 貨幣對</th>
            <th style="padding:8px 10px;text-align:left;">核心主題</th>
            <th style="padding:8px 10px;text-align:left;">事件理據與部署重點</th>
          </tr>
        </thead>
        <tbody>{ideas_rows_html}</tbody>
      </table>

      <div style="font-size:11.5px;color:#56585C;border-top:1px solid #E2DFD5;padding-top:10px;line-height:1.5;">
        <strong>Standard Chartered | 僅限內部使用 Strictly for internal use only</strong>
      </div>
    </div>
  </div>
</body></html>"""

    # Compliance self-audit (including strict zero-external-link and clean headline check!)
    bad = [w for w in FORBIDDEN_TERMS if re.search(re.escape(w), body_html, re.I)]
    if "$" in body_html:
        bad.append("LITERAL_DOLLAR_SIGN($)")
    mh = MEDIA_SOURCE_IN_HEADLINE.search(headline)
    if mh:
        bad.append(f"HEADLINE_SOURCE_FORBIDDEN({mh.group(0)})")
    for ext_host in ("github.io", "github.com", "docs.google.com", "drive.google.com", "canva.com", "http://", "https://"):
        if ext_host in body_html.lower():
            bad.append(f"EXTERNAL_LINK_FORBIDDEN({ext_host})")
    if bad:
        raise RuntimeError(f"GMAIL_COMPLIANCE_FAIL: {bad}")

    if not html_path or not os.path.isfile(html_path):
        raise RuntimeError(f"GMAIL_ATTACHMENT_MISSING: Offline HTML file required for RM draft ({html_path})")

    with tempfile.NamedTemporaryFile("w", suffix=".html", delete=False, encoding="utf-8") as tf:
        tf.write(body_html)
        tf_path = tf.name
    try:
        cmd = [
            "gmail", "mutate", "create-draft",
            "--to", to_email,
            "--subject", subject,
            "--body-file", tf_path,
            "--html",
            "--file", html_path,
        ]
        if hero_path and os.path.isfile(hero_path):
            cmd.extend(["--file", hero_path, "--inline"])
        out = run_cli(cmd)
    finally:
        os.unlink(tf_path)
        if hero_path and os.path.isfile(hero_path):
            try:
                os.unlink(hero_path)
            except Exception:
                pass
    return to_email, out

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--market", required=True)
    ap.add_argument("--analysis", required=True)
    ap.add_argument("--docx", required=True)
    ap.add_argument("--html", required=True)
    ap.add_argument("--out-manifest", required=True)
    ap.add_argument("--live-url", default="")
    ap.add_argument("--canva-url", default="")
    args = ap.parse_args()

    with open(args.market, encoding="utf-8") as f:
        market = json.load(f)
    with open(args.analysis, encoding="utf-8") as f:
        analysis = json.load(f)

    # Extract exact HKT date (prefer market.date_str YYYYMMDD; support both YYYY/MM/DD and YYYY-MM-DD)
    ds = str(market.get("date_str", "")).strip()
    if len(ds) == 8 and ds.isdigit():
        date_ymd = ds
        date_iso = f"{ds[:4]}-{ds[4:6]}-{ds[6:8]}"
    else:
        m_dt = re.search(r"(\d{4})[-/](\d{2})[-/](\d{2})", str(market.get("timestamp_hkt", "")))
        if m_dt:
            date_iso = f"{m_dt.group(1)}-{m_dt.group(2)}-{m_dt.group(3)}"
            date_ymd = f"{m_dt.group(1)}{m_dt.group(2)}{m_dt.group(3)}"
        else:
            date_iso = time.strftime("%Y-%m-%d")
            date_ymd = date_iso.replace("-", "")

    links = {
        "date": date_iso,
        "folder_id": DEFAULT_FOLDER_ID,
        "folder_url": f"https://drive.google.com/drive/folders/{DEFAULT_FOLDER_ID}",
        "doc_id": "",
        "doc_url": "",
        "html_drive_id": "",
        "html_drive_url": "",
        "sheet_id": DEFAULT_SHEET_ID,
        "sheet_url": f"https://docs.google.com/spreadsheets/d/{DEFAULT_SHEET_ID}/edit",
        "live_url": args.live_url,
        "canva_url": args.canva_url,
        "warnings": [],
    }

    # 1. PRIORITY #1: Create formatted HTML Gmail draft FIRST (independent of Google Drive rate limits!)
    email_addr, draft_out = create_gmail_draft(market, analysis, date_iso, links, html_path=args.html)
    links["email"] = email_addr
    links["gmail_draft_output"] = draft_out

    # 2. Persistent Google Sheet tracker (uses gsheets API directly via cached DEFAULT_SHEET_ID — zero Drive quota!)
    try:
        sheet_id = ensure_and_update_sheet(market, analysis, links["folder_id"], date_iso)
        links["sheet_id"] = sheet_id
        links["sheet_url"] = f"https://docs.google.com/spreadsheets/d/{sheet_id}/edit"
    except Exception as e:
        links["warnings"].append(f"sheets_update_warn: {str(e)[:220]}")
        print(f"[warn] Google Sheets update skipped after retries: {e}", file=sys.stderr)

    # 3. Google Drive folder + Native Google Doc (NotebookLM ready) + HTML archive (fault-isolated against Drive 403 rate limits)
    try:
        folder_id = ensure_drive_folder()
        links["folder_id"] = folder_id
        links["folder_url"] = f"https://drive.google.com/drive/folders/{folder_id}"
        doc_name = f"SC_FX_晨會簡報底稿_{date_ymd}"
        doc_id = upload_or_update_drive(args.docx, doc_name, folder_id, mime_type="application/vnd.google-apps.document")
        links["doc_id"] = doc_id
        links["doc_url"] = f"https://docs.google.com/document/d/{doc_id}/edit"
    except Exception as e:
        links["warnings"].append(f"drive_doc_warn: {str(e)[:220]}")
        print(f"[warn] Google Drive Doc upload skipped after retries: {e}", file=sys.stderr)

    try:
        html_name = f"ts_fx_morning_briefing_{date_ymd}.html"
        html_id = upload_or_update_drive(args.html, html_name, links["folder_id"], mime_type=None)
        links["html_drive_id"] = html_id
        links["html_drive_url"] = f"https://drive.google.com/file/d/{html_id}/view"
    except Exception as e:
        links["warnings"].append(f"drive_html_warn: {str(e)[:220]}")
        print(f"[warn] Google Drive HTML archive skipped after retries: {e}", file=sys.stderr)

    with open(args.out_manifest, "w", encoding="utf-8") as f:
        json.dump(links, f, ensure_ascii=False, indent=2)

    warn_tag = f" | warnings={len(links['warnings'])}" if links["warnings"] else ""
    print(f"WORKSPACE_PUBLISHED_OK: gmail_draft_to={email_addr} | doc={links['doc_url'] or 'rate_limited'} | sheet={links['sheet_url']} | folder={links['folder_url']}{warn_tag} | compliance=PASS")

if __name__ == "__main__":
    main()
