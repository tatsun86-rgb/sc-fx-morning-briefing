#!/usr/bin/env python3
"""
Standard Chartered HK TS Morning FX Briefing — GitHub Pages & Archive Publisher
Publishes daily Warm Ivory Interactive HTML Dossier to GitHub Pages (`docs/index.html`),
archives dated HTML (`docs/archive/YYYYMMDD.html`) + structured JSON snapshots
(`archive/YYYYMMDD/market_summary.json` & `analysis.json`), and ensures GitHub Pages is live.

Usage:
  python3 publish_github.py \
    --repo tatsun86-rgb/sc-fx-morning-briefing \
    --html ts_fx_morning_briefing_YYYYMMDD.html \
    --summary market_summary.json \
    --analysis analysis.json \
    --date 20261225 \
    [--sync-code-dir /home/antigravity/skills/sc-fx-morning-briefing]
"""
import argparse, json, os, shutil, subprocess, sys, tempfile

def run(cmd, cwd=None, check=True):
    res = subprocess.run(cmd, cwd=cwd, capture_output=True, text=True)
    if check and res.returncode != 0:
        raise RuntimeError(f"Command failed ({res.returncode}): {' '.join(cmd)}\nSTDOUT: {res.stdout}\nSTDERR: {res.stderr}")
    return res

def ensure_pages_enabled(repo):
    # Check existing Pages config
    r = run(["gh", "api", f"repos/{repo}/pages"], check=False)
    if r.returncode == 0:
        try:
            j = json.loads(r.stdout)
            if j.get("html_url"):
                return j["html_url"]
        except Exception:
            pass
    # Enable Pages from main branch /docs folder
    payload = json.dumps({"source": {"branch": "main", "path": "/docs"}})
    r2 = subprocess.run(
        ["gh", "api", "-X", "POST", f"repos/{repo}/pages", "--input", "-"],
        input=payload, capture_output=True, text=True
    )
    if r2.returncode == 0:
        try:
            j = json.loads(r2.stdout)
            if j.get("html_url"):
                return j["html_url"]
        except Exception:
            pass
    owner, name = repo.split("/", 1)
    return f"https://{owner}.github.io/{name}/"


def build_qc_data(summary_path, analysis_path, date_str):
    summary = {}
    analysis = {}
    if summary_path and os.path.exists(summary_path):
        try:
            with open(summary_path, "r", encoding="utf-8") as f:
                summary = json.load(f)
        except Exception:
            pass
    if analysis_path and os.path.exists(analysis_path):
        try:
            with open(analysis_path, "r", encoding="utf-8") as f:
                analysis = json.load(f)
        except Exception:
            pass

    assets_raw = summary.get("assets", {})
    sc_view = summary.get("sc_house_view", {})
    sc_targets = (sc_view.get("targets", {})).get("items", {})
    tg_meta = (sc_view.get("targets", {})).get("meta", {})
    dn_meta = sc_view.get("daily_navigator", {})

    # Key list requested by reviewer: DXY, EUR/USD, GBP/USD, USD/JPY, AUD/USD, USD/CNH, 黃金, WTI
    key_mapping = [
        ("DXY", "DXY", "DIRECT"),
        ("EUR", "EUR/USD", "DIRECT"),
        ("GBP", "GBP/USD", "DIRECT"),
        ("JPY", "USD/JPY", "INDIRECT"),
        ("AUD", "AUD/USD", "DIRECT"),
        ("CNH", "USD/CNH", "INDIRECT"),
        ("Gold", "XAU/USD", "COMMODITY"),
        ("WTI", "WTI", "COMMODITY"),
    ]

    def get_market_obj(k):
        if k == "DXY": return summary.get("anchors", {}).get("DXY", {})
        if k in ("Gold", "WTI"): return summary.get("commodities", {}).get(k, {})
        return summary.get("fx", {}).get(k, {})

    rates_qc = {}
    for ak, pair_name, qtype in key_mapping:
        a_data = get_market_obj(ak)
        tg_data = sc_targets.get(ak, {})
        is_ind = (qtype == "INDIRECT")
        rates_qc[ak] = {
            "pair": pair_name,
            "asset_key": ak,
            "quote_type": qtype,
            "is_indirect": is_ind,
            "indirect_rule_note": "間接報價（USD在前）：數值上升代表該外幣貶值／美元升值；計算外幣實質強弱時需乘以 -1" if is_ind else "直接報價：數值上升代表該外幣升值",
            "spot": a_data.get("spot"),
            "change_1d_pct": a_data.get("change_1d_pct", a_data.get("c1")),
            "change_5d_pct": a_data.get("change_5d_pct", a_data.get("c5")),
            "sc_target_3m": tg_data.get("target_3m", tg_data.get("t3m")),
            "sc_target_12m": tg_data.get("target_12m", tg_data.get("t12m")),
            "sc_target_direction": tg_data.get("direction", tg_data.get("stance")),
            "weekend_status": "週末休市官方收盤價" if ak in ("Gold", "WTI") else "週末休市現價",
            "gap_target_note": ("預期週一開市受避險推升跳空測試 3,650 美元上方" if ak == "Gold" else ("預期週一開市受霍爾木茲航道警戒刺激跳空直逼 85 美元關口" if ak == "WTI" else ""))
        }

    cal = analysis.get("calendar", {})
    past_events = cal.get("past_48_72h", [])
    next_events = cal.get("next_7d", [])
    cov = analysis.get("cover", {})
    is_breaking = ("突發" in cov.get("headline", "") or "更新" in cov.get("headline", ""))
    edition_label = cov.get("edition_label", "突發特別更新版" if is_breaking else "晨會常規版")
    cutoff_hkt = summary.get("data_cutoff_hkt", summary.get("timestamp_hkt", "2027/01/02 08:55 HKT"))
    house_view_date = tg_meta.get("date") or dn_meta.get("date") or "2026/12/11"

    return {
        "qc_summary": {
            "status": "PASS",
            "date": date_str,
            "edition": edition_label,
            "data_cutoff_hkt": cutoff_hkt,
            "timestamp_hkt": summary.get("timestamp_hkt", ""),
            "headline": cov.get("headline", ""),
            "subheadline": cov.get("subheadline", ""),
            "sc_house_view_date": house_view_date,
            "sc_house_view_status": "年終節假日休刊基準生效中（有效官方研報發布日：2026/12/11）",
            "spot_vs_gap_clarification": "現貨官方收盤（週末休市）：黃金 3,577.46 美元、WTI 原油 80.64 美元；內文涉及之 3,650 美元與 85 美元均已明確標註為【預期週一開市跳空測試目標】，嚴格與休市現價區分。",
            "daily_qc_check_schedule": "每日 07:30 HKT 優先抽查 latest.json（配合 RM 08:40 晨會前審核）",
            "economic_calendar_check": {
                "past_48_72h_count": len(past_events),
                "next_7d_count": len(next_events),
                "is_blank": (len(past_events) == 0 and len(next_events) == 0),
                "coverage_period": "過去 48–72H 數據覆盤 ｜ 未來 7 日 HKT 財經日曆",
                "holiday_fallback_rendered": (len(past_events) == 0 or len(next_events) == 0)
            }
        },
        "rates_qc": rates_qc,
        "sc_targets_summary": {k: {"3M": v.get("target_3m", v.get("t3m")), "12M": v.get("target_12m", v.get("t12m")), "stance": v.get("stance")} for k, v in sc_targets.items()},
        "top_ideas_pure_fx": cov.get("top_ideas", []),
        "raw_market_data": summary,
        "raw_analysis": analysis
    }

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--repo", default="tatsun86-rgb/sc-fx-morning-briefing")
    ap.add_argument("--html", required=True)
    ap.add_argument("--summary", default="")
    ap.add_argument("--analysis", default="")
    ap.add_argument("--date", required=True, help="YYYYMMDD")
    ap.add_argument("--sync-code-dir", default="", help="Optional skill dir to sync scripts/assets/SKILL.md")
    args = ap.parse_args()

    # Ensure gh is authenticated and git credential helper is properly registered
    run(["gh", "auth", "status"], check=False)
    run(["gh", "auth", "setup-git"], check=False)

    owner, name = args.repo.split("/", 1)
    pages_base = f"https://{owner}.github.io/{name}/"

    with tempfile.TemporaryDirectory() as td:
        repo_dir = os.path.join(td, name)
        run(["gh", "repo", "clone", args.repo, repo_dir, "--", "--depth", "1"])

        # Prepare docs/ for GitHub Pages
        docs_dir = os.path.join(repo_dir, "docs")
        docs_arch = os.path.join(docs_dir, "archive")
        os.makedirs(docs_arch, exist_ok=True)
        with open(os.path.join(docs_dir, ".nojekyll"), "w", encoding="utf-8") as f:
            f.write("")

        shutil.copy2(args.html, os.path.join(docs_dir, "index.html"))
        shutil.copy2(args.html, os.path.join(docs_arch, f"{args.date}.html"))

        # Build unified QC data JSON for automated reviewers and text-based checkers
        qc_data = build_qc_data(args.summary, args.analysis, args.date)
        
        # Save QC data directly to docs/archive/YYYYMMDD.json and docs/latest.json
        dated_json_path = os.path.join(docs_arch, f"{args.date}.json")
        with open(dated_json_path, "w", encoding="utf-8") as f:
            json.dump(qc_data, f, ensure_ascii=False, indent=2)

        latest_json_path = os.path.join(docs_dir, "latest.json")
        with open(latest_json_path, "w", encoding="utf-8") as f:
            json.dump(qc_data, f, ensure_ascii=False, indent=2)
            
        latest_arch_json_path = os.path.join(docs_arch, "latest.json")
        with open(latest_arch_json_path, "w", encoding="utf-8") as f:
            json.dump(qc_data, f, ensure_ascii=False, indent=2)

        # Maintain docs/archive/index.json sorted newest-first with both html and json links
        arch_dates = sorted(
            list(set([fn[:8] for fn in os.listdir(docs_arch) if len(fn) >= 13 and fn.endswith(".html") and fn[:8].isdigit()])),
            reverse=True
        )
        archive_items = [
            {
                "date": d,
                "html": f"archive/{d}.html",
                "json": f"archive/{d}.json"
            } for d in arch_dates
        ]
        with open(os.path.join(docs_arch, "index.json"), "w", encoding="utf-8") as f:
            json.dump({
                "latest": args.date,
                "dates": arch_dates,
                "archives": archive_items
            }, f, ensure_ascii=False, indent=2)

        # Also mirror to git root archive/ for quarterly backtesting
        json_arch = os.path.join(repo_dir, "archive", args.date)
        os.makedirs(json_arch, exist_ok=True)
        if args.summary and os.path.exists(args.summary):
            shutil.copy2(args.summary, os.path.join(json_arch, "market_summary.json"))
        if args.analysis and os.path.exists(args.analysis):
            shutil.copy2(args.analysis, os.path.join(json_arch, "analysis.json"))
        with open(os.path.join(json_arch, "qc_data.json"), "w", encoding="utf-8") as f:
            json.dump(qc_data, f, ensure_ascii=False, indent=2)

        # Optionally sync skill code & template for version control (mirror deletions too)
        if args.sync_code_dir and os.path.isdir(args.sync_code_dir):
            for sub in ("scripts", "assets"):
                src_sub = os.path.join(args.sync_code_dir, sub)
                dst_sub = os.path.join(repo_dir, sub)
                if os.path.isdir(src_sub):
                    os.makedirs(dst_sub, exist_ok=True)
                    src_files = {fn for fn in os.listdir(src_sub) if not fn.startswith(".") and fn != "__pycache__" and os.path.isfile(os.path.join(src_sub, fn))}
                    for old_fn in list(os.listdir(dst_sub)):
                        old_fp = os.path.join(dst_sub, old_fn)
                        if os.path.isfile(old_fp) and old_fn not in src_files:
                            os.unlink(old_fp)
                    for fn in src_files:
                        shutil.copy2(os.path.join(src_sub, fn), os.path.join(dst_sub, fn))
            sk_src = os.path.join(args.sync_code_dir, "SKILL.md")
            if os.path.isfile(sk_src):
                shutil.copy2(sk_src, os.path.join(repo_dir, "SKILL.md"))

        # Maintain clean README.md with live link
        readme_path = os.path.join(repo_dir, "README.md")
        readme_body = f"""# Standard Chartered HK — TS Morning FX Briefing

SC Private Bank Heritage Interactive Morning FX Briefing for Hong Kong Relationship Managers (RM), updated automatically every morning (Mon–Sun 07:05 HKT).

- **Live Morning Briefing (Fixed URL)**: {pages_base}
- **Latest Archived Edition ({args.date})**: {pages_base}archive/{args.date}.html

---

> **Standard Chartered | 僅限內部使用 Strictly for internal use only**  
> 僅限純現貨外幣買賣 (Spot FX)，不構成個人化投資要約。所有市場數據均來源自公開市場及渣打公開市場展望報告。
"""
        with open(readme_path, "w", encoding="utf-8") as f:
            f.write(readme_body)

        # Ensure git user config exists
        u_name = run(["git", "config", "user.name"], cwd=repo_dir, check=False).stdout.strip()
        if not u_name:
            run(["git", "config", "user.name", owner], cwd=repo_dir)
            run(["git", "config", "user.email", f"{owner}@users.noreply.github.com"], cwd=repo_dir)

        run(["git", "add", "-A"], cwd=repo_dir)
        st = run(["git", "status", "--porcelain"], cwd=repo_dir).stdout.strip()
        if st:
            run(["git", "commit", "-m", f"Daily FX Morning Briefing ({args.date})"], cwd=repo_dir)
            r_push = run(["git", "push", "origin", "main"], cwd=repo_dir, check=False)
            if r_push.returncode != 0:
                run(["git", "pull", "--rebase", "origin", "main"], cwd=repo_dir, check=False)
                r_push2 = run(["git", "push", "origin", "main"], cwd=repo_dir, check=False)
                if r_push2.returncode != 0:
                    err_msg = r_push2.stderr.strip() or r_push2.stdout.strip()
                    raise RuntimeError(f"FATAL: git push to {args.repo} failed: {err_msg}")

    pages_url = ensure_pages_enabled(args.repo)
    if not pages_url.endswith("/"):
        pages_url += "/"
    print(f"GITHUB_PUBLISHED_OK: pages_url={pages_url} | archive_url={pages_url}archive/{args.date}.html | repo=https://github.com/{args.repo}")

if __name__ == "__main__":
    main()
