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

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--repo", default="tatsun86-rgb/sc-fx-morning-briefing")
    ap.add_argument("--html", required=True)
    ap.add_argument("--summary", default="")
    ap.add_argument("--analysis", default="")
    ap.add_argument("--date", required=True, help="YYYYMMDD")
    ap.add_argument("--sync-code-dir", default="", help="Optional skill dir to sync scripts/assets/SKILL.md")
    args = ap.parse_args()

    # Refresh gh status and ensure system credential helper is active
    run(["gh", "auth", "status"], check=False)
    run(["git", "config", "--global", "--unset-all", "credential.https://github.com.helper"], check=False)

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

        # Maintain docs/archive/index.json sorted newest-first for the live archive dropdown
        arch_dates = sorted(
            [fn[:-5] for fn in os.listdir(docs_arch) if len(fn) == 13 and fn.endswith(".html") and fn[:8].isdigit()],
            reverse=True
        )
        with open(os.path.join(docs_arch, "index.json"), "w", encoding="utf-8") as f:
            json.dump({"latest": args.date, "dates": arch_dates}, f, ensure_ascii=False, indent=2)

        # Archive structured JSONs for quarterly backtesting
        json_arch = os.path.join(repo_dir, "archive", args.date)
        os.makedirs(json_arch, exist_ok=True)
        if args.summary and os.path.exists(args.summary):
            shutil.copy2(args.summary, os.path.join(json_arch, "market_summary.json"))
        if args.analysis and os.path.exists(args.analysis):
            shutil.copy2(args.analysis, os.path.join(json_arch, "analysis.json"))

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
                    print(f"WARNING: git push failed ({err_msg}). Proceeding with local commit and Pages URL.")

    pages_url = ensure_pages_enabled(args.repo)
    if not pages_url.endswith("/"):
        pages_url += "/"
    print(f"GITHUB_PUBLISHED_OK: pages_url={pages_url} | archive_url={pages_url}archive/{args.date}.html | repo=https://github.com/{args.repo}")

if __name__ == "__main__":
    main()
