---
name: sc-fx-morning-briefing
description: Automated Standard Chartered Hong Kong Treasury Specialist (TS) morning FX briefing generator for Relationship Managers (RM), running Mon–Sun daily at 07:05 HKT. Fetches live SC Daily Navigator, SC Global Market Outlook official 3M & 12M FX/commodity targets, real 6-month daily OHLCV + SMA20/50/100/RSI for 13 assets, US Treasury nominal & TIPS real yields, HKMA HIBOR, CFTC COT, HKT calendar, Investing.com HK/EN Forex/Econ/Commodities RSS, Jin10 Global Financial Breakfast (金十全球財經早餐, FX/macro-filtered), Jin10 7x24 flash wire, WallstreetCN Forex/Global flash wire, and Tier-1 bank news with wire photos; compiles a Warm Ivory Editorial HTML Dossier and NotebookLM-ready Word Document (.docx); publishes the live interactive HTML to fixed-URL GitHub Pages (with daily HTML & JSON archive); generates a high-design Canva presentation when Canva MCP is available; and publishes automatically to Google Drive (native Google Doc for NotebookLM direct import + HTML archive), Google Sheets (persistent SC target & Top 3 FX-only strategy track record), and Gmail (clean offline-HTML-attachment morning briefing draft with 1 inline daily featured photo and zero external URLs).
---
# Standard Chartered HK TS Morning FX Briefing (Automated Pipeline)

## Target Audience & Persona
- **Audience**: Hong Kong Bank **Relationship Managers (RM) ONLY** (never mention Branch Manager / BM).
- **Schedule**: Runs **Monday–Sunday daily at 07:05 HKT** (ready ~07:15 HKT, right after Jin10 Global Financial Breakfast publishes ~06:55–07:02 HKT on weekdays). On Saturday/Sunday when spot FX markets are closed (and Jin10 Breakfast has no weekend issue), anchor prices to the latest Friday NY close, label clearly as `週末週度覆盤與下週開市前瞻`, and focus on weekly catalysts & Monday–Friday upcoming calendar.
- **Language**: Natural, institutional **Hong Kong Traditional Chinese / Cantonese (香港繁體中文)** — crisp internal morning briefing & face-to-face meeting tone.
- **Compliance & Data Integrity Red Lines (MANDATORY — ZERO EXCEPTIONS)**:
  1. **100% Spot FX ONLY (`純現貨外幣買賣`)** — NEVER mention `DCI`, `Accumulator`, `Decumulator`, `ELN`, `雙貨幣`, `累沽`, `累購`, or FX options anywhere.
  2. **ZERO WhatsApp / WeChat (`嚴禁出現 WhatsApp / WeChat / 微信`)** — bank policy strictly forbids suggesting messaging-app client pitches. All RM talking points are strictly for internal morning briefings and face-to-face / telephone discussions.
  3. **ZERO `$` dollar signs** anywhere in prose or JSON — always write `USD` (e.g., `USD 3,700`, `USD 4,300`), `HKD`, and **`S-NEER`** for the Singapore dollar nominal effective exchange rate (NEVER `S$NEER`).
  4. **NO macro scenario probabilities** (no soft-landing / no-landing / recession percentages).
  5. **嚴禁模擬 K 線（NO SYNTHETIC OHLCV CHARTS — FAIL-CLOSED）**: All 12 assets' 130-day OHLCV candlestick charts MUST come **100% from real live data fetched by `fetch_fx_data.py`**. If offline, network/DNS failure, or missing real bars occur, **STOP and report the error immediately** — NEVER fabricate, smooth, or simulate price paths (`build_presentation.py` enforces this fail-closed).
  6. **經濟日曆嚴格校準（STRICT CHINESE WEEKDAYS & ZERO PAST/FUTURE DUPLICATION）**: Every calendar date MUST use **Chinese weekday format** (e.g., `12/26(六)`, `12/31(四)`) — **NEVER** English weekdays like `(Sun)` or `(Tue)`. Already-released indicators belong ONLY in `past_48_72h` and MUST NEVER be duplicated into `next_7d`.
  7. **渣打官方目標價逐字對齊（EXACT VERBATIM SC TARGETS）**: Priority #1 Authority = Standard Chartered CIO House View (Daily Navigator + Market Watch + Official Global Market Outlook 3M & 12M targets). Every 3M & 12M target on Page 0 and inside all 12 asset cards MUST match `market_data.json -> sc_house_view.targets` **verbatim** — NEVER estimate from memory or reuse stale numbers. External Tier-1 bank quotes (`Goldman Sachs`, `MUFG`, `ING`, `Rabobank`, `BNY`, `UOB`, `OCBC`, `TD Securities`, `BBH`, `Pepperstone`, `Monex`, etc.) serve as named market-consensus commentary.
  8. **商品僅作宏觀資訊，交易策略 100% 限外匯（FX-ONLY STRATEGIES — NO COMMODITY TRADES）**: We do NOT trade commodities (`Gold`, `WTI`). Keep Gold & WTI market data, 6M charts, SC 3M/12M targets, and macro/FX-linkage commentary, but **NEVER put Gold or WTI in `cover.top_ideas`** and **NEVER put `dual_strategy` trading entries/targets/stops on `Gold` or `WTI` (`dual_strategy: null`)**!
  9. **人民幣嚴禁做空（NO SHORT CNH / RMB）**: For `CNH`, **NEVER suggest shorting RMB (`SHORT CNH`, `SELL CNH`, `LONG USD/CNH`, `BUY USD/CNH`, `沽空/造淡人民幣`)** anywhere in `cover.top_ideas` or `CNH.dual_strategy`. `CNH` primary strategy may only be **LONG CNH (買入人民幣／沽 USD/CNH)**, and its tactical card MUST be **HOLD / WAIT (觀望／暫緩買入人民幣)** with `side: "WAIT"`!
  10. **Gmail 晨會草稿簡潔無外鏈、內嵌當日焦點插圖＋離線 HTML 附件（CLEAN OFFLINE-ONLY GMAIL DRAFT）**: Inside the Gmail Draft (`publish_workspace.py`), **NEVER include ANY external URL** (NO GitHub Pages link, NO Google Doc / Sheets / Drive / Canva links — zero `http://` or `https://` URLs!), and **do NOT add verbose compliance/attachment-instruction banners**. Embed **1 featured daily news photo inline via CID** alongside the 30-sec 3 pillars, Top 3 FX-only table, and attach the standalone offline `ts_fx_morning_briefing_YYYYMMDD.html` file. (Surface GitHub Pages, Google Doc, Sheets, Drive, and Canva links ONLY in the chat reply to the user!)
  11. **SC Private Bank Heritage Light Mode ONLY (風格 A · 渣打私行典雅版)** (`#f4f3ee` alabaster silk canvas + `#ffffff` elevated cards + `#0b3b49` deep emerald-teal masthead with `#c49a45` champagne gold accent + petrol-gold underlined key terms + 12M target-space & 1D/5D strength visual micro-meters in HTML; structured Private Bank Editorial styling in `.docx`, Google Doc, Canva, and Gmail HTML draft) — enforced automatically by `assets/template.html`, `scripts/build_docx.py`, and `scripts/publish_workspace.py` (NO Spot FX Risk Calculator section).
  12. **雙向純現貨策略必須附帶實質理據（MANDATORY LONG & SHORT MACRO RATIONALES — FAIL-CLOSED）**: Inside every FX asset's `dual_strategy` (`DXY`, `EUR`, `GBP`, `JPY`, `AUD`, `NZD`, `CAD`, `CHF`, `SGD`), BOTH `primary` and `tactical` MUST clearly state **`LONG <PAIR>` or `SHORT <PAIR>`** in `badge` (NEVER vague `"TACTICAL RANGE"` without direction!), AND `trigger` MUST be at least **25–55 Chinese characters** explaining **the concrete macro, central-bank, yield-spread, or event rationale WHY** (NEVER bare price action like `"反彈至 106.50 分批造淡"` or `"回踩 105.80 輕倉博反彈"`!). For `CNH`, `primary` MUST be `LONG CNH` with full rationale (>= 25 chars) and `tactical` MUST be `HOLD / 暫緩買入人民幣` (`side: "WAIT"`) with risk/wait rationale (>= 20 chars). Enforced fail-closed by `build_presentation.py` (`STRATEGY_RATIONALE_ERROR`).
  13. **標題嚴禁出現媒體來源名稱、內文無需逐條標註新聞來源（CLEAN INSTITUTIONAL PROSE — ZERO WIRE SOURCE CLUTTER — FAIL-CLOSED）**:
      - **Headlines & event titles (`cover.headline`, `cover.subheadline`, `cover.live_catalysts[*].event`, `cover.top_ideas[*].title`, `geopolitics.events[*].title`, `assets[*].live_event`)**: **NEVER** mention media or wire source names (`金十數據`, `金十早餐`, `金十`, `華爾街見聞`, `Investing.com`, `鉅亨網`, `FXStreet`, `ActionFX`, `CNBC`, `CnYes`). State the market event directly! Enforced fail-closed by `build_presentation.py` (`HEADLINE_SOURCE_FORBIDDEN`).
      - **Body prose & bullets**: Write like an internal Standard Chartered Treasury Specialist desk memo — **do NOT prefix every bullet or calendar note with `"金十速報："` / `"華爾街見聞報導："` / `"據 Investing.com 稱："`**. Only name authoritative institutional views when citing official forecasts (`渣打 CIO`, `高盛`, `花旗`, `美銀`, `MUFG`, `ING`, `央行官方公報`).
  14. **重大突發與熱門重點事件深度全貌解析與 5 大模組黃金架構（UNIFIED 5-MODULE DOSSIER ARCHITECTURE）**:
      - **核心宗旨（貼市保證 · 零重覆）**：RM 必須緊貼市場（貼市）。客戶最關心的往往是當前佔據主流媒體頭條的重大突發事件（如美軍空襲古巴或中東局勢、乃至重大經貿法案）。為確保極致的閱讀效率與專業度，整份晨報**固定採用 5 大黃金模組**（`01 強弱排行` ➔ `02 一頁睇曬` ➔ `03 焦點事件與傳導` ➔ `04 央行矩陣` ➔ `05 數據與財經日曆`），**嚴禁在後續章節二次重覆同一事件**。
      - **焦點事件一件就夠（Top 1 Hot Topic Only · 一版過）**：Section 03 專門聚焦當前全市場最大單一焦點事件，卡片採「1×4 橫排平鋪」緊湊排版（卡片高度控制於 ~480px，電腦屏幕完全一版過免滾動）。
      - **四大結構化全貌解析（4-Tier Event Intelligence + FX Transmission）**：
        1. **01 · 戰略背景與起因（Strategic Context）**：精確起因、打擊/政策行動目標、時間線；
        2. **02 · 各方博弈與立場（Diplomatic Alignment）**：大國與周邊國家、受影響產業界的真實態度與連鎖反應；
        3. **03 · 外匯定價與傳導（Cross-Asset & FX Transmission）**：對美元（DXY）、相關非美貨幣（如 MXN、JPY、EUR、CNH）、長端美債息及黃金的實質傳導脈絡；
        4. **04 · 後續推演與關鍵時點（Upcoming Catalysts & Watchlist）**：未來關鍵閉門磋商、流動性回歸重定價與對客操作時點。
      - **粗體重點字眼（Selective Bolding）**：關鍵行動主體、官方聲明、點位與貨幣代碼全數粗體高亮（`**...**`），助 RM 15 秒掌握全貌。
      - **全端同步**：該 5 大模組架構同步體現於 HTML Dossier、Word 深度底稿（.docx）、Google Docs（供 NotebookLM 匯入查閱）及 Canva 簡報中。

  15. **全球央行矩陣嚴格以利率期貨與 OIS 掉期市場定價為基準（INTEREST RATE FUTURES & OIS BENCHMARK STANDARDIZATION — ZERO GUESSWORK）**: Section 04 全球 9 大央行之基準政策利率必須 100% 精準反映官方最新決議（如 BoJ 1.50%、BoE 4.00%、RBA 4.85%、BoC 2.75%、Fed 4.00%–4.25%），且「市場定價與前瞻」欄位必須統一採用**機構級利率期貨與 OIS 掉期市場之真實隱含機率、終端利率與降息/加息空間**作為權威標準（美聯儲以 CME FedWatch/30D Fed Funds 期貨 ZQ=F 與 SOFR SR3=F 為標準；歐央行以 €STR OIS 為標準；日銀以 TONA OIS 為標準；英倫銀行以 SONIA 利率期貨/掉期為標準；澳聯儲以 ASX 30D 現金利率期貨為標準；紐聯儲以 NZD OIS 為標準；加央行以 CORRA 掉期為標準；瑞央行以 SARON 互換為標準；人行以 DR007 及中金所國債期貨隱含收益率為標準），嚴禁主觀猜測或使用過期數月之陳舊數據。

## Exact Execution Steps (Every Morning Run)

### Step 1: Retrieve Bundled Files
Call `get_skill_resources` for `sc-fx-morning-briefing` with:
`["scripts/fetch_fx_data.py", "scripts/build_presentation.py", "scripts/build_docx.py", "scripts/publish_github.py", "scripts/publish_workspace.py", "assets/template.html"]`
Write them into your conversation's scratch directory (e.g., `<Artifact Directory Path>/scratch/sc_fx/`). Do NOT place a large banner image on page 1.

### Step 2: Fetch Live Data + Official SC 3M/12M Targets + 6M Real Candlesticks + Wire Photo URLs
Run:
```bash
python3 <scratch>/fetch_fx_data.py --out-dir <scratch>/out
```
If `fetch_fx_data.py` fails (DNS/network/offline) or returns fewer than all 12 real OHLCV candlestick series, **STOP and report the error** — NEVER synthesize or smooth chart prices.
This produces:
- `<scratch>/out/market_data.json` (full data + official SC 3M/12M targets + 130-day real OHLCV/SMA/RSI arrays + `news[*].image_url` authentic wire news photos from Investing.com HK/EN, CnYes, CNBC, ING, ActionFX + `live_wires` from Jin10 & WallstreetCN + `jin10_breakfast` FX/macro-filtered Jin10 Global Financial Breakfast)
- `<scratch>/out/market_summary.json` (compact summary without chart arrays — read this file!)

### Step 3: Verify News Freshness & Supplement Live Headlines (MANDATORY ANTI-STALE GUARD)
- Read `<scratch>/out/market_summary.json` and immediately verify `jin10_breakfast.issue_date`:
  - **MANDATORY FRESHNESS CHECK**: Check whether `jin10_breakfast.issue_date` equals **TODAY'S DATE (`YYYY-MM-DD`)**.
  - **FAIL-CLOSED LIVE SEARCH FALLBACK**: If `jin10_breakfast.available_today` is false, or `issue_date` is not today, or news items are from earlier dates: the agent **MUST immediately run `google_search`** querying `"金十數據 全球財經早餐" <TODAY_DATE>` or today's overnight foreign exchange / central bank / geopolitical breaking news, browse the fresh article, and inject today's authentic news into `<scratch>/out/market_data.json` and `<scratch>/out/market_summary.json`!
  - **NEVER use stale news from past days as today's headlines or catalysts**.
- Pay close attention to:
  - `sc_house_view.daily_navigator`, `sc_house_view.market_watch`, and `sc_house_view.targets.items` (all 12 assets' official SC 3M & 12M targets — priority #1).
  - `jin10_breakfast` (**金十數據全球財經早餐** — Mon–Fri ~06:55–07:02 HKT, pre-filtered for FX/rates/central-bank/geopolitics/trade/risk-alerts with A-share/HK-stock individual mover noise stripped; on weekends/holidays `available_today: false` and recent trading-day recap is optional context only). Select ONLY FX/macro-relevant high-signal news for RM talking points — and write findings cleanly in your own TS desk voice WITHOUT repeating "金十數據" in headlines or every bullet!
  - `news` (enriched with **Investing.com HK & EN Forex/Economy/Commodities**, **ING**, **CnYes**, **FXStreet HK**, **CNBC**, **ActionFX**, **BIS & G8 Central Banks**).
  - `live_wires.jin10` & `live_wires.wallstreetcn` for breaking overnight/Asian-session catalysts and surprise data releases!
- If Daily Navigator is older than 2 business days or extra named Tier-1 investment bank quotes are needed for today's top movers, run 1–2 quick `google_search` queries.

### Step 4: Write Deep Institutional Analysis (`<scratch>/out/analysis.json`)
Write `<scratch>/out/analysis.json` matching the Editorial Briefing Dossier 5-section schema (**100% Hong Kong Traditional Chinese — ZERO English prose leaks in tables or cards**, ZERO `$`, ZERO DCI/options, ZERO WhatsApp/WeChat, ZERO wire-source names in headlines):
- **MANDATORY KEY-TERM BOLDING RULE (`**重點字眼**` ACROSS ALL SECTIONS `00`–`05`)**:
  - Wrap the **2–3 most important key phrases, event conclusions, policy actions, or target numbers** in every prose bullet/cell across **ALL sections** (`cover.subheadline`, `cover.rm_briefing_pillars`, `cover.live_catalysts[*].impact`, `cover.top_ideas[*].desc`, `slide1_drivers`, `assets[*].sc_table_stance`, `assets[*].live_event`, `assets[*].live_impact`, `assets[*].rm_selling_points`, `assets[*].dual_strategy`, `assets[*].risk_note`, `central_banks`, `cb_conclusions`, `geopolitics`, `calendar`) using `**...**` (e.g., `**東京核心 CPI 破 3.1%**`、`**渣打 3M 目標 157 / 12M 151**`、`**162 干預警戒區**`). Keep bolding selective (~20–30% of text) so key points jump out cleanly at a glance!
- **STRICT 1-TO-1 EVENT PHOTO RELEVANCE & DAILY FRESH PHOTO RULE (ZERO STALE BASE64 REUSE)**:
  - 嚴禁重複使用前日 Base64 配圖字串或靜態線圖（如 SPR 儲備折線圖、紅圈剪影、宴會西裝照片、美元大眼合成圖等一律嚴禁出現）！
  - Every photo on `cover.live_catalysts` (3 cards), `hot_topics.events` (1 card), and `geopolitics.events` (2 cards) MUST depict the **exact person, central bank, bilateral flags, real ULCC oil tanker / energy infrastructure, or breaking event** described in that card — NEVER generic unrelated graphics, NEVER line charts disguised as photos, and NEVER `investinglive.com` / `forexlive.com` AI cartoons or English text-overlay graphics!
  - 每日必須動態根據當日最新突破事件與主題自動匹配抓取真實新聞實景或官方機構總部高解析度攝影（優先由 `CNBC`、`CnYes 鉅亨網`、`ActionFX`、`FXStreetHK`、`ING` 或 Wikimedia 官方建築與海事航道實景抓取；自動過濾防盜鏈 403 來源如 `Investing.com CDN`）。
  - 若更換事件標題或內容，嚴禁沿用舊 `photo_data_uri`；必須使用 `--force-refresh-photos` 強制重抓並重新壓縮為 16:9 Base64 JPEG（`build_presentation.py` 自動寫回 `analysis.json`），確保每日晨報插圖 100% 嶄新且與當日宏觀主題嚴絲合縫！
- `cover`: `{ headline (NO media source names!), subheadline (NO media source names!), rm_briefing_pillars: [3 concise numbered morning-briefing bullets with **bold** takeaways], rm_briefing_summary, live_catalysts: [{tag, ccy, event (NO media source names!), impact, photo_url, photo_query, photo_theme, photo_credit} x3], top_ideas: [{dir ("LONG"|"SHORT"), pair, asset_key, horizon, title, desc} x3], sc_house_summary: [3-4 bullets citing SC official 3M/12M targets] }`
- `slide1_drivers`: Object mapping `"EUR","GBP","AUD","NZD","JPY","CAD","CHF","SGD","CNH"` to concise **pure 24H objective market event & driver** strings with `**bold**` key drivers (NO House View in Section 01 rightmost column; do NOT prefix with wire-source names).
- `assets`: Array of **exact 12 objects** in order (`DXY`, `EUR`, `GBP`, `JPY` [pure USD/JPY spot], `AUD`, `NZD`, `CAD`, `CHF`, `SGD`, `CNH`, `Gold`, `WTI`). Designed for **true zero-scroll one-page viewing** (39% compact 2-panel Candlestick+RSI chart left : 61% event-driven RM pitch + two-way Long/Short strategy right!).
  - **CRITICAL CONTENT RULE FOR `rm_selling_points` (EVENT-DRIVEN RM PITCH — MINIMAL TECHNICAL JARGON, ZERO RETAIL FLUFF!)**:
    - NEVER write generic retail filler like "適合遊日／留學／置業／北上消費換匯剛需"!
    - **DO NOT overload `rm_selling_points` with technical-indicator jargon** (`SMA20/50/100`, `MACD`, `RSI`, `ATR`). RM pitches clients using **EVENTS, STORIES, CENTRAL BANK DECISIONS, MACRO CATALYSTS, & SC HOUSE VIEW**:
    1. **Point 1 (即時重磅事件切入)** — freshest 24–72H real-world event, data surprise, or policymaker speech (with `**bold**` core event; no wire-source prefix).
    2. **Point 2 (央行博弈與渣打 3M/12M 故事線)** — macro/central-bank policy divergence + fundamentals backing SC's official 3M & 12M target price (with `**bold**` targets & policy hook).
    3. **Point 3 (下個焦點事件日程與提早部署理由)** — concrete upcoming 1–4 week catalyst + at most 1–2 memorable round-number levels (with `**bold**` date/event & level).
  - **PURE FX STRATEGY RULES (`dual_strategy` — WITH MANDATORY LONG & SHORT RATIONALES!)**:
    - For **G10 FX & SGD (`DXY`, `EUR`, `GBP`, `JPY`, `AUD`, `NZD`, `CAD`, `CHF`, `SGD`)**: Include BOTH directions (`primary` + `tactical`) for pure Spot FX trading (`badge`, `side` `"BUY"|"SELL"`, `trigger`, `levels`).
      - `badge` MUST clearly name `LONG <PAIR>` or `SHORT <PAIR>` (NEVER vague `"TACTICAL RANGE"`!).
      - `trigger` MUST be **25–55 Chinese characters** giving the **substantive macro/rate/central-bank/event rationale WHY** (e.g., `"美聯儲最後一加後料於明年轉向減息，加上 106 上方屬過度鷹派定價區，趁 FOMC 紀要驗證美元見頂分批造淡"`), NOT bare `"反彈至 106.50 分批造淡"`!
    - For **`CNH` (離岸人民幣 — 嚴禁做空人民幣)**: `primary` may ONLY be **LONG CNH / 買入人民幣** (`badge: "LONG CNH（買入人民幣）"`, `trigger` >= 25 chars macro/trade/fixing rationale), and `tactical` MUST be **觀望／暫緩買入** (`badge: "HOLD / 暫緩買入人民幣"`, `side: "WAIT"`, `trigger` >= 20 chars risk rationale — NEVER `SHORT CNH` / `LONG USD/CNH`!).
    - For **`Gold` & `WTI` (商品僅作宏觀資訊，不設交易策略)**: Set `dual_strategy: null`! Their `rm_selling_points` cover **macro & FX-linkage context** (e.g., inflation, US real yields, CAD/EUR/AUD spillover), NEVER Buy/Sell commodity trade recommendations!
    - **`cover.top_ideas` MUST be 100% FX ONLY** (NEVER Gold, NEVER WTI, NEVER Short CNH!).
  - Schema per asset: `{ key, tab, title, chart_label, sc_table_stance (concise Traditional Chinese official SC stance with **bold** core point for Page 0 table — ZERO English!), sc_view_label, sc_short_tag, sc_tone ("bull"|"bear"|"neut"|"info"), extra_metric_label, extra_metric_val, live_event (NO media source names!), live_impact, rm_selling_points: [3 event-driven RM pitch points; macro FX-linkage for Gold/WTI], dual_strategy: { primary, tactical } | null (MUST be null for Gold & WTI), card2_views: [2 crisp bullets citing SC CIO + named Tier-1 banks], risk_note: "1 concise event-driven risk & key round-number watch level" }`
- `central_banks`: Array of 7–9 rows (Fed, ECB, BoJ, BoE, RBA, RBNZ, BoC, SNB, PBoC) with `{ bank, short_code, rate, rate_num (number), filter_group ("hawk"|"hold"), stance, stance_tone, macro_context, pricing, sc_implication }` (use `**bold**` key figures/actions).
- `cb_conclusions`: Array of 3 rich institutional bullets on central bank policy divergence & capital flows (with `**bold**` takeaways).
- `geopolitics`: `{ section_title, section_deck, events: [{ pill, meta, title, photo_url, photo_query, photo_theme, photo_credit, bullets: [3 bullets with **bold** facts], impacts: [{title, text (with **bold** asset impact)} x3] } x2] }`.
- `calendar`: `{ liquidity_note, past_48_72h: [{time, ccy, impact, event, values, impact_note}], next_7d: [{time, ccy, impact, event, values, watch_note}] }` (with `**bold**` key notes; **EVERY `time` MUST use Chinese weekday format like `12/26(六)`、`12/31(四)` — NEVER English `(Sun)`/`(Tue)`**; already-released data goes ONLY in `past_48_72h` and MUST NEVER repeat in `next_7d`).

### Step 5: Compile HTML Dossier + Detailed NotebookLM/Gemini Word Document (.docx)
1. Compile the Warm Ivory Editorial Briefing Dossier HTML:
```bash
python3 <scratch>/build_presentation.py \
  --market <scratch>/out/market_data.json \
  --analysis <scratch>/out/analysis.json \
  --template <scratch>/template.html \
  --out <Artifact Directory Path>/ts_fx_morning_briefing_YYYYMMDD.html \
  --force-refresh-photos
```
Verify `BUILT_OK ... photos=5 ... compliance=PASS`.

2. Ensure `python-docx` is installed (`python3 -c "import docx" 2>/dev/null || python3 -m pip install -q python-docx`) and compile the **Detailed NotebookLM / Gemini Word Document (`.docx`)**:
```bash
python3 <scratch>/build_docx.py \
  --market <scratch>/out/market_data.json \
  --analysis <scratch>/out/analysis.json \
  --out <Artifact Directory Path>/ts_fx_morning_briefing_YYYYMMDD.docx
```
Verify `DOCX_BUILT_OK ... compliance=PASS`.

### Step 6: Publish Live Interactive HTML & Archive to GitHub Pages (Fixed URL)
Run:
```bash
python3 <scratch>/publish_github.py \
  --repo tatsun86-rgb/sc-fx-morning-briefing \
  --html <Artifact Directory Path>/ts_fx_morning_briefing_YYYYMMDD.html \
  --summary <scratch>/out/market_summary.json \
  --analysis <scratch>/out/analysis.json \
  --date YYYYMMDD
```
This pushes today's Warm Ivory HTML to `docs/index.html` (live fixed URL: `https://tatsun86-rgb.github.io/sc-fx-morning-briefing/`), archives `docs/archive/YYYYMMDD.html`, updates `docs/archive/index.json`, and commits structured JSONs to `archive/YYYYMMDD/` for future backtesting. Verify `GITHUB_PUBLISHED_OK` (if push fails due to transient repo permissions, gracefully continue with `LIVE_URL="https://tatsun86-rgb.github.io/sc-fx-morning-briefing/"` and note the status).

### Step 7: Generate High-Design Canva Presentation (When Canva MCP Tools Are Available)
- Check your active tool list for Canva MCP tools (e.g., `create-design` / `get-create-design-async-job`; follow `/opt/antigravity/plugins/canva/skills/canva-agent-guide/SKILL.md`).
- If available, invoke `create-design` to design a **10-page 16:9 Private Bank Editorial Presentation** (`design_type`: presentation) in **Hong Kong Traditional Chinese** with Warm Ivory (`#FAF9F5`) background, Deep Petrol (`#1F4E5F`) headings, clean KPI cards, SC 3M/12M target table, Top 3 FX-only Spot strategies (no Gold/WTI trades, no Short CNH), Top 3 FX focus currencies, G8 central bank matrix, geopolitics transmission, and HKT calendar (100% Spot FX ONLY, ZERO forbidden terms, ZERO `$`, footer `Standard Chartered | 僅限內部使用 Strictly for internal use only`).
- Poll `get-create-design-async-job` if async and capture the Canva edit/view URL (`CANVA_URL`). If Canva tools are unavailable or fail, leave `CANVA_URL=""` and proceed cleanly.

### Step 8: Publish to Google Drive, Native Google Doc (NotebookLM Ready), Google Sheets Tracker & Clean RM Gmail Draft
Run:
```bash
python3 <scratch>/publish_workspace.py \
  --market <scratch>/out/market_data.json \
  --analysis <scratch>/out/analysis.json \
  --docx <Artifact Directory Path>/ts_fx_morning_briefing_YYYYMMDD.docx \
  --html <Artifact Directory Path>/ts_fx_morning_briefing_YYYYMMDD.html \
  --out-manifest <scratch>/out/workspace_links.json \
  --live-url "https://tatsun86-rgb.github.io/sc-fx-morning-briefing/" \
  --canva-url "${CANVA_URL:-}"
```
This automatically:
1. Uploads today's `.docx` into Google Drive folder `SC_FX_Morning_Briefing` as a **native Google Doc** (`SC_FX_晨會簡報底稿_YYYYMMDD`) ready for direct zero-upload import in NotebookLM, plus archives the `.html` dossier.
2. Appends today's 12 assets' SC 3M/12M snapshot and Top 3 FX-only strategies into persistent Google Sheet **`SC HK TS FX 每日策略與渣打目標追蹤表`**, and automatically updates prior open strategies' latest spot & directional P&L!
3. Creates a clean Warm Ivory HTML **Gmail Draft** addressed to `kevintatsun.ho@sc.com` and the primary Gmail address, tailored for internal RM forwarding: embeds **1 featured daily news photo inline (CID)**, contains **ZERO external URLs** and **NO compliance/attachment-instruction banner**, presents the 30-sec 3 pillars and Top 3 FX-only strategy table, and attaches the standalone offline `ts_fx_morning_briefing_YYYYMMDD.html` file!
Verify `WORKSPACE_PUBLISHED_OK ... compliance=PASS` and read `<scratch>/out/workspace_links.json`.

### Step 9: Deliver Concise Hong Kong Cantonese Morning Summary
Reply concisely in Hong Kong Cantonese with:
1. Clickable links to:
   - **固定網址 Warm Ivory 互動簡報（GitHub Pages）**：`https://tatsun86-rgb.github.io/sc-fx-morning-briefing/`
   - **Native Google Doc** (`doc_url` — NotebookLM 直連免上傳)
   - **Canva 高顏值簡報** (`canva_url`, if generated)
   - **Google Sheets 每日策略戰績與渣打目標表** (`sheet_url`)
   - **Google Drive 歸檔資料夾** (`folder_url`) & **Gmail 晨會草稿已就緒** confirmation
   - Local **HTML 互動簡報** (`ts_fx_morning_briefing_YYYYMMDD.html`) & **Word `.docx`** (`ts_fx_morning_briefing_YYYYMMDD.docx`)
2. Synced SC Daily Navigator & SC 3M/12M Target table dates + today's **30-second internal morning briefing summary** + Top 3 Long/Short event highlights (ZERO WhatsApp/WeChat, ZERO DCI, ZERO `$`).