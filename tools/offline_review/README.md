# 定期離線覆核

處理 `news_daily/` 中「已人工覆核」不是 True 的新聞，不呼叫 LLM、不使用 Groq 額度。避開每天 08:22–09:15 的每日排程。

1. `git pull --rebase`，確認當天每日排程已完成。
2. `python -m tools.offline_review.run prepare --work DIR`
   - `candidates.csv`：LLM 判在 L1–L5 或規則命中的標題。**逐筆讀完**，不同意就填「決定」。
   - `audit.csv`：規則會排除、但仍有風險字詞的標題。**逐筆讀完**，漏判的填「決定」。
3. 「決定」填 `X`（排除）或 `Parameter_Event.xlsx` 的事件代碼。空白時，candidates 採「建議代碼」，audit 視為排除。需要時填「更正公司」「更正Ticker」「理由」。
4. `python -m tools.offline_review.run build --work DIR`，再執行 `python -m pipeline.review_import`（略過數應為 0）。
5. `python -m tools.offline_review.run tidy`，再執行 `check`：「先前已覆核列被改動」必須為 0，未覆核與空白都應為 0。
6. 提交 `news_daily`、`review_inbox/done` 並推送。

覆核註記開頭「逐筆檢視｜」是讀過標題的列，「規則覆核｜」是只由關鍵字規則判斷的列。`DIR/kept.csv` 是保留下來的風險事件清單。

## 判斷原則

- 公司對不上就排除，例如 AMP Bank（澳洲）不是 Ameriprise、DRI（印度海關情報單位）不是 Darden、CMS（聯邦醫療保險機構）不是 CMS Energy、TTD（印度神廟）不是 Trade Desk、TSN（體育台）不是 Tyson。CMS 對 UnitedHealth 的裁罰，更正公司為 UnitedHealth。
- 發布評等的券商不是被降評對象：「Goldman Sachs maintains X, lowers target」掛在 Goldman Sachs 底下時排除；S&P 調降 Nvidia 掛在 S&P Global 底下時排除。
- 真實的評等或目標價調降（含「維持買進但下修目標價」）→ ANALYST_DOWNGRADE。共識平均值自動文（12-Month Price Target Cut … Implies）排除。
- 律所的徵求或調查公告 → MAJOR_LITIGATION，不是監管調查。公司為提告方、小額勞資或消費訴訟 → 排除。
- 執行長等高層遭指控歧視或騷擾 → EXECUTIVE_MISCONDUCT。
- 監管機關或州檢察長的罰款、和解 → REGULATORY_PENALTY，即使起因是資料外洩。
- 資料已外洩 → DATA_BREACH；系統遭入侵或資金被竊 → CYBER_ATTACK。產品漏洞、駭客評論、別家公司經由該產品被攻擊 → 排除。
- 第三方商品召回 → 排除；零售商自有品牌（如 Walmart 的 Great Value）→ PRODUCT_RECALL。
- 公司調降展望 → EARNINGS_WARNING；實際數字低於預期 → EARNINGS_MISS。
- 單日或單週跌幅約 8% 以上才算 PRICE_MOVEMENT；年初至今跌幅、估值、逢低買進文章排除。
- 工廠大火並造成居家避難 → ENVIRONMENTAL_INCIDENT。服務當機、店內治安事件沒有對應代碼 → 排除。
- 「指控」「報導將」與「已確認」要分開；主動終止第二上市不是 DELISTING；供應商破產不是該公司破產。
