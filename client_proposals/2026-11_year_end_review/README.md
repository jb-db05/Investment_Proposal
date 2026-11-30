# Year-End Portfolio Review 2026 (portfolio as of 27 Nov 2026)

Review only — no switches proposed. Built on the Syz template.

Inputs (not committed): updated client export (`Book_26.12.2026.xlsx`, statement dated 26 Nov 2026),
Syz Market Outlook 2027-H1 (outlook slides), Syz Outlook 2027, Research Forum 23 Nov 2026, Syz Investment Conclusions Nov 2026, Earnings Pulse 23 Nov 2026.

- Commodities per client instruction: XAG/XPT accounts, BGF World Mining, VanEck Gold Miners, M&R Earths ETF, DCI XAG-USD notes.
- Estimated YTD return: buy-and-hold estimate on current holdings, start weight = weight / (1 + TW EUR return).
  Indicative only — excludes flows and positions sold during the year.
- Slides 10-11 (November correction) are frozen as approved on 30 Nov: they use a separate statement with performance from the last IC (23 Oct 2026) to 20 Nov 2026,
  to match the index data on the same slide. Footnotes were removed at the RM's request.
- Region / sector / theme tags: `scripts/analyse.py` (`META`).

```bash
python3 scripts/analyse.py Book_26.12.2026.xlsx && mv analysis.json analysis_new.json
python3 scripts/analyse.py Book_23.10_22.11.xlsx && mv analysis.json analysis_ic.json   # slide 11 only
python3 scripts/analyse.py Book3_27.11.2026.xlsx && mv analysis.json analysis_27.json      # main statement
# analysis_new.json = 26 Nov statement, kept only to freeze slide 11's weights
python3 scripts/build_review.py analysis_27.json ../../investment-proposal-builder/assets/template.pptx out.pptx analysis_ic.json analysis_new.json
```
