---
name: year-end-review-builder
description: "Build a Syz-branded client Year-End Portfolio Review deck (PowerPoint) from a custodian portfolio export plus the house outlook: allocation by asset class, region, currency and sector, thematic exposures, estimated YTD results and contributions, best and worst performers, and the house outlook (macro, ten convictions, positioning) mapped to the client's portfolio. Also produces the sector/theme classification spreadsheet, the client email paragraph and the outlook speech notes. Use whenever an RM asks for a year-end review, portfolio review, annual review or 'the same exercise' for another client. Not for investment proposals with switches – use investment-proposal-builder for those."
---

# Year-End Portfolio Review builder

Turns a client's custodian export into a 13-slide review deck that the RM can present without edits.
It was built and approved on a real client in Nov 2026 (`clients/example_value_client.json`); every
rule below comes from that RM's review and must be kept.

## Quick mode (default for RMs)

The RM should only have to attach files. When a portfolio Excel arrives: run the analysis straight away, then ask
in ONE short message for (a) style/preferences, (b) holdings to reclassify, (c) the client's professional sector,
(d) the key message – proposing defaults from `clients/example_value_client.json` and a suggested message based on
the numbers. "Default" or no answer = use the example settings and say so. Then deliver the deck + spreadsheet.
When a new outlook/research file arrives: rebuild the outlook JSON from it, summarise the changes, use it for the
rest of the conversation, and offer an updated package.

## Inputs to collect (ask for anything missing – never guess)

1. **Portfolio statement** (.xlsx, custodian layout: section headers in column A, one row per holding, columns
   incl. `Weight (%)`, `Valuation + accr. interest (EUR)`, `TW Perf. (EUR, %)`). Note the valuation date.
2. **Client profile**: investment style, AI appetite, what they like / are happy to sell, professional sector
   (a client working in a sector never gets that sector presented as a diversifier), and any holdings to
   **reclassify** (e.g. "treat XAG, XPT, BGF World Mining… as commodities").
3. **House outlook** – the current one is `references/outlook_2027H1.json` (Syz Market Outlook 2027-H1).
   If the RM sends a newer outlook, create a new JSON with the same keys and point the profile's `outlook_file` to it.
4. The message the RM wants the review to carry (one sentence).

**Reference currency**: any statement currency works (EUR, USD, CHF…) – it is read from the
`Valuation + accr. interest (XXX)` / `TW Perf. (XXX, %)` headers and used for every label; the analysis keys stay
`value_eur` / `perf_eur` for compatibility, with `base_ccy` saying which currency they are in.
**Performance source**: set `"performance": "statement"` in the profile when the RM does not want estimates – the deck
then shows only each holding's TW performance from the statement (results slide = per-holding table by asset class),
an official portfolio return can be given as `"official_ytd": <number in %>` (placeholder `{ytd}`); the estimate placeholders (`{est_ytd}`, `{contrib_*}`, `{eu_eq_ytd}`, `{rest_eq_ytd}`, `{gold_ytd}`) are unavailable.
The "Main contributors and detractors" slide (start weight × YTD return, in % points) is on by default (`"contributors_slide": false` turns it off). It also carries, by default, a **contribution by asset class** row under the two charts (RM standing rule, 17 Dec 2026): one box per asset class (same method, % points), a grey "Fees, flows and sales" box = official YTD − sum of contributions (what the statement cannot explain), and the official YTD, so the row adds up to the official return. Needs `official_ytd`; `"asset_class_contrib": false` turns it off. Spanish labels are in `es_usd_client_dec2026.json`.
`"performers_slide": false` drops the "Best and worst performers" slide when the RM wants the contributors slide to replace it.
Every deck carries the **Important Information** (disclaimer) slide from the template layout "Disclaimer (general)", in English, as the penultimate slide (just before the closing page) – RM standing rule from 3 Dec 2026; `"disclaimer_slide": false` only if the RM asks.
`"exclude_asset_classes": [...]` drops whole asset classes (e.g. structured products, options, crypto ETFs) and rescales the weights when the RM wants a partial review; the YTD KPI is then labelled as the total portfolio's.
`"written_off": [{"desc", "short_name", "asset_class", "start_value", "region", "sector"}]` adds positions that fell to zero during the year (the statement lists non-zero balances only): weight 0, −100%, start weight from the start value.
**Other asset classes**: `"asset_class_overrides": {"<description substring>": "<asset class>"}` moves a holding
(e.g. a multi-asset fund booked under "Other investments" → `Multi-asset`).

No switches / proposals in this deck. The market-event module (e.g. the Nov 2026 correction) is **off by default**.

## Workflow

```bash
SK=.claude/skills/year-end-review-builder
# 1. profile: copy the worked example and edit it (see "Writing the profile")
cp $SK/clients/example_value_client.json $SK/clients/<client>.json
# 2. analyse the statement
python3 $SK/scripts/analyse_portfolio.py "<statement.xlsx>" --profile $SK/clients/<client>.json -o analysis.json
# 3. build the deck and the slide-6 spreadsheet
python3 $SK/scripts/build_review.py --analysis analysis.json --profile $SK/clients/<client>.json -o "Year-End Portfolio Review 2026 - <client>.pptx"
python3 $SK/scripts/export_sectors.py analysis.json "Equities by sector and themes - <date>.xlsx"
# ALWAYS deliver the classification workbook with the deck (RM request, 3 Dec 2026): every holding with the
# class / region / sector / theme used, its source, and the chart data rebuilt with live formulas
python3 $SK/scripts/export_classifications.py analysis.json "Classifications - <client> - <date>.xlsx"
python3 /mnt/skills/public/xlsx/scripts/recalc.py "Equities by sector and themes - <date>.xlsx"   # if available
```

Step 2 stops with an `UNCLASSIFIED` list when a holding is not in `references/classification.csv`.
Add a row for each (match = a distinctive substring of the description, or the ISIN; region, sector, theme,
short_name), using issuer / fund-mandate knowledge. Tell the RM which ones you classified and how –
the custodian file has no sector field, so these are judgement calls they must be able to check.
Keep the CSV growing: it is shared by all clients.

## Writing the profile

Run step 2 first, read its printed summary, then write the `text` fields in plain client English:
`glance_subtitle`, `your_portfolio`, `what_drove`, `region_subtitle`, `region_notes`, `sector_subtitle`,
`exposure_notes`, `results_subtitle`, `results_box`, `best_worst_subtitle`, `commodity_note` (optional),
and `conviction_notes` (optional overrides of the outlook's "For your portfolio" column, keyed "1"–"10").
Every statement must be true for *this* client's numbers – re-read them against the analysis output.

Placeholders filled by the build script (always prefer them to typed numbers):
`{total_eur} {total_m} {n} {est_ytd} {eu_eq_ytd} {rest_eq_ytd} {eq_pct} {com_pct} {pa_pct} {fi_pct} {hf_pct}
{cash_pct} {gold_pct} (incl. miners) {gold_phys_pct} {gold_ytd} {white_metals_range} {ai_pct} {defence_pct}
{energy_pct} {usd_pct} {chf_pct} {eur_pct} {it_eq_pct} (% of equities) {eu_eq_share} {us_eq_share} (% of equities)
{eu_eq_w} (% of portfolio) {contrib_pa} {contrib_eq} {contrib_com}`.
Market-event module only: `{ev_<segment>}`, `{ev_<segment>_abs}`, `{ev_total2}`, `{ev:KEY}` (one holding).

## Rules from the RM's review (do not break)

- **No "~" or "≈" before numbers**, anywhere. **No "Source:" footnotes** on slides.
- The YTD return is an **estimate** (buy-and-hold on current holdings, start weight = weight/(1+TW return));
  label it "Estimated YTD return" and say so to the RM; suggest using the official performance figure if they have it.
- **Compare like with like**: equity indices only against equity holdings (or equity-linked certificates/notes on
  the same names) – never mix bonds or credit notes into an equity comparison; same period on both sides of any
  comparison; say which currency each side is in.
- Say "% of equities" vs "% of total portfolio" explicitly in every chart title or label.
- Only use market data from very reliable sources (house research documents, or numbers the RM provides from
  Bloomberg/FactSet). If you cannot verify a number, ask for it – do not fill gaps from web aggregators.
- Gold shown as a share of the **total** portfolio on slide 2, right after portfolio value.
- If the client works in a sector, that sector is never described as a diversifier.
- Private-equity returns over short windows are NAV-lagged / FX-driven – say so if you show them.

## QA before delivering

1. `python3 /mnt/skills/public/pptx/scripts/office/validate.py <deck> --original <template>` → must pass.
2. Grep the deck text for `~`, `≈`, `n/a`, `Source:`, `{` – all must be absent.
3. Export the PDF with `scripts/export_pdf.py deck.pptx` (plain `soffice` turns the orange gradient titles black), render with `pdftoppm` and look at every slide: no overflow,
   no truncated chart labels, no empty cards.
4. Recalc the classification workbook (no formula errors) and check its "Chart data" totals match the deck.
5. Report to the RM: valuation date, total, estimated YTD, top/bottom performers, any new classifications,
   and anything you could not verify.

## Companion texts

**Always deliver the client email with every new review** (RM standing rule, 17 Dec 2026), in the deck's language, without
waiting to be asked: one paragraph saying it is an overview of 2026 performance up to the statement date (dd/mm/yyyy),
the official YTD, main contributors and detractors, the allocation in one sentence, the 2027 outlook in one sentence,
and closing "Quedamos a su disposición para comentarla, si le resulta interesante." Singular ("usted") unless the RM
says the client is a couple. Speech notes only when asked.

See `references/texts_guide.md`: client email paragraph and outlook speech notes, with the approved examples.

## Translating the deck

`scripts/translate_deck.py <deck> <map.json> -o <translated deck>` swaps text by exact match (layout, numbers, colours
and charts untouched). Dump a new deck's strings with `--dump`, write the map, keep holding names in English.
Spanish example: `references/translations/es_usd_client_dec2026.json`. Brazilian Portuguese: `references/translations/pt_br_base_dec2026.json` (all fixed labels and the 2027 outlook) plus a client map such as `pt_br_client10_dec2026.json`; the disclaimer stays in English.

## Optional market-event module

Set `market_event.enabled: true` in the profile, analyse a second statement covering the event window
(`analyse_portfolio.py <window statement> … -o analysis_event.json`) and set `statement_analysis` to it.
Market returns for the same window must come from the RM or house research. The module adds a divider,
a "market vs your holdings" paired-bar slide (market grey, client blue) and a "what made your portfolio resilient"
slide. The example profile contains the approved Nov 2026 configuration.

## Files

```
SKILL.md                         this file
PROMPT_TEMPLATE.md               request template for RMs
scripts/analyse_portfolio.py     statement -> analysis.json (classification from references/classification.csv)
scripts/build_review.py          analysis + profile + outlook -> deck
scripts/export_sectors.py        analysis -> slide-6 sector & theme spreadsheet (live formulas)
references/classification.csv    shared issuer/fund classification (region, sector, theme, short name)
references/outlook_2027H1.json   house outlook content for the three outlook slides
references/texts_guide.md        client email + speech guidance and approved examples
clients/example_value_client.json  approved worked example (incl. market-event config)
```
The template is `assets/template.pptx` when the skill is packaged on its own, otherwise the repository's
`investment-proposal-builder/assets/template.pptx` (override with `--template`).
