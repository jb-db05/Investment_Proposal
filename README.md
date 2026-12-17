# Investment Proposal Builder

An Anthropic Claude skill that builds a fully populated, Syz-branded
Investment Proposal PowerPoint deck from a client's portfolio Excel export,
a weekly market-update PDF, and a chosen risk profile.

The skill itself — documentation, scripts, template, reference material,
and a worked example — lives in [`investment-proposal-builder/`](investment-proposal-builder/).
Start there: [`investment-proposal-builder/SKILL.md`](investment-proposal-builder/SKILL.md).

## Layout

```
investment-proposal-builder/
├── SKILL.md            — entry point: workflow, usage, extension points
├── assets/             — the branded PowerPoint template
├── scripts/            — parser, chart updater, table builder, orchestrator
├── references/         — every calculation rule, slide-by-slide data map, risk-profile bands
└── work/                — worked example (sample Excel, PDF, generated deck)
```

## Quick start

```bash
cd investment-proposal-builder
python3 scripts/parse_portfolio.py work/Portfolio_Excel_Balanced.xlsx \
    --profile Balanced --client-name "Jane Doe" -o parsed.json

python3 scripts/build_proposal.py \
    --excel work/Portfolio_Excel_Balanced.xlsx --profile Balanced \
    --client-name "Jane Doe" --market-update work/market_update.json \
    -o "Investment Proposal - Jane Doe.pptx"
```

See `SKILL.md` for the full workflow, including how the market-update PDF
is turned into `market_update.json` (a judgment call made by Claude, not a
deterministic parser) and the validation/QA steps to run before delivering
a deck to a client.

## Year-End Portfolio Review skill

`.claude/skills/year-end-review-builder/` builds a client year-end review deck (allocation, sectors, results,
best/worst performers and the house outlook mapped to the portfolio) from a custodian statement.
Claude Code picks it up automatically in this repository. Start with its `SKILL.md`; RMs can use
`PROMPT_TEMPLATE.md` to request a review. The approved Nov 2026 client deck is in
`client_proposals/2026-11_year_end_review/`.
