#!/usr/bin/env python3
"""Parse a custodian portfolio export into analysis.json for the year-end review.

Usage:
  analyse_portfolio.py <statement.xlsx> --profile <client.json> [-o analysis.json] [--allow-unclassified]

- Asset class comes from the statement's own section headers, except holdings the client
  asks to treat as commodities (profile "commodity_overrides": description substrings).
- Region / sector / theme / short name come from references/classification.csv
  (match by ISIN first, then by description substring). Unmatched holdings are listed
  and the script stops, unless --allow-unclassified: add them to the CSV instead of guessing.
"""
import argparse, csv, json, re, sys
from collections import defaultdict
from pathlib import Path
import openpyxl

SKILL = Path(__file__).resolve().parents[1]
SECTIONS = {
    "Cash": "Cash & money market", "Short-term instruments": "Cash & money market", "Bonds": "Fixed income",
    "Equities": "Equities", "Structured products": "Structured products", "Hedge Funds": "Hedge funds",
    "Private Assets": "Private assets", "Gold and other commodities": "Commodities", "Other investments": "Digital assets", "Derivatives": "Derivatives",
    "Infrastructure": "Equities",   # listed infrastructure equity funds/ETFs (statement section "Infrastructure")
}
CASH_REGION = {"CHF": "Switzerland", "EUR": "Eurozone", "GBP": "UK", "USD": "US"}
COL = {  # normalised header -> key
    "lastoperationdate": "last_op", "isincode": "isin", "description": "desc", "currency": "ccy",
    "weight(%)": "weight", "twperf.(qc,%)": "perf_qc",
}
norm = lambda s: "".join(str(s).lower().split())
# Reference-currency columns: "Valuation + accr. interest (EUR|USD|CHF…)" and "TW Perf. (EUR|USD|…, %)".
# The keys stay value_eur / perf_eur for compatibility; analysis["base_ccy"] says which currency they are in.
BASE_COLS = [(re.compile(r"^valuation\+accr\.interest\(([a-z]{3})\)$"), "value_eur"),
             (re.compile(r"^twperf\.\(([a-z]{3}),%\)$"), "perf_eur")]


def header_map(hdr):
    idx, base = {}, set()
    for j, c in enumerate(hdr):
        if not c: continue
        n = norm(c)
        if n in COL: idx[COL[n]] = j; continue
        for rx, key in BASE_COLS:
            m = rx.match(n)
            if m and m.group(1) != "qc":
                idx[key] = j; base.add(m.group(1).upper())
    if len(base) > 1:
        sys.exit(f"Statement mixes reference currencies: {sorted(base)}")
    return idx, (base.pop() if base else None)


def num(v):
    """Custodian exports sometimes carry a date/time cell format on numeric columns, so openpyxl returns
    datetime/time objects: convert them back to the underlying Excel serial number."""
    import datetime as _dt
    if isinstance(v, _dt.datetime):
        # openpyxl maps serials 1..59 from 1899-12-31 (Excel's 1900 leap-year quirk), the rest from 1899-12-30
        base = _dt.datetime(1899, 12, 31) if _dt.datetime(1900, 1, 1) <= v < _dt.datetime(1900, 3, 1) else _dt.datetime(1899, 12, 30)
        return (v - base).total_seconds() / 86400
    if isinstance(v, _dt.time):
        return (v.hour * 3600 + v.minute * 60 + v.second + v.microsecond / 1e6) / 86400
    return v


def load_classification(path):
    rows = list(csv.DictReader(open(path, encoding="utf-8")))
    return [r for r in rows if (r.get("match") or r.get("isin"))]


def classify(table, isin, desc):
    for r in table:
        if r.get("isin") and isin and r["isin"].strip() == isin:
            return r
    for r in table:
        if r.get("match") and r["match"].strip().upper() in desc.upper():
            return r
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("statement", nargs="+", help="one statement, or several accounts of the same client (combined)")
    ap.add_argument("--labels", nargs="*", help="account labels for several statements, e.g. 00 01")
    ap.add_argument("--profile", required=True)
    ap.add_argument("-o", "--output", default="analysis.json")
    ap.add_argument("--classification", default=str(SKILL / "references" / "classification.csv"))
    ap.add_argument("--allow-unclassified", action="store_true")
    a = ap.parse_args()
    profile = json.load(open(a.profile, encoding="utf-8"))
    overrides = [s.upper() for s in profile.get("commodity_overrides", [])]
    ac_overrides = {k.upper(): v for k, v in profile.get("asset_class_overrides", {}).items()}
    table = load_classification(a.classification)

    out, unclassified, netted, bases = [], [], [], set()
    labels = a.labels or [f"{i:02d}" for i in range(len(a.statement))]
    for st, acct in zip(a.statement, labels):
        cur = None; n0 = len(out)
        rows = list(openpyxl.load_workbook(st, data_only=True).active.iter_rows(values_only=True))
        hdr_i = next(i for i, r in enumerate(rows) if any(norm(c) == "lastoperationdate" for c in r if c))
        idx, base_ccy = header_map(rows[hdr_i])
        missing = [k for k in list(COL.values()) + ["value_eur", "perf_eur"] if k not in idx]
        if missing:
            sys.exit(f"Statement is missing columns: {missing}")

        for r in rows[hdr_i + 1:]:
            if r[0] in SECTIONS:
                cur = r[0]; continue
            desc = r[idx["desc"]]
            if not desc or cur is None:
                continue
            w = num(r[idx["weight"]]) or 0
            if isinstance(w, (int, float)) and w < 0:
                # A negative line (e.g. a 'Transmitted' sale not yet settled) nets against the same ISIN above,
                # so the holdings add up to the statement total; a fully offset position drops out.
                isin_ = r[idx["isin"]]
                prev = next((o for o in out[n0:] if isin_ and o["isin"] == isin_), None)
                if prev:
                    prev["weight"] += w; prev["value_eur"] += num(r[idx["value_eur"]]) or 0
                    if prev["weight"] <= 1e-9:
                        out.remove(prev); netted.append((isin_, prev["desc"]))
                    continue
                if cur != "Derivatives":
                    continue
                # written options (short calls/puts) are liabilities: kept with their negative value and weight
            elif not isinstance(w, (int, float)) or w <= 0:
                continue                      # zero-weight lines (e.g. uncalled commitments) are excluded
            desc = str(desc); ccy = r[idx["ccy"]]; isin = r[idx["isin"]]
            ac = SECTIONS[cur]; ac_src = "Statement section"
            if any(k in desc.upper() for k in overrides):
                ac = "Commodities"; ac_src = "Client override (commodity)"
            for k, v in ac_overrides.items():
                if k in desc.upper(): ac = v; ac_src = f"Client override ({v})"
            is_account = desc.startswith(("CURRENT ACCOUNT", "INCOME TO BE"))
            c = classify(table, isin, desc)
            sub, short = "", (c or {}).get("short_name") or ""
            if ac == "Commodities":
                region, sector, theme = "Commodities (no region)", "Commodities", ""
                sub = (c or {}).get("commodity_sub") or (
                    "Gold (physical)" if any(k in desc.upper() for k in ("GOLD KG", "KRUGERRAND", "GOLD BAR", "GOLD COIN"))
                    else "Gold miners" if "GOLD MINERS" in desc.upper() else "Other metals & commodities")
            elif cur == "Cash":
                region, sector, theme = CASH_REGION.get(ccy, "Other"), "Cash", ""
                c = None
            elif cur == "Short-term instruments" and "FID." in desc.upper():
                region, sector, theme = CASH_REGION.get(ccy, "Other"), "Money market", ""
            elif cur == "Derivatives" and not c:
                region, sector, theme = "Global", "Options", ""     # written options: no performance, no region of their own
            elif c:
                region, sector, theme = c["region"], c["sector"], c.get("theme") or ""
            else:
                unclassified.append((isin, desc, cur)); region, sector, theme = "Global", "Other", ""
            cls_src = ("Commodity rule" if ac == "Commodities" and not (c and c.get("commodity_sub")) else
                       "Cash rule (account currency)" if cur == "Cash" else
                       (f"Classification list – ISIN {c['isin']}" if c.get("isin") else f"Classification list – match '{c['match']}'") if c else
                       "Money-market rule" if cur == "Short-term instruments" else
                       "Derivatives rule (written option)" if cur == "Derivatives" else "UNCLASSIFIED")
            cls_note = (c or {}).get("note") or ""
            out.append(dict(section=cur, asset_class=ac, sub=sub, isin=isin, desc=desc, short_name=short, ccy=ccy,
                            value_eur=num(r[idx["value_eur"]]) or 0, weight=w, perf_eur=num(r[idx["perf_eur"]]), perf_qc=num(r[idx["perf_qc"]]),
                            region=region, sector=sector, theme=theme,
                            last_op=str(r[idx["last_op"]])[:10] if r[idx["last_op"]] else None, is_account=is_account,
                            ac_source=ac_src, class_source=cls_src, class_note=cls_note))

        bases.add(base_ccy)
        for o in out[n0:]: o["account"] = acct
    if len(bases) > 1:
        sys.exit(f"Statements have different reference currencies: {sorted(bases)}")
    if len(a.statement) > 1:
        # Several accounts of one client, combined into one review (RM request, 4 Dec 2026): weights are rescaled to the
        # combined value. A holding held in more than one account keeps one line per account, tagged with the account
        # label, so each line keeps its own statement performance (nothing is blended or estimated).
        tot = sum(o["value_eur"] for o in out)
        for o in out: o["weight"] = o["value_eur"] / tot * 100
        from collections import Counter
        dup = Counter(o["desc"] for o in out)
        for o in out:
            if dup[o["desc"]] > 1:
                o["short_name"] = f'{o["short_name"] or o["desc"].title()} ({o["account"]})'
                o["desc"] = f'{o["desc"]} [{o["account"]}]'
        print("COMBINED accounts", dict(zip(labels, a.statement)), f"total {tot:,.0f}")

    excl = set(profile.get("exclude_asset_classes", []))
    if excl:
        # RM asks to review only part of the portfolio (e.g. equities, cash and commodities): the other asset classes
        # are dropped and the weights are rescaled to the remaining value.
        dropped = [o for o in out if o["asset_class"] in excl]
        out = [o for o in out if o["asset_class"] not in excl]
        tot = sum(o["value_eur"] for o in out)
        for o in out: o["weight"] = o["value_eur"] / tot * 100
        unclassified = [u for u in unclassified if any(o["desc"] == u[1] for o in out)]
        print(f"EXCLUDED {len(dropped)} holdings in {sorted(excl)}: USD/EUR {sum(o['value_eur'] for o in dropped):,.0f}")
    # Positions that fell to zero during the year are not in the statement ('non-zero-balance positions' only).
    # The RM gives them in the profile: "written_off": [{"desc", "short_name", "asset_class", "start_value",
    # "region", "sector", "theme"}]. They enter with weight 0, performance -100% and an explicit start weight.
    tot_now = sum(o["value_eur"] for o in out)
    for wo in profile.get("written_off", []):
        out.append(dict(section="Written off (not in statement)", asset_class=wo.get("asset_class", "Equities"), sub="",
                        isin=wo.get("isin"), desc=wo["desc"], short_name=wo.get("short_name", ""), ccy=wo.get("ccy", base_ccy),
                        value_eur=0.0, weight=0.0, perf_eur=-100.0, perf_qc=-100.0,
                        region=wo.get("region", "Global"), sector=wo.get("sector", "Other"), theme=wo.get("theme", ""),
                        last_op=None, is_account=False, written_off=True,
                        start_weight=wo["start_value"] / tot_now * 100, start_value=wo["start_value"],
                        ac_source="RM (written off, not in statement)", class_source="RM (written off, not in statement)",
                        class_note=wo.get("note", f"Position written off in 2026; start value {wo['start_value']:,.0f} given by the RM")))
    for n_ in netted:
        print("NETTED OUT (offsetting negative line, e.g. pending sale):", n_)
    if unclassified:
        print("UNCLASSIFIED holdings – add them to references/classification.csv (region, sector, theme):")
        for u in unclassified: print("  ", u)
        if not a.allow_unclassified:
            sys.exit(2)

    def agg(key, filt=lambda o: True, normed=False):
        d = defaultdict(float)
        for o in out:
            if filt(o): d[o[key]] += o["weight"]
        s = sum(d.values())
        if normed and s: d = {k: v / s * 100 for k, v in d.items()}
        return dict(sorted(d.items(), key=lambda x: -x[1]))

    perf = [o for o in out if (not o["is_account"] or o["ccy"] in ("XAU", "XAG", "XPT"))
            and o["section"] not in ("Short-term instruments", "Derivatives") and o["perf_eur"] is not None and (o["value_eur"] > 1000 or o.get("written_off"))]
    perf.sort(key=lambda o: -o["perf_eur"])
    res = dict(base_ccy=base_ccy, total_eur=sum(o["value_eur"] for o in out), n=len(out), holdings=out,
               asset_class=agg("asset_class"), commodity_sub=agg("sub", lambda o: o["asset_class"] == "Commodities"),
               region=agg("region"), ccy=agg("ccy"),
               eq_sector=agg("sector", lambda o: o["asset_class"] == "Equities", True),
               eq_region=agg("region", lambda o: o["asset_class"] == "Equities", True),
               theme=agg("theme", lambda o: o["theme"]),
               perf_sorted=[(o["desc"], o["asset_class"], o["weight"], o["perf_eur"], o["perf_qc"], o["last_op"]) for o in perf])
    json.dump(res, open(a.output, "w"), indent=1, default=str)

    print(f"positions {res['n']}  total {base_ccy} {res['total_eur']:,.0f}  weight sum {sum(o['weight'] for o in out):.2f}")
    for k in ("asset_class", "commodity_sub", "region", "ccy", "eq_sector", "eq_region", "theme"):
        print(f"{k:14s}", {x: round(y, 2) for x, y in res[k].items()})
    print("TOP 5   ", [(o["desc"][:28], round(o["perf_eur"], 1)) for o in perf[:5]])
    print("BOTTOM 5", [(o["desc"][:28], round(o["perf_eur"], 1)) for o in perf[-5:]])
    print("saved", a.output)


if __name__ == "__main__":
    main()
