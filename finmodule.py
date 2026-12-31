"""Financial model audit, correction, DCF, Monte Carlo and news.
Usage:  pip install openpyxl numpy
        python finmodule.py model1.xlsx [model2.xlsx ...]
Supports two layouts, matched by row labels: an FCF-style DCF sheet, and a 3-statement sheet.
Money is in Rs crore. Edit CONFIG to change assumptions.
"""
import sys, re, datetime as dt, urllib.request, urllib.parse
import xml.etree.ElementTree as ET
import numpy as np, openpyxl
from openpyxl.styles import Font

N_SIM, YEARS, SEED = 10000, 5, 42
CONFIG = {
 "reliance": dict(name="Reliance Industries", price=1220.70, price_date="30 Dec 2026",
    shares=None, wacc=None, tax=None, g=(0.05, 0.065, 0.08), base_year=2026, nci=0.0),
 "tvs": dict(name="TVS Electronics", price=366.45, price_date="11 Dec 2026",
    shares=1.865, wacc=0.13, tax=0.2517, g=(0.04, 0.05, 0.06), base_year=2026,
    base_revenue=455.2, net_debt=None, nci=0.0),  # FY26 reported revenue
}

def rows(ws):
    out = {}
    for r in range(1, ws.max_row + 1):
        k = ws.cell(r, 1).value
        if isinstance(k, str): out.setdefault(re.sub(r"\s+", " ", k).strip().lower(), r)
    return out

def series(wv, wf, idx, label, cols):
    r = idx[label.lower()]
    return np.array([float(wv.cell(r, c).value or 0) for c in cols])

def hist_cols(wf, row):
    return [c for c in range(2, wf.max_column + 1) if isinstance(wf.cell(row, c).value, (int, float))]

def load(path):
    V, F = openpyxl.load_workbook(path, data_only=True), openpyxl.load_workbook(path)
    issues, fixes = [], []
    if "DCF" in V.sheetnames:                                   # ---- DCF layout
        key, v, f = "reliance", V["DCF"], F["DCF"]; ix = rows(f)
        cols = hist_cols(f, ix["revenue"]); s = lambda l: series(v, f, ix, l, cols)
        rev = s("revenue"); ebit = s("ebit"); da = s("d&a"); capex = -s("capex")
        dwc = s("change in working capital")
        w = V["WACC"]
        d = dict(rev=rev, margin=ebit/rev, da=da/rev, capex=capex/rev, dwc=dwc/rev, nwc=None,
                 tax=float(np.mean(s("% ebit"))), wacc=w["B14"].value,
                 shares=v["L39"].value, net_debt=v["L35"].value - v["L36"].value,
                 model_value=v["L40"].value)
        if "NPV($B$3,L29)" in str(f["L30"].value):
            fixes.append(("DCF","L30","=L29/(1+$B$3)^L4","Terminal value was discounted 1 year instead of 5"))
        if "K27)" in str(f["L31"].value):
            fixes.append(("DCF","L31","=SUM(H28:L28)","PV of cash flows left out year 5"))
        if str(F["Sheet1"]["B3"].value) == "=DCF!L29/DCF!L34":
            fixes.append(("Sheet1","B3","=DCF!L30/DCF!L34","TV % of EV used the undiscounted terminal value"))
        tg = float(str(v["L2"].value).rstrip("%")); tg = tg/100 if tg > 1 else tg
        issues.append(("Medium", "Terminal growth in L2 is stored as text, and the Base/Worst scenario changes nothing else"))
        if tg >= 0.08:
            issues.append(("High", f"Terminal growth {tg:.0%} is aggressive against a {d['wacc']:.1%} WACC"))
        mc, implied = w["B3"].value, v["D2"].value * d["shares"]
        if abs(mc/implied - 1) > 0.03:
            issues.append(("Medium", f"WACC equity value {mc:,.0f} differs from price x shares {implied:,.0f}"))
        issues.append(("High", "No minority-interest deduction. This is material for Reliance (Jio, Retail), so per-share value is overstated. Set CONFIG nci from the annual report"))
        issues.append(("Check", "Confirm the sign of 'Change In Working Capital'. The model subtracts it; a cash-flow-statement figure should be added"))
    else:                                                       # ---- 3-statement layout
        key, v, f = "tvs", V.active, F.active; ix = rows(f)
        rr = ix["revenue from operations [net]"]; cols = hist_cols(f, rr)
        s = lambda l: series(v, f, ix, l, cols)
        rev = s("revenue from operations [net]")
        dep = s("depreciation and amortisation expenses")
        opex = sum(s(l) for l in ["cost of materials consumed","purchase of stock-in trade",
                 "changes in inventories of fg,wip and stock-in trade","employee benefit expenses","other expenses"]) + dep
        ebit = rev + s("other operating revenues") - opex
        scale = np.median(s("depreciation & amortisation, total") / dep)
        unit = 10.0 if 8 < scale < 12 else 1.0
        if unit == 10:
            issues.append(("High", "Cash-flow statement is in Rs million; P&L and balance sheet are in Rs crore (converted)"))
        nwc = s("inventories") + s("trade receivables") - s("trade payables")
        debt = s("long term borrowings")[-1] + s("short term borrowings")[-1]
        d = dict(rev=rev, margin=ebit/rev, da=dep/rev, capex=-s("capital expenditures (capex)")/unit/rev,
                 nwc=nwc/rev, dwc=None, net_debt=debt - s("cash and cash equivalents")[-1] - s("current investments")[-1],
                 model_value=None)
        L = openpyxl.utils.get_column_letter
        for c in range(cols[-1] + 1, cols[-1] + 6):
            x = L(c)
            if f"I55" and str(f[f"{x}59"].value).upper() == f"=SUM({x}51:{x}58)":
                fixes.append((f.title, f"{x}59", f"=SUM({x}55:{x}58)", "Fixed assets counted twice"))
            if str(f[f"{x}49"].value).upper() == f"={x}48+{x}42":
                fixes.append((f.title, f"{x}49", f"={x}48+{x}42+{x}37", "Shareholders' funds missing from total liabilities"))
        blanks = [f.cell(r,1).value.strip() for r in (ix["finance costs"], ix["depreciation and amortisation expenses"],
                  ix["trade payables"], ix["cash and cash equivalents"], ix["other current assets"])
                  if f.cell(r, cols[-1]+1).value is None]
        issues.append(("High", "Forecast rows are empty: " + ", ".join(blanks) + ". The balance sheet cannot balance"))
        issues.append(("High", "Forecast tax is zero and D&A and finance cost are omitted, turning an FY25 loss into a large FY26 profit"))
        issues.append(("Medium", "Cost ratios are calculated on total revenue but applied to operating revenue"))
    cfg = CONFIG[key]
    for k in ("shares","wacc","tax","net_debt"):
        if cfg.get(k) is not None: d[k] = cfg[k]
    d["base"] = cfg.get("base_revenue") or d["rev"][-1]
    d["growth"] = d["rev"][1:]/d["rev"][:-1] - 1
    return key, cfg, d, F, issues, fixes

def simulate(d, cfg, n, rng, fixed_g=None):
    gm, gs = d["growth"].mean(), min(d["growth"].std(ddof=1), 0.10)
    mm, ms = d["margin"].mean(), max(d["margin"].std(ddof=1), 0.005)
    # one persistent shock per run plus year-to-year noise
    growth = np.clip(gm + rng.normal(0, gs*0.5, (n,1)) + rng.normal(0, gs*0.7, (n,YEARS)), -0.2, 0.35)
    margin = mm + rng.normal(0, ms*0.8, (n,1)) + rng.normal(0, ms*0.6, (n,YEARS))
    rev = d["base"] * np.cumprod(1 + growth, axis=1)
    ebit = rev * margin
    capex = rev * d["capex"].mean() * rng.triangular(0.85, 1, 1.15, (n,1))
    if d["nwc"] is None:
        wc = rev * d["dwc"].mean()
    else:
        full = np.column_stack([np.full(n, d["base"]), rev])
        wc = np.diff(full, axis=1) * d["nwc"].mean()
    fcf = ebit - np.maximum(ebit, 0)*d["tax"] + rev*d["da"].mean() - capex - wc
    wacc = rng.triangular(d["wacc"]-0.01, d["wacc"], d["wacc"]+0.01, n)
    g = np.full(n, fixed_g) if fixed_g else rng.triangular(*cfg["g"], n)
    disc = (1 + wacc[:,None]) ** np.arange(1, YEARS+1)
    tv = fcf[:,-1]*(1+g)/(wacc-g)
    pv_tv = tv/disc[:,-1]
    equity = (fcf/disc).sum(1) + pv_tv - d["net_debt"] - cfg["nci"]
    # limited liability: a share cannot be worth less than zero
    return rev, ebit, fcf, np.maximum(equity, 0)/d["shares"]

def news(name, snapshot_note):
    q = urllib.parse.quote(f'"{name}" when:30d')
    url = f"https://news.google.com/rss/search?q={q}&hl=en-IN&gl=IN&ceid=IN:en"
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        items = ET.fromstring(urllib.request.urlopen(req, timeout=15).read()).findall(".//item")[:10]
        return [(i.findtext("pubDate"), i.findtext("title"), i.findtext("link")) for i in items]
    except Exception as e:
        return [("Live feed unavailable", f"{type(e).__name__}. {snapshot_note}", "")]

SNAPSHOT = {
 "reliance": "Saved 31 Dec 2026: Jio Platforms listed 28 Oct 2026; Q2 FY27 PAT Rs 29,550 cr; stock down about 21% in 2026",
 "tvs": "Saved 31 Dec 2026: H1 FY27 net loss Rs 8.03 cr; Sep quarter revenue down 8.9% YoY",
}

def sheet(wb, title, head, data, widths):
    ws = wb.create_sheet(title); ws.append(head)
    for row in data: ws.append(row)
    for c in ws[1]: c.font = Font(name="Arial", bold=True)
    for i, w in enumerate(widths): ws.column_dimensions["ABCDEFGH"[i]].width = w
    return ws

def run(path):
    key, cfg, d, F, issues, fixes = load(path)
    for sh, cell, formula, why in fixes:
        F[sh][cell] = formula
    F.save(f"{key}_corrected.xlsx")
    rev, ebit, fcf, val = simulate(d, cfg, N_SIM, np.random.default_rng(SEED))
    pct = lambda a: [round(float(x), 1) for x in np.percentile(a, [10,50,90], axis=0)]
    years = []
    for i in range(YEARS):
        years.append([f"FY{cfg['base_year']+i+1}", *pct(rev[:,i]), *pct(fcf[:,i]), round(float((fcf[:,i]<0).mean()),3)])
    p = np.percentile(val, [5,25,50,75,95])
    summary = [["Current price (Rs), "+cfg["price_date"], cfg["price"]],
        *[[f"Value per share P{q}", round(float(x),1)] for q,x in zip((5,25,50,75,95), p)],
        ["Probability value > price", round(float((val>cfg["price"]).mean()),3)],
        ["WACC (mid)", round(d["wacc"],4)], ["Terminal growth (mid)", cfg["g"][1]],
        ["Historical mean growth", round(float(d["growth"].mean()),4)],
        ["Historical mean EBIT margin", round(float(d["margin"].mean()),4)], ["Simulations", N_SIM]]
    if d["model_value"]: summary.insert(1, ["Original workbook value per share", round(d["model_value"],1)])
    feed = news(cfg["name"], SNAPSHOT[key])
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    sheet(wb, "Summary", ["Metric","Value"], summary, [42,16])
    sheet(wb, "Year_by_year", ["Year","Rev P10","Rev P50","Rev P90","FCF P10","FCF P50","FCF P90","Prob FCF<0"], years, [10]+[13]*7)
    sheet(wb, "Issues_and_fixes", ["Severity / cell","Finding","New formula"],
          [[f"{a}!{b}", w, "'"+c] for a,b,c,w in fixes] + [[a,b,""] for a,b in issues], [20,110,24])
    sheet(wb, "News", ["Date","Headline","Link"], feed, [32,100,50])
    wb.save(f"{key}_report.xlsx")
    print(f"\n=== {cfg['name']} ({dt.date.today()}) ===")
    for k, x in summary: print(f"  {k}: {x}")
    for y in years: print("  ", y)
    print(f"  fixes applied: {len(fixes)}, other issues: {len(issues)}")

if __name__ == "__main__":
    if len(sys.argv) < 2: sys.exit(__doc__)
    for p in sys.argv[1:]: run(p)
