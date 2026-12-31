import io, tempfile
import numpy as np, pandas as pd, streamlit as st
import finmodule as fm

st.set_page_config(page_title="Model Check and Valuation", layout="wide")
st.title("Model check, valuation and Monte Carlo")
up = st.file_uploader("Upload a financial model (.xlsx)", type="xlsx")
if not up:
    st.info("Supports an FCF-style DCF sheet, or a 3-statement sheet laid out like the TVS model.")
    st.stop()
try:
    with tempfile.NamedTemporaryFile(suffix=".xlsx") as t:
        t.write(up.getvalue()); t.flush()
        key, base_cfg, d, F, issues, fixes = fm.load(t.name)
except Exception as e:
    st.error(f"This layout could not be read ({type(e).__name__}: {e})"); st.stop()

cfg = dict(base_cfg)
with st.sidebar:
    st.header("Assumptions")
    st.caption("Defaults depend on the layout. Check them match your company.")
    def num(label, value, k):
        return st.number_input(label, value=float(value), format="%.2f", key=f"{key}{k}")
    cfg["name"] = st.text_input("Company (used for news)", cfg["name"], key=key+"n")
    cfg["price"] = num(f"Share price, Rs ({cfg['price_date']})", cfg["price"], "p")
    d["shares"] = num("Shares (crore)", d["shares"], "s")
    d["net_debt"] = num("Net debt (Rs crore)", d["net_debt"], "nd")
    cfg["nci"] = num("Minority interest (Rs crore)", cfg["nci"], "m")
    d["base"] = num("Latest annual revenue (Rs crore)", d["base"], "b")
    cfg["base_year"] = int(st.number_input("Latest fiscal year", value=cfg["base_year"], key=key+"y"))
    d["wacc"] = num("WACC %", d["wacc"]*100, "w")/100
    d["tax"] = num("Tax rate %", d["tax"]*100, "t")/100
    g = num("Terminal growth %", cfg["g"][1]*100, "g")/100
    cfg["g"] = (g-0.01, g, g+0.01)
    growth = num("Mean revenue growth %", d["growth"].mean()*100, "gr")/100
    margin = num("Mean EBIT margin %", d["margin"].mean()*100, "mg")/100
    d["growth"] = d["growth"] - d["growth"].mean() + growth
    d["margin"] = d["margin"] - d["margin"].mean() + margin

if d["wacc"] - 0.01 <= cfg["g"][2] + 0.005 or d["shares"] <= 0:
    st.error("WACC must be at least 2.5 points above terminal growth, and shares above zero."); st.stop()

rev, ebit, fcf, val = fm.simulate(d, cfg, fm.N_SIM, np.random.default_rng(fm.SEED))
a, b, c = st.columns(3)
a.metric("Median value per share", f"Rs {np.median(val):,.0f}")
b.metric("P5 to P95", f"{np.percentile(val,5):,.0f} to {np.percentile(val,95):,.0f}")
c.metric("Chance value > price", f"{(val > cfg['price']).mean():.1%}")

t1, t2, t3, t4 = st.tabs(["Year by year", "Distribution", "Issues and fixes", "News"])
years = [f"FY{cfg['base_year']+i}" for i in range(1, fm.YEARS+1)]
table = pd.DataFrame({f"{n} P{q}": np.percentile(x, q, axis=0) for n, x in (("Revenue", rev), ("FCF", fcf)) for q in (10,50,90)}, index=years)
with t1:
    st.line_chart(table[[f"Revenue P{q}" for q in (10,50,90)]])
    st.dataframe(table.round(1))
with t2:
    counts, edges = np.histogram(val, bins=40)
    st.bar_chart(pd.DataFrame({"Simulations": counts}, index=edges[:-1].round()))
    st.caption("Value per share (Rs). Values below zero are shown as zero.")
with t3:
    for sh, cell, formula, why in fixes: st.write(f"**Fixed {sh}!{cell}**: {why}")
    for level, text in issues: st.write(f"**{level}**: {text}")
    for sh, cell, formula, why in fixes: F[sh][cell] = formula
    buf = io.BytesIO(); F.save(buf)
    st.download_button("Download corrected workbook", buf.getvalue(), "corrected.xlsx")
with t4:
    @st.cache_data(ttl=900, show_spinner="Fetching news")
    def get_news(name): return fm.news(name, "Try again later.")
    for date, title, link in get_news(cfg["name"]):
        st.markdown(f"- [{title}]({link}) ({date})" if link else f"- {date}: {title}")
