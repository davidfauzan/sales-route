from pathlib import Path
import html
import statistics

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

import routing_model as rm

# ============================================================
# 1. PAGE CONFIG + WARNA
# ============================================================
st.set_page_config(
    page_title="Sales Routing Simulator",
    page_icon="🧭",
    layout="wide",
    initial_sidebar_state="collapsed",
)

BASE_DIR = Path(__file__).parent
DATA_FILE = BASE_DIR / "routing_data.xlsx"

GREEN = "#16834A"
DARK_GREEN = "#174B35"
LIME = "#A8CF27"
YELLOW = "#E9BD35"
TEXT = "#263D31"
MUTED = "#718176"
BORDER = "#DFE9DC"
WHITE = "#FFFFFF"
RED = "#C0392B"

TYPE_COLORS = {
    "A1": "#0F3B2A", "A2": "#1D5C41", "B1": "#174B35", "B2": GREEN,
    "C1": "#6DB33F", "C2": LIME, "C3": YELLOW,
}
ROLE_COLORS = [GREEN, LIME, YELLOW, "#2F6F8F", "#8E6BB5"]

# ============================================================
# 2. CSS (tema terang paksa, sudah disesuaikan untuk Streamlit baru)
# ============================================================
st.html("""
<style>
:root, html, body,
[data-testid="stApp"], [data-testid="stAppViewContainer"],
[data-testid="stMain"], [data-testid="stMainBlockContainer"], .main {
    color-scheme: light !important;
    background: #FFFFFF !important;
    color: #263D31 !important;
}
[data-testid="stHeader"], [data-testid="stToolbar"], [data-testid="stDeployButton"],
[data-testid="stMainMenu"], [data-testid="stDecoration"], [data-testid="stStatusWidget"],
footer { display: none !important; }

.block-container {
    max-width: 1500px !important; width: 100% !important;
    padding: 0.8rem 1.1rem 1rem !important; margin: auto !important;
}
h1, h2, h3, h4, p, label, [data-testid="stWidgetLabel"] p { color: #263D31 !important; }
[data-testid="stWidgetLabel"] p {
    font-weight: 650 !important; font-size: 0.85rem !important; margin-bottom: 0.2rem !important;
}

/* dropdown */
[data-testid="stSelectbox"], [data-testid="stSelectbox"] div,
[data-testid="stSelectbox"] input, [data-testid="stSelectbox"] [role="combobox"] {
    color-scheme: light !important; background-color: #FFFFFF !important;
    color: #263D31 !important; -webkit-text-fill-color: #263D31 !important;
}
[data-testid="stSelectbox"] svg { fill: #263D31 !important; color: #263D31 !important; }
[role="listbox"], [role="listbox"] *, [role="option"], [role="option"] * {
    color-scheme: light !important; background-color: #FFFFFF !important;
    color: #263D31 !important; -webkit-text-fill-color: #263D31 !important;
}
[role="option"]:hover, [role="option"]:hover *,
[role="option"][aria-selected="true"], [role="option"][aria-selected="true"] * {
    background-color: #F3F8F0 !important;
}

/* number input */
html body [data-testid="stNumberInput"][data-testid="stNumberInput"] [data-testid="stNumberInputContainer"],
html body [data-testid="stNumberInput"][data-testid="stNumberInput"] [data-testid="stNumberInputField"] {
    background-color: #FFFFFF !important; border: 0 !important; border-radius: 0 !important;
}
html body [data-testid="stNumberInput"][data-testid="stNumberInput"] div:has(> [data-testid="stNumberInputContainer"]) {
    background-color: #FFFFFF !important; border: 1px solid #D7E5D3 !important;
    border-radius: 9px !important; overflow: hidden !important;
}
html body [data-testid="stNumberInput"][data-testid="stNumberInput"] button {
    border: 0 !important; background-color: #F3F8F0 !important; color: #263D31 !important;
}
html body [data-testid="stNumberInput"][data-testid="stNumberInput"] *,
html body [data-testid="stNumberInput"][data-testid="stNumberInput"] *:focus,
html body [data-testid="stNumberInput"][data-testid="stNumberInput"] *:focus-within {
    box-shadow: none !important; outline: none !important;
}
[data-testid="stNumberInput"] input {
    color: #263D31 !important; -webkit-text-fill-color: #263D31 !important;
}

[data-testid="stCaptionContainer"] p { color: #718176 !important; font-size: 0.78rem !important; }
[data-testid="stVerticalBlock"] { gap: 0.55rem !important; }

.top-header {
    background: linear-gradient(105deg, #174B35 0%, #16834A 72%, #91BD32 100%);
    border-radius: 12px; padding: 13px 20px; margin-bottom: 10px; min-height: 76px;
    display: flex; align-items: center; justify-content: space-between; box-sizing: border-box;
}
.top-kicker { color: #E3F2BC !important; font-size: 10px; font-weight: 800; letter-spacing: 2px; margin-bottom: 4px; }
.top-title { color: #FFFFFF !important; font-size: 23px; line-height: 1.2; font-weight: 800; }
.top-subtitle { color: #E5F0E6 !important; font-size: 11px; margin-top: 3px; }
.header-tag {
    color: #E3F2BC !important; font-size: 11px; font-weight: 700;
    border: 1px solid rgba(255,255,255,.35); border-radius: 22px; padding: 8px 13px; white-space: nowrap;
}
.section-title { color: #174B35 !important; font-size: 15px; font-weight: 800; margin: 8px 0 5px 2px; }

.kpi-card {
    background: var(--bg); border: 1px solid var(--bd); border-radius: 12px;
    padding: 12px 15px; min-height: 96px; box-sizing: border-box;
}
.kpi-label { color: #718176 !important; font-size: 10px; font-weight: 700; letter-spacing: .3px; }
.kpi-value { color: #16834A !important; font-size: 22px; line-height: 1.2; font-weight: 800; margin: 3px 0 5px; }
.kpi-foot { color: #718176 !important; font-size: 11px; line-height: 1.4; }

.note-box {
    background: #F3F8F0; border: 1px solid #DFE9DC; border-radius: 10px;
    padding: 9px 13px; font-size: 13px; color: #263D31;
}
[data-testid="stPlotlyChart"] {
    background: #FFFFFF !important; border: 1px solid #DFE9DC; border-radius: 12px; padding: 5px;
}
</style>
""")

st.html("""
<div class="top-header">
    <div>
        <div class="top-kicker">SALES ROUTING</div>
        <div class="top-title">Sales Routing Simulator</div>
        <div class="top-subtitle">Simulasi dari aturan di Excel · bukan prediksi penjualan</div>
    </div>
    <div class="header-tag">SUMBER: EXCEL</div>
</div>
""")


# ============================================================
# 3. FORMAT ANGKA
# ============================================================
def _id(s: str) -> str:
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def rp(x: float) -> str:
    a = abs(x)
    if a >= 1e12:
        s = f"{x / 1e12:,.2f} T"
    elif a >= 1e9:
        s = f"{x / 1e9:,.2f} M"
    elif a >= 1e6:
        s = f"{x / 1e6:,.1f} jt"
    elif a >= 1e3:
        s = f"{x / 1e3:,.0f} rb"
    else:
        s = f"{x:,.0f}"
    return "Rp " + _id(s)


def full(x: float) -> str:
    return _id(f"{x:,.0f}")


def hhmm(minutes: float) -> str:
    m = int(round(minutes)) % 1440
    return f"{m // 60:02d}:{m % 60:02d}"


def card(label, value, foot, bg="#DDEFE3", bd="#C5E3D0"):
    return f"""
    <div class="kpi-card" style="--bg:{bg}; --bd:{bd}">
        <div class="kpi-label">{html.escape(label)}</div>
        <div class="kpi-value">{html.escape(value)}</div>
        <div class="kpi-foot">{html.escape(foot)}</div>
    </div>"""


TINT = [("#DDEFE3", "#C5E3D0"), ("#EDF6CF", "#DCEBA6"), ("#FBF0CC", "#F2E0A0"), ("#E3EEF4", "#C9DDE8")]


def cards(items):
    cols = st.columns(len(items), gap="medium")
    for col, (it, tint) in zip(cols, zip(items, TINT * 3)):
        with col:
            st.html(card(*it, *tint))


# ============================================================
# 4. LOAD DATA DARI EXCEL
# ============================================================
@st.cache_data(show_spinner=False)
def read_model(file_bytes: bytes):
    return rm.load_model(file_bytes)


with st.expander("Sumber data (Excel)", expanded=False):
    up = st.file_uploader(
        "Ganti dengan file Excel yang sudah di-update (opsional)", type=["xlsx"], key="uploader"
    )
    st.caption(
        "Tanpa upload, aplikasi memakai file routing_data.xlsx di folder yang sama. "
        "Semua angka dibaca dari sheet 'SLS Routing LOW VALUE' dan 'SLS routing HIGH VALUE'."
    )

try:
    if up is not None:
        raw, source_name = up.getvalue(), up.name
    else:
        raw, source_name = DATA_FILE.read_bytes(), DATA_FILE.name
    M = read_model(raw)
except FileNotFoundError:
    st.error("File routing_data.xlsx tidak ditemukan di folder aplikasi. Upload Excel lewat panel di atas.")
    st.stop()
except rm.ModelError as e:
    st.error(f"Excel tidak bisa dibaca: {e}")
    st.stop()
except Exception as e:
    st.error(f"Gagal membaca Excel: {e}")
    st.stop()

checks = {k: rm.check_against_excel(v) for k, v in M.items()}
if all(c["ok"] for c in checks.values()):
    st.caption(f"✔ Sumber: {source_name}. Perhitungan aplikasi cocok dengan total di Excel (Low dan High Value).")
else:
    bad = ", ".join(k for k, c in checks.items() if not c["ok"])
    st.warning(
        f"Sumber: {source_name}. Perhitungan aplikasi berbeda dari total tersimpan di Excel ({bad}). "
        "Kemungkinan Excel belum di-recalculate/disimpan, atau struktur sheet berubah."
    )

LABEL = {"low": "Low Value", "high": "High Value"}

tab1, tab2, tab3 = st.tabs(["1 · Susun hari sales", "2 · Low vs High Value", "3 · Skala regional"])

# ============================================================
# TAB 1: SUSUN HARI SALES
# ============================================================
with tab1:
    st.markdown('<div class="section-title">Susun satu hari kerja seorang sales</div>', unsafe_allow_html=True)
    st.caption(
        "Pilih jumlah outlet per tipe. Satu hari punya batas menit kunjungan. "
        "Omset per outlet = omset minimal tipe itu di Excel."
    )

    pick = st.radio("Mulai dari rute", ["Low Value", "High Value"], horizontal=True, key="base_route")
    bkey = "low" if pick == "Low Value" else "high"
    sc = M[bkey]
    rs = rm.route_summary(sc)

    shown = ["B1", "B2", "C1", "C2", "C3"] + [t for t in ("A1", "A2") if rs["counts"].get(t)]
    shown = [t for t in shown if t in sc["otypes"]]

    cols = st.columns(len(shown), gap="small")
    counts = {}
    for col, t in zip(cols, shown):
        o = sc["otypes"][t]
        with col:
            counts[t] = st.slider(
                f"{t} · {o['dwell']:.0f} mnt · {rp(o['omset_min'])}",
                0, 40, int(rs["counts"].get(t, 0)), 1, key=f"n_{bkey}_{t}",
            )

    c1, c2, c3 = st.columns(3, gap="medium")
    with c1:
        travel = st.slider(
            "Waktu tempuh antar outlet (menit)", 0.0, 25.0,
            float(rm.default_travel(sc, {t: rs["counts"].get(t, 0) for t in shown})), 0.1,
            key=f"trv_{bkey}",
        )
    with c2:
        budget = st.slider(
            "Menit kunjungan tersedia per hari", 240, 600, int(round(sc["budget"])), 15,
            key=f"bud_{bkey}",
        )
    with c3:
        smix_pct = st.slider(
            "Omset SMIX dibanding SE (%)", 0, 100, int(round(rs["smix_ratio"] * 100)), 1,
            key=f"smx_{bkey}",
        )

    cr = rm.custom_route(sc, counts, travel, smix_pct / 100)
    total_min = cr["minutes"]
    fits = total_min <= budget + 1e-6
    per_min = cr["se_day"] / total_min if total_min else 0
    end_clock = sc["start_clock"] + total_min + sc["lunch"]

    cards([
        ("OMSET SE PER HARI", rp(cr["se_day"]), f"{cr['n']} outlet dikunjungi"),
        ("MENIT TERPAKAI", f"{total_min:,.0f} / {budget}".replace(",", "."),
         "muat" if fits else f"kelebihan {total_min - budget:,.0f} menit".replace(",", ".")),
        ("PERKIRAAN JAM PULANG", hhmm(end_clock), f"mulai {hhmm(sc['start_clock'])}, istirahat {sc['lunch']:.0f} mnt"),
        ("OMSET SE PER MENIT", rp(per_min), f"SMIX per hari: {rp(cr['smix_day'])}"),
    ])

    if cr["n"] == 0:
        st.info("Belum ada outlet. Geser slider jumlah outlet di atas.")
    elif fits:
        st.success(f"Rute muat. Sisa waktu {budget - total_min:,.0f} menit.".replace(",", "."))
    else:
        st.warning(
            f"Rute tidak muat: kelebihan {total_min - budget:,.0f} menit. "
            "Kurangi jumlah outlet atau waktu tempuh.".replace(",", ".")
        )

    # bar waktu
    fig = go.Figure()
    for r in cr["rows"]:
        fig.add_trace(go.Bar(
            y=["Hari sales"], x=[r["minutes"]], orientation="h", name=r["type"],
            marker_color=TYPE_COLORS.get(r["type"], GREEN),
            text=f"{r['type']} ×{r['n']}", textposition="inside",
            hovertemplate=f"{r['type']} ×{r['n']}<br>{r['minutes']:.0f} menit<br>{rp(r['omset'])}<extra></extra>",
        ))
    fig.add_vline(x=budget, line_dash="dash", line_color=RED)
    fig.update_layout(
        barmode="stack", height=170, margin=dict(l=8, r=8, t=24, b=8),
        paper_bgcolor=WHITE, plot_bgcolor=WHITE, font=dict(family="Arial", size=11, color=TEXT),
        xaxis=dict(title="menit (garis putus-putus = batas harian)",
                   range=[0, max(budget * 1.12, total_min * 1.05, 60)], gridcolor="#E8EEE5"),
        yaxis=dict(showticklabels=False), legend=dict(orientation="h", y=1.25, x=0),
    )
    st.plotly_chart(fig, width="stretch", config={"displayModeBar": False}, key="day_bar")

    # tabel per tipe + insight
    ref_rows = []
    for t in shown:
        o = sc["otypes"][t]
        denom = o["dwell"] + travel
        ref_rows.append(dict(
            Tipe=t, Jumlah=counts[t], **{
                "Menit/outlet": round(denom, 1),
                "Omset/outlet": full(o["omset_min"]),
                "Omset/menit": full(o["omset_min"] / denom) if denom else "0",
                "Total menit": round(counts[t] * denom),
                "Total omset": full(counts[t] * o["omset_min"]),
                "SKU yang ditawarkan": o["focus"],
            }))
    st.dataframe(pd.DataFrame(ref_rows), hide_index=True, width="stretch")

    pm = {t: sc["otypes"][t]["omset_min"] / (sc["otypes"][t]["dwell"] + travel)
          for t in shown if (sc["otypes"][t]["dwell"] + travel) > 0}
    if pm:
        best = max(pm, key=pm.get)
        worst = min(pm, key=pm.get)
        if pm[worst] > 0:
            st.html(
                f'<div class="note-box">Per menit kerja, tipe <b>{best}</b> menghasilkan {rp(pm[best])} '
                f'sedangkan <b>{worst}</b> hanya {rp(pm[worst])} '
                f'(<b>{pm[best] / pm[worst]:.1f}×</b>). Waktu tempuh {travel:.1f} menit ikut dihitung.</div>'
            )

# ============================================================
# TAB 2: LOW VS HIGH VALUE
# ============================================================
with tab2:
    st.markdown('<div class="section-title">Rute Low Value vs High Value (apa adanya dari Excel)</div>',
                unsafe_allow_html=True)
    days0 = int(round(statistics.mean(M["low"]["days"]))) if M["low"]["days"] else 24
    days_cmp = st.slider("Hari kerja per bulan", 18, 28, days0, 1, key="days_cmp")

    summ = {k: rm.route_summary(M[k]) for k in ("low", "high")}

    def comp(s):
        return ", ".join(f"{t}×{n}" for t, n in sorted(s["counts"].items()))

    rows = [
        ("Jumlah outlet per hari", lambda k, s: f"{s['n']}"),
        ("Komposisi", lambda k, s: comp(s)),
        ("Menit terpakai", lambda k, s: f"{s['minutes']:.0f}"),
        ("Omset SE per hari", lambda k, s: full(s["se_day"])),
        ("Omset SMIX per hari", lambda k, s: full(s["smix_day"])),
        ("Omset SE per menit", lambda k, s: full(s["se_day"] / s["minutes"]) if s["minutes"] else "0"),
        ("Omset 1 SE per bulan", lambda k, s: full(s["se_day"] * days_cmp)),
        ("Omset 1 SE per bulan ÷ dukungan UMR",
         lambda k, s: (f"{s['se_day'] * days_cmp / M[k]['umr']:.1f}×" if M[k]["umr"] else "-")),
    ]
    df_cmp = pd.DataFrame(
        [{"Metrik": name, "Low Value": f("low", summ["low"]), "High Value": f("high", summ["high"])}
         for name, f in rows]
    )
    st.dataframe(df_cmp, hide_index=True, width="stretch")

    figc = go.Figure()
    all_types = sorted({t for s in summ.values() for t in s["counts"]})
    for k, colr in (("low", YELLOW), ("high", GREEN)):
        figc.add_trace(go.Bar(
            x=all_types, y=[summ[k]["counts"].get(t, 0) for t in all_types],
            name=LABEL[k], marker_color=colr,
        ))
    figc.update_layout(
        barmode="group", height=300, margin=dict(l=8, r=8, t=30, b=8),
        paper_bgcolor=WHITE, plot_bgcolor=WHITE, font=dict(family="Arial", size=11, color=TEXT),
        title=dict(text="Jumlah outlet per tipe dalam satu hari", font=dict(size=13)),
        yaxis=dict(gridcolor="#E8EEE5"), legend=dict(orientation="h", y=1.15, x=0),
    )
    st.plotly_chart(figc, width="stretch", config={"displayModeBar": False}, key="cmp_chart")

    lo, hi = summ["low"], summ["high"]
    if lo["se_day"] and lo["minutes"]:
        st.html(
            f'<div class="note-box">Rute High Value menghasilkan <b>{hi["se_day"] / lo["se_day"]:.1f}×</b> '
            f'omset SE per hari dengan <b>{hi["n"]}</b> kunjungan, dibanding {lo["n"]} kunjungan di Low Value. '
            f'Waktu yang dipakai sama ({lo["minutes"]:.0f} menit), jadi bedanya ada di nilai outlet yang dikunjungi.</div>'
        )

    st.caption(
        "Pembagian kerja di Excel: pada Low Value outlet A ditangani "
        f"{M['low']['cover']['A1']['by']} dan outlet B oleh {M['low']['cover']['B1']['by']}; "
        f"pada High Value outlet A oleh {M['high']['cover']['A1']['by']} dan outlet B masuk rute harian "
        f"({M['high']['cover']['B1']['by']})."
    )

# ============================================================
# TAB 3: SKALA REGIONAL
# ============================================================
with tab3:
    st.markdown('<div class="section-title">Omset per regional</div>', unsafe_allow_html=True)

    opts = ["Low Value (Excel)", "High Value (Excel)", "Rute buatan (dari tab 1)"]
    scen = st.radio("Rute yang dipakai", opts, horizontal=True, key="scen3")

    if scen.startswith("Low"):
        skey, ssc = "low", M["low"]
        s_ = rm.route_summary(ssc)
        se_day, smix_day = s_["se_day"], s_["smix_day"]
        route_ok = True
    elif scen.startswith("High"):
        skey, ssc = "high", M["high"]
        s_ = rm.route_summary(ssc)
        se_day, smix_day = s_["se_day"], s_["smix_day"]
        route_ok = True
    else:
        skey, ssc = bkey, sc
        se_day, smix_day = cr["se_day"], cr["smix_day"]
        route_ok = fits
        if not fits:
            st.warning("Rute buatan di tab 1 belum muat dalam sehari. Perhitungan tetap jalan memakai rute itu.")

    d_excel = ssc["days"]
    d_default = int(round(statistics.mean(d_excel))) if d_excel else 24
    k1, k2 = st.columns(2, gap="medium")
    with k1:
        days_sel = st.slider("Hari kerja per bulan", 18, 28, d_default, 1, key=f"days3_{skey}")
    with k2:
        ec_pct = st.slider("Kunjungan yang jadi transaksi (%) — hanya SE dan SMIX", 10, 100, 100, 5, key="ec3")

    with st.expander("Jumlah distributor per regional (dari Excel, bisa diubah)", expanded=False):
        dcols = st.columns(4, gap="small")
        disti_sel = []
        for i, reg in enumerate(ssc["regions"]):
            with dcols[i % 4]:
                disti_sel.append(float(st.number_input(
                    reg, min_value=0, value=int(ssc["disti"][i]), step=1, key=f"disti_{skey}_{reg}")))

    days_used = ssc["days"] if days_sel == d_default else days_sel
    res = rm.compute(ssc, se_day, smix_day, disti=disti_sel, days=days_used, ec=ec_pct / 100)
    base = rm.baseline(ssc)
    delta = res["monthly"] - base["monthly"]
    pct = (delta / base["monthly"] * 100) if base["monthly"] else 0

    sign = "+" if delta >= 0 else "−"
    cards([
        ("TOTAL PER BULAN", rp(res["monthly"]), f"semua regional · {sum(disti_sel):.0f} distributor"),
        ("TOTAL PER TAHUN", rp(res["yearly"]), "bulanan × 12"),
        ("SELISIH VS RENCANA EXCEL (BULANAN)",
         "sama dengan Excel" if abs(delta) < 1 else f"{sign}{rp(abs(delta))}",
         "" if abs(delta) < 1 else f"{sign}{abs(pct):.1f}% dibanding {LABEL[skey]} di Excel"),
    ])

    # tabel
    roles = res["roles"]
    out = []
    for i, r in enumerate(res["regions"]):
        row = {"Regional": r["region"], "Distributor": int(disti_sel[i])}
        for ro in roles:
            row[ro] = full(r["roles"].get(ro, 0))
        row["Total bulanan"] = full(r["monthly"])
        row["Total tahunan"] = full(r["yearly"])
        out.append(row)
    tot = {"Regional": "TOTAL", "Distributor": int(sum(disti_sel))}
    for ro in roles:
        tot[ro] = full(sum(r["roles"].get(ro, 0) for r in res["regions"]))
    tot["Total bulanan"] = full(res["monthly"])
    tot["Total tahunan"] = full(res["yearly"])
    out.append(tot)
    st.dataframe(pd.DataFrame(out), hide_index=True, width="stretch")

    figr = go.Figure()
    for j, ro in enumerate(roles):
        figr.add_trace(go.Bar(
            x=[r["region"] for r in res["regions"]],
            y=[r["roles"].get(ro, 0) for r in res["regions"]],
            name=ro, marker_color=ROLE_COLORS[j % len(ROLE_COLORS)],
        ))
    figr.update_layout(
        barmode="stack", height=360, margin=dict(l=8, r=8, t=30, b=8),
        paper_bgcolor=WHITE, plot_bgcolor=WHITE, font=dict(family="Arial", size=11, color=TEXT),
        title=dict(text="Omset bulanan per regional dan peran", font=dict(size=13)),
        yaxis=dict(gridcolor="#E8EEE5", tickformat="~s"), legend=dict(orientation="h", y=1.12, x=0),
    )
    st.plotly_chart(figr, width="stretch", config={"displayModeBar": False}, key="region_chart")

    hoa_lbl = ", ".join(roles[2:]) or "HOA/SPV"
    st.caption(
        f"Cara hitung: SE dan SMIX = distributor × orang per distributor × omset per hari × hari kerja. "
        f"{hoa_lbl} = distributor × jumlah outlet A/B per distributor × omset minimal tipe itu, per bulan "
        "(tidak dikali hari kerja, sama seperti di Excel)."
    )
