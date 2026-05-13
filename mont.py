import streamlit as st
import numpy as np
import matplotlib.pyplot as plt
import matplotlib
from scipy.stats import truncnorm
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
import io
import warnings
 
warnings.filterwarnings("ignore")
 
# ─── PAGE CONFIG ────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Análisis UCS – Relleno Cementado",
    page_icon="⛏️",
    layout="wide",
    initial_sidebar_state="expanded",
)
 
# ─── WARM DARK THEME ────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Playfair+Display:wght@600;700&family=Source+Sans+3:wght@300;400;600&display=swap');
 
/* ── Root palette ── */
:root {
    --bg:        #1a1208;
    --surface:   #261b0e;
    --surface2:  #332214;
    --border:    #5c3d1e;
    --gold:      #c9873a;
    --gold-lt:   #e8a857;
    --amber:     #d97c2b;
    --cream:     #f2deb8;
    --text:      #eedcb8;
    --muted:     #a08060;
    --green:     #7ab87a;
    --yellow:    #d4c44a;
    --orange:    #e08040;
    --red:       #d05040;
}
 
/* ── App shell ── */
.stApp { background-color: var(--bg); font-family: 'Source Sans 3', sans-serif; color: var(--text); }
section[data-testid="stSidebar"] { background-color: var(--surface) !important; border-right: 1px solid var(--border); }
section[data-testid="stSidebar"] * { color: var(--text) !important; }
 
/* ── Typography ── */
h1, h2, h3, .stMarkdown h1, .stMarkdown h2, .stMarkdown h3 {
    font-family: 'Playfair Display', serif !important;
    color: var(--gold-lt) !important;
}
 
/* ── Slider & widgets ── */
.stSlider > label { color: var(--cream) !important; font-weight: 600; }
.stSlider [data-baseweb="slider"] div[role="slider"] { background-color: var(--gold) !important; }
.stSlider [data-baseweb="slider"] div { background-color: var(--border) !important; }
.stSlider [data-baseweb="slider"] div[data-testid="stThumbValue"] { color: var(--gold-lt) !important; background: var(--surface2) !important; }
 
/* ── Number inputs ── */
input[type="number"], .stNumberInput input { background-color: var(--surface2) !important; color: var(--cream) !important; border: 1px solid var(--border) !important; border-radius: 6px; }
 
/* ── Buttons ── */
.stButton > button {
    background: linear-gradient(135deg, var(--amber), var(--gold)) !important;
    color: #1a1208 !important; font-weight: 700 !important;
    border: none !important; border-radius: 8px !important;
    font-family: 'Source Sans 3', sans-serif !important;
    letter-spacing: .5px;
    transition: transform .15s, box-shadow .15s;
}
.stButton > button:hover { transform: translateY(-2px); box-shadow: 0 6px 20px rgba(201,135,58,.45) !important; }
 
/* ── Download button ── */
.stDownloadButton > button {
    background: linear-gradient(135deg, #3d6b3d, #5a9a5a) !important;
    color: #f0fff0 !important; font-weight: 700 !important;
    border: none !important; border-radius: 8px !important;
}
 
/* ── Metric cards ── */
[data-testid="metric-container"] {
    background: var(--surface2) !important;
    border: 1px solid var(--border) !important;
    border-radius: 12px !important;
    padding: 16px !important;
}
[data-testid="metric-container"] label { color: var(--muted) !important; font-size: .8rem !important; text-transform: uppercase; letter-spacing: .8px; }
[data-testid="metric-container"] [data-testid="stMetricValue"] { color: var(--gold-lt) !important; font-family: 'Playfair Display', serif !important; font-size: 1.8rem !important; }
 
/* ── Tabs ── */
.stTabs [data-baseweb="tab-list"] { background: var(--surface) !important; border-bottom: 2px solid var(--border); }
.stTabs [data-baseweb="tab"] { color: var(--muted) !important; font-weight: 600; }
.stTabs [data-baseweb="tab"][aria-selected="true"] { color: var(--gold-lt) !important; border-bottom: 2px solid var(--gold) !important; }
 
/* ── Expander ── */
.streamlit-expanderHeader { color: var(--cream) !important; background: var(--surface2) !important; border-radius: 8px !important; }
 
/* ── Alerts / info ── */
.stAlert { background: var(--surface2) !important; border-left: 4px solid var(--gold) !important; }
 
/* ── Divider ── */
hr { border-color: var(--border) !important; }
 
/* ── Selectbox ── */
.stSelectbox div[data-baseweb="select"] > div { background-color: var(--surface2) !important; border-color: var(--border) !important; color: var(--cream) !important; }
 
/* ── Progress ── */
.stProgress > div > div { background: var(--gold) !important; }
</style>
""", unsafe_allow_html=True)
 
matplotlib.rcParams.update({
    "figure.facecolor":  "#261b0e",
    "axes.facecolor":    "#1f1408",
    "axes.edgecolor":    "#5c3d1e",
    "axes.labelcolor":   "#eedcb8",
    "xtick.color":       "#a08060",
    "ytick.color":       "#a08060",
    "text.color":        "#eedcb8",
    "grid.color":        "#3a2510",
    "grid.alpha":        0.6,
})
 
# ─── CONSTANTS ───────────────────────────────────────────────────────────────────
PARAM_INFO = {
    "gamma": {"label": "Peso unitario γ",          "unit": "MN/m³",  "hint": "Duro:0.028–0.032 | Medio:0.022–0.028 | Blando:0.018–0.022", "default": 0.024,  "std_frac": 0.10, "min": 0.010, "max": 0.040, "step": 0.001},
    "H":     {"label": "Altura del relleno H",     "unit": "m",      "hint": "Bajo:<10 | Medio:10–30 | Alto:>30",                          "default": 30.0,   "std_frac": 0.05, "min": 1.0,   "max": 150.0, "step": 0.5},
    "B":     {"label": "Ancho expuesto B",         "unit": "m",      "hint": "Estrecho:<10 | Medio:10–20 | Amplio:>20",                    "default": 15.0,   "std_frac": 0.05, "min": 1.0,   "max": 100.0, "step": 0.5},
    "D":     {"label": "Longitud del bloque D",    "unit": "m",      "hint": "Corto:<10 | Medio:10–30 | Largo:>30",                        "default": 15.0,   "std_frac": 0.10, "min": 1.0,   "max": 100.0, "step": 0.5},
    "phi":   {"label": "Ángulo de fricción φ",     "unit": "grados", "hint": "Bajo:<25 | Medio:25–35 | Alto:>35",                          "default": 30.0,   "std_frac": 0.10, "min": 15.0,  "max": 50.0,  "step": 0.5},
    "L":     {"label": "Luz del techo L",          "unit": "m",      "hint": "Pequeño:<10 | Medio:10–25 | Grande:>25",                     "default": 20.0,   "std_frac": 0.05, "min": 1.0,   "max": 100.0, "step": 0.5},
    "t":     {"label": "Espesor del techo t",      "unit": "m",      "hint": "Delgado:<3 | Medio:3–6 | Grueso:>6",                         "default": 5.0,    "std_frac": 0.05, "min": 0.5,   "max": 30.0,  "step": 0.1},
    "FS":    {"label": "Factor de seguridad FS",   "unit": "-",      "hint": "Bajo:1.2 | Medio:1.3–1.5 | Alto:>1.5",                       "default": 1.5,    "std_frac": 0.00, "min": 1.0,   "max": 3.0,   "step": 0.05},
}
 
# ─── CALCULATION FUNCTIONS (unchanged) ──────────────────────────────────────────
def calc_alpha(phi):        return 45 + phi / 2
def calc_ucs_yu(gamma, H): return 2.5 * gamma * H
 
def calc_ucs_potvin(gamma, B, H, D):
    return (gamma * B * (2 * H - D)) / (2 * H + 2 * B - D)
 
def calc_ucs_mitchell(gamma, B, H, D, phi):
    alpha = np.radians(calc_alpha(phi))
    Hs    = H - (D * np.tan(alpha) / 2)
    num   = gamma * Hs * B
    den   = Hs + B * np.tan(alpha)
    c     = num / (2 * den)
    return (2 * c * np.cos(np.radians(phi))) / (1 - np.sin(np.radians(phi)))
 
def calc_ucs_roof(gamma, L, t, FS):
    return (3 * gamma * (L ** 2) / (4 * (t ** 2))) * FS
 
def interpret(val):
    if   val < 0.5: return "Favorable", "#7ab87a"
    elif val < 1.5: return "Moderado",  "#d4c44a"
    elif val < 3.0: return "Severo",    "#e08040"
    else:           return "Crítico",   "#d05040"
 
def sample_param(mean, std_frac, size):
    if std_frac == 0:
        return np.full(size, mean)
    std  = mean * std_frac
    a, b = (0 - mean) / std, (10 * mean - mean) / std
    return truncnorm.rvs(a, b, loc=mean, scale=std, size=size)
 
def monte_carlo(p, n_mc):
    keys = list(PARAM_INFO.keys())
    samples = {k: sample_param(p[k], PARAM_INFO[k]["std_frac"], n_mc) for k in keys}
    g, H, B, D, phi, L, t, FS = (samples[k] for k in keys)
    u1 = calc_ucs_yu(g, H)
    u2 = calc_ucs_potvin(g, B, H, D)
    u3 = calc_ucs_mitchell(g, B, H, D, phi)
    u4 = calc_ucs_roof(g, L, t, FS)
    inp = np.column_stack([samples[k] for k in keys])
    out = np.column_stack([u1, u2, u3, u4])
    return inp, out, keys
 
def stats(arr):
    return dict(mean=np.mean(arr), std=np.std(arr),
                p5=np.percentile(arr,5), p50=np.percentile(arr,50),
                p90=np.percentile(arr,90), p95=np.percentile(arr,95))
 
# ─── PLOT HELPERS ────────────────────────────────────────────────────────────────
GOLD   = "#c9873a"
AMBER  = "#d97c2b"
CREAM  = "#f2deb8"
MUTED  = "#a08060"
METHOD_COLORS = ["#c9873a", "#d97c2b", "#e8c069", "#a07844"]
METHOD_NAMES  = ["Yu (2006)", "Potvin (2005)", "Mitchell (1982)", "Obert y Duvall (1967)"]
 
def fig_histograms(outputs):
    fig, axes = plt.subplots(2, 2, figsize=(11, 7), tight_layout=True)
    fig.patch.set_facecolor("#1a1208")
    for i, ax in enumerate(axes.flat):
        color = METHOD_COLORS[i]
        ax.hist(outputs[:, i], bins=60, density=True, color=color, alpha=.85, edgecolor="#1a1208", linewidth=.4)
        ax.axvline(np.mean(outputs[:, i]),   color=CREAM,  lw=1.8, ls="--", label=f"Media: {np.mean(outputs[:,i]):.3f}")
        ax.axvline(np.percentile(outputs[:, i], 5),  color=MUTED,  lw=1.2, ls=":",  label="P5")
        ax.axvline(np.percentile(outputs[:, i], 95), color=MUTED,  lw=1.2, ls=":",  label="P95")
        ax.set_title(METHOD_NAMES[i], fontsize=11, color=color, pad=8)
        ax.set_xlabel("UCS (MPa)", fontsize=9)
        ax.set_ylabel("Densidad", fontsize=9)
        ax.legend(fontsize=7, framealpha=.3)
        ax.grid(True, alpha=.4)
    return fig
 
def fig_cdf(outputs):
    fig, axes = plt.subplots(2, 2, figsize=(11, 7), tight_layout=True)
    fig.patch.set_facecolor("#1a1208")
    for i, ax in enumerate(axes.flat):
        color = METHOD_COLORS[i]
        s   = np.sort(outputs[:, i])
        cdf = np.arange(len(s)) / len(s)
        ax.plot(s, cdf, color=color, lw=2)
        ax.fill_between(s, cdf, alpha=.15, color=color)
        for pct, ls in [(5,"--"),(50,"-."),(95,":")]:
            v = np.percentile(outputs[:, i], pct)
            ax.axvline(v, color=CREAM, lw=1, ls=ls, label=f"P{pct}: {v:.3f}")
        ax.set_title(METHOD_NAMES[i], fontsize=11, color=color, pad=8)
        ax.set_xlabel("UCS (MPa)", fontsize=9)
        ax.set_ylabel("Probabilidad acumulada", fontsize=9)
        ax.legend(fontsize=7, framealpha=.3)
        ax.grid(True, alpha=.4)
    return fig
 
def fig_tornado(inputs, outputs, keys):
    labels = [PARAM_INFO[k]["label"] for k in keys]
    corrs  = [np.corrcoef(inputs[:, i], outputs[:, 0])[0, 1] for i in range(inputs.shape[1])]
    order  = np.argsort(np.abs(corrs))
    fig, ax = plt.subplots(figsize=(9, 5))
    fig.patch.set_facecolor("#1a1208")
    bars = ax.barh(range(len(corrs)), [corrs[i] for i in order],
                   color=[GOLD if corrs[i] >= 0 else "#d05040" for i in order],
                   edgecolor="#1a1208", height=0.65)
    ax.set_yticks(range(len(corrs)))
    ax.set_yticklabels([labels[i] for i in order], fontsize=9)
    ax.axvline(0, color=CREAM, lw=1, alpha=.5)
    ax.set_xlabel("Correlación de Pearson con UCS Yu", fontsize=9)
    ax.set_title("Diagrama de Tornado — Sensibilidad de parámetros", fontsize=11, color=GOLD)
    ax.grid(True, axis="x", alpha=.35)
    return fig, corrs
 
def fig_scatter_grid(inputs, outputs, keys):
    fig, axes = plt.subplots(2, 4, figsize=(14, 6), tight_layout=True)
    fig.patch.set_facecolor("#1a1208")
    for i, ax in enumerate(axes.flat):
        ax.scatter(inputs[:, i], outputs[:, 0], s=2, alpha=.25, color=GOLD)
        ax.set_xlabel(PARAM_INFO[keys[i]]["label"], fontsize=7)
        ax.set_ylabel("UCS Yu (MPa)", fontsize=7)
        ax.set_title(PARAM_INFO[keys[i]]["label"], fontsize=8, color=AMBER)
        ax.grid(True, alpha=.3)
    return fig
 
def fig_box(outputs):
    fig, ax = plt.subplots(figsize=(8, 4))
    fig.patch.set_facecolor("#1a1208")
    bp = ax.boxplot([outputs[:, i] for i in range(4)],
                    patch_artist=True,
                    medianprops=dict(color=CREAM, lw=2),
                    whiskerprops=dict(color=MUTED),
                    capprops=dict(color=MUTED),
                    flierprops=dict(marker="o", markerfacecolor=MUTED, markersize=2, alpha=.3))
    for patch, color in zip(bp["boxes"], METHOD_COLORS):
        patch.set_facecolor(color)
        patch.set_alpha(.75)
    ax.set_xticks(range(1, 5))
    ax.set_xticklabels(METHOD_NAMES)
    ax.set_ylabel("UCS (MPa)")
    ax.set_title("Distribución de UCS por método", fontsize=11, color=GOLD)
    ax.grid(True, axis="y", alpha=.35)
    return fig
 
# ─── EXCEL EXPORT ────────────────────────────────────────────────────────────────
HEADER_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True)
 
def export_excel(p, det, mc_stats, inputs, outputs, corr, keys):
    wb = Workbook()
 
    # Sheet 1 – Datos de entrada
    ws1 = wb.active
    ws1.title = "1_Datos_Entrada"
    ws1.append(["Parámetro", "Valor", "Unidad", "Típicos", "CoV (%)"])
    for cell in ws1[1]:
        cell.fill = HEADER_FILL; cell.font = HEADER_FONT
    for k, v in PARAM_INFO.items():
        ws1.append([v["label"], p[k], v["unit"], v["hint"], v["std_frac"] * 100])
    for col in ["A","B","C","D","E"]:
        ws1.column_dimensions[col].width = 28
 
    # Sheet 2 – Interpretación
    ws2 = wb.create_sheet("2_Interpretacion")
    ws2.append(["Método", "UCS (MPa)", "Clasificación"])
    for cell in ws2[1]:
        cell.fill = HEADER_FILL; cell.font = HEADER_FONT
    COLOR_MAP = {"Favorable":"00CC44","Moderado":"DDDD00","Severo":"FF8800","Crítico":"FF2200"}
    for k, val in det.items():
        txt, _ = interpret(val)
        row = [k, round(val, 4), txt]
        ws2.append(row)
        ws2.cell(ws2.max_row, 3).fill = PatternFill(start_color=COLOR_MAP[txt], end_color=COLOR_MAP[txt], fill_type="solid")
    for col in ["A","B","C"]:
        ws2.column_dimensions[col].width = 22
 
    # Sheet 3 – Determinístico
    ws3 = wb.create_sheet("3_Analisis_Deterministico")
    ws3.append(["Método", "UCS (MPa)"])
    for cell in ws3[1]:
        cell.fill = HEADER_FILL; cell.font = HEADER_FONT
    for k, v in det.items():
        ws3.append([k, round(v, 5)])
 
    # Sheet 4 – Estadísticas Monte Carlo
    ws4 = wb.create_sheet("4_MonteCarlo_Estadisticas")
    ws4.append(["Método", "Media", "Std", "P5", "P50", "P90", "P95"])
    for cell in ws4[1]:
        cell.fill = HEADER_FILL; cell.font = HEADER_FONT
    for i, name in enumerate(METHOD_NAMES):
        s = mc_stats[i]
        ws4.append([name, round(s["mean"],4), round(s["std"],4),
                    round(s["p5"],4), round(s["p50"],4), round(s["p90"],4), round(s["p95"],4)])
 
    # Sheet 5 – Sensibilidad (tornado)
    ws5 = wb.create_sheet("5_Sensibilidad")
    ws5.append(["Parámetro", "Correlación con UCS Yu"])
    for cell in ws5[1]:
        cell.fill = HEADER_FILL; cell.font = HEADER_FONT
    for k, c in zip(keys, corr):
        ws5.append([PARAM_INFO[k]["label"], round(c, 4)])
 
    # Sheet 6 – Muestra MC
    ws6 = wb.create_sheet("6_MonteCarlo_Muestra")
    header = [PARAM_INFO[k]["label"] for k in keys] + METHOD_NAMES
    ws6.append(header)
    for cell in ws6[1]:
        cell.fill = HEADER_FILL; cell.font = HEADER_FONT
    for i in range(min(1000, len(outputs))):
        ws6.append(list(inputs[i]) + list(outputs[i]))
 
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
 
# ─── SIDEBAR INPUTS ──────────────────────────────────────────────────────────────
st.sidebar.markdown("""
<div style='text-align:center; padding:16px 0 8px 0;'>
  <span style='font-family:Playfair Display,serif; font-size:1.35rem; color:#e8a857; font-weight:700;'>⛏️ Parámetros de Diseño</span>
</div>
""", unsafe_allow_html=True)
st.sidebar.divider()
 
p = {}
for k, v in PARAM_INFO.items():
    p[k] = st.sidebar.number_input(
        f"{v['label']}  [{v['unit']}]",
        min_value=float(v["min"]),
        max_value=float(v["max"]),
        value=float(v["default"]),
        step=float(v["step"]),
        help=v["hint"],
        key=k,
    )
 
st.sidebar.divider()
n_mc = st.sidebar.select_slider(
    "Simulaciones Monte Carlo",
    options=[1000, 5000, 10000, 25000, 50000],
    value=10000,
)
 
run_btn = st.sidebar.button("▶  Calcular", use_container_width=True)
 
# ─── HEADER ──────────────────────────────────────────────────────────────────────
st.markdown("""
<div style='padding:28px 0 8px 0;'>
  <h1 style='margin:0; font-size:2.1rem; letter-spacing:-.5px;'>Análisis de UCS — Relleno Cementado</h1>
  <p style='color:#a08060; margin-top:4px; font-size:.95rem;'>
    Métodos determinísticos &amp; simulación Monte Carlo · Yu · Potvin · Mitchell
  </p>
</div>
<hr>
""", unsafe_allow_html=True)
 
# ─── INITIAL STATE ───────────────────────────────────────────────────────────────
if "results" not in st.session_state:
    st.session_state.results = None
 
# ─── RUN ─────────────────────────────────────────────────────────────────────────
if run_btn:
    with st.spinner("Ejecutando simulación…"):
        det = {
            "UCS_Yu":     calc_ucs_yu(p["gamma"], p["H"]),
            "UCS_Potvin": calc_ucs_potvin(p["gamma"], p["B"], p["H"], p["D"]),
            "UCS_Mitchell": calc_ucs_mitchell(p["gamma"], p["B"], p["H"], p["D"], p["phi"]),
            "UCS_Techo":  calc_ucs_roof(p["gamma"], p["L"], p["t"], p["FS"]),
        }
        prog = st.sidebar.progress(0, text="Monte Carlo…")
        inputs, outputs, keys = monte_carlo(p, n_mc)
        prog.progress(100, text="Listo ✓")
        mc_stats = [stats(outputs[:, i]) for i in range(4)]
        _, corr = fig_tornado(inputs, outputs, keys)  # just to get corrs
        st.session_state.results = dict(det=det, inputs=inputs, outputs=outputs, keys=keys, mc_stats=mc_stats, corr=corr)
 
# ─── DISPLAY RESULTS ─────────────────────────────────────────────────────────────
if st.session_state.results:
    r = st.session_state.results
    det, inputs, outputs, keys, mc_stats, corr = r["det"], r["inputs"], r["outputs"], r["keys"], r["mc_stats"], r["corr"]
 
    # ── Deterministic metrics ──
    st.markdown("### Resultados Determinísticos")
    cols = st.columns(4)
    for col, (name, val) in zip(cols, det.items()):
        label, color = interpret(val)
        col.metric(label=name, value=f"{val:.4f} MPa", delta=label)
 
    st.divider()
 
    # ── Tabs ──
    tab1, tab2, tab3, tab4, tab5 = st.tabs(["📊 Histogramas", "📈 CDF", "🌪 Tornado", "✦ Dispersión", "📦 Box Plot"])
 
    with tab1:
        st.markdown("**Distribución de frecuencias** para cada método (Monte Carlo)")
        fig = fig_histograms(outputs)
        st.pyplot(fig, use_container_width=True)
 
    with tab2:
        st.markdown("**Función de distribución acumulada** — probabilidad de excedencia")
        fig = fig_cdf(outputs)
        st.pyplot(fig, use_container_width=True)
 
    with tab3:
        st.markdown("**Sensibilidad de parámetros** respecto a UCS Yu")
        fig_t, _ = fig_tornado(inputs, outputs, keys)
        st.pyplot(fig_t, use_container_width=True)
 
    with tab4:
        st.markdown("**Diagramas de dispersión** — cada variable vs UCS Yu")
        fig = fig_scatter_grid(inputs, outputs, keys)
        st.pyplot(fig, use_container_width=True)
 
    with tab5:
        st.markdown("**Box-plot comparativo** de las cuatro distribuciones Monte Carlo")
        fig = fig_box(outputs)
        st.pyplot(fig, use_container_width=True)
 
    st.divider()
 
    # ── MC statistics table ──
    st.markdown("### Estadísticas Monte Carlo")
    import pandas as pd
    rows = []
    for i, name in enumerate(METHOD_NAMES):
        s = mc_stats[i]
        rows.append({"Método": name, "Media": f"{s['mean']:.4f}", "Std": f"{s['std']:.4f}",
                     "P5": f"{s['p5']:.4f}", "P50": f"{s['p50']:.4f}", "P90": f"{s['p90']:.4f}", "P95": f"{s['p95']:.4f}"})
    st.dataframe(pd.DataFrame(rows).set_index("Método"), use_container_width=True)
 
    st.divider()
 
    # ── Excel download ──
    st.markdown("### Exportar resultados")
    excel_bytes = export_excel(p, det, mc_stats, inputs, outputs, corr, keys)
    st.download_button(
        label="⬇  Descargar Excel completo",
        data=excel_bytes,
        file_name="resultados_relleno.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
    st.caption("El archivo incluye: Datos de entrada · Interpretación · Análisis determinístico · Estadísticas MC · Sensibilidad · Muestra MC (1 000 filas)")
 
else:
    st.markdown("""
    <div style='text-align:center; padding:60px 20px; color:#a08060;'>
      <div style='font-size:3.5rem;'>⛏️</div>
      <h3 style='color:#c9873a; font-family: Playfair Display, serif;'>Configure los parámetros y presione <em>Calcular</em></h3>
      <p style='max-width:480px; margin:0 auto; line-height:1.6;'>
        Ingrese los valores geotécnicos en el panel lateral y ejecute el análisis determinístico + simulación Monte Carlo
        para obtener los gráficos de distribución, tornado de sensibilidad y estadísticas de percentiles.
      </p>
    </div>
    """, unsafe_allow_html=True)
