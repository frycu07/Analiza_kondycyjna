import streamlit as st
import pandas as pd
import numpy as np
import io
import os

st.set_page_config(
    page_title="GPS Kondycja",
    page_icon="🏃",
    layout="wide",
    initial_sidebar_state="expanded",
)

CSS = """
<style>
.stApp { background-color: #f5f5f5; }
section[data-testid="stSidebar"] { background-color: #0a1628; }
section[data-testid="stSidebar"] * { color: #ffffff !important; }

/* ── Sidebar: selectbox ── */
section[data-testid="stSidebar"] [data-baseweb="select"] > div:first-child {
    background-color: #1e3a5f !important;
    border: 1px solid rgba(255,255,255,0.25) !important;
    border-radius: 6px !important;
}
section[data-testid="stSidebar"] [data-baseweb="select"] svg {
    fill: white !important;
}

/* ── Sidebar: file uploader ── */
section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] {
    background-color: #1e3a5f !important;
    border: 1px dashed rgba(255,255,255,0.35) !important;
    border-radius: 6px !important;
}
section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] * {
    color: #ffffff !important;
}

/* ── Sidebar: buttons ── */
section[data-testid="stSidebar"] .stButton > button {
    background-color: #1e3a5f !important;
    border: 1px solid rgba(255,255,255,0.25) !important;
    color: white !important;
    border-radius: 6px !important;
}
section[data-testid="stSidebar"] .stButton > button:hover {
    background-color: #2a4d7a !important;
    border-color: rgba(255,255,255,0.5) !important;
}

/* ── Sidebar: labels ── */
section[data-testid="stSidebar"] label {
    color: rgba(255,255,255,0.75) !important;
    font-size: 0.82rem !important;
}

.main-header {
    background: linear-gradient(135deg, #0a1628 0%, #1a2d50 100%);
    color: white; padding: 1.2rem 1.5rem; border-radius: 10px; margin-bottom: 1rem;
}
.main-header h1 { margin: 0; font-size: 1.8rem; }
.main-header p  { margin: 0.3rem 0 0 0; opacity: 0.8; font-size: 0.95rem; }
.section-header {
    background: #0a1628; color: white; padding: 0.55rem 1rem;
    border-radius: 6px 6px 0 0; font-weight: 600; font-size: 0.95rem; margin-top: 1.2rem;
}
.metrics-table {
    width: 100%; border-collapse: collapse; background: white;
    border-radius: 0 0 6px 6px; overflow: hidden;
    box-shadow: 0 1px 4px rgba(0,0,0,0.1);
}
.metrics-table th {
    background: #1a2d50; color: white; padding: 0.6rem 1rem;
    text-align: left; font-size: 0.82rem; font-weight: 600; white-space: nowrap;
}
.metrics-table td {
    padding: 0.65rem 1rem; border-bottom: 1px solid #eee;
    font-size: 0.88rem; color: #333; vertical-align: middle;
}
.metrics-table tr:nth-child(even) { background: #f8f9fa; }
.metrics-table tr:hover          { background: #e8edf3; }
.session-table { width:100%; border-collapse:collapse; font-size:0.82rem; }
.session-table th { background:#0a1628; color:white; padding:0.4rem 0.7rem; text-align:right; white-space:nowrap; }
.session-table th:first-child { text-align:left; }
.session-table td { padding:0.4rem 0.7rem; border-bottom:1px solid #eee; text-align:right; }
.session-table td:first-child { text-align:left; font-weight:600; }
.session-table tr:nth-child(even) { background:#f8f9fa; }
#MainMenu { visibility: hidden; }
footer    { visibility: hidden; }
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)

# ─── Metric definitions ───────────────────────────────────────────────────────
METRICS = [
    ("Dystans (m)",  "Total Distance/Dystans całkowity (m)",                "sum"),
    ("HSR (m)",      "HSR Dist/ Dystans w biegach szybkich [m] (m)",        "sum"),
    ("HSR #",        "HSR/ Liczba biegów szybkich",                         "sum"),
    ("Sprinty (m)",  "Sprints [m] (m)",                                     "sum"),
    ("Sprinty #",    "Sprints/Liczba Sprintów",                             "sum"),
    ("V max (km/h)", "Maximum Velocity/Prędkość Maksymalna (km/h)",         "max"),
    ("Acc B2-3",     "Acceleration B2-3 Total Efforts (Gen 2)",             "sum"),
    ("Dec B2-3",     "Deceleration B2-3 Total Efforts (Gen 2)",             "sum"),
    ("Acc B1-3",     "Acceleration B1-3 Total Efforts (Gen 2)",             "sum"),
    ("Dec B1-3",     "Deceleration B1-3 Total Efforts (Gen 2)",             "sum"),
    ("m/min",        "Meterage Per Minute",                                  "mean"),
]

SESSION_COLS = [
    ("Total Duration/Czas trwania",                          "Czas"),
    ("Total Distance/Dystans całkowity (m)",                 "Dystans (m)"),
    ("HSR Dist/ Dystans w biegach szybkich [m] (m)",         "HSR (m)"),
    ("HSR/ Liczba biegów szybkich",                          "HSR #"),
    ("Sprints [m] (m)",                                      "Sprinty (m)"),
    ("Sprints/Liczba Sprintów",                              "Sprinty #"),
    ("Maximum Velocity/Prędkość Maksymalna (km/h)",          "V max"),
    ("Acceleration B2-3 Total Efforts (Gen 2)",              "Acc B2-3"),
    ("Deceleration B2-3 Total Efforts (Gen 2)",              "Dec B2-3"),
    ("Meterage Per Minute",                                  "m/min"),
]


# ─── Helpers ─────────────────────────────────────────────────────────────────
def read_df(src, name):
    if isinstance(src, (str, os.PathLike)):
        return pd.read_excel(src) if str(name).endswith((".xlsx", ".xls")) else pd.read_csv(src, sep=None, engine="python")
    return (
        pd.read_excel(io.BytesIO(src))
        if str(name).endswith((".xlsx", ".xls"))
        else pd.read_csv(io.StringIO(src.decode("utf-8-sig")), sep=None, engine="python")
    )


def aggregate_player(df, player):
    """Return dict of {short_name: aggregated_value} for one player."""
    p = df[df["Name"] == player].copy()
    out = {}
    for short, col, agg in METRICS:
        if col not in p.columns:
            out[short] = np.nan
            continue
        vals = pd.to_numeric(p[col], errors="coerce").dropna()
        if len(vals) == 0:
            out[short] = np.nan
        elif agg == "sum":
            out[short] = vals.sum()
        elif agg == "max":
            out[short] = vals.max()
        else:
            out[short] = vals.mean()
    return out


def fmt(short, val):
    if pd.isna(val):
        return "—"
    if short in ("V max (km/h)", "m/min"):
        return f"{val:.1f}"
    return f"{val:,.0f}"


def pct_color(pct):
    if 90 <= pct <= 110:
        return "#2ecc71"
    elif (80 <= pct < 90) or (110 < pct <= 120):
        return "#f39c12"
    return "#e74c3c"


def aggregate_team(df):
    """Return dict of {short: mean_across_players} using per-player aggregates."""
    players = df["Name"].dropna().unique()
    if len(players) == 0:
        return {}
    all_stats = [aggregate_player(df, p) for p in players]
    out = {}
    for short, _, _ in METRICS:
        vals = [s[short] for s in all_stats if not pd.isna(s.get(short, np.nan))]
        out[short] = float(np.mean(vals)) if vals else np.nan
    return out


def get_targets(goals_df, player):
    if goals_df is None:
        return {}
    name_col = next(
        (c for c in goals_df.columns if c.strip().lower() in ("zawodnik", "name", "player")),
        None,
    )
    if name_col is None:
        return {}
    row = goals_df[goals_df[name_col].astype(str).str.strip() == player.strip()]
    if len(row) == 0:
        return {}
    t = {}
    for short, _, _ in METRICS:
        if short in goals_df.columns:
            v = row[short].iloc[0]
            if not pd.isna(v):
                t[short] = float(v)
    return t


# ─── Example goals CSV (generated once for download) ─────────────────────────
EXAMPLE_PLAYERS = [
    ("Adam Kamiński",    25000, 750,  48, 260, 14, 31.0, 68, 58, 260, 220, 62),
    ("Artur Czarnecki",  27000, 900,  55, 320, 16, 32.0, 75, 65, 290, 250, 64),
    ("Damian Woźniak",   24000, 700,  45, 240, 13, 30.5, 65, 55, 250, 210, 61),
    ("Dawid Baran",      26000, 850,  52, 300, 15, 31.5, 72, 62, 280, 240, 63),
    ("Dawid Dudek",      23000, 680,  43, 230, 12, 30.0, 62, 52, 240, 200, 60),
    ("Filip Pietrzak",   28000, 950,  58, 350, 17, 32.5, 78, 68, 300, 260, 65),
    ("Grzegorz Pawlak",  22000, 650,  41, 220, 11, 30.0, 60, 50, 235, 195, 59),
    ("Hubert Krawczyk",  26500, 870,  53, 310, 15, 31.5, 73, 63, 285, 245, 63),
    ("Marcin Czarnecki", 25500, 800,  50, 270, 14, 31.0, 69, 59, 265, 225, 62),
    ("Mateusz Nowak",    27500, 920,  56, 340, 17, 32.0, 76, 66, 295, 255, 64),
    ("Mateusz Olszewski",24500, 720,  46, 250, 13, 30.5, 66, 56, 255, 215, 61),
    ("Oskar Jaworski",   26000, 840,  51, 295, 15, 31.5, 71, 61, 278, 238, 63),
    ("Patryk Wiśniewski",28500, 980,  60, 370, 18, 33.0, 80, 70, 305, 265, 66),
    ("Paweł Czarnecki",  23500, 690,  44, 235, 12, 30.0, 63, 53, 245, 205, 60),
    ("Rafał Kubiak",     27000, 900,  55, 325, 16, 32.0, 74, 64, 292, 252, 64),
    ("Sebastian Krawczyk",25000,760,  49, 265, 14, 31.0, 68, 58, 262, 222, 62),
    ("Szymon Piotrowski",26500, 860,  52, 305, 15, 31.5, 72, 62, 283, 243, 63),
    ("Wiktor Grabowski", 24000, 710,  45, 245, 13, 30.5, 65, 55, 252, 212, 61),
]
_cols = ["Zawodnik","Dystans (m)","HSR (m)","HSR #","Sprinty (m)","Sprinty #",
         "V max (km/h)","Acc B2-3","Dec B2-3","Acc B1-3","Dec B1-3","m/min"]
EXAMPLE_GOALS_CSV = pd.DataFrame(EXAMPLE_PLAYERS, columns=_cols).to_csv(index=False).encode("utf-8")


# ─── Sidebar ──────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("### 🏃 GPS Kondycja")
    st.markdown("---")

    gps_uploads = st.file_uploader(
        "Pliki GPS (.csv / .xlsx)",
        type=["csv", "xlsx", "xls"],
        accept_multiple_files=True,
        key="gps",
    )
    goals_file = st.file_uploader(
        "Cele mikrocyklu (.csv / .xlsx)",
        type=["csv", "xlsx", "xls"],
        key="goals",
    )

    st.markdown("---")

    # Build GPS DataFrame
    gps_df = None
    if gps_uploads:
        _parts = []
        for _f in gps_uploads:
            try:
                _parts.append(read_df(_f.getvalue(), _f.name))
            except Exception as _e:
                st.error(f"Błąd: {_f.name} — {_e}")
        if _parts:
            gps_df = pd.concat(_parts, ignore_index=True)

    # Load goals
    goals_df = None
    if goals_file:
        try:
            goals_df = read_df(goals_file.getvalue(), goals_file.name)
        except Exception as _e:
            st.error(f"Błąd celów: {_e}")

    # Player list + navigation
    selected_player = None
    if gps_df is not None and "Name" in gps_df.columns:
        players = sorted(gps_df["Name"].dropna().unique().tolist())
        if players:
            _default = 0
            if "nav_player" in st.session_state and st.session_state["nav_player"] in players:
                _default = players.index(st.session_state.pop("nav_player"))
            selected_player = st.selectbox("Zawodnik", players, index=_default)

            _idx = players.index(selected_player)
            _c1, _c2 = st.columns(2)
            with _c1:
                if st.button("⬅ Poprzedni", use_container_width=True):
                    st.session_state["nav_player"] = players[(_idx - 1) % len(players)]
                    st.rerun()
            with _c2:
                if st.button("Następny ➡", use_container_width=True):
                    st.session_state["nav_player"] = players[(_idx + 1) % len(players)]
                    st.rerun()

    st.markdown("---")
    st.markdown("<small style='opacity:0.5'>Cracovia · GPS Kondycja</small>", unsafe_allow_html=True)


# ─── Guard: no data ───────────────────────────────────────────────────────────
if gps_df is None:
    st.markdown(
        '<div class="main-header"><h1>GPS Kondycja</h1>'
        '<p>Wgraj pliki GPS i opcjonalnie plik z celami, aby rozpocząć analizę</p></div>',
        unsafe_allow_html=True,
    )
    c1, c2 = st.columns(2)
    with c1:
        st.info(
            "**Pliki GPS** (wymagane)\n\n"
            "Wgraj jeden lub więcej plików `.csv` / `.xlsx`.\n"
            "Dystans, HSR, Sprinty, Acc/Dec → suma ze wszystkich sesji.\n"
            "V max → maksimum."
        )
    with c2:
        st.info(
            "**Plik z celami** (opcjonalne)\n\n"
            "CSV z kolumnami: `Zawodnik`, `Dystans (m)`, `HSR (m)`, …\n"
            "Pobierz gotowy przykład poniżej i uzupełnij wartości."
        )
        st.download_button(
            "⬇ Pobierz przykładowy plik celów",
            data=EXAMPLE_GOALS_CSV,
            file_name="cele_przyklad.csv",
            mime="text/csv",
            use_container_width=True,
        )
    st.stop()

if selected_player is None:
    st.warning("Brak zawodników w danych.")
    st.stop()


# ─── Main view ────────────────────────────────────────────────────────────────
player_sessions = gps_df[gps_df["Name"] == selected_player]
n_sessions = len(player_sessions)
n_files = len(gps_uploads)

_wrd = "mikrocykl" if n_files == 1 else ("mikrocykle" if n_files in (2, 3, 4) else "mikrocykli")
_files_label = ", ".join(os.path.splitext(f.name)[0] for f in gps_uploads)

st.markdown(
    f'<div class="main-header">'
    f'<h1>{selected_player}</h1>'
    f'<p>{n_sessions} sesji z {n_files} {_wrd}: {_files_label}</p>'
    f'</div>',
    unsafe_allow_html=True,
)

# Aggregate stats + targets + team mean
stats       = aggregate_player(gps_df, selected_player)
team_stats  = aggregate_team(gps_df)
targets     = get_targets(goals_df, selected_player)
has_targets = bool(targets)

# ─── Build metrics table ──────────────────────────────────────────────────────
_th = (
    "<tr>"
    "<th>Metryka</th>"
    "<th style='text-align:right;'>Wartość</th>"
    "<th style='text-align:right;'>Śr. drużyny</th>"
    "<th style='text-align:right;'>vs drużyna</th>"
)
if has_targets:
    _th += (
        "<th style='text-align:right;'>Cel</th>"
        "<th style='min-width:220px;'>Postęp</th>"
    )
_th += "</tr>"

_rows = ""
for short, col, agg in METRICS:
    val      = stats.get(short, np.nan)
    team_val = team_stats.get(short, np.nan)
    val_str  = fmt(short, val)

    # Team comparison cells
    if not pd.isna(val) and not pd.isna(team_val) and team_val != 0:
        delta     = (val - team_val) / team_val * 100
        delta_clr = "#2ecc71" if delta >= 0 else "#e74c3c"
        delta_sgn = "+" if delta >= 0 else ""
        team_td   = f'<td style="text-align:right;color:#666;">{fmt(short, team_val)}</td>'
        delta_td  = (
            f'<td style="text-align:right;">'
            f'<span style="color:{delta_clr};font-weight:700;">{delta_sgn}{delta:.1f}%</span>'
            f'</td>'
        )
    else:
        team_td  = '<td style="text-align:center;color:#bbb;">—</td>'
        delta_td = '<td style="text-align:center;color:#bbb;">—</td>'

    # Progress / target cells
    if has_targets:
        if short in targets and not pd.isna(val):
            target = targets[short]
            pct    = val / target * 100 if target > 0 else 0
            clr    = pct_color(pct)
            bar_w  = min(pct, 100)
            diff   = target - val

            note = (
                f'<span style="color:#2ecc71;font-size:0.78rem;font-weight:600;">✓ cel osiągnięty</span>'
                if diff <= 0
                else f'<span style="color:#888;font-size:0.78rem;">brakuje <b>{fmt(short, diff)}</b></span>'
            )
            progress_cell = (
                f'<div style="display:flex;align-items:center;gap:10px;">'
                f'  <div style="flex:1;background:#e0e0e0;border-radius:6px;height:13px;overflow:hidden;">'
                f'    <div style="width:{bar_w:.1f}%;height:13px;background:{clr};border-radius:6px;"></div>'
                f'  </div>'
                f'  <span style="color:{clr};font-weight:700;font-size:0.88rem;white-space:nowrap;">{pct:.0f}%</span>'
                f'</div>'
                f'<div style="margin-top:3px;">{note}</div>'
            )
            target_td   = f'<td style="text-align:right;color:#555;">{fmt(short, target)}</td>'
            progress_td = f'<td>{progress_cell}</td>'
        else:
            target_td   = '<td style="text-align:center;color:#bbb;">—</td>'
            progress_td = '<td style="color:#bbb;font-size:0.8rem;">brak celu</td>'
        extra_tds = target_td + progress_td
    else:
        extra_tds = ""

    _rows += (
        f"<tr>"
        f"<td style='font-weight:600;'>{short}</td>"
        f"<td style='text-align:right;font-weight:700;font-size:1rem;'>{val_str}</td>"
        f"{team_td}"
        f"{delta_td}"
        f"{extra_tds}"
        f"</tr>"
    )

st.markdown(
    f'<div class="section-header">Statystyki GPS — suma / maks ze wszystkich sesji</div>',
    unsafe_allow_html=True,
)
st.markdown(
    f'<table class="metrics-table"><thead>{_th}</thead><tbody>{_rows}</tbody></table>',
    unsafe_allow_html=True,
)

if not has_targets:
    st.markdown(
        '<div style="margin-top:8px;color:#888;font-size:0.82rem;">'
        '💡 Wgraj plik z celami (sidebar), aby zobaczyć paski postępu.'
        '</div>',
        unsafe_allow_html=True,
    )
elif goals_df is not None and not targets:
    st.warning(f"Zawodnik **{selected_player}** nie znaleziony w pliku celów. Sprawdź pisownię imienia i nazwiska.")

# ─── Session breakdown (collapsible) ─────────────────────────────────────────
with st.expander(f"📋 Szczegóły sesji ({n_sessions})", expanded=False):
    if n_sessions == 0:
        st.info("Brak sesji dla tego zawodnika.")
    else:
        # Build session table
        sess_cols = [
            ("_source_file", "Plik"),
            *SESSION_COLS,
        ]
        # Add source file info if available
        if "_source_file" not in player_sessions.columns:
            # Try to reconstruct from available data — just show row index
            _sess = player_sessions.copy().reset_index(drop=True)
            _sess["_source_file"] = [f"Sesja {i+1}" for i in range(len(_sess))]
        else:
            _sess = player_sessions.copy()

        _headers = [s[1] for s in sess_cols]
        _s_th = "".join(
            f'<th style="{"text-align:left;" if i==0 else "text-align:right;"}">{h}</th>'
            for i, h in enumerate(_headers)
        )
        _s_rows = ""
        for _, row in _sess.iterrows():
            _s_rows += "<tr>"
            for orig, _ in sess_cols:
                v = row.get(orig, "")
                if orig == "_source_file":
                    _s_rows += f"<td>{v}</td>"
                elif isinstance(v, float):
                    _s_rows += f"<td>{v:,.1f}</td>"
                else:
                    _s_rows += f"<td>{v}</td>"
            _s_rows += "</tr>"

        st.markdown(
            f'<div style="overflow-x:auto;">'
            f'<table class="session-table"><thead><tr>{_s_th}</tr></thead>'
            f'<tbody>{_s_rows}</tbody></table></div>',
            unsafe_allow_html=True,
        )

# ─── Download example goals (always accessible) ──────────────────────────────
with st.expander("⬇ Pobierz przykładowy plik celów"):
    st.markdown(
        "Uzupełnij wartości dla swoich zawodników i wgraj w sidebar jako **Cele mikrocyklu**."
    )
    st.download_button(
        "Pobierz `cele_przyklad.csv`",
        data=EXAMPLE_GOALS_CSV,
        file_name="cele_przyklad.csv",
        mime="text/csv",
    )
