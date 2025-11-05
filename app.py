# app.py
# ClanertX — Environmental Analytics (Wind Rose + Visualization + Air Quality)
# - Wind Rose Studio: hour filtering (00–23) added.
# - Live map hides date; export HTML applies user-selected customization.
# - Matching legend colors; right-side panel; grouped downloads.
# - Resultant vector shown as a plain line; value label at the plot bottom.
# - Air Quality page: Single/Multi-point analysis, interactive Plotly dashboards,
#   AQI (PM2.5/PM10), tables & stats, DOCX report export with logo and project metadata.
# - Air Quality is fully independent of wind data.

from __future__ import annotations
import io, math, tempfile, base64, datetime as dt, os
from typing import List, Dict, Tuple

import numpy as np
import pandas as pd
import streamlit as st
import matplotlib.pyplot as plt
from matplotlib import cm
from windrose import WindroseAxes
from streamlit_option_menu import option_menu

# ---- Optional Plotly import guard (put near other imports) ----
try:
    import plotly.express as px
    import plotly.graph_objects as go
    HAS_PLOTLY = True
except Exception:
    HAS_PLOTLY = False
    st.warning(
        "Plotly is not installed. Interactive charts will fall back to Streamlit/Matplotlib. "
        "Install with `pip install plotly` for the full interactive experience."
    )


from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

import folium
from folium import Map, TileLayer, Marker
from folium.features import CustomIcon
from folium.plugins import Fullscreen, MiniMap
from streamlit_folium import st_folium
import branca


# ---------------- App config ----------------
st.set_page_config(page_title="ClanertX", page_icon="", layout="wide")

CALM_THR       = 0.3
FIGSIZE        = (7, 7)
MAP_ROSE_SIZE  = 220
MAP_DPI        = 120
MAP_MIN_ZOOM   = 3
MAP_MAX_ZOOM   = 19
DEFAULT_ZOOM   = 7


# --------------- Air Quality: reader + AQI helpers ----------------
def read_air_quality(upload) -> pd.DataFrame:
    """Reads air quality data (CSV, Excel, etc.) and normalizes columns."""
    from pathlib import Path
    name = Path(getattr(upload, "name", "upload")).name.lower()

    if name.endswith((".xlsx", ".xls")):
        try:
            import openpyxl  # noqa: F401
        except ImportError:
            st.error("Excel file support requires 'openpyxl'. Install it with `pip install openpyxl`.")
            st.stop()
        df = pd.read_excel(upload, engine="openpyxl")
    else:
        raw = upload.read()
        try:
            upload.seek(0)
        except Exception:
            pass
        text = None
        for enc in ("utf-8", "utf-8-sig", "cp1252", "latin1"):
            try:
                text = raw.decode(enc)
                break
            except Exception:
                continue
        if text is None:
            raise ValueError("Could not decode file.")
        df = pd.read_csv(io.StringIO(text), sep=None, engine="python")

    # Normalize headers
    df.columns = [c.strip().upper() for c in df.columns]
    rename = {
        "DATE": "DATE",
        "DATETIME": "DATE",
        "TIME": "DATE",
        "PM2.5": "PM25",
        "PM_2.5": "PM25",
        "PM-2.5": "PM25",
        "PM10": "PM10",
        "PM-10": "PM10",
        "TEMPERATURE": "TEMP",
        "TEM": "TEMP",
        "HUMIDITY": "HUMI",
        "RH": "HUMI",
    }
    for k, v in rename.items():
        if k in df.columns:
            df.rename(columns={k: v}, inplace=True)

    if "DATE" not in df.columns:
        raise ValueError("No DATE column found")
    df["DATE"] = pd.to_datetime(df["DATE"], errors="coerce")
    df = df.dropna(subset=["DATE"]).sort_values("DATE")
    # Ensure numerics if present
    for col in ("PM25", "PM10", "TEMP", "HUMI"):
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")
    return df


def compute_aqi_pm25(x):
    """US EPA AQI breakpoints for PM2.5 (µg/m³)."""
    if x is None or np.isnan(x):
        return None
    brk = [
        (0.0, 12.0, 0, 50),
        (12.1, 35.4, 51, 100),
        (35.5, 55.4, 101, 150),
        (55.5, 150.4, 151, 200),
        (150.5, 250.4, 201, 300),
        (250.5, 350.4, 301, 400),
        (350.5, 500.4, 401, 500),
    ]
    for c_low, c_high, aqi_low, aqi_high in brk:
        if c_low <= x <= c_high:
            return round((aqi_high - aqi_low) / (c_high - c_low) * (x - c_low) + aqi_low)
    return None


def compute_aqi_pm10(x):
    """US EPA AQI breakpoints for PM10 (µg/m³)."""
    if x is None or np.isnan(x):
        return None
    brk = [
        (0, 54, 0, 50),
        (55, 154, 51, 100),
        (155, 254, 101, 150),
        (255, 354, 151, 200),
        (355, 424, 201, 300),
        (425, 504, 301, 400),
        (505, 604, 401, 500),
    ]
    for c_low, c_high, aqi_low, aqi_high in brk:
        if c_low <= x <= c_high:
            return round((aqi_high - aqi_low) / (c_high - c_low) * (x - c_low) + aqi_low)
    return None


def classify_aqi(aqi):
    if aqi is None or np.isnan(aqi):
        return "NA"
    if aqi <= 50:
        return "Good"
    elif aqi <= 100:
        return "Moderate"
    elif aqi <= 150:
        return "Unhealthy for Sensitive"
    elif aqi <= 200:
        return "Unhealthy"
    elif aqi <= 300:
        return "Very Unhealthy"
    else:
        return "Hazardous"


# --------------- Robust hourly wind reader ----------------
def read_hourly(upload) -> pd.DataFrame:
    from pathlib import Path

    name = Path(getattr(upload, "name", "upload")).name.lower()
    required = {"YEAR", "MO", "DY", "HR", "WS10M", "WD10M"}

    if name.endswith((".xlsx", ".xls")):
        try:
            import openpyxl  # noqa: F401
        except ImportError:
            st.error("Excel file support requires 'openpyxl'. Install it with `pip install openpyxl`.")
            st.stop()
        df = pd.read_excel(upload, engine="openpyxl")
    else:
        raw = upload.read()
        try:
            upload.seek(0)
        except Exception:
            pass

        text = None
        for enc in ("utf-8", "utf-8-sig", "cp1252", "latin1"):
            try:
                text = raw.decode(enc)
                break
            except Exception:
                continue
        if text is None:
            raise ValueError("Could not decode the file. Save as UTF-8 CSV/TSV/Excel and try again.")

        buf = io.StringIO(text)
        attempts = [
            dict(sep=","),
            dict(sep=";"),
            dict(sep="\t"),
            dict(sep=r"\s+", engine="python"),
            dict(sep=None, engine="python"),
        ]
        df = None
        last_err = None
        for kw in attempts:
            try:
                buf.seek(0)
                df = pd.read_csv(buf, **kw, comment="#", skip_blank_lines=True)
                break
            except Exception as e:
                last_err = e
                continue
        if df is None:
            raise last_err

    # Normalize headers and types
    df.columns = [c.strip() for c in df.columns]
    df.rename(columns={c: c.upper() for c in df.columns}, inplace=True)
    alt = {
        "YEAR": ["YEAR", "YYYY"],
        "MO": ["MO", "MONTH", "MM"],
        "DY": ["DY", "DAY", "DD"],
        "HR": ["HR", "HOUR", "HH"],
        "WS10M": ["WS10M", "WS", "WSPD", "WSPD10M", "WS_MPS"],
        "WD10M": ["WD10M", "WD", "WDIR", "WDIR10M", "DIR_DEG"],
    }
    rename = {}
    for std, cand in alt.items():
        if std not in df.columns:
            for c in cand:
                if c in df.columns:
                    rename[c] = std
                    break
    if rename:
        df.rename(columns=rename, inplace=True)

    missing = required - set(df.columns)
    if missing:
        raise ValueError("Required columns missing: " + ", ".join(sorted(missing)))

    df = df.dropna(subset=["WS10M", "WD10M"]).copy()
    df["WS10M"] = pd.to_numeric(df["WS10M"], errors="coerce")
    df["WD10M"] = pd.to_numeric(df["WD10M"], errors="coerce") % 360.0
    df["HR"] = pd.to_numeric(df["HR"], errors="coerce").astype("Int64")
    return df.dropna(subset=["WS10M", "WD10M"]).reset_index(drop=True)


# --------------- Plot helpers (wind) ----------------
def auto_bins(max_speed: float) -> np.ndarray:
    base = np.array([0, 1, 3, 5, 7, 9, 11, 13, 15, 18, 21, 25, 30, 35, 40], float)
    b = base[base <= max(1.1, max_speed * 1.01)]
    if b[-1] <= max_speed:
        b = np.append(b, math.ceil(max_speed + 1))
    if len(b) < 4:
        b = np.array([0, max_speed / 3, 2 * max_speed / 3, max_speed * 1.1])
    return np.unique(b)


def ring_ticks(ax: WindroseAxes, target_nrings: int = 6, min_step: int = 5) -> list[int]:
    """Return evenly-spaced % rings; ~target_nrings total, step ≥ min_step."""
    try:
        mx = float(np.nanmax(ax._info["table"].sum(axis=0)))
    except Exception:
        mx = 10.0
    raw_step = max(min_step, int(np.ceil(mx / target_nrings)))
    top = int(np.ceil(mx / raw_step) * raw_step)
    return list(range(raw_step, top + 1, raw_step))


def bin_labels(bins: np.ndarray) -> List[str]:
    return [f"{bins[i]:g}–{bins[i + 1]:g}" for i in range(len(bins) - 1)]


def fig_to_png(fig, dpi=220, transparent=False) -> bytes:
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi, bbox_inches="tight", transparent=transparent)
    buf.seek(0)
    return buf.getvalue()


def tmp_png(png_bytes: bytes, prefix="rose_", suffix=".png") -> str:
    f = tempfile.NamedTemporaryFile(delete=False, prefix=prefix, suffix=suffix)
    f.write(png_bytes)
    f.flush()
    f.close()
    return f.name


def palette_for_bins(bins: np.ndarray, cmap_name="turbo"):
    """Shared palette with len(bins) colors (keeps windrose happy)."""
    n = len(bins)
    cmap = cm.get_cmap(cmap_name, max(n, 2))
    return [cmap(i) for i in range(n)]


def make_rose(dirs, spd, bins, nsector, colors, *, minimal=False):
    """Wind rose using a shared palette (colors length == len(bins))."""
    fig = plt.figure(figsize=FIGSIZE)
    ax = WindroseAxes.from_ax(fig=fig)
    ax.bar(
        dirs,
        spd,
        bins=bins,
        nsector=nsector,
        normed=True,
        opening=0.9,
        edgecolor="white",
        colors=colors,
    )
    if minimal:
        fig.patch.set_alpha(0.0)
        ax.set_facecolor("none")
        ax.grid(False)
        ax.set_yticklabels([])
        ax.set_thetagrids([], labels=[])
    else:
        lgd = ax.set_legend(title="WIND SPEED (m/s)", loc="lower right", bbox_to_anchor=(1.16, 0.02))
        lgd.get_title().set_fontsize(9)
        for t in lgd.get_texts():
            t.set_fontsize(8)
        ax.set_thetagrids([0, 90, 180, 270], labels=["NORTH", "EAST", "SOUTH", "WEST"])
        yt = ring_ticks(ax)
        ax.set_yticks(yt)
        ax.set_yticklabels([f"{t}%" for t in yt])
        ax.grid(True, alpha=0.35, linestyle="--", linewidth=0.8)
    return fig, ax


# ---- Resultant wind vector (vector-averaged; meteorological "from" convention)
def resultant_from(spd: np.ndarray, dir_from_deg: np.ndarray) -> tuple[float, float]:
    """
    Returns (R_speed, R_dir_from_deg).
    u = -spd*sin(D), v = -spd*cos(D) for met 'from' directions D (deg clockwise from North).
    """
    rad = np.deg2rad(dir_from_deg)
    u = -spd * np.sin(rad)
    v = -spd * np.cos(rad)
    u_bar = np.nanmean(u)
    v_bar = np.nanmean(v)
    r_speed = float(np.hypot(u_bar, v_bar))
    # Convert back to 'from' direction
    dir_to_rad = math.atan2(v_bar, u_bar)  # angle (to)
    dir_from_rad = (dir_to_rad + math.pi) % (2 * math.pi)
    r_dir_from = (np.rad2deg(dir_from_rad) + 360.0) % 360.0
    return r_speed, r_dir_from


# --------------- Right-side PANEL (25% width) ----------------
def legend_list_html(bins: np.ndarray, palette, calm_thr: float, calm_pct: float) -> str:
    css_colors = [f"rgba({int(r*255)},{int(g*255)},{int(b*255)},{a})" for (r, g, b, a) in palette[:-1]]
    labels = [f"{bins[i]:g}–{bins[i + 1]:g}" for i in range(len(bins) - 1)]
    css_colors.append("#9CA3AF")
    labels.append(f"Calm ≤{calm_thr:g} m/s ({calm_pct:.1f}%)")
    rows = "".join(
        f'<div style="display:flex;align-items:center;margin:3px 0">'
        f'<span style="display:inline-block;width:14px;height:14px;background:{css_colors[i]};'
        f'border:1px solid #333;margin-right:6px"></span>'
        f'<span style="font-size:12px">{labels[i]}</span></div>'
        for i in range(len(css_colors))
    )
    return f'<div style="font-weight:700;margin-bottom:6px;font-size:12px">Wind speed (m/s)</div>{rows}'


def build_right_panel_html(
    *,
    title: str,
    info: str,
    show_title: bool,
    show_arrow: bool,
    show_legend: bool,
    legend_html: str,
    logo_bytes: bytes | None,
    show_logo: bool,
    date_val: dt.date | None,
    show_date: bool,
) -> branca.element.MacroElement:
    logo_tag = ""
    if show_logo and logo_bytes:
        data64 = base64.b64encode(logo_bytes).decode("utf-8")
        logo_tag = f"""
        <div class="panel-block">
          <img src="data:image/*;base64,{data64}" style="max-width:100%; height:auto; display:block;" />
        </div>"""

    title_tag = (
        f"""
    <div class="panel-block">
      <div style="font-weight:700; font-size:14px; margin-bottom:4px;">{(title or '').strip()}</div>
      <div style="font-size:12px;">{(info or '').strip()}</div>
    </div>"""
        if show_title and (title or info)
        else ""
    )

    arrow_tag = (
        """
    <div class="panel-block" style="text-align:center;">
      <svg width="32" height="64" viewBox="0 0 32 64" xmlns="http://www.w3.org/2000/svg" aria-label="North">
        <text x="16" y="12" font-size="12" text-anchor="middle" fill="#111" font-weight="700">N</text>
        <polygon points="16,18 8,32 24,32" fill="#111"/>
        <rect x="15" y="32" width="2" height="24" fill="#111" rx="1"/>
      </svg>
    </div>"""
        if show_arrow
        else ""
    )

    date_tag = (
        f"""
    <div class="panel-block">
      <div style="font-size:12px;">Date: {(date_val.strftime('%Y-%m-%d') if date_val else '')}</div>
    </div>"""
        if show_date
        else ""
    )

    legend_tag = f"""<div class="panel-block">{legend_html}</div>""" if show_legend else ""

    html = f"""
    <style>
      .right-panel {{
        position: fixed;
        top: 56px; right: 10px;
        width: min(25vw, 360px);
        max-height: calc(100vh - 72px);
        overflow-y: auto;
        background: rgba(255,255,255,0.96);
        border: 1px solid #666; border-radius: 8px;
        padding: 10px 12px; z-index: 9998;
        box-shadow: 0 3px 10px rgba(0,0,0,0.15);
      }}
      .panel-block {{ margin-bottom: 12px; }}
      .panel-block:last-child {{ margin-bottom: 0; }}
      .leaflet-control-scale {{ left: auto !important; right: 20px !important; bottom: 14px !important; }}
      .leaflet-control-layers {{ margin-top: 8px; margin-right: 8px; }}
    </style>
    <div class="right-panel">
      {title_tag}
      {arrow_tag}
      {legend_tag}
      {logo_tag}
      {date_tag}
    </div>
    """
    el = branca.element.MacroElement()
    el._template = branca.element.Template(f"{{% macro html(this, kwargs) %}}{html}{{% endmacro %}}")
    return el


# --------------- Sidebar nav ----------------
with st.sidebar:
    page = option_menu(
        "ClanertX",
        ["Wind Rose", "Visualization", "Air Quality", "Noise", "About"],
        icons=["compass", "map", "cloud", "activity", "info-circle"],
        default_index=0,
        orientation="vertical",
    )



# --------------- PAGES ----------------
# -------------------- WIND ROSE --------------------
if page == "Wind Rose":
    st.title("Wind Rose")

    # — Upload wind data (page-local) —
    up_wind = st.file_uploader(
        "Upload hourly wind data (CSV/TSV/TXT/XLS/XLSX) with YEAR, MO, DY, HR, WS10M, WD10M",
        type=["csv", "txt", "tsv", "xlsx", "xls"],
        key="wind_uploader_rose",
    )
    if up_wind:
        df_wind = read_hourly(up_wind)
        st.session_state["wind_df"] = df_wind  # persist for Visualization page
    else:
        df_wind = st.session_state.get("wind_df")
        if df_wind is None:
            st.info("Upload a wind file to continue.")
            st.stop()

    # — Shared filters (Wind) —
    f1, f2, f3, f4, f5 = st.columns(5)
    with f1:
        all_years = sorted(df_wind["YEAR"].dropna().unique().tolist())
        years = st.multiselect("Years", options=all_years, default=all_years)
    with f2:
        months_present = (
            sorted(df_wind[df_wind["YEAR"].isin(years)]["MO"].dropna().unique().tolist()) if years else list(range(1, 13))
        )
        month_opts = [f"{m:02d}" for m in range(1, 13)]
        month_def = [f"{m:02d}" for m in months_present] or month_opts
        months = st.multiselect("Months", options=month_opts, default=month_def)
        months_int = [int(m) for m in months]
    with f3:
        hour_opts = [f"{h:02d}" for h in range(24)]
        hours = st.multiselect("Hours (0–23)", options=hour_opts, default=hour_opts)
        hours_int = [int(h) for h in hours] if hours else list(range(24))
    with f4:
        nsector = st.selectbox("Wind directions", [8, 12, 16, 18, 24, 36], index=3)
    with f5:
        orient = st.selectbox("Direction meaning", ["Blowing from (met)", "Blowing to (flow)"], index=0)

    df_sel = df_wind[df_wind["YEAR"].isin(years)] if years else df_wind.copy()
    if months_int:
        df_sel = df_sel[df_sel["MO"].isin(months_int)]
    if hours_int:
        df_sel = df_sel[df_sel["HR"].isin(hours_int)]
    if df_sel.empty:
        st.warning("No wind data for the selected filters.")
        st.stop()

    # — Plot —
    show_res = st.checkbox("Show resultant vector", value=True)
    data = df_sel.copy()
    dirs_from = (data["WD10M"].to_numpy() % 360).astype(float)
    spd = data["WS10M"].to_numpy().astype(float)
    dirs_display = dirs_from.copy()
    if orient.startswith("Blowing to"):
        dirs_display = (dirs_from + 180.0) % 360.0

    calm = spd <= CALM_THR
    if (~calm).sum() == 0:
        st.warning("All observations are calm.")
        st.stop()
    bins = auto_bins(float(np.nanmax(spd[~calm])))
    labels = bin_labels(bins)
    palette = palette_for_bins(bins, cmap_name="turbo")

    left, right = st.columns(2, gap="large")

    with left:
        fig, ax = make_rose(dirs_display[~calm], spd[~calm], bins=bins, nsector=nsector, colors=palette, minimal=False)

        if show_res:
            r_speed, r_dir_from = resultant_from(spd[~calm], dirs_from[~calm])
            r_dir_display = (r_dir_from + 180.0) % 360.0 if orient.startswith("Blowing to") else r_dir_from
            try:
                rmax = ax.get_rmax()
            except Exception:
                rmax = ax.get_ylim()[1]
            max_spd = float(np.nanmax(spd[~calm])) if (~calm).any() else 1.0
            frac = min(1.0, r_speed / max_spd) if max_spd > 0 else 0.6
            r_len = 0.85 * rmax * (0.4 + 0.6 * frac)
            theta = np.deg2rad(r_dir_display)
            ax.plot([theta, theta], [0, r_len], color="crimson", lw=2.6)
            fig.subplots_adjust(bottom=0.1)
            fig.text(
                0.5, 0.03,
                f"Resultant R = {r_speed:.2f} m/s @ {r_dir_display:.0f}°",
                ha="center", va="bottom", color="crimson", fontsize=10
            )

        st.pyplot(fig, use_container_width=False)

    with right:
        st.subheader("Wind Class Distribution")
        total = len(spd)
        idx = np.digitize(spd[~calm], bins, right=False) - 1
        idx = np.clip(idx, 0, len(bins) - 2)
        counts = np.bincount(idx, minlength=len(bins) - 1).astype(float)
        perc = 100.0 * counts / total
        classes = labels + [f"Calm ≤{CALM_THR:g}"]
        values = list(perc) + [100.0 * calm.mean()]
        class_colors = palette[:-1] + [(0.7, 0.7, 0.7, 1.0)]

        fig2, ax2 = plt.subplots(figsize=FIGSIZE)
        x = np.arange(len(classes))
        bars = ax2.bar(x, values, color=class_colors, edgecolor="black", linewidth=0.8)
        ax2.set_ylabel("% of observations")
        ax2.set_xlabel("Wind speed class (m/s)")
        ax2.set_xticks(x)
        ax2.set_xticklabels(classes, rotation=25, ha="right")
        ax2.set_ylim(0, max(values) * 1.15 if total > 0 else 1)
        ax2.grid(True, axis="y", alpha=0.3, linestyle="--")
        for b in bars:
            h = b.get_height()
            if h > 0:
                ax2.annotate(f"{h:.1f}%", (b.get_x() + b.get_width() / 2, h),
                             textcoords="offset points", xytext=(0, 3),
                             ha="center", va="bottom", fontsize=9)
        st.pyplot(fig2, use_container_width=False)

    with st.expander("⬇️ Downloads", expanded=False):
        st.download_button(
            "Wind Rose (PNG)",
            data=fig_to_png(fig, dpi=220, transparent=False),
            file_name="wind_rose.png",
            mime="image/png",
            use_container_width=True,
        )
        st.download_button(
            "Wind Class Distribution (PNG)",
            data=fig_to_png(fig2, dpi=220, transparent=False),
            file_name="wind_classes.png",
            mime="image/png",
            use_container_width=True,
        )

# -------------------- VISUALIZATION --------------------
elif page == "Visualization":
    st.title("Visualization")

    # — Upload or reuse wind data (page-local) —
    up_wind_v = st.file_uploader(
        "Upload hourly wind data (CSV/TSV/TXT/XLS/XLSX) with YEAR, MO, DY, HR, WS10M, WD10M",
        type=["csv", "txt", "tsv", "xlsx", "xls"],
        key="wind_uploader_vis",
    )
    if up_wind_v:
        df_wind_v = read_hourly(up_wind_v)
        st.session_state["wind_df"] = df_wind_v
    else:
        df_wind_v = st.session_state.get("wind_df")
        if df_wind_v is None:
            st.info("Upload a wind file to use the Visualization page.")
            st.stop()

    # Aggregate selection & orientation
    df_frame = df_wind_v.copy()
    dirs_from = (df_frame["WD10M"].to_numpy() % 360).astype(float)
    spd = df_frame["WS10M"].to_numpy().astype(float)

    # Controls for sectors/orientation
    c1, c2 = st.columns(2)
    with c1:
        nsector = st.selectbox("Wind directions", [8, 12, 16, 18, 24, 36], index=3)
    with c2:
        orient = st.selectbox("Direction meaning", ["Blowing from (met)", "Blowing to (flow)"], index=0)

    dirs_display = dirs_from.copy()
    if orient.startswith("Blowing to"):
        dirs_display = (dirs_from + 180.0) % 360.0
    calm_mask = spd <= CALM_THR
    calm_pct = 100.0 * calm_mask.mean()
    if (~calm_mask).sum() == 0:
        st.warning("All observations are calm for this selection.")
        st.stop()

    bins = auto_bins(float(np.nanmax(spd[~calm_mask])))
    palette = palette_for_bins(bins, cmap_name="turbo")

    # Inputs: location + (export-only) customization
    with st.expander("Location & Export Customization", expanded=True):
        latlon = st.text_input("Lat, Lon", value="-6.369028, 34.888822")  # Tanzania default
        try:
            lat_str, lon_str = [s.strip() for s in latlon.split(",")]
            lat = float(lat_str); lon = float(lon_str)
        except Exception:
            st.error("Enter coordinates like: -6.369028, 34.888822")
            st.stop()

        colA, colB, colC = st.columns([2, 2, 1])
        with colA:
            proj_title = st.text_input("Project title (live & export)", "Wind Resource Assessment")
        with colB:
            proj_info  = st.text_input("Info / site name (live & export)", "Dar es Salaam Region")
        with colC:
            export_date  = st.date_input("Export Date", dt.date.today())

        st.markdown("**Export options (apply to downloaded HTML only):**")
        d1, d2, d3, d4, d5 = st.columns(5)
        with d1: exp_show_title  = st.checkbox("Title",  value=True)
        with d2: exp_show_arrow  = st.checkbox("Arrow",  value=True)
        with d3: exp_show_legend = st.checkbox("Legend", value=True)
        with d4:
            logo_file = st.file_uploader("Logo (PNG/JPG/SVG)", type=["png","jpg","jpeg","svg"])
        with d5: exp_show_date   = st.checkbox("Date",   value=False)

    # Minimal transparent rose PNG for the map (shared palette)
    fig_map, ax_map = make_rose(dirs_display[~calm_mask], spd[~calm_mask], bins=bins, nsector=nsector, colors=palette, minimal=True)
    png = fig_to_png(fig_map, dpi=MAP_DPI, transparent=True)
    plt.close(fig_map)
    icon_path = tmp_png(png, prefix="rose_map_", suffix=".png")

    # Build live map (no date in live panel)
    fmap_live = Map(
        location=[lat, lon],
        zoom_start=DEFAULT_ZOOM,
        min_zoom=MAP_MIN_ZOOM,
        max_zoom=MAP_MAX_ZOOM,
        control_scale=True,
        prefer_canvas=True,
        tiles=None
    )
    TileLayer("OpenStreetMap", name="OpenStreetMap", control=True).add_to(fmap_live)
    TileLayer(
        tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",
        attr="Esri — World Imagery", name="Esri Satellite", overlay=False, control=True
    ).add_to(fmap_live)
    Fullscreen(position="topleft").add_to(fmap_live)
    MiniMap(toggle_display=True, minimized=False, position="bottomleft").add_to(fmap_live)
    folium.LayerControl(position="topright", collapsed=True).add_to(fmap_live)

    icon = CustomIcon(icon_image=icon_path, icon_size=(MAP_ROSE_SIZE, MAP_ROSE_SIZE))
    Marker(location=[lat, lon], icon=icon, tooltip="Wind rose (selected data)").add_to(fmap_live)

    legend_html_live = legend_list_html(bins, palette, CALM_THR, calm_pct)
    logo_bytes_live = logo_file.read() if logo_file is not None else None
    panel_live = build_right_panel_html(
        title=proj_title, info=proj_info, show_title=True,
        show_arrow=True, show_legend=True, legend_html=legend_html_live,
        logo_bytes=logo_bytes_live, show_logo=(logo_bytes_live is not None),
        date_val=None, show_date=False,
    )
    fmap_live.get_root().add_child(panel_live)

    st_folium(fmap_live, height=560, use_container_width=True)

    # ---- Export map (applies export toggles)
    fmap_export = Map(
        location=[lat, lon],
        zoom_start=DEFAULT_ZOOM,
        min_zoom=MAP_MIN_ZOOM,
        max_zoom=MAP_MAX_ZOOM,
        control_scale=True,
        prefer_canvas=True,
        tiles=None
    )
    TileLayer("OpenStreetMap", name="OpenStreetMap", control=True).add_to(fmap_export)
    TileLayer(
        tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",
        attr="Esri — World Imagery", name="Esri Satellite", overlay=False, control=True
    ).add_to(fmap_export)
    Fullscreen(position="topleft").add_to(fmap_export)
    MiniMap(toggle_display=True, minimized=False, position="bottomleft").add_to(fmap_export)
    folium.LayerControl(position="topright", collapsed=True).add_to(fmap_export)

    icon2 = CustomIcon(icon_image=icon_path, icon_size=(MAP_ROSE_SIZE, MAP_ROSE_SIZE))
    Marker(location=[lat, lon], icon=icon2, tooltip="Wind rose (selected data)").add_to(fmap_export)

    legend_html_export = legend_list_html(bins, palette, CALM_THR, calm_pct) if exp_show_legend else ""
    logo_bytes_export = None
    if logo_file is not None and (exp_show_title or exp_show_arrow or exp_show_legend or exp_show_date):
        try:
            logo_file.seek(0)
            logo_bytes_export = logo_file.read()
        except Exception:
            logo_bytes_export = None

    panel_export = build_right_panel_html(
        title=proj_title, info=proj_info, show_title=exp_show_title,
        show_arrow=exp_show_arrow, show_legend=exp_show_legend, legend_html=legend_html_export,
        logo_bytes=logo_bytes_export, show_logo=(logo_bytes_export is not None),
        date_val=export_date if exp_show_date else None, show_date=exp_show_date,
    )
    fmap_export.get_root().add_child(panel_export)

    with st.expander("⬇️ Downloads", expanded=False):
        map_html = fmap_export.get_root().render().encode("utf-8")
        st.download_button(
            "Map (HTML) — applies export options",
            data=map_html,
            file_name="wind_rose_map.html",
            mime="text/html",
            use_container_width=True,
        )

# -------------------- AIR QUALITY (ENHANCED, flexible mapping + time range) --------------------
elif page == "Air Quality":
    st.title("Air Quality Analysis")

    import matplotlib.dates as mdates

    # ---------- SAFE IMPORTS (Plotly optional) ----------
    plotly_ok = True
    try:
        import plotly.express as px
        import plotly.graph_objects as go
    except Exception as e:
        plotly_ok = False
        st.warning(
            "Interactive charts (Plotly) are unavailable because `plotly` is not installed.\n"
            "Use *Tables* view for now, or install it:\n"
            "`pip install plotly`"
        )

    # ---------- READERS & ERROR-SAFE WRAPPERS ----------
    def safe_read_air_quality(upload):
        """
        Wraps your read_air_quality() with safe guards.
        Returns (df or None). Never throws; shows user-friendly messages.
        """
        if upload is None:
            st.info("Please upload a data file to continue.")
            return None
        try:
            df = read_air_quality(upload)  # your robust reader
        except UnicodeDecodeError:
            st.error(
                f"Could not decode **{getattr(upload, 'name', 'file')}**.\n"
                "Please re-save as UTF-8 (CSV/TSV) or Excel and try again."
            )
            return None
        except ValueError as ve:
            st.error(
                f"File **{getattr(upload, 'name', 'file')}** is not in a readable structure.\n"
                f"Details: {ve}\n\n"
                "Make sure your file has a clear **Date/Time** column and pollutant columns."
            )
            return None
        except Exception as e:
            st.error(
                f"Failed to read **{getattr(upload, 'name', 'file')}**.\n"
                f"Reason: {type(e).__name__}: {e}\n"
                "Accepted formats: CSV, TXT/TSV, XLS, XLSX."
            )
            return None

        if df is None or df.empty:
            st.warning(
                f"**{getattr(upload, 'name', 'file')}** contains no usable rows after parsing."
            )
            return None

        # Hard sanity check: must be able to map a Date/Time later
        if "DATE" not in [c.strip().upper() for c in df.columns]:
            # it's okay — mapping UI will let the user pick the Date/Time column
            pass

        return df

    # ---- Helpers ----
    def apply_datetime_filters(df: pd.DataFrame, date_range: tuple, t0: dt.time, t1: dt.time) -> pd.DataFrame:
        """Filter to date window + time-of-day window (supports overnight)."""
        if df is None or df.empty:
            return df
        if "DATE" not in df.columns:
            # Defensive: if DATE is missing, do nothing but warn
            st.warning("DATE column missing after mapping; time filters skipped.")
            return df
        dmask = (df["DATE"].dt.date >= date_range[0]) & (df["DATE"].dt.date <= date_range[1])
        times = df["DATE"].dt.time
        if t0 <= t1:
            tmask = (times >= t0) & (times <= t1)
        else:
            tmask = (times >= t0) | (times <= t1)  # overnight
        return df.loc[dmask & tmask].copy()

    # Common pollutant canonical names (we’ll map to these)
    CANON = ["PM25","PM10","NO2","SO2","CO","CO2","CH4","TEMP","HUMI"]

    # Build a mapping UI for a dataframe, return normalized dataframe + available columns
    def map_pollutant_columns_ui(df_raw: pd.DataFrame, label: str) -> tuple[pd.DataFrame | None, list[str], dict]:
        """
        Returns:
          df_norm (DATE, and any mapped canonical pollutant columns as float),
          available_cols (list of columns available after mapping),
          mapping (dict canon->chosen column name)

        Never raises; shows messages and returns (None, [], {}) on errors.
        """
        if df_raw is None or (hasattr(df_raw, "empty") and df_raw.empty):
            st.warning(f"{label}: file is empty or unreadable.")
            return None, [], {}

        st.markdown(f"### Column Mapping — {label}")
        try:
            cols = list(map(str, df_raw.columns.tolist()))
        except Exception:
            st.error(f"{label}: could not list columns from the uploaded file.")
            return None, [], {}

        if not cols:
            st.warning(f"{label}: no columns found in the uploaded file.")
            return None, [], {}

        # Best-effort guesses
        def guess(keys):
            for k in cols:
                low = k.lower().replace(" ", "").replace("_", "")
                for pat in keys:
                    if pat in low:
                        return k
            return None

        # Date/Time mapping (mandatory)
        g_date = guess(["date", "time", "datetime", "timestamp"])
        try:
            col_date = st.selectbox(
                f"{label}: Select *Date/Time* column",
                ["(select)"] + cols,
                index=(0 if not g_date else cols.index(g_date) + 1),
                key=f"aq_date_{label}"
            )
        except Exception:
            # Defensive against Streamlit widget key collisions or other UI errors
            col_date = "(select)"

        col_date = None if col_date == "(select)" else col_date

        if not col_date:
            st.info(f"{label}: please select a *Date/Time* column to proceed.")
            return None, [], {}

        d = df_raw.copy()
        try:
            d["DATE"] = pd.to_datetime(d[col_date], errors="coerce")
        except Exception:
            st.error(
                f"{label}: could not parse the selected *Date/Time* column **{col_date}**.\n"
                "Please ensure it contains valid timestamps."
            )
            return None, [], {}

        d = d.dropna(subset=["DATE"]).sort_values("DATE")
        if d.empty:
            st.info(f"{label}: no valid timestamps after parsing.")
            return None, [], {}

        # Canonical pollutant mappings
        guesses = {
            "PM25": guess(["pm25", "pm2.5", "pm_2.5"]),
            "PM10": guess(["pm10"]),
            "NO2":  guess(["no2"]),
            "SO2":  guess(["so2"]),
            "CO":   guess(["co"]),
            "CO2":  guess(["co2"]),
            "CH4":  guess(["ch4", "methane"]),
            "TEMP": guess(["temp", "temperature"]),
            "HUMI": guess(["humi", "rh", "humidity"]),
        }

        mapping = {}
        grid = st.columns(3)
        for i, canon in enumerate(CANON):
            with grid[i % 3]:
                cur = guesses.get(canon)
                try:
                    sel = st.selectbox(
                        f"{label}: {canon} column",
                        ["(skip)"] + cols,
                        index=(0 if not cur else cols.index(cur) + 1),
                        key=f"aq_{canon}_{label}"
                    )
                except Exception:
                    sel = "(skip)"
                if sel != "(skip)":
                    mapping[canon] = sel

        # Extra user-selected columns (unlisted pollutants)
        st.markdown(f"*Additional columns (optional)* — include any other pollutants/sensors to analyze/plot")
        try:
            extras = st.multiselect(
                f"{label}: Additional columns",
                [c for c in cols if c not in set(mapping.values()) and c != col_date],
                default=[]
            )
        except Exception:
            extras = []

        # Build normalized numeric columns
        out = d[["DATE"]].copy()
        for canon, src in mapping.items():
            # Numeric coercion — never raise
            try:
                out[canon] = pd.to_numeric(d[src], errors="coerce")
            except Exception:
                out[canon] = np.nan
                st.warning(f"{label}: could not convert **{src}** to numeric for {canon}; set to NaN.")

        for ex in extras:
            try:
                safe = str(ex).strip()
                new_name = safe if safe.upper() not in CANON else f"{safe}_EXTRA"
                out[new_name] = pd.to_numeric(d[ex], errors="coerce")
            except Exception:
                st.warning(f"{label}: failed to include extra column **{ex}**; skipped.")

        # Track available series for plotting
        avail = [c for c in out.columns if c != "DATE"]
        if not avail:
            st.warning(f"{label}: no numeric pollutant columns selected/mapped. You can proceed with *DATE* only.")
        return out, avail, mapping

    # ---- Metadata / Report Inputs ----
    with st.expander("Project & Report Metadata", expanded=True):
        c0, c1 = st.columns([2, 1])
        with c0:
            project_title = st.text_input("Project Title", "Ambient Air Quality Assessment")
            methodology = st.text_area("Methodology (brief)", "Describe monitoring methods, QA/QC, averaging periods, AQI method etc.")
            receptors_desc = st.text_area("Receptors (describe)", "List and describe sensitive receptors near the monitoring location(s).")
            report_date = st.date_input("Report Date", dt.date.today())
        with c1:
            company_logo = st.file_uploader("Company Logo (for report)", type=["png", "jpg", "jpeg"])
        analysis_mode = st.radio("Analysis Mode", ["Single point", "Multi point"], index=0, horizontal=True)

    # ---- Data upload(s) + column mapping ----
    if analysis_mode == "Single point":
        loc_name = st.text_input("Location Name", "Site A")
        up_aq = st.file_uploader(
            "Upload air quality data (CSV/XLS/TXT)",
            type=["csv", "xls", "xlsx", "txt"],
            key="aq_single"
        )
        if not up_aq:
            st.info("Upload data to continue.")
            st.stop()

        df_aq_raw = safe_read_air_quality(up_aq)  # <-- SAFE
        if df_aq_raw is None:
            st.stop()

        df_norm, avail_cols, mapping = map_pollutant_columns_ui(df_aq_raw, loc_name)
        if df_norm is None:
            st.stop()
        points: List[Dict] = [{"name": loc_name, "df": df_norm, "avail": avail_cols}]

    else:
        uploads = st.file_uploader(
            "Upload 2+ air quality files (CSV/XLS/TXT)",
            type=["csv", "xls", "xlsx", "txt"],
            accept_multiple_files=True,
            key="aq_multi"
        )
        if not uploads:
            st.info("Upload one or more files to continue.")
            st.stop()
        points = []
        for i, up in enumerate(uploads, start=1):
            with st.expander(f"Point {i} details — {getattr(up, 'name', f'File {i}')}", expanded=True):
                nm = st.text_input(f"Location Name #{i}", f"Site {i}")
                dfp_raw = safe_read_air_quality(up)  # <-- SAFE
                if dfp_raw is None:
                    st.warning(f"Skipping **{getattr(up, 'name', 'file')}** due to read/format issues.")
                    continue
                dfp_norm, avail_cols, mapping = map_pollutant_columns_ui(dfp_raw, nm)
                if dfp_norm is not None:
                    points.append({"name": nm, "df": dfp_norm, "avail": avail_cols})

        if not points:
            st.info("No valid points after column mapping.")
            st.stop()

    # ---- Global time filters (date + time-of-day) ----
    try:
        min_date_global = min(p["df"]["DATE"].min() for p in points).date()
        max_date_global = max(p["df"]["DATE"].max() for p in points).date()
    except Exception:
        st.error("Time bounds could not be determined — ensure at least one dataset mapped a valid Date/Time column.")
        st.stop()

    with st.expander("Global Time Filters", expanded=True):
        ctf1, ctf2 = st.columns([2, 2])
        with ctf1:
            try:
                date_range = st.date_input("Date range", [min_date_global, max_date_global], key="aq_date_range")
                if isinstance(date_range, (list, tuple)) and len(date_range) == 2:
                    pass
                else:
                    raise ValueError
            except Exception:
                st.warning("Invalid date range selected; using full available range.")
                date_range = (min_date_global, max_date_global)
        with ctf2:
            tt1, tt2 = st.columns(2)
            with tt1:
                try:
                    t_start = st.time_input("Start time", value=dt.time(0, 0), key="aq_t0")
                except Exception:
                    t_start = dt.time(0, 0)
            with tt2:
                try:
                    t_end   = st.time_input("End time",   value=dt.time(23, 59), key="aq_t1")
                except Exception:
                    t_end = dt.time(23, 59)

    # If Plotly isn't available, default to Tables mode
    view_mode_default = "Interactive (Plotly)" if plotly_ok else "Tables"
    view_mode = st.radio("View Mode", ["Interactive (Plotly)", "Tables"], index=(0 if plotly_ok else 1), horizontal=True)

    # Helper: filter DF by global controls + compute AQI columns
    def prepare_point_df(df: pd.DataFrame) -> pd.DataFrame:
        if df is None or df.empty:
            return df
        try:
            d = apply_datetime_filters(df, (date_range[0], date_range[1]), t_start, t_end)
        except Exception:
            st.warning("Could not apply time filters due to invalid inputs; showing unfiltered data.")
            d = df.copy()

        if d is None or d.empty:
            return d

        # AQI columns (only if mapped/available)
        try:
            if "PM25" in d.columns:
                d["AQI_PM25"] = d["PM25"].apply(compute_aqi_pm25)
            else:
                d["AQI_PM25"] = np.nan
            if "PM10" in d.columns:
                d["AQI_PM10"] = d["PM10"].apply(compute_aqi_pm10)
            else:
                d["AQI_PM10"] = np.nan
            d["AQI_OVERALL"] = d[["AQI_PM25", "AQI_PM10"]].max(axis=1)
            d["AQI_LEVEL"] = d["AQI_OVERALL"].apply(classify_aqi)
        except Exception:
            st.warning("AQI computation failed for this dataset; continuing without AQI.")
            d["AQI_PM25"] = np.nan
            d["AQI_PM10"] = np.nan
            d["AQI_OVERALL"] = np.nan
            d["AQI_LEVEL"] = np.nan
        return d

    # Keep copies for report (also create matplotlib figures for export)
    report_sections: List[Tuple[str, pd.DataFrame, Dict[str, str]]] = []  # (name, df_sel, {"time": img, "daily": img, "dist": img, "corr": img})
    aggregated_rows = []

    for idx, pt in enumerate(points, start=1):
        name = pt["name"]
        d = prepare_point_df(pt["df"])
        st.markdown(f"## 📍 {name}")
        if d is None or d.empty:
            st.warning("No data for selected period.")
            continue

        # Let user choose pollutants to plot from available columns
        try:
            numeric_cols = [c for c in d.columns if c != "DATE" and pd.api.types.is_numeric_dtype(d[c])]
        except Exception:
            numeric_cols = []
        default_plots = [c for c in ["PM25", "PM10", "AQI_OVERALL"] if c in numeric_cols]
        st.markdown("*Select pollutants/metrics to plot*")
        to_plot = st.multiselect(f"{name}: series to plot", numeric_cols, default=default_plots, key=f"plot_{name}")

        # --- Summary stats ---
        env_cols = [c for c in ["TEMP","HUMI"] if c in d.columns]
        cols_present = [c for c in ["PM25","PM10"] + env_cols + ["AQI_OVERALL"] if c in d.columns]
        stats_df = d[cols_present].describe().T if cols_present else pd.DataFrame()
        try:
            avg_aqi = float(d["AQI_OVERALL"].mean()) if "AQI_OVERALL" in d.columns and not d["AQI_OVERALL"].empty else float("nan")
            level = classify_aqi(avg_aqi) if np.isfinite(avg_aqi) else "N/A"
        except Exception:
            avg_aqi, level = float("nan"), "N/A"
        aggregated_rows.append({"Location": name, "Avg AQI": avg_aqi, "Category": level})

        # --- AQI Distribution ---
        try:
            order = ["Good","Moderate","Unhealthy for Sensitive","Unhealthy","Very Unhealthy","Hazardous"]
            dist = d["AQI_LEVEL"].value_counts().reindex(order).fillna(0) if "AQI_LEVEL" in d.columns else pd.Series(dtype=float)
        except Exception:
            dist = pd.Series(dtype=float)

        # --- Daily averages ---
        try:
            daily = d.resample("D", on="DATE").mean(numeric_only=True) if not d.empty else pd.DataFrame()
        except Exception:
            daily = pd.DataFrame()

        # --- Correlation ---
        try:
            corr_cols = [c for c in ["PM25","PM10"] + env_cols if c in d.columns]
            corr = d[corr_cols].corr() if len(corr_cols) >= 2 else None
        except Exception:
            corr = None

        # ====== DISPLAY ======
        if view_mode.startswith("Interactive") and plotly_ok:
            tabs = st.tabs(["Time Series", "AQI Distribution", "Daily Averages", "Correlation", "Summary Table"])

            # Time series (Plotly) - user-selected list
            with tabs[0]:
                if to_plot:
                    try:
                        fig_ts = px.line(d, x="DATE", y=to_plot, title=f"Time Series — {name}")
                        fig_ts.update_layout(
                            template="plotly_white", hovermode="x unified",
                            xaxis_title="Time", yaxis_title="Value",
                            legend=dict(orientation="v", x=1.02, xanchor="left", y=1.0, yanchor="top",
                                        bgcolor="rgba(255,255,255,0.85)")
                        )
                        st.plotly_chart(fig_ts, use_container_width=True)
                    except Exception:
                        st.warning("Could not render interactive time series for this dataset.")
                else:
                    st.info("Select at least one series to plot.")

            # Distribution
            with tabs[1]:
                if not dist.empty:
                    try:
                        fig_dist = px.bar(dist, title=f"AQI Level Distribution — {name}", labels={"value":"Count","index":"AQI Category"})
                        fig_dist.update_layout(template="plotly_white")
                        st.plotly_chart(fig_dist, use_container_width=True)
                    except Exception:
                        st.warning("Could not render AQI distribution chart.")
                else:
                    st.info("AQI not available (needs PM2.5 or PM10).")

            # Daily averages
            with tabs[2]:
                try:
                    day_cols = [c for c in (["PM25","PM10","AQI_OVERALL"] + env_cols) if c in daily.columns]
                    if len(day_cols):
                        fig_daily = px.line(daily.reset_index(), x="DATE", y=day_cols, markers=True, title=f"Daily Averages — {name}")
                        fig_daily.update_layout(template="plotly_white", hovermode="x unified")
                        st.plotly_chart(fig_daily, use_container_width=True)
                    else:
                        st.info("No daily averages to plot.")
                except Exception:
                    st.warning("Could not render daily averages chart.")

            # Correlation
            with tabs[3]:
                if corr is not None:
                    try:
                        fig_corr = go.Figure(data=go.Heatmap(
                            z=corr.values, x=corr.columns, y=corr.columns, zmin=-1, zmax=1, colorscale="RdBu"))
                        fig_corr.update_layout(template="plotly_white", title=f"Correlation Matrix — {name}")
                        st.plotly_chart(fig_corr, use_container_width=True)
                    except Exception:
                        st.warning("Could not render correlation heatmap.")
                else:
                    st.info("Not enough numeric columns for correlation matrix.")

            # Summary table
            with tabs[4]:
                if not stats_df.empty:
                    st.dataframe(stats_df, use_container_width=True)
                if np.isfinite(avg_aqi):
                    st.markdown(f"*Average AQI:* {avg_aqi:.1f} — *{level}*")

        else:
            st.subheader("Summary Statistics")
            if not stats_df.empty:
                st.dataframe(stats_df, use_container_width=True)
            if np.isfinite(avg_aqi):
                st.markdown(f"*Average AQI:* {avg_aqi:.1f} — *{level}*")

            st.subheader("AQI Distribution")
            if not dist.empty:
                st.dataframe(dist.to_frame("Count"), use_container_width=True)
            else:
                st.info("AQI not available (needs PM2.5 or PM10).")

            st.subheader("Daily Averages")
            day_cols = [c for c in (["PM25","PM10","AQI_OVERALL"] + env_cols) if c in daily.columns]
            if len(day_cols) and not daily.empty:
                st.dataframe(daily[day_cols], use_container_width=True)

            st.subheader("Correlation Matrix")
            if corr is not None:
                st.dataframe(corr, use_container_width=True)

        # ====== EXPORT FIGURES (matplotlib for DOCX) ======
        export_imgs = {}

        # Time series (matplotlib) — HH:MM x-axis for report; plot selected series (cap at 6 for readability)
        try:
            ts_cols = to_plot[:6] if to_plot else []
            if ts_cols:
                fig_ts_m, ax_ts = plt.subplots(figsize=(8, 3))
                for cseries in ts_cols:
                    try:
                        ax_ts.plot(d["DATE"], d[cseries], label=cseries)
                    except Exception:
                        pass
                ax_ts.xaxis.set_major_formatter(mdates.DateFormatter('%H:%M'))
                ax_ts.xaxis.set_major_locator(mdates.AutoDateLocator())
                ax_ts.set_xlabel("Time (HH:MM)")
                ax_ts.set_title(f"Time Series — {name}")
                ax_ts.legend(ncol=3, fontsize=8)
                ax_ts.grid(True, alpha=0.3)
                fig_ts_m.autofmt_xdate(rotation=45)
                ts_png = tmp_png(fig_to_png(fig_ts_m, dpi=200))
                export_imgs["time"] = ts_png
                plt.close(fig_ts_m)
        except Exception:
            pass

        # Distribution (matplotlib)
        try:
            if not dist.empty:
                fig_d_m, ax_d = plt.subplots(figsize=(5, 3))
                ax_d.bar(dist.index, dist.values, edgecolor="black")
                ax_d.set_title(f"AQI Level Distribution — {name}")
                ax_d.set_ylabel("Count")
                ax_d.set_xticklabels(dist.index, rotation=25, ha="right")
                ax_d.grid(True, axis="y", alpha=0.3)
                dist_png = tmp_png(fig_to_png(fig_d_m, dpi=200))
                export_imgs["dist"] = dist_png
                plt.close(fig_d_m)
        except Exception:
            pass

        # Daily averages (matplotlib)
        try:
            day_cols = [c for c in (["PM25","PM10","AQI_OVERALL"] + env_cols) if c in daily.columns]
            if day_cols:
                fig_day_m, ax_day = plt.subplots(figsize=(8, 3))
                for cseries in day_cols[:6]:
                    try:
                        ax_day.plot(daily.index, daily[cseries], marker="o", label=cseries)
                    except Exception:
                        pass
                ax_day.set_title(f"Daily Averages — {name}")
                ax_day.set_xlabel("Date")
                ax_day.legend(ncol=3, fontsize=8)
                ax_day.grid(True, alpha=0.3)
                day_png = tmp_png(fig_to_png(fig_day_m, dpi=200))
                export_imgs["daily"] = day_png
                plt.close(fig_day_m)
        except Exception:
            pass

        # Correlation (matplotlib)
        try:
            if corr is not None:
                fig_c_m, ax_c = plt.subplots(figsize=(4, 3))
                im = ax_c.imshow(corr.values, vmin=-1, vmax=1, cmap="RdBu")
                ax_c.set_xticks(range(len(corr.columns))); ax_c.set_xticklabels(corr.columns, rotation=45, ha="right")
                ax_c.set_yticks(range(len(corr.columns))); ax_c.set_yticklabels(corr.columns)
                ax_c.set_title(f"Correlation — {name}")
                fig_c_m.colorbar(im, ax=ax_c, fraction=0.046, pad=0.04)
                corr_png = tmp_png(fig_to_png(fig_c_m, dpi=200))
                export_imgs["corr"] = corr_png
                plt.close(fig_c_m)
        except Exception:
            pass

        report_sections.append((name, d, export_imgs))

    # ---- Aggregated table across points ----
    if len(aggregated_rows):
        st.markdown("## 🔢 Overall Summary")
        try:
            overall_df = pd.DataFrame(aggregated_rows).sort_values("Avg AQI")
            st.dataframe(overall_df, use_container_width=True)
        except Exception:
            st.dataframe(pd.DataFrame(aggregated_rows), use_container_width=True)

    # ---- DOCX Report Generation ----
    def build_docx_report(sections: List[Tuple[str, pd.DataFrame, Dict[str,str]]],
                          project_title: str, receptors_desc: str, methodology: str,
                          report_date: dt.date, company_logo, analysis_mode: str) -> bytes:
        from docx import Document
        from docx.shared import Inches
        from docx.enum.text import WD_ALIGN_PARAGRAPH

        doc = Document()

        # Header: Logo (if provided)
        if company_logo is not None:
            try:
                tmp_logo = tempfile.NamedTemporaryFile(delete=False, suffix=os.path.splitext(company_logo.name)[-1])
                tmp_logo.write(company_logo.read()); tmp_logo.flush(); tmp_logo.close()
                doc.add_picture(tmp_logo.name, width=Inches(1.6))
                last_par = doc.paragraphs[-1]; last_par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                os.unlink(tmp_logo.name)
            except Exception:
                # Non-fatal; continue without logo
                pass

        # Title
        try:
            title = doc.add_heading(project_title, level=1)
            title.alignment = WD_ALIGN_PARAGRAPH.LEFT
        except Exception:
            doc.add_heading("Air Quality Report", level=1)
        doc.add_paragraph(f"Report Date: {report_date.isoformat()}")

        # Meta sections
        doc.add_heading("Receptors", level=2)
        doc.add_paragraph(receptors_desc or "")
        doc.add_heading("Methodology", level=2)
        doc.add_paragraph(methodology or "")
        doc.add_paragraph(f"Analysis Mode: {analysis_mode}")

        # Each point section
        for (nm, dsel, imgs) in sections:
            doc.add_page_break()
            doc.add_heading(f"Location: {nm}", level=2)

            # Stats table (compact)
            try:
                cols_present = [c for c in ["PM25","PM10","TEMP","HUMI","AQI_OVERALL"] if c in dsel.columns]
                if len(cols_present):
                    stats = dsel[cols_present].describe().T.reset_index().rename(columns={"index": "Metric"})
                    doc.add_paragraph("Summary Statistics")
                    table = doc.add_table(rows=1, cols=len(stats.columns), style="Light Shading")
                    hdr_cells = table.rows[0].cells
                    for j, col in enumerate(stats.columns):
                        hdr_cells[j].text = str(col)
                    for _, row in stats.iterrows():
                        cells = table.add_row().cells
                        for j, col in enumerate(stats.columns):
                            val = row[col]
                            cells[j].text = f"{val}" if not isinstance(val, float) else f"{val:.3g}"
            except Exception:
                pass

            # Images
            for k in ("time","dist","daily","corr"):
                try:
                    if k in imgs:
                        doc.add_paragraph("")  # spacing
                        doc.add_picture(imgs[k], width=Inches(6.5))
                except Exception:
                    # continue even if a figure is missing
                    continue

            # Small AQI table snapshot
            try:
                if "AQI_LEVEL" in dsel.columns:
                    aqi_order = ["Good","Moderate","Unhealthy for Sensitive","Unhealthy","Very Unhealthy","Hazardous"]
                    aqi_counts = dsel["AQI_LEVEL"].value_counts().reindex(aqi_order).fillna(0)
                    doc.add_paragraph("AQI Level Distribution")
                    tbl = doc.add_table(rows=1, cols=2, style="Light Shading")
                    hdr = tbl.rows[0].cells
                    hdr[0].text = "AQI Category"
                    hdr[1].text = "Count"
                    for cat, val in aqi_counts.items():
                        r = tbl.add_row().cells
                        r[0].text = str(cat)
                        r[1].text = str(int(val))
            except Exception:
                pass

        # Save to bytes
        buf = io.BytesIO()
        try:
            doc.save(buf)
        except Exception:
            # In rare cases docx save might fail; still return whatever is in buffer
            pass
        buf.seek(0)
        return buf.getvalue()

    with st.expander("⬇ Report Export", expanded=True):
        try:
            docx_bytes = build_docx_report(
                report_sections, project_title, receptors_desc, methodology, report_date, company_logo, analysis_mode
            )
            st.download_button(
                "Download Word Report (.docx)",
                data=docx_bytes,
                file_name=f"{project_title.replace(' ','_')}_AQ_Report.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )
        except Exception as e:
            st.error(
                "Could not generate the Word report. "
                f"Reason: {type(e).__name__}: {e}"
            )


        # ---------- POLLUTANT ROSE (pollutant adapts to wind rose) ----------
    with st.expander("Pollutant Rose (adapts to wind time window)", expanded=False):
        st.markdown(
            "Create a pollution rose by aligning this site's pollutant series to **wind** direction/speed. "
            "The pollutant data will automatically **adapt** to the wind time filters you set here."
        )

        import matplotlib.dates as mdates
        from matplotlib import cm

        # --- Helpers ---
        def wind_with_datetime(dfw: pd.DataFrame) -> pd.DataFrame:
            """Ensure a DATE column from YEAR, MO, DY, HR (top-of-hour)."""
            dt_idx = pd.to_datetime(
                dict(year=dfw["YEAR"].astype(int),
                    month=dfw["MO"].astype(int),
                    day=dfw["DY"].astype(int),
                    hour=dfw["HR"].astype(int)),
                errors="coerce"
            )
            out = dfw.copy()
            out["DATE"] = dt_idx
            out = out.dropna(subset=["DATE"]).sort_values("DATE")
            return out

        def filter_by_date_time(df: pd.DataFrame, start_date: dt.date, end_date: dt.date,
                                t0: dt.time, t1: dt.time) -> pd.DataFrame:
            """Filter dataframe by date + time-of-day (supports overnight)."""
            if df.empty:
                return df
            dmask = (df["DATE"].dt.date >= start_date) & (df["DATE"].dt.date <= end_date)
            times = df["DATE"].dt.time
            if t0 <= t1:
                tmask = (times >= t0) & (times <= t1)
            else:
                tmask = (times >= t0) | (times <= t1)  # overnight
            return df.loc[dmask & tmask].copy()

        def join_aq_wind(df_poll: pd.DataFrame, df_wind: pd.DataFrame, tol_minutes: int = 30) -> pd.DataFrame:
            """Nearest-time asof join (pollutant -> wind), tolerance in minutes."""
            a = df_poll.dropna(subset=["DATE"]).sort_values("DATE")
            w = df_wind.dropna(subset=["DATE"]).sort_values("DATE")
            if a.empty or w.empty:
                return pd.DataFrame()
            joined = pd.merge_asof(
                a, w[["DATE", "WS10M", "WD10M"]].rename(columns={"DATE": "DATE_W"}),
                left_on="DATE", right_on="DATE_W", direction="nearest",
                tolerance=pd.Timedelta(minutes=tol_minutes)
            ).drop(columns=["DATE_W"])
            return joined

        def sector_edges(nsector: int) -> np.ndarray:
            return np.linspace(0, 360, nsector + 1)

        def sector_centers(edges: np.ndarray) -> np.ndarray:
            return (edges[:-1] + edges[1:]) / 2.0

        def plot_direction_mean(ax, wd_deg, pollutant_vals, nsector: int, title: str):
            edges = sector_edges(nsector)
            centers = np.deg2rad(sector_centers(edges))
            inds = np.digitize(wd_deg % 360.0, edges, right=False) - 1
            inds = np.where(inds == nsector, 0, inds)  # wrap 360→0
            mean_by_bin = []
            for i in range(nsector):
                v = pollutant_vals[inds == i]
                mean_by_bin.append(np.nanmean(v) if v.size else np.nan)
            mean_by_bin = np.nan_to_num(np.array(mean_by_bin), nan=0.0)

            # color by magnitude (avoid division by zero)
            denom = mean_by_bin.max() if mean_by_bin.max() > 0 else 1.0
            colors = cm.viridis(mean_by_bin / denom)

            width = np.deg2rad(360.0 / nsector) * 0.95
            ax.bar(centers, mean_by_bin, width=width, bottom=0, align="center",
                color=colors, edgecolor="white", linewidth=0.7)
            ax.set_theta_zero_location("N"); ax.set_theta_direction(-1)
            ax.set_title(title)
            ax.grid(True, alpha=0.35, linestyle="--")

        def plot_exceedance_freq(ax, wd_deg, pollutant_vals, nsector: int, threshold: float, title: str):
            edges = sector_edges(nsector)
            centers = np.deg2rad(sector_centers(edges))
            inds = np.digitize(wd_deg % 360.0, edges, right=False) - 1
            inds = np.where(inds == nsector, 0, inds)
            perc_by_bin = []
            for i in range(nsector):
                v = pollutant_vals[inds == i]
                if v.size == 0:
                    perc_by_bin.append(0.0)
                else:
                    perc_by_bin.append(100.0 * np.sum(v > threshold) / v.size)
            perc_by_bin = np.array(perc_by_bin)
            colors = cm.inferno(perc_by_bin / 100.0)

            width = np.deg2rad(360.0 / nsector) * 0.95
            ax.bar(centers, perc_by_bin, width=width, bottom=0, align="center",
                color=colors, edgecolor="white", linewidth=0.7)
            ax.set_theta_zero_location("N"); ax.set_theta_direction(-1)
            ax.set_title(title)
            ax.grid(True, alpha=0.35, linestyle="--")

        def plot_bivariate_dir_speed(ax, wd_deg, ws, pollutant_vals, nsector: int,
                                    speed_bins: np.ndarray, cmap_name="turbo", title="Dir × Speed — Mean Conc"):
            dir_edges = sector_edges(nsector)
            dir_inds = np.digitize(wd_deg % 360.0, dir_edges, right=False) - 1
            dir_inds = np.where(dir_inds == nsector, 0, dir_inds)
            spd_inds = np.digitize(ws, speed_bins, right=False) - 1
            spd_inds = np.clip(spd_inds, 0, len(speed_bins) - 2)

            M = np.full((nsector, len(speed_bins)-1), np.nan)
            for i in range(nsector):
                mask_dir = dir_inds == i
                if not np.any(mask_dir):
                    continue
                for j in range(len(speed_bins)-1):
                    mask = mask_dir & (spd_inds == j)
                    if np.any(mask):
                        M[i, j] = np.nanmean(pollutant_vals[mask])

            theta_edges = np.deg2rad(dir_edges)
            r_edges = speed_bins
            Z = M.T  # (r_bins, theta_bins)

            cmap = cm.get_cmap(cmap_name)
            pc = ax.pcolormesh(theta_edges, r_edges, Z, cmap=cmap)
            ax.set_theta_zero_location("N"); ax.set_theta_direction(-1)
            ax.set_title(title)
            ax.set_rlabel_position(225)
            ax.grid(True, alpha=0.35, linestyle="--")
            cbar = plt.colorbar(pc, ax=ax, pad=0.12, shrink=0.9)
            cbar.set_label("Mean concentration")

        # --- Upload wind (uses your robust hourly reader) ---
        wind_file = st.file_uploader(
            "Upload wind data (CSV/TSV/TXT/XLS/XLSX) — YEAR, MO, DY, HR, WS10M, WD10M",
            type=["csv","txt","tsv","xlsx","xls"],
            key=f"pollrose_wind_{name}"
        )

        if wind_file is None:
            st.info("Upload wind data to enable the pollutant rose.")
        else:
            try:
                df_wind_hr = read_hourly(wind_file)  # your existing robust reader
                df_wind = wind_with_datetime(df_wind_hr)
            except Exception as e:
                st.error(f"Could not read wind file: {e}")
                df_wind = pd.DataFrame()

            if df_wind.empty:
                st.warning("Wind dataset is empty after parsing.")
            else:
                # --- Independent wind time range (this controls the pollutant adaptation) ---
                w_min, w_max = df_wind["DATE"].min().date(), df_wind["DATE"].max().date()
                with st.expander("Wind Time Window", expanded=True):
                    wind_date_range = st.date_input("Wind Date Range", (w_min, w_max), key=f"wind_dr_{name}")
                    wc1, wc2 = st.columns(2)
                    with wc1:
                        wind_t0 = st.time_input("Start time", value=dt.time(0,0), key=f"wind_t0_{name}")
                    with wc2:
                        wind_t1 = st.time_input("End time", value=dt.time(23,59), key=f"wind_t1_{name}")

                # Filter wind by its own controls
                df_wind_f = filter_by_date_time(df_wind, wind_date_range[0], wind_date_range[1], wind_t0, wind_t1)
                if df_wind_f.empty:
                    st.warning("No wind data in the selected wind time window.")
                else:
                    # --- Choose pollutant series from current site dataframe `d`
                    poll_choices = [c for c in d.columns if c != "DATE" and pd.api.types.is_numeric_dtype(d[c])]
                    if not poll_choices:
                        st.warning("No numeric pollutant/metric columns found in this dataset.")
                    else:
                        pollutant = st.selectbox("Select pollutant/metric", poll_choices, key=f"pollrose_poll_{name}")

                        # 🔧 ADAPT pollutant to the wind time window BEFORE joining
                        # Trim pollutant to wind's date window (keeps user AQ filters AND adapts to wind time)
                        d_adapt = d[(d["DATE"] >= df_wind_f["DATE"].min()) & (d["DATE"] <= df_wind_f["DATE"].max())].copy()
                        if d_adapt.empty:
                            st.warning("No pollutant data overlaps the selected wind time window.")
                        else:
                            # Nearest-time join (±30 min by default)
                            tol_min = st.number_input("Join tolerance (minutes)", value=30, min_value=1, step=1)
                            joined = join_aq_wind(d_adapt[["DATE", pollutant]].dropna(), df_wind_f, tol_minutes=int(tol_min))
                            joined = joined.dropna(subset=["WS10M", "WD10M", pollutant])

                            if joined.empty:
                                st.warning("No overlapping timestamps within tolerance. Try increasing the tolerance or adjusting time windows.")
                            else:
                                # Options
                                cA, cB, cC = st.columns(3)
                                with cA:
                                    rose_type = st.radio("Rose Type", ["Direction Mean", "Exceedance Frequency", "Bivariate (Dir × Speed)"],
                                                        horizontal=False, key=f"pollrose_type_{name}")
                                with cB:
                                    nsector = st.selectbox("Direction sectors", [8, 12, 16, 18, 24, 36], index=3, key=f"pollrose_sectors_{name}")
                                with cC:
                                    if rose_type == "Exceedance Frequency":
                                        default_thr = float(np.nanpercentile(joined[pollutant], 75.0))
                                        thr = st.number_input(f"Threshold for {pollutant}", value=default_thr, step=1.0)
                                    elif rose_type == "Bivariate (Dir × Speed)":
                                        max_ws = float(np.nanmax(df_wind_f["WS10M"])) if df_wind_f["WS10M"].notna().any() else 1.0
                                        auto = auto_bins(max_ws)
                                        sb_text = st.text_input(
                                            "Speed bin edges (m/s, comma-separated)",
                                            ",".join(str(int(x)) if float(x).is_integer() else f"{x:.1f}" for x in auto),
                                            key=f"pollrose_bins_{name}"
                                        )
                                        try:
                                            speed_bins = np.array(
                                                [float(x) for x in sb_text.replace(" ", "").split(",") if x != ""], float
                                            )
                                            if np.any(np.diff(speed_bins) <= 0) or len(speed_bins) < 2:
                                                raise ValueError
                                        except Exception:
                                            st.error("Invalid speed bins; using automatic.")
                                            speed_bins = auto
                                        cmap_name = st.selectbox("Colormap", ["turbo","viridis","magma","plasma","inferno","cividis"], index=0, key=f"pollrose_cmap_{name}")

                                # Draw
                                wd = joined["WD10M"].to_numpy()
                                ws = joined["WS10M"].to_numpy()
                                pv = joined[pollutant].to_numpy()

                                if rose_type == "Direction Mean":
                                    fig, ax = plt.subplots(subplot_kw=dict(polar=True), figsize=(6.5, 6.5))
                                    plot_direction_mean(ax, wd, pv, nsector, title=f"{pollutant} — Direction Mean")
                                elif rose_type == "Exceedance Frequency":
                                    fig, ax = plt.subplots(subplot_kw=dict(polar=True), figsize=(6.5, 6.5))
                                    plot_exceedance_freq(ax, wd, pv, nsector, threshold=float(thr), title=f"{pollutant} — Exceedance Frequency (%)")
                                else:
                                    fig, ax = plt.subplots(subplot_kw=dict(polar=True), figsize=(7.0, 6.8))
                                    plot_bivariate_dir_speed(ax, wd, ws, pv, nsector, speed_bins=speed_bins, cmap_name=cmap_name,
                                                            title=f"{pollutant} — Dir × Speed (Mean)")

                                st.pyplot(fig, use_container_width=False)
                                st.download_button(
                                    "Download Pollutant Rose (PNG)",
                                    data=fig_to_png(fig, dpi=220, transparent=False),
                                    file_name=f"pollutant_rose_{name}_{pollutant}.png",
                                    mime="image/png",
                                    use_container_width=True,
                                )
                                plt.close(fig)




# ---------- GAUSSIAN DISPERSION (Folium overlay, live + rich source specs) ----------
    with st.expander("Gaussian Dispersion (2-D) ", expanded=False):
        st.markdown(
            "Overlay a *steady-state Gaussian plume* on the map. Updates *live* as you change inputs. "
            "Supports *single/multi-source; **Stack / Vehicle / Aerial* sources with dimensions/specs; "
            "*Pasquill–Gifford A–F* stability; independent *wind time window* (YEAR, MO, DY, HR, WS10M, WD10M)."
        )

        import math
        import numpy as np
        import pandas as pd
        import matplotlib.pyplot as plt
        import folium
        from folium.raster_layers import ImageOverlay
        from folium.plugins import Fullscreen, MiniMap
        import branca

        # ---------------- Coordinate helpers ----------------
        def deg2m_factors(lat0_deg: float) -> tuple[float, float]:
            m_per_deg_lat = 111_320.0
            m_per_deg_lon = 111_320.0 * math.cos(math.radians(lat0_deg))
            return m_per_deg_lat, m_per_deg_lon

        def ll_to_local_xy(lats, lons, lat0, lon0):
            m_per_deg_lat, m_per_deg_lon = deg2m_factors(lat0)
            x = (np.asarray(lons) - lon0) * m_per_deg_lon
            y = (np.asarray(lats) - lat0) * m_per_deg_lat
            return x, y

        def local_xy_to_ll(x, y, lat0, lon0):
            m_per_deg_lat, m_per_deg_lon = deg2m_factors(lat0)
            lats = y / m_per_deg_lat + lat0
            lons = x / m_per_deg_lon + lon0
            return lats, lons

        def wind_rotate_to_frame(x, y, dir_from_deg):
            """Rotate map-frame (east=x, north=y) to wind frame where +x is downwind."""
            theta = math.radians(dir_from_deg)        # FROM (met)
            phi = theta + math.pi                     # TO direction
            cosp, sinp = math.cos(phi), math.sin(phi)
            xw = cosp * x + sinp * y
            yw = -sinp * x + cosp * y
            return xw, yw

        # ---------------- Pasquill–Gifford sigmas ----------------
        def pg_sigma_y(x_m: np.ndarray, stab: str) -> np.ndarray:
            x = np.clip(np.asarray(x_m), 1.0, None)
            s = stab.upper()[0]
            if s == "A":  return 0.22 * x * (1 + 0.0001 * x) ** (-0.5)
            if s == "B":  return 0.16 * x * (1 + 0.0001 * x) ** (-0.5)
            if s == "C":  return 0.11 * x * (1 + 0.0001 * x) ** (-0.5)
            if s == "D":  return 0.08 * x * (1 + 0.0001 * x) ** (-0.5)
            if s == "E":  return 0.06 * x * (1 + 0.0001 * x) ** (-0.5)
            return 0.04 * x * (1 + 0.0001 * x) ** (-0.5)  # F

        def pg_sigma_z(x_m: np.ndarray, stab: str) -> np.ndarray:
            x = np.clip(np.asarray(x_m), 1.0, None)
            s = stab.upper()[0]
            if s == "A":  return 0.20 * x
            if s == "B":  return 0.12 * x
            if s == "C":  return 0.08 * x * (1 + 0.0002 * x) ** (-0.5)
            if s == "D":  return 0.06 * x * (1 + 0.0015 * x) ** (-0.5)
            if s == "E":  return 0.03 * x * (1 + 0.0003 * x) ** (-1.0)
            return 0.016 * x * (1 + 0.0003 * x) ** (-1.0)  # F

        # ---------------- Simplified Briggs plume rise (optional) ----------------
        def briggs_final_rise(Qb: float, U: float, urban: bool) -> float:
            """
            Very simplified final buoyant rise (m): Δh ≈ K * (F)^(1/3) / U
            where F≈Qb (m^4/s^3). K ~ 1.6 (urban) or 2.6 (rural). If inputs unknown → return 0.
            """
            if Qb <= 0 or U <= 0:
                return 0.0
            K = 1.6 if urban else 2.6
            return K * (Qb ** (1.0/3.0)) / U

        def buoyancy_flux_parameter(D: float, V: float, Ta: float, Texit: float) -> float:
            """
            Approximate buoyancy flux parameter F (m^4/s^3):
            F = g * Vs * D^2 * (ΔT / Ta) with Vs ~ exit velocity (m/s),
            g ~ 9.81, ΔT=Texit−Ta (K). Uses a simple proxy (not regulatory).
            """
            try:
                g = 9.81
                dT = max(Texit - Ta, 0.0)
                return g * V * (D ** 2) * (dT / max(Ta, 1e-6))
            except Exception:
                return 0.0

        # ---------------- Gaussian plume (ground-level, reflection) ----------------
        def gaussian_plume_ground(Q_gps, U_ms, H_eff_m, x_m, y_m, stab: str, decay_s: float | None = None):
            """
            Ground-level concentration (z=0), with ground reflection image term.
            Returns C in g/m^3.
            """
            C = np.zeros_like(x_m, dtype=float)
            mask = x_m > 0
            if not np.any(mask) or U_ms <= 0:
                return C
            x = x_m[mask]
            y = y_m[mask]
            sig_y = pg_sigma_y(x, stab)
            sig_z = pg_sigma_z(x, stab)
            pref = Q_gps / (2 * math.pi * U_ms * sig_y * sig_z + 1e-12)
            term_y = np.exp(-(y ** 2) / (2 * sig_y ** 2 + 1e-12))
            term_z = np.exp(-(H_eff_m ** 2) / (2 * sig_z ** 2 + 1e-12))  # reflection doubles
            conc = pref * term_y * (2 * term_z)
            if decay_s and decay_s > 0:
                t_sec = x / max(U_ms, 1e-9)
                conc *= np.exp(-t_sec / decay_s)
            C[mask] = conc
            return C

        # ---------------- UI: modes & global controls ----------------
        topA, topB, topC = st.columns([1, 1, 1])
        with topA:
            mode = st.radio("Source mode", ["Single source", "Multi source"], horizontal=True)
        with topB:
            stab = st.selectbox("Pasquill–Gifford Stability Class", ["A", "B", "C", "D", "E", "F"], index=3)
        with topC:
            opacity = st.slider("Overlay opacity", 0.2, 1.0, 0.75, 0.05)

        dom_cols = st.columns(3)
        with dom_cols[0]:
            dom_half_km = st.number_input("Half-domain (km)", value=5.0, min_value=0.5, step=0.5)
        with dom_cols[1]:
            res_m = st.number_input("Grid resolution (m)", value=50, min_value=10, step=10)
        with dom_cols[2]:
            show_contours = st.checkbox("Add contours", value=True)

        # Units & decay
        phys_cols = st.columns(3)
        with phys_cols[0]:
            unit_choice = st.selectbox("Output units", ["µg/m³", "mg/m³", "g/m³"], index=0)
        with phys_cols[1]:
            decay_t = st.number_input("Decay time constant (s, optional)", value=0.0, min_value=0.0, step=10.0)
            decay_t = decay_t if decay_t > 0 else None
        with phys_cols[2]:
            env_is_urban = st.checkbox("Urban plume-rise", value=True, help="Affects Briggs final rise if enabled.")

        # ---- Wind data (independent window) ----
        st.markdown("*Wind data for dispersion* (YEAR, MO, DY, HR, WS10M, WD10M)")
        up_wind = st.file_uploader("Upload wind file", type=["csv", "txt", "tsv", "xlsx", "xls"], key="gauss_wind_live")
        wind_df = None
        if up_wind:
            try:
                wdf = read_hourly(up_wind)
                wdf = wdf.copy()
                wdf["DATE"] = pd.to_datetime(dict(
                    year=wdf["YEAR"].astype(int),
                    month=wdf["MO"].astype(int),
                    day=wdf["DY"].astype(int),
                    hour=wdf["HR"].astype(int)
                ), errors="coerce")
                wdf = wdf.dropna(subset=["DATE"]).sort_values("DATE")
                wmin, wmax = wdf["DATE"].min().date(), wdf["DATE"].max().date()
                with st.expander("Wind window", expanded=True):
                    wdr = st.date_input("Date range", (wmin, wmax), key="gauss_wdate")
                    wc1, wc2 = st.columns(2)
                    with wc1:
                        wt0 = st.time_input("Start time", dt.time(0, 0), key="gauss_wt0")
                    with wc2:
                        wt1 = st.time_input("End time", dt.time(23, 59), key="gauss_wt1")
                times = wdf["DATE"].dt.time
                if wt0 <= wt1:
                    mask = ((wdf["DATE"].dt.date >= wdr[0]) & (wdf["DATE"].dt.date <= wdr[1]) &
                            (times >= wt0) & (times <= wt1))
                else:
                    mask = ((wdf["DATE"].dt.date >= wdr[0]) & (wdf["DATE"].dt.date <= wdr[1]) &
                        ((times >= wt0) | (times <= wt1)))
                wind_df = wdf.loc[mask].copy()
                if wind_df.empty:
                    st.warning("No wind data in selected window.")
            except Exception as e:
                st.error(f"Wind file error: {e}")

        # Representative wind values with manual override
        if wind_df is not None and not wind_df.empty:
            U_rep = float(np.nanmedian(wind_df["WS10M"])) if wind_df["WS10M"].notna().any() else 2.0
            D_rep = float(np.nanmedian(wind_df["WD10M"])) if wind_df["WD10M"].notna().any() else 0.0
        else:
            U_rep, D_rep = 2.0, 0.0

        wcols = st.columns(2)
        with wcols[0]:
            U_ms = st.number_input("Wind speed at stack height U (m/s)", value=float(round(U_rep, 2)), min_value=0.0, step=0.1)
        with wcols[1]:
            dir_from = st.number_input("Wind direction FROM (deg, met)", value=float(round(D_rep, 0)),
                                    min_value=0.0, max_value=360.0, step=1.0)

        # ---- Sources (type & specs) ----
        def source_editor(i: int, default_name="Source 1"):
            with st.expander(f"Source #{i}", expanded=True):
                src_type = st.selectbox("Source type", ["Stack", "Vehicle", "Aerial"], key=f"src_type_{i}")
                name = st.text_input("Name", default_name, key=f"src_name_{i}")
                lat = st.number_input("Latitude", value=-6.369028, format="%.6f", key=f"src_lat_{i}")
                lon = st.number_input("Longitude", value=34.888822, format="%.6f", key=f"src_lon_{i}")
                Q = st.number_input("Emission rate Q (g/s)", value=1.0, min_value=0.0, step=0.1, key=f"src_Q_{i}")

                # Defaults
                H_eff = 10.0
                plume_text = ""
                if src_type == "Stack":
                    st.markdown("*Stack specs*")
                    col1, col2, col3 = st.columns(3)
                    with col1:
                        H_phys = st.number_input("Stack physical height Hs (m)", value=30.0, min_value=0.0, step=1.0, key=f"stack_H_{i}")
                    with col2:
                        D_stack = st.number_input("Stack diameter (m)", value=1.5, min_value=0.1, step=0.1, key=f"stack_D_{i}")
                    with col3:
                        V_exit = st.number_input("Exit velocity (m/s)", value=12.0, min_value=0.0, step=0.5, key=f"stack_V_{i}")
                    col4, col5 = st.columns(2)
                    with col4:
                        T_exit = st.number_input("Exit temperature (K)", value=423.0, min_value=200.0, step=1.0, key=f"stack_Te_{i}")
                    with col5:
                        T_amb  = st.number_input("Ambient temperature (K)", value=298.0, min_value=200.0, step=1.0, key=f"stack_Ta_{i}")
                    use_briggs = st.checkbox("Compute plume-rise (Briggs, simple)", value=True, key=f"stack_PR_{i}")
                    if use_briggs and U_ms > 0:
                        F = buoyancy_flux_parameter(D_stack, V_exit, T_amb, T_exit)
                        dH = briggs_final_rise(F, U_ms, urban=env_is_urban)
                        H_eff = H_phys + max(dH, 0.0)
                        plume_text = f"(Briggs) H_eff ≈ {H_eff:.1f} m"
                    else:
                        H_eff = H_phys
                        plume_text = f"H_eff = {H_eff:.1f} m (no plume-rise)"
                    st.caption(plume_text)

                elif src_type == "Vehicle":
                    st.markdown("*Vehicle specs* (treated as a near-ground point source)")
                    col1, col2, col3 = st.columns(3)
                    with col1:
                        H_rel = st.number_input("Effective release height (m)", value=1.5, min_value=0.0, step=0.1, key=f"veh_H_{i}")
                    with col2:
                        veh_len = st.number_input("Vehicle length (m) [info]", value=4.5, min_value=0.0, step=0.1, key=f"veh_L_{i}")
                    with col3:
                        veh_wid = st.number_input("Vehicle width (m) [info]", value=1.8, min_value=0.0, step=0.1, key=f"veh_W_{i}")
                    H_eff = H_rel

                else:  # Aerial
                    st.markdown("*Aerial specs*")
                    col1, col2 = st.columns(2)
                    with col1:
                        H_rel = st.number_input("Release altitude AGL (m)", value=120.0, min_value=0.0, step=1.0, key=f"aer_H_{i}")
                    with col2:
                        a_speed = st.number_input("Platform speed (m/s) [info]", value=0.0, min_value=0.0, step=0.5, key=f"aer_V_{i}")
                    H_eff = H_rel

                return dict(
                    type=src_type, name=name, lat=lat, lon=lon,
                    Q=Q, H_eff=H_eff,
                )

        sources = []
        if mode == "Single source":
            sources.append(source_editor(1, "Source 1"))
        else:
            nsrc = st.number_input("Number of sources", value=2, min_value=1, step=1, key="nsrc_gauss")
            for i in range(1, nsrc + 1):
                sources.append(source_editor(i, f"Source {i}"))

        # ---------------- Live compute & map render ----------------
        def can_compute():
            return (U_ms > 0) and len(sources) > 0

        if can_compute():
            # Reference lat/lon center
            lat0 = float(np.mean([s["lat"] for s in sources]))
            lon0 = float(np.mean([s["lon"] for s in sources]))

            # Grid (map frame, meters)
            half_m = float(dom_half_km) * 1000.0
            nx = int((2 * half_m) / float(res_m)) + 1
            ny = int((2 * half_m) / float(res_m)) + 1
            x_lin = np.linspace(-half_m, +half_m, nx)
            y_lin = np.linspace(-half_m, +half_m, ny)
            XX, YY = np.meshgrid(x_lin, y_lin)

            # Sum concentrations
            Csum = np.zeros_like(XX, dtype=float)
            for src in sources:
                sx, sy = ll_to_local_xy([src["lat"]], [src["lon"]], lat0, lon0)
                x_rel, y_rel = XX - sx[0], YY - sy[0]
                xw, yw = wind_rotate_to_frame(x_rel, y_rel, dir_from)
                Ci = gaussian_plume_ground(Q_gps=float(src["Q"]), U_ms=float(U_ms), H_eff_m=float(src["H_eff"]),
                                        x_m=xw, y_m=yw, stab=stab, decay_s=decay_t)
                Csum += Ci

            # Units
            if unit_choice == "µg/m³":
                C_plot = Csum * 1e6; unit_label = "µg/m³"
            elif unit_choice == "mg/m³":
                C_plot = Csum * 1e3; unit_label = "mg/m³"
            else:
                C_plot = Csum;       unit_label = "g/m³"

            # Lat/lon grid & bounds
            lats_grid, lons_grid = local_xy_to_ll(XX, YY, lat0, lon0)
            lat_min, lat_max = float(lats_grid.min()), float(lats_grid.max())
            lon_min, lon_max = float(lons_grid.min()), float(lons_grid.max())
            bounds = [[lat_min, lon_min], [lat_max, lon_max]]

            # Heatmap image (transparent) → temp file path for Folium
            fig_hm, ax_hm = plt.subplots(figsize=(6.0, 5.4), dpi=180)
            pos = C_plot[C_plot > 0]
            if pos.size > 0 and np.isfinite(pos).any():
                vmin, vmax = np.nanpercentile(pos, [5, 95])
                if not np.isfinite(vmin) or not np.isfinite(vmax) or vmin == vmax:
                    vmin, vmax = float(pos.min()), float(pos.max() + 1e-9)
            else:
                vmin, vmax = 0.0, 1.0
            ax_hm.imshow(np.flipud(C_plot), cmap="turbo", vmin=vmin, vmax=vmax)
            ax_hm.axis("off")
            hm_png_bytes = fig_to_png(fig_hm, dpi=220, transparent=True)
            plt.close(fig_hm)
            hm_path = tmp_png(hm_png_bytes, prefix="dispersion_heatmap_", suffix=".png")

            # Optional contour overlay
            contour_path = None
            if show_contours and np.any(C_plot > 0):
                try:
                    lv = np.unique(np.nanquantile(pos, [0.2, 0.4, 0.6, 0.8]))
                    if lv.size > 0:
                        fig_c, ax_c = plt.subplots(figsize=(6.0, 5.4), dpi=180)
                        ax_c.contour(np.flipud(C_plot), levels=lv, colors="k", linewidths=0.8)
                        ax_c.axis("off")
                        contour_png_bytes = fig_to_png(fig_c, dpi=220, transparent=True)
                        plt.close(fig_c)
                        contour_path = tmp_png(contour_png_bytes, prefix="dispersion_contours_", suffix=".png")
                except Exception:
                    contour_path = None

            # Folium map (updates live every rerun)
            fmap = folium.Map(location=[lat0, lon0], zoom_start=13, control_scale=True, tiles=None)
            folium.TileLayer("OpenStreetMap", name="OpenStreetMap").add_to(fmap)
            folium.TileLayer(
                tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",
                attr="Esri — World Imagery", name="Esri Satellite", overlay=False, control=True
            ).add_to(fmap)
            Fullscreen(position="topleft").add_to(fmap)
            MiniMap(toggle_display=True, minimized=False, position="bottomleft").add_to(fmap)

            # Overlays
            ImageOverlay(image=hm_path, bounds=bounds, opacity=float(opacity), name=f"Dispersion ({unit_label})").add_to(fmap)
            if contour_path is not None:
                ImageOverlay(image=contour_path, bounds=bounds, opacity=float(opacity), name="Contours").add_to(fmap)

            # Source markers with type/specs in popup
            for s in sources:
                spec = f"<b>{s['name']}</b><br>Type: {s['type']}<br>Q={s['Q']} g/s<br>H_eff={s['H_eff']:.1f} m"
                folium.Marker([s["lat"], s["lon"]], tooltip=s["name"], popup=spec).add_to(fmap)

            # Legend
            try:
                cm = branca.colormap.linear._getattr_("turbo").scale(vmin, vmax)
            except Exception:
                cm = branca.colormap.linear.viridis.scale(vmin, vmax)
            cm.caption = f"Concentration ({unit_label})"
            cm.add_to(fmap)

            folium.LayerControl(collapsed=True).add_to(fmap)
            st_folium(fmap, height=600, use_container_width=True)

            # Downloads & exports (heatmap PNG, CSV grid, interactive HTML)
            with st.expander("⬇ Downloads / Export", expanded=False):
                st.download_button(
                    "Heatmap (PNG)",
                    data=hm_png_bytes, file_name="dispersion_heatmap.png",
                    mime="image/png", use_container_width=True
                )
                grid_df = pd.DataFrame({
                    "lat": lats_grid.ravel().astype(float),
                    "lon": lons_grid.ravel().astype(float),
                    "conc": C_plot.ravel().astype(float)
                })
                st.download_button(
                    "Grid (CSV: lat,lon,conc)",
                    data=grid_df.to_csv(index=False).encode("utf-8"),
                    file_name="dispersion_grid.csv",
                    mime="text/csv", use_container_width=True
                )
                map_html = fmap.get_root().render().encode("utf-8")
                st.download_button(
                    "Interactive map (HTML)",
                    data=map_html, file_name="dispersion_map.html",
                    mime="text/html", use_container_width=True
                )
        else:
            st.info("Set wind speed > 0 and at least one source to render the map.")


# -------------------- NOISE ANALYSIS (with per-point Date/Time filtering) --------------------
elif page == "Noise":
    st.title("🔊 Noise Analysis")

    import matplotlib.dates as mdates

    # ---------- Helpers ----------
    def read_noise_generic(upload) -> pd.DataFrame | None:
        """Robust reader for CSV/TXT/Excel with tolerant decoding."""
        try:
            name = upload.name.lower()
            if name.endswith((".xlsx", ".xls")):
                try:
                    import openpyxl  # noqa
                except ImportError:
                    st.warning("Excel support needs `openpyxl` (pip install openpyxl). Trying CSV reader fallback…")
                try:
                    return pd.read_excel(upload, engine="openpyxl")
                except Exception:
                    upload.seek(0)
                    return pd.read_excel(upload)
            else:
                raw = upload.read()
                try: upload.seek(0)
                except Exception: pass
                text = None
                for enc in ("utf-8", "utf-8-sig", "cp1252", "latin1"):
                    try: text = raw.decode(enc); break
                    except Exception: continue
                if text is None:
                    st.error("Could not decode file; please save as UTF-8 CSV/XLSX.")
                    return None
                buf = io.StringIO(text)
                try:
                    return pd.read_csv(buf, sep=None, engine="python")
                except Exception:
                    buf.seek(0); return pd.read_csv(buf)
        except Exception as e:
            st.error(f"Could not read file: {e}"); return None

    def sanitize_mapping(df: pd.DataFrame, time_col: str | None, spl_col: str | None, label: str) -> pd.DataFrame | None:
        """Return normalized df with TIME (datetime) and SPL (float); non-crashing messaging if invalid."""
        if df is None or df.empty:
            st.warning(f"{label}: file is empty or unreadable."); return None
        if not time_col or not spl_col:
            st.info(f"{label}: select both **Date/Time** and **SPL (dBA)** columns to proceed."); return None
        if time_col not in df.columns or spl_col not in df.columns:
            st.info(f"{label}: selected columns not found. Please reselect."); return None

        d = df.rename(columns={time_col: "TIME", spl_col: "SPL"}).copy()
        d["TIME"] = pd.to_datetime(d["TIME"], errors="coerce")
        d["SPL"]  = pd.to_numeric(d["SPL"], errors="coerce")
        d = d.dropna(subset=["TIME", "SPL"]).sort_values("TIME")
        if d.empty:
            st.info(f"{label}: no valid rows after parsing. Check your column selections."); return None
        return d

    def laeq_of_series(s: pd.Series) -> float:
        arr = pd.to_numeric(s, errors="coerce").dropna().to_numpy()
        if arr.size == 0: return float("nan")
        return float(10 * np.log10(np.nanmean(10 ** (arr / 10.0))))

    def compute_noise_metrics(df_norm: pd.DataFrame, peak_threshold: float) -> dict:
        """Compute LAeq, L10, L50, L90, Lmin, Lmax, SEL, Ldn, peak events/counts."""
        spl = df_norm["SPL"].to_numpy()
        metrics = {
            "Lmax": float(np.nanmax(spl)),
            "Lmin": float(np.nanmin(spl)),
            "L10":  float(np.percentile(spl, 90)),
            "L50":  float(np.percentile(spl, 50)),
            "L90":  float(np.percentile(spl, 10)),
            "LAeq": laeq_of_series(df_norm["SPL"]),
        }
        metrics["SEL"] = float(metrics["LAeq"] + 10 * np.log10(len(spl)))

        # Day/Night split for Ldn
        dfh = df_norm.assign(hour=df_norm["TIME"].dt.hour)
        day = dfh.loc[(dfh["hour"] >= 7) & (dfh["hour"] < 22), "SPL"]
        night = dfh.loc[(dfh["hour"] < 7) | (dfh["hour"] >= 22), "SPL"]
        if len(day) and len(night):
            laeq_day = laeq_of_series(day)
            laeq_night = laeq_of_series(night)
            metrics["Ldn"] = float(10 * np.log10((15 * 10 ** (laeq_day / 10.0) + 9 * 10 ** ((laeq_night + 10) / 10.0)) / 24))
        else:
            metrics["Ldn"] = float("nan")

        peaks_df = df_norm[df_norm["SPL"] > peak_threshold][["TIME", "SPL"]].copy()
        peaks_df = peaks_df.rename(columns={"SPL": "Peak (dBA)"})
        metrics["Peaks"] = peaks_df
        metrics["PeakCount"] = int(len(peaks_df))
        return metrics

    def resample_laeq(df_norm: pd.DataFrame, freq: str) -> pd.DataFrame:
        """Return LAeq aggregated dataframe for freq='H' or 'D'."""
        if freq not in ("H", "D"): return pd.DataFrame()
        g = df_norm.set_index("TIME")["SPL"].resample(freq)
        laeq = g.apply(laeq_of_series)
        out = laeq.reset_index().rename(columns={"SPL": "LAeq", 0: "LAeq", "TIME": "TIME"})
        return out.dropna(subset=["LAeq"])

    # NEW: Date + time-of-day filters (per dataset)
    def apply_datetime_filters(df_norm: pd.DataFrame, date_range: tuple, t0: dt.time, t1: dt.time) -> pd.DataFrame:
        """Filter dataframe to selected date range and time-of-day window (supports overnight)."""
        if df_norm.empty: return df_norm
        dmask = (df_norm["TIME"].dt.date >= date_range[0]) & (df_norm["TIME"].dt.date <= date_range[1])
        times = df_norm["TIME"].dt.time
        if t0 <= t1:
            tmask = (times >= t0) & (times <= t1)
        else:
            # Overnight selection, e.g. 22:00 → 06:00
            tmask = (times >= t0) | (times <= t1)
        return df_norm.loc[dmask & tmask].copy()

    def build_plotly_noise_chart(df_norm: pd.DataFrame, metrics: dict, tbs_limit: float, ifc_limit: float,
                                 name: str, show_overlays: list[str]):
        """Interactive Plotly chart with legend on RIGHT, toggleable overlays."""
        import plotly.graph_objects as go
        fig = go.Figure()
        fig.add_trace(go.Scatter(
            x=df_norm["TIME"], y=df_norm["SPL"], mode="lines",
            name="SPL (dBA)", line=dict(color="royalblue")
        ))
        x0, x1 = df_norm["TIME"].iloc[0], df_norm["TIME"].iloc[-1]
        overlays = [
            ("LAeq", metrics["LAeq"], "green", "dash"),
            ("L10",  metrics["L10"],  "orange", "dot"),
            ("L50",  metrics["L50"],  "red",    "dot"),
            ("L90",  metrics["L90"],  "purple", "dot"),
            ("Lmax", metrics["Lmax"], "black",  "dash"),
            ("Lmin", metrics["Lmin"], "gray",   "dash"),
            ("TBS Limit", tbs_limit,  "firebrick", "longdash"),
            ("IFC Limit", ifc_limit,  "darkcyan",  "longdash"),
        ]
        for label, val, color, dash in overlays:
            if label in show_overlays and np.isfinite(val):
                fig.add_trace(
                    go.Scatter(x=[x0, x1], y=[val, val], mode="lines",
                               name=label, line=dict(color=color, dash=dash),
                               hovertemplate=f"{label}: {val:.2f} dBA<extra></extra>")
                )
        fig.update_layout(
            title=f"Noise Time History — {name}",
            xaxis_title="Time", yaxis_title="SPL (dBA)",
            hovermode="x unified", template="plotly_white", height=500,
            legend=dict(orientation="v", x=1.02, xanchor="left", y=1.0, yanchor="top",
                        bgcolor="rgba(255,255,255,0.85)", font=dict(size=12)),
            margin=dict(l=60, r=180, t=70, b=60),
            legend_itemclick="toggle", legend_itemdoubleclick="toggleothers"
        )
        return fig

    def build_plotly_agg_chart(agg: pd.DataFrame, name: str, tbs_limit: float, ifc_limit: float, freq_label: str):
        """Interactive chart of LAeq aggregated (hourly/daily) with standards lines."""
        import plotly.graph_objects as go
        if agg.empty:
            return None
        fig = go.Figure()
        fig.add_trace(go.Scatter(x=agg["TIME"], y=agg["LAeq"], mode="lines+markers", name=f"LAeq ({freq_label})"))
        x0, x1 = agg["TIME"].iloc[0], agg["TIME"].iloc[-1]
        for label, val, col, dash in [("TBS Limit", tbs_limit, "firebrick", "longdash"),
                                      ("IFC Limit", ifc_limit, "darkcyan", "longdash")]:
            if np.isfinite(val):
                fig.add_trace(go.Scatter(x=[x0, x1], y=[val, val], mode="lines",
                                         name=label, line=dict(color=col, dash=dash)))
        fig.update_layout(
            title=f"Aggregated LAeq — {name} ({freq_label})",
            xaxis_title="Time", yaxis_title="LAeq (dBA)",
            hovermode="x unified", template="plotly_white",
            height=420, legend=dict(orientation="v", x=1.02, xanchor="left", y=1.0, yanchor="top"),
            margin=dict(l=60, r=180, t=60, b=60)
        )
        return fig

    def build_plotly_heatmap(df_norm: pd.DataFrame, threshold: float, name: str):
        """Exceedance heatmap: rows = date, cols = hour (0-23), values = counts SPL > threshold."""
        import plotly.express as px
        if df_norm.empty: return None
        d = df_norm.assign(date=df_norm["TIME"].dt.date, hour=df_norm["TIME"].dt.hour)
        mask = d["SPL"] > threshold
        grp = d.loc[mask].groupby(["date", "hour"]).size().rename("count").reset_index()
        # Ensure full grid
        all_dates = pd.date_range(d["TIME"].dt.floor("D").min(), d["TIME"].dt.floor("D").max(), freq="D").date
        full = pd.MultiIndex.from_product([all_dates, range(24)], names=["date", "hour"])
        grid = grp.set_index(["date", "hour"]).reindex(full, fill_value=0).reset_index()
        pivot = grid.pivot(index="date", columns="hour", values="count")
        fig = px.imshow(pivot, aspect="auto", color_continuous_scale="YlOrRd",
                        labels=dict(x="Hour of Day", y="Date", color="Exceedance Count"),
                        title=f"Exceedances of {threshold:.1f} dBA — {name}")
        fig.update_layout(height=500, margin=dict(l=60, r=40, t=70, b=60))
        return fig, pivot

    # Matplotlib images for report
    def noise_ts_plot_for_report(df_norm: pd.DataFrame, metrics: dict, tbs_limit: float, ifc_limit: float) -> str | None:
        try:
            fig_m, ax_m = plt.subplots(figsize=(8, 3))
            ax_m.plot(df_norm["TIME"], df_norm["SPL"], color="blue", label="SPL (dBA)")
            for y, lbl, c, ls in [
                (metrics["LAeq"], "LAeq", "green", "--"),
                (metrics["L10"],  "L10",  "orange", ":"),
                (metrics["L50"],  "L50",  "red",    ":"),
                (metrics["L90"],  "L90",  "purple", ":"),
                (metrics["Lmax"], "Lmax", "black",  "--"),
                (metrics["Lmin"], "Lmin", "gray",   "--"),
                (tbs_limit, "TBS Limit", "firebrick", "-."),
                (ifc_limit, "IFC Limit", "darkcyan",  "-.")
            ]:
                if np.isfinite(y): ax_m.axhline(y=y, color=c, linestyle=ls, linewidth=1, label=lbl)
            ax_m.set_title("Noise Levels and Standards")
            ax_m.set_xlabel("Time (HH:MM)"); ax_m.set_ylabel("SPL (dBA)")
            ax_m.xaxis.set_major_formatter(mdates.DateFormatter('%H:%M'))
            ax_m.xaxis.set_major_locator(mdates.AutoDateLocator())
            ax_m.grid(True, alpha=0.3); ax_m.legend(ncol=4, fontsize=8)
            fig_m.autofmt_xdate(rotation=45)
            p = tmp_png(fig_to_png(fig_m, dpi=200)); plt.close(fig_m); return p
        except Exception: return None

    def png_agg_for_report(agg: pd.DataFrame, tbs_limit: float, ifc_limit: float) -> str | None:
        try:
            if agg.empty: return None
            fig, ax = plt.subplots(figsize=(8, 2.8))
            ax.plot(agg["TIME"], agg["LAeq"], marker="o", label="LAeq")
            for y, lbl, c, ls in [(tbs_limit, "TBS", "firebrick", "-."), (ifc_limit, "IFC", "darkcyan", "-.")]:
                if np.isfinite(y): ax.axhline(y, color=c, linestyle=ls, label=lbl)
            ax.set_title("Aggregated LAeq")
            ax.set_xlabel("Time (HH:MM)"); ax.set_ylabel("LAeq (dBA)")
            ax.xaxis.set_major_formatter(mdates.DateFormatter('%H:%M')); ax.grid(True, alpha=0.3)
            ax.legend(fontsize=8, ncol=3); fig.autofmt_xdate(rotation=45)
            p = tmp_png(fig_to_png(fig, dpi=200)); plt.close(fig); return p
        except Exception: return None

    def png_heatmap_for_report(pivot: pd.DataFrame) -> str | None:
        try:
            fig, ax = plt.subplots(figsize=(6.5, 4))
            im = ax.imshow(pivot.values, aspect="auto", cmap="YlOrRd")
            ax.set_yticks(range(len(pivot.index))); ax.set_yticklabels([d.strftime("%Y-%m-%d") for d in pd.to_datetime(pivot.index)])
            ax.set_xticks(range(24)); ax.set_xticklabels(range(24))
            ax.set_xlabel("Hour of Day"); ax.set_ylabel("Date"); ax.set_title("Exceedance Count Heatmap")
            fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
            p = tmp_png(fig_to_png(fig, dpi=200)); plt.close(fig); return p
        except Exception: return None

    def build_docx_noise_multi(project_title, methodology, site_desc, report_date, company_logo,
                               sections, tbs_limit, ifc_limit) -> bytes:
        from docx import Document
        from docx.shared import Inches
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        doc = Document()
        if company_logo is not None:
            try:
                tmp_logo = tempfile.NamedTemporaryFile(delete=False, suffix=os.path.splitext(company_logo.name)[-1])
                tmp_logo.write(company_logo.read()); tmp_logo.flush(); tmp_logo.close()
                doc.add_picture(tmp_logo.name, width=Inches(1.6))
                last_par = doc.paragraphs[-1]; last_par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                os.unlink(tmp_logo.name)
            except Exception: pass
        doc.add_heading(project_title, level=1)
        doc.add_paragraph(f"Report Date: {report_date.isoformat()}")
        doc.add_heading("Site / Receptors Description", level=2); doc.add_paragraph(site_desc)
        doc.add_heading("Methodology", level=2); doc.add_paragraph(methodology)
        doc.add_heading("Standards (Reference Limits)", level=2)
        tbl_s = doc.add_table(rows=1, cols=2, style="Light Shading")
        hdrs = tbl_s.rows[0].cells; hdrs[0].text = "Standard"; hdrs[1].text = "Limit (dBA)"
        for std, lim in [("TBS", tbs_limit), ("IFC", ifc_limit)]:
            r = tbl_s.add_row().cells; r[0].text = std; r[1].text = f"{lim:.1f}"
        # Per-location
        for sec in sections:
            doc.add_page_break(); doc.add_heading(f"Location: {sec['name']}", level=2)
            # metrics
            mdf = sec["metrics_df"]; doc.add_paragraph("Summary Noise Metrics")
            t1 = doc.add_table(rows=1, cols=2, style="Light Shading")
            h = t1.rows[0].cells; h[0].text = "Metric"; h[1].text = "Value"
            for _, r in mdf.iterrows():
                rr = t1.add_row().cells; rr[0].text = str(r["Metric"]); rr[1].text = str(r["Value"])
            # peaks
            peaks_df = sec.get("peaks_df")
            if peaks_df is not None and not peaks_df.empty:
                doc.add_paragraph("Peak Events (exceedance)")
                t2 = doc.add_table(rows=1, cols=2, style="Light List")
                hh = t2.rows[0].cells; hh[0].text = "Time"; hh[1].text = "Peak (dBA)"
                for _, r in peaks_df.iterrows():
                    rr = t2.add_row().cells
                    rr[0].text = r["TIME"].strftime("%Y-%m-%d %H:%M:%S")
                    rr[1].text = f"{float(r['Peak (dBA)']):.1f}"
            # charts
            for key in ["chart_png", "agg_png", "heat_png", "dist_png"]:
                if sec.get(key):
                    doc.add_paragraph(""); doc.add_picture(sec[key], width=Inches(6.5))
        buf = io.BytesIO(); doc.save(buf); buf.seek(0); return buf.getvalue()

    def compliance_summary(metrics_df: pd.DataFrame, tbs_limit: float, ifc_limit: float) -> pd.DataFrame:
        """Build compliance flags vs TBS/IFC for key metrics."""
        limits = pd.DataFrame({
            "Metric": ["LAeq", "L10", "Lmax"],
            "TBS_Limit": [tbs_limit, tbs_limit, tbs_limit],
            "IFC_Limit": [ifc_limit, ifc_limit, ifc_limit],
        })
        m = metrics_df.set_index("Metric")
        out = limits.copy()
        out["Value"] = out["Metric"].map(m["Value"].to_dict())
        out["Exceeds_TBS"] = out["Value"] > out["TBS_Limit"]
        out["Exceeds_IFC"] = out["Value"] > out["IFC_Limit"]
        return out

    def build_hourly_distribution(df_norm: pd.DataFrame, measure: str, chart: str, name: str):
        """Plotly box/violin by hour for SPL (raw) or LAeq/hour."""
        import plotly.express as px
        if df_norm.empty: return None, None
        d = df_norm.copy()
        d["hour"] = d["TIME"].dt.hour
        if measure == "SPL (raw)":
            use = d[["hour", "SPL"]].rename(columns={"SPL": "Value"})
        else:  # LAeq/hour
            laeq_h = d.groupby("hour")["SPL"].apply(laeq_of_series).reset_index(name="Value")
            use = laeq_h
        if chart == "Box":
            fig = px.box(use, x="hour", y="Value", points="outliers", title=f"{measure} by Hour — {name}",
                         labels={"hour":"Hour of Day","Value":"dBA"})
        else:
            fig = px.violin(use, x="hour", y="Value", box=True, points="outliers",
                            title=f"{measure} by Hour — {name}", labels={"hour":"Hour of Day","Value":"dBA"})
        fig.update_layout(template="plotly_white", height=420, margin=dict(l=50, r=40, t=70, b=50))
        # Matplotlib export for report
        try:
            fig_m, ax = plt.subplots(figsize=(6.5, 3))
            data = [use.loc[use["hour"] == h, "Value"].dropna().values for h in range(24)]
            if chart == "Box":
                ax.boxplot(data, positions=range(24), showfliers=True)
            else:
                ax.violinplot(data, positions=range(24), showmeans=True, showextrema=True)
            ax.set_title(f"{measure} by Hour — {name}")
            ax.set_xlabel("Hour"); ax.set_ylabel("dBA"); ax.grid(True, axis="y", alpha=0.3)
            ax.set_xticks(range(0,24,2)); ax.set_xticklabels(range(0,24,2))
            dist_png = tmp_png(fig_to_png(fig_m, dpi=200)); plt.close(fig_m)
        except Exception:
            dist_png = None
        return fig, dist_png

    def build_excel_summary(sections, overall_df) -> bytes:
        """Create an .xlsx workbook with per-site sheets: metrics, peaks, agg, heatmap pivot."""
        try:
            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as xw:
                # Overall
                if overall_df is not None and not overall_df.empty:
                    overall_df.to_excel(xw, index=False, sheet_name="Overall Summary")
                # Per site
                for sec in sections:
                    nm = sec["name"][:28]  # excel sheet name limit
                    metrics_df = sec.get("metrics_df")
                    peaks_df   = sec.get("peaks_df")
                    agg_df     = sec.get("agg_df")
                    heat_pivot = sec.get("heat_pivot")
                    if metrics_df is not None:
                        metrics_df.to_excel(xw, index=False, sheet_name=f"{nm} Metrics")
                    if peaks_df is not None and not peaks_df.empty:
                        peaks_df.to_excel(xw, index=False, sheet_name=f"{nm} Peaks")
                    if agg_df is not None and not agg_df.empty:
                        agg_df.to_excel(xw, index=False, sheet_name=f"{nm} LAeqAgg")
                    if heat_pivot is not None and not heat_pivot.empty:
                        hp = heat_pivot.copy()
                        hp.insert(0, "date", hp.index.astype(str))
                        hp.reset_index(drop=True, inplace=True)
                        hp.to_excel(xw, index=False, sheet_name=f"{nm} Heatmap")
            buf.seek(0)
            return buf.getvalue()
        except Exception as e:
            st.error(f"Excel export failed: {e}")
            return b""

    # ---------- Metadata ----------
    with st.expander("Project & Report Metadata", expanded=True):
        c0, c1 = st.columns([2, 1])
        with c0:
            project_title_n = st.text_input("Project Title", "Environmental Noise Assessment")
            methodology_n = st.text_area("Methodology (brief)", "Describe measurement setup, instrumentation, and QA/QC.")
            site_desc_n = st.text_area("Location / Receptors Description", "Describe monitoring location(s) and environment.")
            report_date_n = st.date_input("Report Date", dt.date.today(), key="noise_date")
        with c1:
            company_logo_n = st.file_uploader("Company Logo (for report)", type=["png", "jpg", "jpeg"], key="logo_noise")

    analysis_mode_n = st.radio("Analysis Mode", ["Single point", "Multi point"], index=0, horizontal=True)

    st.markdown("### Standards & Detection")
    csa, csb, csc, csd = st.columns(4)
    with csa:
        tbs_limit = st.number_input("TBS Limit (dBA)", value=55.0, step=1.0)
    with csb:
        ifc_limit = st.number_input("IFC Limit (dBA)", value=50.0, step=1.0)
    with csc:
        peak_threshold = st.number_input("Peak Event Threshold (dBA)", value=75.0, step=1.0)
    with csd:
        heat_threshold = st.number_input("Heatmap Exceedance Threshold (dBA)", value=55.0, step=1.0)

    overlay_options = ["LAeq","L10","L50","L90","Lmin","Lmax","TBS Limit","IFC Limit"]
    show_overlays = st.multiselect("Choose which lines to display on chart:", overlay_options,
                                   default=["LAeq","L10","L50","L90","TBS Limit","IFC Limit"])

    agg_choice = st.selectbox("Aggregation for LAeq", ["None (raw)", "Hourly (LAeq,1h)", "Daily (LAeq,day)"], index=0)

    st.markdown("### Geo (optional)")
    map_col1, map_col2 = st.columns([2,1])
    with map_col1:
        mapbox_token = st.text_input("Mapbox Access Token (optional; leave blank to use OpenStreetMap)", value="", type="password")
    with map_col2:
        default_lat = st.number_input("Default Latitude (if point has none)", value=0.0, format="%.6f")
        default_lon = st.number_input("Default Longitude (if point has none)", value=0.0, format="%.6f")

    sections_for_report, any_valid = [], False
    overall_rows = []

    # ---------- SINGLE ----------
    if analysis_mode_n == "Single point":
        loc_name = st.text_input("Location Name", "Site A")
        col_lat, col_lon = st.columns(2)
        with col_lat:
            loc_lat = st.number_input("Latitude (optional)", value=default_lat, format="%.6f")
        with col_lon:
            loc_lon = st.number_input("Longitude (optional)", value=default_lon, format="%.6f")

        up_noise = st.file_uploader("Upload noise data (CSV/XLS/TXT)", type=["csv","xls","xlsx","txt"], key="noise_single")
        if up_noise:
            df_src = read_noise_generic(up_noise)
            if df_src is not None and not df_src.empty:
                st.subheader("Map Columns")
                cols = df_src.columns.tolist()
                guess_time = next((c for c in cols if "time" in c.lower() or "date" in c.lower()), None)
                guess_spl  = next((c for c in cols if "spl" in c.lower() or "dba" in c.lower() or c.lower() in ("laeq","leq")), None)
                col_time = st.selectbox("Select Date/Time column", ["(select)"] + cols,
                                        index=(0 if not guess_time else cols.index(guess_time)+1))
                col_spl  = st.selectbox("Select SPL (dBA) column", ["(select)"] + cols,
                                        index=(0 if not guess_spl else cols.index(guess_spl)+1))
                col_time = None if col_time == "(select)" else col_time
                col_spl  = None if col_spl  == "(select)" else col_spl
                df_norm = sanitize_mapping(df_src, col_time, col_spl, loc_name)
                if df_norm is not None:
                    # NEW: Per-point Date & Time-of-day filters
                    st.markdown("#### Time Filters")
                    min_d = df_norm["TIME"].min().date()
                    max_d = df_norm["TIME"].max().date()
                    date_range_sp = st.date_input("Date range", (min_d, max_d), key=f"dr_single_{loc_name}")
                    tcol1, tcol2 = st.columns(2)
                    with tcol1:
                        t_start = st.time_input("Start time", value=dt.time(0, 0), key=f"t0_single_{loc_name}")
                    with tcol2:
                        t_end   = st.time_input("End time",   value=dt.time(23, 59), key=f"t1_single_{loc_name}")

                    df_norm = apply_datetime_filters(df_norm, date_range_sp, t_start, t_end)
                    if df_norm.empty:
                        st.warning("No data after applying the time filters."); st.stop()

                    any_valid = True
                    metrics = compute_noise_metrics(df_norm, peak_threshold)
                    metrics_df = pd.DataFrame({
                        "Metric":["LAeq","L10","L50","L90","Lmin","Lmax","SEL","Ldn","Peak Events"],
                        "Value":[metrics["LAeq"],metrics["L10"],metrics["L50"],metrics["L90"],
                                 metrics["Lmin"],metrics["Lmax"],metrics["SEL"],metrics["Ldn"],metrics["PeakCount"]]
                    }).round(2)
                    st.subheader(f"Summary Noise Metrics — {loc_name}")
                    st.dataframe(metrics_df, use_container_width=True)

                    # Compliance
                    comp_df = compliance_summary(metrics_df, tbs_limit, ifc_limit)
                    st.subheader("Compliance Summary")
                    st.dataframe(comp_df, use_container_width=True)

                    # Raw time series
                    fig = build_plotly_noise_chart(df_norm, metrics, tbs_limit, ifc_limit, loc_name, show_overlays)
                    st.plotly_chart(fig, use_container_width=True)

                    # Aggregated LAeq
                    agg_df = pd.DataFrame()
                    agg_png = None
                    if agg_choice.startswith("Hourly"):
                        agg_df = resample_laeq(df_norm, "H"); freq_label = "1h"
                    elif agg_choice.startswith("Daily"):
                        agg_df = resample_laeq(df_norm, "D"); freq_label = "day"
                    else:
                        freq_label = ""
                    if not agg_df.empty:
                        fig_agg = build_plotly_agg_chart(agg_df, loc_name, tbs_limit, ifc_limit, freq_label)
                        if fig_agg is not None: st.plotly_chart(fig_agg, use_container_width=True)
                        agg_png = png_agg_for_report(agg_df, tbs_limit, ifc_limit)

                    # Heatmap
                    heat_png = None; heat_pivot = None
                    res = build_plotly_heatmap(df_norm, heat_threshold, loc_name)
                    if res is not None:
                        fig_heat, heat_pivot = res
                        st.plotly_chart(fig_heat, use_container_width=True)
                        heat_png = png_heatmap_for_report(heat_pivot)

                    # Hourly Distribution
                    st.markdown("### Hourly Distribution")
                    mcol1, mcol2 = st.columns(2)
                    with mcol1:
                        dist_measure = st.selectbox("Measure", ["SPL (raw)", "LAeq per hour"], index=0)
                    with mcol2:
                        dist_chart = st.selectbox("Chart", ["Box", "Violin"], index=0)
                    fig_dist, dist_png = build_hourly_distribution(df_norm, dist_measure, dist_chart, loc_name)
                    if fig_dist is not None:
                        st.plotly_chart(fig_dist, use_container_width=True)

                    # Peaks
                    peaks_df = metrics["Peaks"]
                    if not peaks_df.empty:
                        st.subheader("Peak Events"); st.dataframe(peaks_df.sort_values("Peak (dBA)", ascending=False).head(20), use_container_width=True)

                    # For report & excel
                    chart_png = noise_ts_plot_for_report(df_norm, metrics, tbs_limit, ifc_limit)
                    sections_for_report.append({
                        "name":loc_name,"metrics_df":metrics_df,"peaks_df":peaks_df,
                        "chart_png":chart_png,"agg_png":agg_png,"heat_png":heat_png,"dist_png":dist_png,
                        "agg_df":agg_df,"heat_pivot":heat_pivot
                    })
                    overall_rows.append({"Location": loc_name, "LAeq": metrics["LAeq"], "L10": metrics["L10"], "Lmax": metrics["Lmax"],
                                         "Exceeds_TBS": metrics["LAeq"] > tbs_limit, "Exceeds_IFC": metrics["LAeq"] > ifc_limit,
                                         "Lat": loc_lat, "Lon": loc_lon})
        else:
            st.info("Upload a file to begin.")

    # ---------- MULTI ----------
    else:
        uploads = st.file_uploader("Upload 2+ noise files (CSV/XLS/TXT)", type=["csv","xls","xlsx","txt"],
                                   accept_multiple_files=True, key="noise_multi")
        if uploads:
            for i, up in enumerate(uploads, start=1):
                df_src = read_noise_generic(up)
                with st.expander(f"Point {i} — {up.name}", expanded=True):
                    loc_name = st.text_input(f"Location Name #{i}", f"Site {i}")
                    cxy1, cxy2 = st.columns(2)
                    with cxy1:
                        loc_lat = st.number_input(f"Latitude #{i}", value=default_lat, format="%.6f", key=f"lat_{i}")
                    with cxy2:
                        loc_lon = st.number_input(f"Longitude #{i}", value=default_lon, format="%.6f", key=f"lon_{i}")
                    if df_src is None or df_src.empty:
                        st.warning("File unreadable or empty."); continue
                    cols = df_src.columns.tolist()
                    guess_time = next((c for c in cols if "time" in c.lower() or "date" in c.lower()), None)
                    guess_spl  = next((c for c in cols if "spl" in c.lower() or "dba" in c.lower() or c.lower() in ("laeq","leq")), None)
                    col_time = st.selectbox(f"Select Date/Time column #{i}", ["(select)"] + cols,
                                            index=(0 if not guess_time else cols.index(guess_time)+1))
                    col_spl  = st.selectbox(f"Select SPL (dBA) column #{i}", ["(select)"] + cols,
                                            index=(0 if not guess_spl else cols.index(guess_spl)+1))
                    col_time = None if col_time == "(select)" else col_time
                    col_spl  = None if col_spl  == "(select)" else col_spl

                    df_norm = sanitize_mapping(df_src, col_time, col_spl, loc_name)
                    if df_norm is None: continue

                    # NEW: Per-point Date & Time-of-day filters
                    st.markdown("**Time Filters**")
                    min_d = df_norm["TIME"].min().date()
                    max_d = df_norm["TIME"].max().date()
                    date_range_mp = st.date_input(f"Date range #{i}", (min_d, max_d), key=f"dr_multi_{i}")
                    tt1, tt2 = st.columns(2)
                    with tt1:
                        t_start = st.time_input(f"Start time #{i}", value=dt.time(0, 0), key=f"t0_multi_{i}")
                    with tt2:
                        t_end   = st.time_input(f"End time #{i}",   value=dt.time(23, 59), key=f"t1_multi_{i}")

                    df_norm = apply_datetime_filters(df_norm, date_range_mp, t_start, t_end)
                    if df_norm.empty:
                        st.warning("No data after applying the time filters."); continue

                    any_valid = True
                    metrics = compute_noise_metrics(df_norm, peak_threshold)
                    metrics_df = pd.DataFrame({
                        "Metric":["LAeq","L10","L50","L90","Lmin","Lmax","SEL","Ldn","Peak Events"],
                        "Value":[metrics["LAeq"],metrics["L10"],metrics["L50"],metrics["L90"],
                                 metrics["Lmin"],metrics["Lmax"],metrics["SEL"],metrics["Ldn"],metrics["PeakCount"]]
                    }).round(2)
                    st.dataframe(metrics_df, use_container_width=True)

                    # Compliance
                    comp_df = compliance_summary(metrics_df, tbs_limit, ifc_limit)
                    st.markdown("**Compliance Summary**")
                    st.dataframe(comp_df, use_container_width=True)

                    fig = build_plotly_noise_chart(df_norm, metrics, tbs_limit, ifc_limit, loc_name, show_overlays)
                    st.plotly_chart(fig, use_container_width=True)

                    # Aggregation
                    agg_df = pd.DataFrame(); agg_png = None
                    if agg_choice.startswith("Hourly"):
                        agg_df = resample_laeq(df_norm, "H"); freq_label = "1h"
                    elif agg_choice.startswith("Daily"):
                        agg_df = resample_laeq(df_norm, "D"); freq_label = "day"
                    else:
                        freq_label = ""
                    if not agg_df.empty:
                        fig_agg = build_plotly_agg_chart(agg_df, loc_name, tbs_limit, ifc_limit, freq_label)
                        if fig_agg is not None: st.plotly_chart(fig_agg, use_container_width=True)
                        agg_png = png_agg_for_report(agg_df, tbs_limit, ifc_limit)

                    # Heatmap
                    heat_png = None; heat_pivot = None
                    res = build_plotly_heatmap(df_norm, heat_threshold, loc_name)
                    if res is not None:
                        fig_heat, heat_pivot = res
                        st.plotly_chart(fig_heat, use_container_width=True)
                        heat_png = png_heatmap_for_report(heat_pivot)

                    # Hourly Distribution
                    mcol1, mcol2 = st.columns(2)
                    with mcol1:
                        dist_measure = st.selectbox(f"Measure #{i}", ["SPL (raw)", "LAeq per hour"], index=0, key=f"m_{i}")
                    with mcol2:
                        dist_chart = st.selectbox(f"Chart #{i}", ["Box", "Violin"], index=0, key=f"c_{i}")
                    fig_dist, dist_png = build_hourly_distribution(df_norm, dist_measure, dist_chart, loc_name)
                    if fig_dist is not None:
                        st.plotly_chart(fig_dist, use_container_width=True)

                    peaks_df = metrics["Peaks"]
                    if not peaks_df.empty:
                        st.markdown("**Peak Events (Top 20)**")
                        st.dataframe(peaks_df.sort_values("Peak (dBA)", ascending=False).head(20), use_container_width=True)

                    chart_png = noise_ts_plot_for_report(df_norm, metrics, tbs_limit, ifc_limit)
                    sections_for_report.append({"name":loc_name,"metrics_df":metrics_df,"peaks_df":peaks_df,
                                                "chart_png":chart_png,"agg_png":agg_png,"heat_png":heat_png,"dist_png":dist_png,
                                                "agg_df":agg_df,"heat_pivot":heat_pivot})
                    overall_rows.append({"Location": loc_name, "LAeq": metrics["LAeq"], "L10": metrics["L10"], "Lmax": metrics["Lmax"],
                                         "Exceeds_TBS": metrics["LAeq"] > tbs_limit, "Exceeds_IFC": metrics["LAeq"] > ifc_limit,
                                         "Lat": loc_lat, "Lon": loc_lon})
        else:
            st.info("Upload one or more files to begin.")

    # ---------- Overall summary ----------
    overall_df = pd.DataFrame(overall_rows) if len(overall_rows) else pd.DataFrame()
    if not overall_df.empty:
        st.markdown("## Overall Summary")
        st.dataframe(overall_df.sort_values("LAeq"), use_container_width=True)

    # ---------- Geo map ----------
    if not overall_df.empty:
        st.markdown("## Locations Map")
        fmap = folium.Map(location=[overall_df["Lat"].mean() if overall_df["Lat"].notna().any() else default_lat,
                                    overall_df["Lon"].mean() if overall_df["Lon"].notna().any() else default_lon],
                          zoom_start=6, control_scale=True, prefer_canvas=True, tiles=None)
        # Tiles
        if mapbox_token.strip():
            folium.TileLayer(
                tiles=f"https://api.mapbox.com/styles/v1/mapbox/streets-v11/tiles/{{z}}/{{x}}/{{y}}?access_token={mapbox_token.strip()}",
                attr="Mapbox", name="Mapbox Streets", overlay=False, control=True
            ).add_to(fmap)
        folium.TileLayer("OpenStreetMap", name="OpenStreetMap", control=True).add_to(fmap)
        folium.LayerControl(position="topright", collapsed=True).add_to(fmap)

        # Markers
        for row in overall_df.itertuples(index=False):
            popup = folium.Popup(f"<b>{row.Location}</b><br>LAeq: {row.LAeq:.1f} dBA<br>Lmax: {row.Lmax:.1f} dBA<br>"
                                 f"TBS exceed: {bool(row.Exceeds_TBS)}<br>IFC exceed: {bool(row.Exceeds_IFC)}",
                                 max_width=280)
            folium.CircleMarker(
                location=[row.Lat or default_lat, row.Lon or default_lon],
                radius=7, color="#2563eb", weight=1, fill=True,
                fill_color="#60a5fa", fill_opacity=0.8, popup=popup
            ).add_to(fmap)
        st_folium(fmap, height=520, use_container_width=True)

    # ---------- Report & Excel Export ----------
    with st.expander("⬇️ Export Noise Report (.docx) & Excel (.xlsx)", expanded=True):
        cexp1, cexp2 = st.columns(2)
        with cexp1:
            if any_valid and len(sections_for_report) > 0:
                docx_bytes = build_docx_noise_multi(
                    project_title_n, methodology_n, site_desc_n, report_date_n, company_logo_n,
                    sections_for_report, tbs_limit, ifc_limit
                )
                st.download_button(
                    "Download Noise Report (.docx)",
                    data=docx_bytes,
                    file_name=f"{project_title_n.replace(' ','_')}_Noise_Report.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                )
            else:
                st.info("Add at least one valid point (select Time & SPL columns) to enable report export.")
        with cexp2:
            if not overall_df.empty:
                xlsx_bytes = build_excel_summary(sections_for_report, overall_df)
                st.download_button(
                    "Download Excel Summary (.xlsx)",
                    data=xlsx_bytes,
                    file_name=f"{project_title_n.replace(' ','_')}_Noise_Summary.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
            else:
                st.info("Excel export available after at least one valid point.")


# -------------------- ABOUT --------------------
else:
    st.title("ℹ️ About ClanertX Platform")

    st.markdown("""
    **ClanertX** is a comprehensive environmental data analysis platform developed by 
    **Clanert Sustain Co. Ltd.** ([www.clanertsustain.co.tz](https://www.clanertsustain.co.tz)).

    It integrates advanced analytics, visualization, and reporting tools for environmental monitoring and sustainability research.
    The system combines meteorological, air quality, noise, and dispersion modeling into one unified analytical interface.

    ---
    ###  **Wind Rose Studio**
    - Analyze wind direction and speed frequency distributions.
    - Supports year, month, and hour filters.
    - Choose between *Blowing From* or *Blowing To* conventions.
    - Displays color-coded frequency sectors with a matching legend.
    - Optional **Resultant Vector** line and summary statistics.
    - Export to PNG or embed on interactive **Folium maps** with metadata and legends.

    ---
    ### **Visualization Module**
    - Generates interactive maps with **wind rose overlays**, project title, site info, and optional logo.
    - Live preview updates automatically when parameters are changed.
    - Export maps as self-contained **HTML** files for sharing or reports.

    ---
    ### **Air Quality Analysis**
    - Handles both **single-point** and **multi-point** data uploads.
    - Accepts any pollutant columns (e.g., PM₂.₅, PM₁₀, NO₂, SO₂, CO, CO₂, CH₄, TEMP, HUMIDITY, etc.).
    - Select specific **date and time ranges** for analysis.
    - Computes **AQI** (Air Quality Index) based on U.S. EPA standards.
    - Provides time-series, correlation matrices, and daily averages.
    - Exports automated **Word reports (DOCX)** with logo, tables, and visualizations.

    ---
    ###  **Noise Analysis**
    - Computes **LAeq, L10, L50, L90, Lmin, Lmax, SEL, and Ldn** from uploaded SPL data.
    - Flexible column mapping (e.g., SPL, Time, Date).
    - Compliance checks against **TBS** and **IFC** standards.
    - Interactive frequency spectrum and hourly box plots.
    - Multi-point analysis with comparative summaries.
    - Export full **DOCX report** including graphs and compliance tables.

    ---
    ###  **Gaussian Dispersion Modeling**
    - Implements a **2D Gaussian Plume Model** for pollutant dispersion.
    - Supports **single or multiple emission sources** (stack, vehicle, or aerial).
    - Uses **Pasquill–Gifford stability classes (A–F)** for σᵧ/σ_z estimation.
    - User can define source height, emission rate, wind speed, and direction.
    - Outputs are overlaid on interactive maps for spatial interpretation.

    ---
    ###  **Exports & Reports**
    - Download results as **Word (DOCX)**, **Excel**, **PNG**, or **interactive HTML** maps.
    - All modules integrate metadata: project title, receptors, methodology, and company branding.
    - Auto-generated summaries and formatted visuals ready for inclusion in professional reports.

    ---
    ### **Technical Manuals & Documentation**
    Full technical and theoretical manuals for all modules are available at:
    👉 [**ClanertX Technical Manuals Repository**](https://drive.google.com/drive/folders/1N6ORDJORVyHBp8mJIFCAtcENX9sty2l3)
    
    Trial Data (See Data Format and Sample of Data to Get you started)-(https://drive.google.com/drive/folders/1aAn6_8o19C8qqImi0sov48KoWmi7J2GD?dmr=1&ec=wgc-drive-hero-goto)

    These manuals include:
    - System architecture & equations (Wind Rose, AQI, Noise, Dispersion)
    - Theoretical basis and implementation details
    - Workflow diagrams and case study examples

    ---
    ### **Developed By**  
    Environmental Systems Developer – *Clanert Sustain Co. Ltd.*  
    [www.clanertsustain.co.tz](https://www.clanertsustain.co.tz)  
    Dar es Salaam, Tanzania
    """)

