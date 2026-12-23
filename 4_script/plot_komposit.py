"""Generator grafik Well Log Komposit (PNG) dari Excel (.xlsx/.xls), CSV, atau LAS.

Mendukung dua gaya tampilan:
1. 'classic' (gaya Tulageak 1): Gamma/SP/Caliper | Depth | Resistivity | Neutron/Density | Sonic/MudWgt | Permeability | Depth | Formation
2. 'full' (gaya 1_log_komposit): Classic + Vshale | Porosity | Water Saturation | Pay | Interval
"""
from __future__ import annotations

import io
import json
import re
from pathlib import Path
from typing import Any

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as ticker
import numpy as np
import pandas as pd

try:
    from .analisis_welllog import hitung, qc
except ImportError:
    from analisis_welllog import hitung, qc


ALIASES = {
    "DEPTH": ["DEPTH", "DEPT", "MD", "DEPTH_MD"],
    "GR": ["GR", "GAPI", "SGR", "GR_LOG"],
    "CALI": ["CALI", "CAL", "HCAL"],
    "SP": ["SP"],
    "BS": ["BS", "BITSIZE", "BIT_SIZE"],
    "RT": ["RT", "LLD", "ILD", "RDEP", "AT90", "RESD"],
    "LLS": ["LLS", "ILM", "MSFL", "AT10", "RESS"],
    "RHOB": ["RHOB", "RHOB_LOG", "RHOZ", "DEN"],
    "NPHI": ["NPHI", "TNPH", "NEU", "PHIN"],
    "DT": ["DT", "DT_LOG", "DTC", "AC"],
    "MUDWGT": ["MUDWGT", "MUDWT", "MW", "MUD_WGT"],
    "PERM": ["PERM", "K", "PERMEABILITY"],
    "VSH": ["VSH", "VSHALE"],
    "PHIT": ["PHIT"],
    "PHIE": ["PHIE"],
    "SW": ["SW_INDO", "SW", "SW_ARCHIE"],
    "PAY": ["PAY"],
    "RW": ["RW"],
}

CORE_ALIASES = {
    "DEPTH": ["DEPTH", "DEPTH CORE", "ORIGDEPTH", "MD"],
    "PORCORE": ["CPOR", "POR_CORE", "PORCORE", "POROSITAS CORE", "POROSITY"],
    "SW_CORE": ["SW", "SW_CORE", "SW CORE", "SWCORE"],
    "PERMCORE": ["CKHG", "CKHL", "PERMCORE", "PERM_CORE", "PERM CORE (MD)", "PERM", "K"],
    "RHOGCORE": ["CGD", "CGDV", "RHOGCORE", "RHOG_CORE", "DENSITAS BUTIR CORE", "RHOG"],
}


def _clean_col_name(col: Any) -> str:
    s = str(col).strip().upper()
    # Hapus satuan di dalam kurung di akhir nama kolom, misal "MD (M)" -> "MD", "GR (API)" -> "GR"
    return re.sub(r"\s*\([^)]*\)\s*$", "", s).strip()


def _normalize_df(df: pd.DataFrame, alias_map: dict[str, list[str]]) -> pd.DataFrame:
    df = df.copy()
    depth_cands = {c.upper() for c in alias_map.get("DEPTH", ["DEPTH"])}
    # If DEPTH is not in current columns, scan the first 10 rows to find the real header row
    cur_cols = [_clean_col_name(c) for c in df.columns]
    if not any(c in depth_cands for c in cur_cols):
        for r_idx in range(min(10, len(df))):
            row_vals = [_clean_col_name(v) for v in df.iloc[r_idx].tolist()]
            if any(v in depth_cands for v in row_vals):
                df.columns = row_vals
                df = df.iloc[r_idx + 1:].reset_index(drop=True)
                break
        else:
            df.columns = cur_cols
    else:
        df.columns = cur_cols

    # Drop unit row if row 0 is mostly non-numeric
    if len(df) > 1:
        first_row = pd.to_numeric(df.iloc[0], errors="coerce")
        if first_row.notna().sum() <= max(1, len(df.columns) // 4):
            df = df.iloc[1:].reset_index(drop=True)

    rename_dict = {}
    used_targets = set()
    for target, candidates in alias_map.items():
        for cand in candidates:
            if cand in df.columns and target not in used_targets:
                rename_dict[cand] = target
                used_targets.add(target)
                break
    df = df.rename(columns=rename_dict)
    for col in df.columns:
        if col in ("LITHOLOGY", "ZONA"):
            df[col] = df[col].astype(str).str.strip()
        else:
            df[col] = pd.to_numeric(df[col], errors="coerce")
    df = df.replace([-999, -999.25, -9999], np.nan)
    if "DEPTH" in df.columns:
        df = df.dropna(subset=["DEPTH"]).sort_values("DEPTH").reset_index(drop=True)
    return df


def load_well_data(
    file_bytes: bytes,
    filename: str,
    core_bytes: bytes | None = None,
    core_filename: str | None = None,
    sheet_name: str | None = None,
) -> tuple[pd.DataFrame, pd.DataFrame | None]:
    """Baca data sumur (.xlsx, .xls, .csv, .las) dan opsional data core."""
    ext = Path(filename).suffix.lower()
    core_df = None

    if ext in (".xlsx", ".xls"):
        xls = pd.ExcelFile(io.BytesIO(file_bytes))
        target_sheet = sheet_name if (sheet_name and sheet_name in xls.sheet_names) else (
            "Hitung" if "Hitung" in xls.sheet_names else xls.sheet_names[0]
        )
        raw = pd.read_excel(xls, sheet_name=target_sheet)
        df = _normalize_df(raw, ALIASES)
        if core_bytes is None and "Core" in xls.sheet_names:
            raw_core = pd.read_excel(xls, sheet_name="Core")
            core_df = _normalize_df(raw_core, CORE_ALIASES)
    elif ext == ".las":
        import lasio
        text = file_bytes.decode("utf-8", errors="ignore")
        las = lasio.read(io.StringIO(text))
        raw = las.df().reset_index()
        df = _normalize_df(raw, ALIASES)
    else:
        raw = pd.read_csv(io.BytesIO(file_bytes), skipinitialspace=True)
        df = _normalize_df(raw, ALIASES)

    if "DEPTH" not in df.columns:
        raise ValueError(f"Kolom DEPTH tidak ditemukan. Kolom tersedia: {list(df.columns)}")

    if core_bytes is not None and core_filename:
        cext = Path(core_filename).suffix.lower()
        if cext in (".xlsx", ".xls"):
            craw = pd.read_excel(io.BytesIO(core_bytes))
        else:
            craw = pd.read_csv(io.BytesIO(core_bytes), skipinitialspace=True)
        core_df = _normalize_df(craw, CORE_ALIASES)

    # Normalisasi NPHI & core % -> v/v jika terdeteksi dalam persen (> 1.5)
    if "NPHI" in df.columns and df["NPHI"].quantile(0.95) > 1.5:
        df["NPHI"] = df["NPHI"] / 100.0
    if core_df is not None:
        for c in ("PORCORE", "SW_CORE"):
            if c in core_df.columns and core_df[c].quantile(0.95) > 1.5:
                core_df[c] = core_df[c] / 100.0

    return df, core_df


def _ensure_petrophysics(df: pd.DataFrame, params: dict[str, Any]) -> pd.DataFrame:
    """Hitung VSH, PHIT, PHIE, SW, NET, PAY jika belum tersedia dan kurva dasar ada."""
    needed = {"GR", "RHOB", "NPHI", "RT", "CALI"}
    if not {"VSH", "PHIE", "SW"}.issubset(df.columns) and needed.issubset(df.columns):
        d_qc, _, _ = qc(df)
        d_calc = hitung(d_qc, params)
        d_calc["SW"] = d_calc["SW_INDO"]
        return d_calc
    return df


def _draw_header_box(
    ax: plt.Axes,
    title: str,
    curves: list[tuple[str, str, str, str, str]],
    y_top: float = 1.0,
) -> None:
    """Gambar header kotak standar di atas setiap track log.

    curves: list of (label, left_val, unit, right_val, color)
    """
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")

    # Border kotak header
    rect = plt.Rectangle((0, 0), 1, 1, fill=False, edgecolor="black", linewidth=0.9, clip_on=False)
    ax.add_patch(rect)

    # Judul track di bagian atas
    ax.text(0.5, 0.91, title, ha="center", va="top", fontsize=8.5, fontweight="bold", color="black")

    n = len(curves)
    if n == 0:
        return
    slot_h = 0.72 / max(n, 1)
    for idx, (label, lval, unit, rval, color) in enumerate(curves):
        y_line = 0.12 + idx * slot_h
        ax.plot([0.02, 0.98], [y_line + slot_h * 0.42, y_line + slot_h * 0.42], color=color, linewidth=1.3)
        ax.text(0.5, y_line + slot_h * 0.48, label, ha="center", va="bottom", fontsize=6.5, color="black")
        ax.text(0.03, y_line + slot_h * 0.02, lval, ha="left", va="bottom", fontsize=6.0, color="black")
        ax.text(0.5, y_line + slot_h * 0.02, unit, ha="center", va="bottom", fontsize=6.0, color="black")
        ax.text(0.97, y_line + slot_h * 0.02, rval, ha="right", va="bottom", fontsize=6.0, color="black")


def _style_log_ax(ax: plt.Axes, dmin: float, dmax: float, log_x: bool = False, y_nbins: int = 12) -> None:
    ax.set_ylim(dmax, dmin)
    ax.tick_params(axis="both", which="both", labelbottom=False, labelleft=False, length=0)
    ax.yaxis.set_major_locator(ticker.MaxNLocator(nbins=y_nbins))
    ax.yaxis.set_minor_locator(ticker.AutoMinorLocator(5))
    if log_x:
        ax.set_xscale("log")
        ax.xaxis.set_major_locator(ticker.LogLocator(base=10.0, numticks=10))
        ax.xaxis.set_minor_locator(ticker.LogLocator(base=10.0, subs=np.arange(2, 10) * 0.1, numticks=15))
        ax.grid(True, which="major", axis="x", color="#777777", linewidth=0.6)
        ax.grid(True, which="minor", axis="x", color="#cccccc", linewidth=0.35)
    else:
        ax.grid(True, which="major", axis="x", color="#999999", linewidth=0.5)
        ax.minorticks_on()
        ax.grid(True, which="minor", axis="x", color="#dddddd", linewidth=0.3)

    ax.grid(True, which="major", axis="y", color="#666666", linewidth=0.6)
    ax.grid(True, which="minor", axis="y", color="#cccccc", linewidth=0.3)
    for spine in ax.spines.values():
        spine.set_linewidth(0.85)
        spine.set_color("black")


def _style_depth_ax(ax: plt.Axes, dmin: float, dmax: float, unit: str, y_nbins: int = 12) -> None:
    ax.set_ylim(dmax, dmin)
    ax.set_xlim(0, 1)
    ax.set_xticks([])
    ax.yaxis.set_major_locator(ticker.MaxNLocator(nbins=y_nbins))
    ax.yaxis.set_minor_locator(ticker.AutoMinorLocator(5))
    ax.tick_params(axis="y", which="both", direction="in", pad=-22, labelsize=7.5, colors="black")
    for label in ax.get_yticklabels():
        label.set_horizontalalignment("center")
        label.set_bbox(dict(facecolor="white", edgecolor="none", pad=0.8))
    ax.grid(True, which="major", axis="y", color="#666666", linewidth=0.6)
    for spine in ax.spines.values():
        spine.set_linewidth(0.85)
        spine.set_color("black")


def render_composite_png(
    df: pd.DataFrame,
    core_df: pd.DataFrame | None = None,
    well_name: str = "Sumur 15/9-19 A",
    depth_unit: str = "m",
    layout: str = "classic",
    depth_min: float | None = None,
    depth_max: float | None = None,
    zones: list[list[Any]] | None = None,
    params: dict[str, Any] | None = None,
    dpi: int = 200,
) -> bytes:
    """Render composite well log PNG dan kembalikan bytes PNG."""
    default_param_path = Path(__file__).with_name("parameter.json")
    if params is None and default_param_path.exists():
        params = json.loads(default_param_path.read_text(encoding="utf-8"))
    elif params is None:
        params = {
            "zona": [], "gr_bersih": 15.8, "gr_serpih": 104.1,
            "rho_ma": 2.65, "rho_fl": 1.0, "rho_sh": 2.457,
            "a": 1.0, "m": 2.0, "n": 2.0, "rw": 0.02, "r_sh": 1.79,
            "cut_vsh": 0.4, "cut_phi": 0.1, "cut_sw": 0.5,
        }

    if zones is None:
        zones = params.get("zona", [])
    else:
        params = {**params, "zona": zones}

    df = _ensure_petrophysics(df, params)

    dmin = float(depth_min) if depth_min is not None else float(df["DEPTH"].min())
    dmax = float(depth_max) if depth_max is not None else float(df["DEPTH"].max())
    sub = df[(df["DEPTH"] >= dmin) & (df["DEPTH"] <= dmax)].copy()
    if sub.empty:
        raise ValueError(f"Tidak ada data pada rentang kedalaman {dmin} - {dmax}.")

    csub = None
    if core_df is not None and not core_df.empty and "DEPTH" in core_df.columns:
        csub = core_df[(core_df["DEPTH"] >= dmin) & (core_df["DEPTH"] <= dmax)].copy()

    if layout == "nontrack":
        return _render_nontrack_png(sub, csub, well_name, dmin, dmax, depth_unit, params, dpi)

    # Tinggi gambar dinamis mengikuti panjang kedalaman (mendukung hingga 20 km+)
    span_m = abs(dmax - dmin) * (0.3048 if depth_unit == "ft" else 1.0)
    fig_h = max(10.5, min(200.0, 4.0 + span_m / 120.0))
    effective_dpi = min(dpi, max(100, int(28000 / fig_h)))
    y_nbins = min(150, max(12, int(fig_h * 1.1)))

    # Tentukan konfigurasi track per layout
    layout_specs: dict[str, tuple[list[float], float]] = {
        "full": ([1.4, 0.55, 1.4, 1.5, 1.1, 1.3, 0.55, 1.0, 1.1, 1.1, 0.45, 1.15, 1.15], 18.7),
        "triple": ([1.7, 0.6, 1.7, 1.8, 1.3, 1.3], 10.6),
        "quad": ([1.55, 0.58, 1.55, 1.65, 1.45, 1.35, 1.25], 12.8),
        "cpi": ([1.45, 0.58, 1.2, 1.35, 1.35, 0.55, 1.25, 1.25], 12.0),
        "lithopet": ([1.45, 0.58, 2.0, 1.2, 1.65], 10.2),
        "geomech": ([1.55, 0.58, 1.45, 1.45, 1.35, 1.45, 1.25], 12.5),
        "quicklook": ([1.45, 0.58, 1.5, 1.65, 1.3, 0.55, 1.25], 11.4),
        "classic": ([1.55, 0.58, 1.55, 1.65, 1.45, 1.55, 0.58, 1.45, 1.25], 15.5),
    }
    widths, fig_w = layout_specs.get(layout, layout_specs["classic"])

    fig = plt.figure(figsize=(fig_w, fig_h), dpi=effective_dpi, facecolor="white")
    fig.suptitle(well_name, fontsize=16, fontweight="bold", y=1.0 - (0.30 / fig_h))

    header_in = 1.65
    body_in = max(8.0, fig_h - header_in - 1.3)
    gs = fig.add_gridspec(
        nrows=2,
        ncols=len(widths),
        height_ratios=[header_in, body_in],
        width_ratios=widths,
        hspace=0.0,
        wspace=0.0,
        left=0.025,
        right=0.975,
        top=1.0 - (0.75 / fig_h),
        bottom=0.55 / fig_h,
    )

    col = 0
    if layout == "cpi":
        col = _draw_track_gr_sp_cali(fig, gs, col, sub, dmin, dmax, y_nbins, gr_only=True)
        col = _draw_track_depth(fig, gs, col, dmin, dmax, depth_unit, y_nbins)
        col = _draw_track_vsh(fig, gs, col, sub, dmin, dmax, y_nbins)
        col = _draw_track_poro(fig, gs, col, sub, csub, dmin, dmax, y_nbins, include_phit=True)
        col = _draw_track_sw(fig, gs, col, sub, csub, dmin, dmax, y_nbins)
        col = _draw_track_pay(fig, gs, col, sub, dmin, dmax, y_nbins)
        col = _draw_track_zones(fig, gs, col, zones, dmin, dmax, "Interval / Formation")
        col = _draw_track_lithology(fig, gs, col, sub, dmin, dmax)
    elif layout == "lithopet":
        col = _draw_track_gr_sp_cali(fig, gs, col, sub, dmin, dmax, y_nbins, gr_only=True)
        col = _draw_track_depth(fig, gs, col, dmin, dmax, depth_unit, y_nbins)
        col = _draw_track_neu_den(fig, gs, col, sub, csub, dmin, dmax, y_nbins, crossover=True)
        col = _draw_track_vsh(fig, gs, col, sub, dmin, dmax, y_nbins)
        col = _draw_track_lithology(fig, gs, col, sub, dmin, dmax)
    elif layout == "geomech":
        col = _draw_track_washout(fig, gs, col, sub, dmin, dmax, y_nbins)
        col = _draw_track_depth(fig, gs, col, dmin, dmax, depth_unit, y_nbins)
        col = _draw_track_sonic_mw(fig, gs, col, sub, dmin, dmax, y_nbins, only_sonic=True)
        col = _draw_track_rhob_only(fig, gs, col, sub, dmin, dmax, y_nbins)
        col = _draw_track_mw_only(fig, gs, col, sub, dmin, dmax, y_nbins)
        col = _draw_track_res(fig, gs, col, sub, dmin, dmax, y_nbins, "#16a34a")
        col = _draw_track_lithology(fig, gs, col, sub, dmin, dmax)
    elif layout == "quicklook":
        col = _draw_track_gr_sp_cali(fig, gs, col, sub, dmin, dmax, y_nbins, gr_only=True)
        col = _draw_track_depth(fig, gs, col, dmin, dmax, depth_unit, y_nbins)
        col = _draw_track_res(fig, gs, col, sub, dmin, dmax, y_nbins, "#16a34a")
        col = _draw_track_neu_den(fig, gs, col, sub, csub, dmin, dmax, y_nbins, crossover=True)
        col = _draw_track_sw(fig, gs, col, sub, csub, dmin, dmax, y_nbins)
        col = _draw_track_pay(fig, gs, col, sub, dmin, dmax, y_nbins)
        col = _draw_track_lithology(fig, gs, col, sub, dmin, dmax)
    else:
        # classic, full, triple, quad
        col = _draw_track_gr_sp_cali(fig, gs, col, sub, dmin, dmax, y_nbins)
        col = _draw_track_depth(fig, gs, col, dmin, dmax, depth_unit, y_nbins)
        col = _draw_track_res(fig, gs, col, sub, dmin, dmax, y_nbins, "#16a34a" if layout == "full" else "#c026d3")
        col = _draw_track_neu_den(fig, gs, col, sub, csub, dmin, dmax, y_nbins)
        if layout == "quad":
            col = _draw_track_sonic_mw(fig, gs, col, sub, dmin, dmax, y_nbins, only_sonic=True)
        elif layout != "triple":
            col = _draw_track_sonic_mw(fig, gs, col, sub, dmin, dmax, y_nbins)
            col = _draw_track_perm(fig, gs, col, sub, csub, dmin, dmax, y_nbins)
            col = _draw_track_depth(fig, gs, col, dmin, dmax, depth_unit, y_nbins)
        if layout == "full":
            col = _draw_track_vsh(fig, gs, col, sub, dmin, dmax, y_nbins)
            col = _draw_track_poro(fig, gs, col, sub, csub, dmin, dmax, y_nbins)
            col = _draw_track_sw(fig, gs, col, sub, csub, dmin, dmax, y_nbins)
            col = _draw_track_pay(fig, gs, col, sub, dmin, dmax, y_nbins)
        col = _draw_track_zones(fig, gs, col, zones, dmin, dmax, "Interval / Formation" if layout == "full" else "General Eng.")
        col = _draw_track_lithology(fig, gs, col, sub, dmin, dmax)

    if layout in ("classic", "full", "triple", "quad", "lithopet", "quicklook"):
        from matplotlib.patches import Patch
        nd_handles = [
            Patch(facecolor="#fde047", edgecolor="#ca8a04", alpha=0.65, label="Kuning (Crossover RHOB < NPHI): Indikasi Gas / Batupasir Berpori"),
            Patch(facecolor="#bfdbfe", edgecolor="#2563eb", alpha=0.65, label="Biru Muda (Separasi NPHI < RHOB): Indikasi Serpih (Shale) / Batuan Rapat"),
        ]
        fig.legend(
            handles=nd_handles,
            loc="lower left",
            bbox_to_anchor=(0.025, 0.004),
            ncol=2,
            fontsize=8.0,
            frameon=True,
            facecolor="white",
            edgecolor="#94a3b8",
        )

    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=effective_dpi)
    plt.close(fig)
    buf.seek(0)
    return buf.getvalue()


def _draw_track_gr_sp_cali(fig, gs, col: int, sub: pd.DataFrame, dmin: float, dmax: float, y_nbins: int, gr_only: bool = False) -> int:
    ax_h = fig.add_subplot(gs[0, col])
    ax = fig.add_subplot(gs[1, col])
    _style_log_ax(ax, dmin, dmax, y_nbins=y_nbins)
    t1_curves = []
    if not gr_only:
        if "SP" in sub and sub["SP"].notna().any():
            ax_sp = ax.twiny()
            ax_sp.set_xlim(-160, 40); ax_sp.axis("off")
            ax_sp.plot(sub["SP"], sub["DEPTH"], color="black", linewidth=0.65)
            t1_curves.append(("Spontaneous Potential (SP)", "-160", "(mV)", "40", "black"))
        if "CALI" in sub and sub["CALI"].notna().any():
            ax_cal = ax.twiny()
            ax_cal.set_xlim(0, 30); ax_cal.axis("off")
            ax_cal.plot(sub["CALI"], sub["DEPTH"], color="#1f4ed8", linewidth=0.65)
            t1_curves.append(("Caliper (CALI)", "0", "(in)", "30", "#1f4ed8"))
    if "GR" in sub and sub["GR"].notna().any():
        ax_gr = ax.twiny()
        ax_gr.set_xlim(0, 200); ax_gr.axis("off")
        ax_gr.plot(sub["GR"], sub["DEPTH"], color="#dc2626", linewidth=0.7)
        t1_curves.append(("Gamma Ray (GR)", "0", "(GAPI)", "200", "#dc2626"))
    if not gr_only and "BS" in sub and sub["BS"].notna().any():
        ax_bs = ax.twiny()
        ax_bs.set_xlim(0, 30); ax_bs.axis("off")
        ax_bs.plot(sub["BS"], sub["DEPTH"], color="#7c2d12", linewidth=0.6, linestyle="--")
        t1_curves.append(("BitSize", "0", "(in)", "30", "#7c2d12"))
    ax.set_xlim(0, 200)
    _draw_header_box(ax_h, "Gamma Ray" if gr_only else "Gamma, SP, Caliper", t1_curves)
    return col + 1


def _draw_track_washout(fig, gs, col: int, sub: pd.DataFrame, dmin: float, dmax: float, y_nbins: int) -> int:
    ax_h = fig.add_subplot(gs[0, col])
    ax = fig.add_subplot(gs[1, col])
    _style_log_ax(ax, dmin, dmax, y_nbins=y_nbins)
    ax.set_xlim(0, 30)
    curves = []
    if "CALI" in sub and sub["CALI"].notna().any():
        ax.plot(sub["CALI"], sub["DEPTH"], color="#1f4ed8", linewidth=0.75)
        curves.append(("Caliper (CALI)", "0", "(in)", "30", "#1f4ed8"))
    if "BS" in sub and sub["BS"].notna().any():
        ax.plot(sub["BS"], sub["DEPTH"], color="#7c2d12", linewidth=0.7, linestyle="--")
        curves.append(("BitSize (BS)", "0", "(in)", "30", "#7c2d12"))
        if "CALI" in sub and sub["CALI"].notna().any():
            ax.fill_betweenx(sub["DEPTH"], sub["BS"], sub["CALI"], where=sub["CALI"] > sub["BS"], color="#fca5a5", alpha=0.45)
    _draw_header_box(ax_h, "Caliper / BitSize", curves)
    return col + 1


def _draw_track_depth(fig, gs, col: int, dmin: float, dmax: float, depth_unit: str, y_nbins: int) -> int:
    ax_dh = fig.add_subplot(gs[0, col])
    ax_d = fig.add_subplot(gs[1, col])
    _style_depth_ax(ax_d, dmin, dmax, depth_unit, y_nbins=y_nbins)
    ax_dh.set_xlim(0, 1); ax_dh.set_ylim(0, 1); ax_dh.axis("off")
    ax_dh.add_patch(plt.Rectangle((0, 0), 1, 1, fill=False, edgecolor="black", linewidth=0.9))
    ax_dh.text(0.5, 0.5, f"M. DEPTH ({depth_unit})", ha="center", va="center", rotation=270, fontsize=8.5, fontweight="bold")
    return col + 1


def _draw_track_res(fig, gs, col: int, sub: pd.DataFrame, dmin: float, dmax: float, y_nbins: int, rt_color: str) -> int:
    ax_h = fig.add_subplot(gs[0, col])
    ax = fig.add_subplot(gs[1, col])
    _style_log_ax(ax, dmin, dmax, log_x=True, y_nbins=y_nbins)
    ax.set_xlim(0.2, 2000)
    curves = []
    if "RT" in sub and sub["RT"].notna().any():
        ax.plot(sub["RT"].clip(0.2, 2000), sub["DEPTH"], color=rt_color, linewidth=0.75)
        curves.append(("Deep Resistivity (RT)", "0.2", "(ohmm)", "2000", rt_color))
    if "LLS" in sub and sub["LLS"].notna().any():
        ax.plot(sub["LLS"].clip(0.2, 2000), sub["DEPTH"], color="#22c55e", linewidth=0.65)
        curves.append(("Shallow Laterolog (LLS)", "0.2", "(ohmm)", "2000", "#22c55e"))
    _draw_header_box(ax_h, "Resistivity", curves)
    return col + 1


def _draw_track_neu_den(fig, gs, col: int, sub: pd.DataFrame, csub: pd.DataFrame | None, dmin: float, dmax: float, y_nbins: int, crossover: bool = True) -> int:
    ax_h = fig.add_subplot(gs[0, col])
    ax = fig.add_subplot(gs[1, col])
    _style_log_ax(ax, dmin, dmax, y_nbins=y_nbins)
    ax.set_xlim(1.65, 2.9)
    curves = []
    if "RHOB" in sub and sub["RHOB"].notna().any():
        ax.plot(sub["RHOB"], sub["DEPTH"], color="#dc2626", linewidth=0.7)
        curves.append(("Bulk Density (RHOB)", "1.65", "(g/cc)", "2.9", "#dc2626"))
    if "NPHI" in sub and sub["NPHI"].notna().any():
        ax_n = ax.twiny()
        ax_n.set_xlim(0.6, -0.15); ax_n.axis("off")
        ax_n.plot(sub["NPHI"], sub["DEPTH"], color="#1d4ed8", linewidth=0.65)
        curves.append(("Neutron (NPHI)", "0.6", "(v/v)", "-0.15", "#1d4ed8"))
        if crossover and "RHOB" in sub and sub["RHOB"].notna().any():
            # Map NPHI (0.6..-0.15) ke skala RHOB (1.65..2.9) untuk shading crossover
            nphi_mapped = 1.65 + (0.6 - sub["NPHI"]) / (0.6 - (-0.15)) * (2.9 - 1.65)
            # Kuning: RHOB (merah) di kiri NPHI (biru) -> indikasi gas / batupasir berpori (crossover)
            ax.fill_betweenx(sub["DEPTH"], sub["RHOB"], nphi_mapped, where=sub["RHOB"] < nphi_mapped, color="#fde047", alpha=0.45)
            # Biru: NPHI (biru) di kiri RHOB (merah) -> indikasi serpih / batuan rapat
            ax.fill_betweenx(sub["DEPTH"], sub["RHOB"], nphi_mapped, where=sub["RHOB"] >= nphi_mapped, color="#bfdbfe", alpha=0.35)
    if csub is not None and "PORCORE" in csub and csub["PORCORE"].notna().any():
        ax_pc = ax.twiny()
        ax_pc.set_xlim(0.6, -0.15); ax_pc.axis("off")
        ax_pc.scatter(csub["PORCORE"], csub["DEPTH"], s=9, facecolors="none", edgecolors="#06b6d4", linewidths=0.7)
        curves.append(("PORCORE", "0.6", "(v/v)", "-0.15", "#06b6d4"))
    if csub is not None and "RHOGCORE" in csub and csub["RHOGCORE"].notna().any():
        ax_rc = ax.twiny()
        ax_rc.set_xlim(1.65, 2.9); ax_rc.axis("off")
        ax_rc.scatter(csub["RHOGCORE"], csub["DEPTH"], s=9, marker="x", color="#7f1d1d", linewidths=0.7)
        curves.append(("RHOGCORE", "1.65", "(g/cc)", "2.9", "#7f1d1d"))
    _draw_header_box(ax_h, "Neutron-Density Crossover" if crossover else "Neutron, Density", curves)
    return col + 1


def _draw_track_sonic_mw(fig, gs, col: int, sub: pd.DataFrame, dmin: float, dmax: float, y_nbins: int, only_sonic: bool = False) -> int:
    ax_h = fig.add_subplot(gs[0, col])
    ax = fig.add_subplot(gs[1, col])
    _style_log_ax(ax, dmin, dmax, y_nbins=y_nbins)
    ax.set_xlim(200, 40)
    curves = []
    if "DT" in sub and sub["DT"].notna().any():
        ax.plot(sub["DT"], sub["DEPTH"], color="#1d4ed8", linewidth=0.65)
        curves.append(("Sonic (DT)", "200", "(us/ft)", "40", "#1d4ed8"))
    if not only_sonic and "MUDWGT" in sub and sub["MUDWGT"].notna().any():
        ax_mw = ax.twiny()
        ax_mw.set_xlim(8, 18); ax_mw.axis("off")
        ax_mw.plot(sub["MUDWGT"], sub["DEPTH"], color="#7f1d1d", linewidth=0.65)
        curves.append(("MudWgt", "8", "", "18", "#7f1d1d"))
    title = "Sonic (DT)" if only_sonic else ("Sonic, Mud Weight" if "MUDWGT" in sub else "Sonic")
    _draw_header_box(ax_h, title, curves)
    return col + 1


def _draw_track_rhob_only(fig, gs, col: int, sub: pd.DataFrame, dmin: float, dmax: float, y_nbins: int) -> int:
    ax_h = fig.add_subplot(gs[0, col])
    ax = fig.add_subplot(gs[1, col])
    _style_log_ax(ax, dmin, dmax, y_nbins=y_nbins)
    ax.set_xlim(1.65, 2.9)
    curves = []
    if "RHOB" in sub and sub["RHOB"].notna().any():
        ax.plot(sub["RHOB"], sub["DEPTH"], color="#dc2626", linewidth=0.7)
        curves.append(("Bulk Density (RHOB)", "1.65", "(g/cc)", "2.9", "#dc2626"))
    _draw_header_box(ax_h, "Overburden Density", curves)
    return col + 1


def _draw_track_mw_only(fig, gs, col: int, sub: pd.DataFrame, dmin: float, dmax: float, y_nbins: int) -> int:
    ax_h = fig.add_subplot(gs[0, col])
    ax = fig.add_subplot(gs[1, col])
    _style_log_ax(ax, dmin, dmax, y_nbins=y_nbins)
    ax.set_xlim(8, 18)
    curves = []
    if "MUDWGT" in sub and sub["MUDWGT"].notna().any():
        ax.plot(sub["MUDWGT"], sub["DEPTH"], color="#7f1d1d", linewidth=0.75)
        curves.append(("Mud Weight", "8", "(ppg)", "18", "#7f1d1d"))
    _draw_header_box(ax_h, "Mud Weight", curves)
    return col + 1


def _draw_track_perm(fig, gs, col: int, sub: pd.DataFrame, csub: pd.DataFrame | None, dmin: float, dmax: float, y_nbins: int) -> int:
    ax_h = fig.add_subplot(gs[0, col])
    ax = fig.add_subplot(gs[1, col])
    _style_log_ax(ax, dmin, dmax, log_x=True, y_nbins=y_nbins)
    ax.set_xlim(20000, 0.2)
    curves = []
    if "PERM" in sub and sub["PERM"].notna().any():
        ax.plot(sub["PERM"].clip(0.2, 20000), sub["DEPTH"], color="#0f766e", linewidth=0.7)
        curves.append(("Permeability", "20000", "(mD)", "0.2", "#0f766e"))
    if csub is not None and "PERMCORE" in csub and csub["PERMCORE"].notna().any():
        ax.scatter(csub["PERMCORE"].clip(0.2, 20000), csub["DEPTH"], s=10, facecolors="none", edgecolors="#1d4ed8", linewidths=0.7)
        curves.append(("PERMCORE", "20000", "(mD)", "0.2", "#1d4ed8"))
    _draw_header_box(ax_h, "Permeability", curves)
    return col + 1


def _draw_track_vsh(fig, gs, col: int, sub: pd.DataFrame, dmin: float, dmax: float, y_nbins: int) -> int:
    ax_h = fig.add_subplot(gs[0, col]); ax = fig.add_subplot(gs[1, col])
    _style_log_ax(ax, dmin, dmax, y_nbins=y_nbins); ax.set_xlim(0, 1)
    if "VSH" in sub and sub["VSH"].notna().any():
        ax.plot(sub["VSH"], sub["DEPTH"], color="#854d0e", linewidth=0.7)
        ax.fill_betweenx(sub["DEPTH"], 0, sub["VSH"].clip(0, 1), color="#d6d3d1", alpha=0.45)
    _draw_header_box(ax_h, "Vshale", [("Vshale", "0", "(v/v)", "1", "#854d0e")])
    return col + 1


def _draw_track_poro(fig, gs, col: int, sub: pd.DataFrame, csub: pd.DataFrame | None, dmin: float, dmax: float, y_nbins: int, include_phit: bool = False) -> int:
    ax_h = fig.add_subplot(gs[0, col]); ax = fig.add_subplot(gs[1, col])
    _style_log_ax(ax, dmin, dmax, y_nbins=y_nbins); ax.set_xlim(0.4, 0)
    curves = []
    if include_phit and "PHIT" in sub and sub["PHIT"].notna().any():
        ax.plot(sub["PHIT"], sub["DEPTH"], color="#94a3b8", linewidth=0.65, linestyle="--")
        curves.append(("PHIT", "0.4", "(v/v)", "0", "#94a3b8"))
    if "PHIE" in sub and sub["PHIE"].notna().any():
        ax.plot(sub["PHIE"], sub["DEPTH"], color="#dc2626", linewidth=0.7)
        curves.append(("PHIE", "0.4", "(v/v)", "0", "#dc2626"))
    if csub is not None and "PORCORE" in csub and csub["PORCORE"].notna().any():
        ax.scatter(csub["PORCORE"], csub["DEPTH"], s=9, facecolors="none", edgecolors="#06b6d4", linewidths=0.7)
        curves.append(("PORCORE", "0.4", "(v/v)", "0", "#06b6d4"))
    _draw_header_box(ax_h, "Porosity", curves)
    return col + 1


def _draw_track_sw(fig, gs, col: int, sub: pd.DataFrame, csub: pd.DataFrame | None, dmin: float, dmax: float, y_nbins: int) -> int:
    ax_h = fig.add_subplot(gs[0, col]); ax = fig.add_subplot(gs[1, col])
    _style_log_ax(ax, dmin, dmax, y_nbins=y_nbins); ax.set_xlim(1, 0)
    curves = []
    if "SW" in sub and sub["SW"].notna().any():
        ax.plot(sub["SW"], sub["DEPTH"], color="#1d4ed8", linewidth=0.7)
        curves.append(("Sw Indonesia", "1", "(v/v)", "0", "#1d4ed8"))
    if csub is not None and "SW_CORE" in csub and csub["SW_CORE"].notna().any():
        ax.scatter(csub["SW_CORE"], csub["DEPTH"], s=9, facecolors="none", edgecolors="#0f172a", linewidths=0.7)
        curves.append(("Sw core", "1", "(v/v)", "0", "#0f172a"))
    _draw_header_box(ax_h, "Water Saturation", curves)
    return col + 1


def _draw_track_pay(fig, gs, col: int, sub: pd.DataFrame, dmin: float, dmax: float, y_nbins: int) -> int:
    ax_h = fig.add_subplot(gs[0, col]); ax = fig.add_subplot(gs[1, col])
    _style_log_ax(ax, dmin, dmax, y_nbins=y_nbins); ax.set_xlim(0, 1)
    if "PAY" in sub and sub["PAY"].notna().any():
        ax.fill_betweenx(sub["DEPTH"], 0, sub["PAY"], color="#15803d", step="mid")
    _draw_header_box(ax_h, "Pay", [("Pay", "0", "(0/1)", "1", "#15803d")])
    return col + 1


def _draw_track_zones(fig, gs, col: int, zones: list[list[Any]], dmin: float, dmax: float, title: str) -> int:
    ax_h = fig.add_subplot(gs[0, col])
    ax = fig.add_subplot(gs[1, col])
    ax.set_ylim(dmax, dmin); ax.set_xlim(0, 1); ax.set_xticks([]); ax.set_yticks([])
    for spine in ax.spines.values():
        spine.set_linewidth(0.85); spine.set_color("black")
    ax_h.set_xlim(0, 1); ax_h.set_ylim(0, 1); ax_h.axis("off")
    ax_h.add_patch(plt.Rectangle((0, 0), 1, 1, fill=False, edgecolor="black", linewidth=0.9))
    ax_h.text(0.5, 0.5, title, ha="center", va="center", rotation=270, fontsize=8.5, fontweight="bold")
    for z in zones:
        if len(z) >= 3:
            name, top_d, bot_d = str(z[0]), float(z[1]), float(z[2])
            if bot_d < dmin or top_d > dmax:
                continue
            t_clip = max(top_d, dmin); b_clip = min(bot_d, dmax)
            ax.axhline(t_clip, color="black", linewidth=0.9)
            ax.axhline(b_clip, color="black", linewidth=0.9)
            ax.text(0.5, (t_clip + b_clip) / 2, name, ha="center", va="center", fontsize=8, fontweight="bold")
    return col + 1


def _lith_style(name: str) -> tuple[str, str]:
    low = name.lower()
    if "silty" in low or "shaly" in low or "silt" in low:
        return ("#eab308", ".-")
    if "sand" in low:
        return ("#fde047", "..")
    if "shale" in low or "clay" in low or "mud" in low:
        return ("#9ca3af", "--")
    if "lime" in low or "carb" in low or "chalk" in low:
        return ("#60a5fa", "++")
    if "dolo" in low:
        return ("#93c5fd", "//")
    if "coal" in low:
        return ("#374151", "xx")
    if "salt" in low or "anhyd" in low or "evap" in low:
        return ("#f472b6", "vv")
    palette = ["#a78bfa", "#34d399", "#fb923c", "#f87171", "#38bdf8"]
    return (palette[abs(hash(low)) % len(palette)], "//")


def _extract_lith_series(sub: pd.DataFrame) -> pd.Series | None:
    if "LITHOLOGY" in sub.columns:
        s_raw = sub["LITHOLOGY"].replace({"nan": "", "None": "", "NONE": "", "NAN": ""}).fillna("").astype(str).str.strip()
        if (s_raw != "").any():
            return s_raw
    if "VSH" in sub.columns and sub["VSH"].notna().any():
        return pd.Series(
            np.where(
                sub["VSH"].isna(), "",
                np.where(sub["VSH"] >= 0.6, "Shale", np.where(sub["VSH"] >= 0.3, "Silty sandstone", "Sandstone")),
            ),
            index=sub.index,
        )
    return None


def _draw_track_lithology(fig, gs, col: int, sub: pd.DataFrame, dmin: float, dmax: float) -> int:
    ax_lh = fig.add_subplot(gs[0, col])
    ax_l = fig.add_subplot(gs[1, col])
    ax_l.set_ylim(dmax, dmin); ax_l.set_xlim(0, 1); ax_l.set_xticks([]); ax_l.set_yticks([])
    for spine in ax_l.spines.values():
        spine.set_linewidth(0.85); spine.set_color("black")
    ax_lh.set_xlim(0, 1); ax_lh.set_ylim(0, 1); ax_lh.axis("off")
    ax_lh.add_patch(plt.Rectangle((0, 0), 1, 1, fill=False, edgecolor="black", linewidth=0.9))
    ax_lh.text(0.5, 0.91, "Lithology", ha="center", va="top", fontsize=8.5, fontweight="bold", color="black")

    lith_series = _extract_lith_series(sub)
    if lith_series is not None:
        depths = sub["DEPTH"].to_numpy()
        lith_vals = lith_series.to_numpy()
        blocks: list[tuple[str, float, float]] = []
        cur_val = lith_vals[0]; cur_start = float(depths[0])
        for i in range(1, len(depths)):
            if lith_vals[i] != cur_val:
                mid_d = 0.5 * (float(depths[i - 1]) + float(depths[i]))
                if cur_val:
                    blocks.append((cur_val, cur_start, mid_d))
                cur_val = lith_vals[i]; cur_start = mid_d
        if cur_val:
            blocks.append((cur_val, cur_start, float(depths[-1])))

        total_span = max(abs(dmax - dmin), 1e-6)
        seen_liths: list[str] = []
        for lname, t_d, b_d in blocks:
            if lname not in seen_liths:
                seen_liths.append(lname)
            fcol, fhat = _lith_style(lname)
            ax_l.add_patch(plt.Rectangle((0, t_d), 1, b_d - t_d, facecolor=fcol, edgecolor="#333333", linewidth=0.35, hatch=fhat))
            if abs(b_d - t_d) / total_span >= 0.03:
                ax_l.text(
                    0.5, 0.5 * (t_d + b_d), lname,
                    ha="center", va="center", fontsize=6.5, fontweight="bold", color="black",
                    bbox=dict(facecolor="white", alpha=0.82, edgecolor="none", pad=0.8),
                )
        if seen_liths:
            max_leg = min(len(seen_liths), 6)
            step_y = 0.72 / max_leg
            for idx_l, lname in enumerate(seen_liths[:max_leg]):
                y_pos = 0.74 - idx_l * step_y
                fcol, fhat = _lith_style(lname)
                ax_lh.add_patch(plt.Rectangle((0.05, y_pos - step_y * 0.55), 0.22, step_y * 0.65, facecolor=fcol, edgecolor="black", linewidth=0.5, hatch=fhat))
                short_name = lname if len(lname) <= 14 else lname[:12] + ".."
                ax_lh.text(0.31, y_pos - step_y * 0.22, short_name, ha="left", va="center", fontsize=6.0, color="black")
    return col + 1


def _render_nontrack_png(
    sub: pd.DataFrame,
    csub: pd.DataFrame | None,
    well_name: str,
    dmin: float,
    dmax: float,
    depth_unit: str,
    params: dict[str, Any],
    dpi: int,
) -> bytes:
    """Render Plot Non-Track (Crossplot Neutron-Density, Pickett Plot, Histogram, & Proporsi Litologi)."""
    fig, axes = plt.subplots(2, 2, figsize=(13.5, 10.0), dpi=dpi, facecolor="white")
    fig.suptitle(f"{well_name} — Plot Non-Track ({dmin:.1f}–{dmax:.1f} {depth_unit})", fontsize=14, fontweight="bold")

    # 1. Neutron-Density Crossplot
    ax1 = axes[0, 0]
    if "NPHI" in sub and "RHOB" in sub and sub["NPHI"].notna().any() and sub["RHOB"].notna().any():
        c_val = sub["GR"] if ("GR" in sub and sub["GR"].notna().any()) else sub["DEPTH"]
        sc1 = ax1.scatter(sub["NPHI"], sub["RHOB"], c=c_val, cmap="turbo", s=14, alpha=0.75, edgecolors="none")
        fig.colorbar(sc1, ax=ax1, label="GR (API)" if "GR" in sub else f"Depth ({depth_unit})", pad=0.02)
        ax1.set_xlim(-0.05, 0.55)
        ax1.set_ylim(2.95, 1.85)
        ax1.set_xlabel("NPHI (v/v)")
        ax1.set_ylabel("RHOB (g/cc)")
        ax1.grid(True, linestyle="--", alpha=0.4)
    else:
        ax1.text(0.5, 0.5, "Data NPHI / RHOB tidak tersedia", ha="center", va="center", transform=ax1.transAxes)
    ax1.set_title("Neutron–Density Crossplot", fontweight="bold")

    # 2. Pickett Plot (log PHIE vs log RT)
    ax2 = axes[0, 1]
    por_col = "PHIE" if ("PHIE" in sub and sub["PHIE"].notna().any()) else ("PHIT" if ("PHIT" in sub and sub["PHIT"].notna().any()) else None)
    if por_col and "RT" in sub and sub["RT"].notna().any():
        valid = (sub[por_col] > 0.01) & (sub["RT"] > 0.05)
        if valid.any():
            c_sw = sub.loc[valid, "SW"] if ("SW" in sub and sub["SW"].notna().any()) else sub.loc[valid, "DEPTH"]
            sc2 = ax2.scatter(sub.loc[valid, por_col], sub.loc[valid, "RT"], c=c_sw, cmap="coolwarm_r", s=14, alpha=0.75, edgecolors="none")
            fig.colorbar(sc2, ax=ax2, label="Sw (v/v)" if "SW" in sub else f"Depth ({depth_unit})", pad=0.02)
            phi_line = np.logspace(np.log10(0.02), np.log10(0.45), 50)
            a_val = float(params.get("a", 1.0)); m_val = float(params.get("m", 2.0)); n_val = float(params.get("n", 2.0)); rw_val = float(params.get("rw", 0.02))
            for sw_ref, ls in [(1.0, "-"), (0.5, "--"), (0.25, ":")]:
                rt_line = (a_val * rw_val) / ((phi_line ** m_val) * (sw_ref ** n_val))
                ax2.plot(phi_line, rt_line, linestyle=ls, linewidth=1.1, color="black", label=f"Sw={int(sw_ref*100)}%")
            ax2.legend(fontsize=8, loc="upper right")
        ax2.set_xscale("log"); ax2.set_yscale("log")
        ax2.set_xlim(0.02, 0.5); ax2.set_ylim(0.1, 2000)
        ax2.set_xlabel(f"{por_col} (v/v)")
        ax2.set_ylabel("RT (ohm.m)")
        ax2.grid(True, which="both", linestyle="--", alpha=0.35)
    else:
        ax2.text(0.5, 0.5, "Data Porositas / RT tidak tersedia", ha="center", va="center", transform=ax2.transAxes)
    ax2.set_title("Pickett Plot (Archie Iso-Sw)", fontweight="bold")

    # 3. Distribusi GR & PHIE
    ax3 = axes[1, 0]
    if "GR" in sub and sub["GR"].notna().any():
        ax3.hist(sub["GR"].dropna(), bins=30, color="#ef4444", alpha=0.65, edgecolor="black", linewidth=0.5, label="GR (API)")
        ax3.set_xlabel("Gamma Ray (API)")
        ax3.set_ylabel("Jumlah Sampel")
        ax3.grid(True, linestyle="--", alpha=0.4)
        ax3.legend(loc="upper right", fontsize=8)
    else:
        ax3.text(0.5, 0.5, "Data GR tidak tersedia", ha="center", va="center", transform=ax3.transAxes)
    ax3.set_title("Distribusi Gamma Ray", fontweight="bold")

    # 4. Proporsi Litologi & Ringkasan Net Pay
    ax4 = axes[1, 1]
    lith_s = _extract_lith_series(sub)
    if lith_s is not None:
        vc = lith_s[lith_s != ""].value_counts(normalize=True) * 100.0
        if not vc.empty:
            colors = [_lith_style(k)[0] for k in vc.index]
            bars = ax4.barh(vc.index, vc.values, color=colors, edgecolor="black", linewidth=0.7)
            ax4.invert_yaxis()
            ax4.set_xlim(0, max(100, vc.max() * 1.15))
            ax4.set_xlabel("Persentase (%)")
            for bar, val in zip(bars, vc.values):
                ax4.text(val + 1.2, bar.get_y() + bar.get_height() / 2, f"{val:.1f}%", va="center", fontsize=8.5, fontweight="bold")
            ax4.grid(True, axis="x", linestyle="--", alpha=0.4)
    if "PAY" in sub and sub["PAY"].notna().any():
        net_pct = float((sub["PAY"] > 0).mean() * 100.0)
        ax4.set_title(f"Proporsi Litologi (Net Pay: {net_pct:.1f}%)", fontweight="bold")
    else:
        ax4.set_title("Proporsi Litologi", fontweight="bold")

    fig.tight_layout(rect=[0, 0, 1, 0.95])
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi)
    plt.close(fig)
    buf.seek(0)
    return buf.getvalue()


def _prepare_sub_df(
    df: pd.DataFrame,
    zones: list[list[Any]] | None = None,
    params: dict[str, Any] | None = None,
    depth_min: float | None = None,
    depth_max: float | None = None,
) -> tuple[pd.DataFrame, list[list[Any]], dict[str, Any], float, float]:
    default_param_path = Path(__file__).with_name("parameter.json")
    if params is None and default_param_path.exists():
        params = json.loads(default_param_path.read_text(encoding="utf-8"))
    elif params is None:
        params = {
            "zona": [], "gr_bersih": 15.8, "gr_serpih": 104.1,
            "rho_ma": 2.65, "rho_fl": 1.0, "rho_sh": 2.457,
            "a": 1.0, "m": 2.0, "n": 2.0, "rw": 0.02, "r_sh": 1.79,
            "cut_vsh": 0.4, "cut_phi": 0.1, "cut_sw": 0.5,
        }
    if zones is None:
        zones = params.get("zona", [])
    else:
        params = {**params, "zona": zones}
    df_calc = _ensure_petrophysics(df, params)
    dmin = float(depth_min) if depth_min is not None else float(df_calc["DEPTH"].min())
    dmax = float(depth_max) if depth_max is not None else float(df_calc["DEPTH"].max())
    sub = df_calc[(df_calc["DEPTH"] >= dmin) & (df_calc["DEPTH"] <= dmax)].copy()
    if sub.empty:
        raise ValueError(f"Tidak ada data pada rentang kedalaman {dmin} - {dmax}.")
    return sub, zones, params, dmin, dmax


def _zone_stats(sub: pd.DataFrame, name: str, top_d: float, bot_d: float) -> dict[str, Any]:
    zdf = sub[(sub["DEPTH"] >= top_d) & (sub["DEPTH"] <= bot_d)]
    gross = round(float(abs(bot_d - top_d)), 2)
    if zdf.empty:
        return {
            "name": name, "top": round(top_d, 2), "bottom": round(bot_d, 2),
            "gross": gross, "net_pay": 0.0, "ng_ratio": 0.0,
            "avg_gr": None, "avg_vsh": None, "avg_phie": None, "avg_sw": None,
        }
    step = float(zdf["DEPTH"].diff().median()) if len(zdf) > 1 else 0.0
    if not np.isfinite(step) or step <= 0:
        step = gross / max(len(zdf), 1)
    pay_count = int((zdf["PAY"] > 0).sum()) if "PAY" in zdf else 0
    net_pay = round(min(gross, pay_count * step), 2)
    ng_ratio = round((net_pay / gross * 100.0) if gross > 0 else 0.0, 1)

    def _mean(col: str) -> float | None:
        if col in zdf and zdf[col].notna().any():
            return round(float(zdf[col].mean()), 3)
        return None

    return {
        "name": name,
        "top": round(float(top_d), 2),
        "bottom": round(float(bot_d), 2),
        "gross": gross,
        "net_pay": net_pay,
        "ng_ratio": ng_ratio,
        "avg_gr": _mean("GR"),
        "avg_vsh": _mean("VSH"),
        "avg_phie": _mean("PHIE"),
        "avg_sw": _mean("SW"),
    }


def compute_analysis_summary(
    df: pd.DataFrame,
    zones: list[list[Any]] | None = None,
    params: dict[str, Any] | None = None,
    depth_min: float | None = None,
    depth_max: float | None = None,
) -> dict[str, Any]:
    """Hitung ringkasan KPI, tabel zona, distribusi litologi, & data interaktif."""
    sub, zones, params, dmin, dmax = _prepare_sub_df(df, zones, params, depth_min, depth_max)

    overall = _zone_stats(sub, "Seluruh Interval", dmin, dmax)
    lith_s = _extract_lith_series(sub)
    lith_table: list[dict[str, Any]] = []
    dominant_lith = "-"
    if lith_s is not None:
        vc = lith_s[lith_s != ""].value_counts()
        tot = int(vc.sum())
        if tot > 0:
            dominant_lith = str(vc.index[0])
            for k, cnt in vc.items():
                lith_table.append({"lithology": str(k), "count": int(cnt), "pct": round(float(cnt) / tot * 100.0, 1)})

    zone_table: list[dict[str, Any]] = []
    for z in zones:
        if len(z) >= 3:
            name, top_d, bot_d = str(z[0]), float(z[1]), float(z[2])
            if bot_d < dmin or top_d > dmax:
                continue
            zone_table.append(_zone_stats(sub, name, max(top_d, dmin), min(bot_d, dmax)))
    if not zone_table:
        zone_table.append(overall)

    # Downsample untuk Viewer Interaktif (maks 1500 titik agar ringan di browser)
    if len(sub) > 1500:
        idx = np.linspace(0, len(sub) - 1, 1500, dtype=int)
        isub = sub.iloc[idx]
    else:
        isub = sub

    interactive_cols = [c for c in ["DEPTH", "GR", "RT", "RHOB", "NPHI", "DT", "VSH", "PHIE", "SW", "PAY", "LITHOLOGY"] if c in isub.columns]
    interactive_data: dict[str, list[Any]] = {}
    for c in interactive_cols:
        if c == "LITHOLOGY":
            interactive_data[c] = isub[c].fillna("").astype(str).tolist()
        else:
            interactive_data[c] = [None if (pd.isna(v) or not np.isfinite(v)) else round(float(v), 4) for v in isub[c].tolist()]

    def _stat(col: str, fn: str) -> float | None:
        if col in sub and sub[col].notna().any():
            val = getattr(sub[col], fn)()
            return round(float(val), 3) if np.isfinite(val) else None
        return None

    crossover_pct = None
    if "RHOB" in sub and "NPHI" in sub and sub["RHOB"].notna().any() and sub["NPHI"].notna().any():
        nphi_mapped = 1.65 + (0.6 - sub["NPHI"]) / 0.75 * 1.25
        valid_nd = sub["RHOB"].notna() & nphi_mapped.notna()
        if valid_nd.any():
            crossover_pct = round(float(((sub.loc[valid_nd, "RHOB"] < nphi_mapped.loc[valid_nd]).mean()) * 100.0), 1)

    return {
        "overview": {
            "rows": int(len(sub)),
            "depth_min": round(dmin, 2),
            "depth_max": round(dmax, 2),
            "gross": overall["gross"],
            "net_pay": overall["net_pay"],
            "ng_ratio": overall["ng_ratio"],
            "avg_gr": overall["avg_gr"],
            "avg_vsh": overall["avg_vsh"],
            "avg_phie": overall["avg_phie"],
            "avg_sw": overall["avg_sw"],
            "min_gr": _stat("GR", "min"),
            "max_gr": _stat("GR", "max"),
            "max_rt": _stat("RT", "max"),
            "min_rhob": _stat("RHOB", "min"),
            "max_phie": _stat("PHIE", "max"),
            "min_sw": _stat("SW", "min"),
            "crossover_pct": crossover_pct,
            "dominant_lith": dominant_lith,
        },
        "params_used": {
            "gr_bersih": params.get("gr_bersih", 15.8),
            "gr_serpih": params.get("gr_serpih", 104.1),
            "rho_ma": params.get("rho_ma", 2.65),
            "rho_fl": params.get("rho_fl", 1.0),
            "a": params.get("a", 1.0),
            "m": params.get("m", 2.0),
            "n": params.get("n", 2.0),
            "rw": params.get("rw", 0.02),
            "cut_vsh": params.get("cut_vsh", 0.4),
            "cut_phi": params.get("cut_phi", 0.1),
            "cut_sw": params.get("cut_sw", 0.5),
        },
        "zone_table": zone_table,
        "lith_table": lith_table,
        "interactive": interactive_data,
    }


def export_excel_bytes(
    df: pd.DataFrame,
    zones: list[list[Any]] | None = None,
    params: dict[str, Any] | None = None,
    well_name: str = "Sumur",
    depth_min: float | None = None,
    depth_max: float | None = None,
) -> bytes:
    """Export data hasil perhitungan petrofisika & ringkasan zona ke Excel (.xlsx)."""
    sub, zones, params, dmin, dmax = _prepare_sub_df(df, zones, params, depth_min, depth_max)
    analysis = compute_analysis_summary(sub, zones, params, dmin, dmax)

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        sub.to_excel(writer, sheet_name="Data Petrofisika", index=False)
        pd.DataFrame(analysis["zone_table"]).to_excel(writer, sheet_name="Ringkasan Zona", index=False)
        if analysis["lith_table"]:
            pd.DataFrame(analysis["lith_table"]).to_excel(writer, sheet_name="Distribusi Litologi", index=False)
    buf.seek(0)
    return buf.getvalue()


def export_pdf_bytes(
    df: pd.DataFrame,
    core_df: pd.DataFrame | None = None,
    well_name: str = "Sumur",
    depth_unit: str = "m",
    layout: str = "classic",
    depth_min: float | None = None,
    depth_max: float | None = None,
    zones: list[list[Any]] | None = None,
    params: dict[str, Any] | None = None,
) -> bytes:
    """Export Laporan PDF (Halaman 1: Ringkasan Zona & Litologi, Halaman 2: Grafik Well Log)."""
    from matplotlib.backends.backend_pdf import PdfPages

    analysis = compute_analysis_summary(df, zones, params, depth_min, depth_max)
    ov = analysis["overview"]
    png_bytes = render_composite_png(
        df=df, core_df=core_df, well_name=well_name, depth_unit=depth_unit,
        layout=layout, depth_min=depth_min, depth_max=depth_max, zones=zones, params=params, dpi=180,
    )

    buf = io.BytesIO()
    with PdfPages(buf) as pdf:
        # Page 1: Ringkasan Eksekutif & Tabel Zona
        fig1 = plt.figure(figsize=(11.69, 8.27), facecolor="white")
        fig1.suptitle(f"Laporan Evaluasi Well Log — {well_name}", fontsize=16, fontweight="bold", y=0.95)
        ax = fig1.add_axes([0.06, 0.06, 0.88, 0.82])
        ax.axis("off")

        info_lines = [
            f"Rentang Kedalaman: {ov['depth_min']} – {ov['depth_max']} {depth_unit}  |  Total Sampel: {ov['rows']}",
            f"Gross Thickness: {ov['gross']} {depth_unit}  |  Net Pay: {ov['net_pay']} {depth_unit} ({ov['ng_ratio']}%)",
            f"Rata-rata Vshale: {ov['avg_vsh']}  |  PHIE: {ov['avg_phie']}  |  Sw: {ov['avg_sw']}  |  Litologi Dominan: {ov['dominant_lith']}",
        ]
        ax.text(0.0, 0.96, "\n".join(info_lines), va="top", fontsize=10.5, linespacing=1.5)

        ax.text(0.0, 0.78, "Ringkasan Per Zona / Formasi", fontsize=12, fontweight="bold")
        zt = analysis["zone_table"]
        cols = ["Zona", "Top", "Bottom", "Gross", "Net Pay", "N/G (%)", "Avg GR", "Avg Vsh", "Avg PHIE", "Avg Sw"]
        rows = [
            [
                z["name"], z["top"], z["bottom"], z["gross"], z["net_pay"], z["ng_ratio"],
                z["avg_gr"] if z["avg_gr"] is not None else "-",
                z["avg_vsh"] if z["avg_vsh"] is not None else "-",
                z["avg_phie"] if z["avg_phie"] is not None else "-",
                z["avg_sw"] if z["avg_sw"] is not None else "-",
            ]
            for z in zt[:12]
        ]
        tbl = ax.table(cellText=rows, colLabels=cols, loc="center", bbox=[0.0, 0.35, 1.0, 0.39])
        tbl.auto_set_font_size(False)
        tbl.set_fontsize(8.5)

        if analysis["lith_table"]:
            ax.text(0.0, 0.28, "Distribusi Litologi", fontsize=12, fontweight="bold")
            lrows = [[l["lithology"], l["count"], f"{l['pct']}%"] for l in analysis["lith_table"][:8]]
            ltbl = ax.table(cellText=lrows, colLabels=["Litologi", "Jumlah Sampel", "Persentase"], loc="lower left", bbox=[0.0, 0.02, 0.55, 0.23])
            ltbl.auto_set_font_size(False)
            ltbl.set_fontsize(8.5)

        pdf.savefig(fig1)
        plt.close(fig1)

        # Page 2: Grafik Well Log
        img = plt.imread(io.BytesIO(png_bytes), format="png")
        ih, iw = img.shape[0], img.shape[1]
        aspect = iw / max(ih, 1)
        fig2_h = 11.0
        fig2_w = max(8.5, min(18.0, fig2_h * aspect))
        fig2 = plt.figure(figsize=(fig2_w, fig2_h), facecolor="white")
        ax2 = fig2.add_axes([0.01, 0.01, 0.98, 0.98])
        ax2.imshow(img)
        ax2.axis("off")
        pdf.savefig(fig2)
        plt.close(fig2)

    buf.seek(0)
    return buf.getvalue()


def render_correlation_png(
    wells: list[tuple[str, pd.DataFrame]],
    curve: str = "GR",
    depth_unit: str = "m",
    dpi: int = 160,
) -> bytes:
    """Render perbandingan korelasi multi-sumur berdampingan pada 1 kurva pilihan + Lithology."""
    if len(wells) < 2:
        raise ValueError("Minimal 2 sumur diperlukan untuk korelasi.")

    curve_u = curve.upper()
    ncols = len(wells) * 3  # per sumur: Depth | Curve | Lithology
    widths: list[float] = []
    for _ in wells:
        widths.extend([0.55, 1.8, 0.9])

    fig_w = max(10.0, 3.3 * len(wells))
    fig_h = 11.5
    fig = plt.figure(figsize=(fig_w, fig_h), dpi=dpi, facecolor="white")
    fig.suptitle(f"Korelasi Multi-Sumur — Kurva {curve_u}", fontsize=15, fontweight="bold", y=0.98)

    gs = fig.add_gridspec(
        nrows=2, ncols=ncols, height_ratios=[1.3, 9.2], width_ratios=widths,
        hspace=0.0, wspace=0.06, left=0.03, right=0.97, top=0.93, bottom=0.03,
    )

    c_limits = {
        "GR": (0, 200, False, "#dc2626", "(GAPI)"),
        "RT": (0.2, 2000, True, "#16a34a", "(ohmm)"),
        "RHOB": (1.65, 2.9, False, "#dc2626", "(g/cc)"),
        "NPHI": (0.6, -0.15, False, "#1d4ed8", "(v/v)"),
        "VSH": (0, 1, False, "#854d0e", "(v/v)"),
        "PHIE": (0.4, 0, False, "#dc2626", "(v/v)"),
        "SW": (1, 0, False, "#1d4ed8", "(v/v)"),
    }
    x0, x1, is_log, ccol, cunit = c_limits.get(curve_u, (0, 200, False, "#1d4ed8", ""))

    col = 0
    for wname, wdf in wells:
        wcalc = _ensure_petrophysics(wdf, {
            "zona": [], "gr_bersih": 15.8, "gr_serpih": 104.1,
            "rho_ma": 2.65, "rho_fl": 1.0, "rho_sh": 2.457,
            "a": 1.0, "m": 2.0, "n": 2.0, "rw": 0.02, "r_sh": 1.79,
            "cut_vsh": 0.4, "cut_phi": 0.1, "cut_sw": 0.5,
        })
        dmin = float(wcalc["DEPTH"].min())
        dmax = float(wcalc["DEPTH"].max())

        col = _draw_track_depth(fig, gs, col, dmin, dmax, depth_unit, y_nbins=14)

        ax_h = fig.add_subplot(gs[0, col])
        ax = fig.add_subplot(gs[1, col])
        _style_log_ax(ax, dmin, dmax, log_x=is_log, y_nbins=14)
        ax.set_xlim(x0, x1)
        if curve_u in wcalc.columns and wcalc[curve_u].notna().any():
            vals = wcalc[curve_u].clip(x0, x1) if is_log else wcalc[curve_u]
            ax.plot(vals, wcalc["DEPTH"], color=ccol, linewidth=0.8)
        _draw_header_box(ax_h, wname[:18], [(curve_u, str(x0), cunit, str(x1), ccol)])
        col += 1

        col = _draw_track_lithology(fig, gs, col, wcalc, dmin, dmax)

    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi)
    plt.close(fig)
    buf.seek(0)
    return buf.getvalue()


def generate_template_excel(kind: str = "log") -> bytes:
    """Buat file template Excel (.xlsx) siap pakai untuk Data Log atau Data Core."""
    buf = io.BytesIO()
    if kind == "core":
        df_tpl = pd.DataFrame({
            "DEPTH (m)": [1500.0, 1505.0, 1510.0],
            "PORCORE (v/v)": [0.18, 0.22, 0.15],
            "PERMCORE (mD)": [45.2, 120.5, 18.0],
            "SW_CORE (v/v)": [0.35, 0.28, 0.42],
            "RHOGCORE (g/cc)": [2.65, 2.65, 2.68],
        })
        sheet = "Data Core"
    else:
        df_tpl = pd.DataFrame({
            "MD (m)": [1500.0, 1500.5, 1501.0, 1501.5],
            "GR (API)": [85.2, 78.4, 32.1, 28.5],
            "RT (ohm.m)": [3.2, 4.5, 28.4, 35.1],
            "RHOB (g/cm3)": [2.52, 2.48, 2.24, 2.21],
            "NPHI (v/v)": [0.32, 0.29, 0.16, 0.14],
            "CALI (in)": [8.7, 8.6, 8.5, 8.5],
            "SP (mV)": [-15.0, -18.0, -45.0, -48.0],
            "DT (us/ft)": [88.0, 84.0, 72.0, 70.0],
            "Lithology": ["Shale", "Shale", "Sandstone", "Sandstone"],
        })
        sheet = "Well Log"

    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_tpl.to_excel(writer, sheet_name=sheet, index=False)
    buf.seek(0)
    return buf.getvalue()
