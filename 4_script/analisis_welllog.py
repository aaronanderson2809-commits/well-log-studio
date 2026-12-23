"""Analisis well log: QC -> Vshale -> porositas -> Sw -> net pay -> validasi core.

Pakai:  python analisis_welllog.py data.csv [--core core.csv] [--param parameter.json] [--out folder]
Input:  .csv (baris ke-2 berisi satuan) atau .las, dengan kurva DEPTH GR RHOB NPHI RT CALI,
        dan RW bila ada (bila tidak ada, isi "rw" di parameter.json).
"""
import argparse, json
from pathlib import Path
import numpy as np
import pandas as pd

KURVA = ["GR", "RHOB", "NPHI", "RT", "CALI"]
# Batas nilai yang masih masuk akal secara fisik. Di luar ini nilai dibuang.
BATAS = {"GR": (0, 2000), "RHOB": (1.0, 3.2), "NPHI": (-0.05, 1.0), "RT": (0.05, 20000), "CALI": (4, 30)}


def baca(path):
    path = Path(path)
    if path.suffix.lower() == ".las":
        import lasio
        d = lasio.read(str(path)).df().reset_index()
        d.columns = ["DEPTH"] + [c.upper().strip() for c in d.columns[1:]]
    else:
        d = pd.read_csv(path, skiprows=[1], skipinitialspace=True)
        d.columns = d.columns.str.strip().str.upper()
    kurang = [k for k in ["DEPTH"] + KURVA if k not in d]
    if kurang:
        raise SystemExit(f"Kurva tidak ditemukan: {kurang}. Kurva di file: {list(d.columns)}")
    return d.replace([-999, -999.25], np.nan).sort_values("DEPTH").reset_index(drop=True)


def qc(d):
    """Hitung data kosong dan data mustahil, lalu buang yang mustahil."""
    d, baris, buang = d.copy(), [], []
    for k in KURVA:
        lo, hi = BATAS[k]
        kosong = d[k].isna()
        salah = ~kosong & ~d[k].between(lo, hi)
        buang += [(d.DEPTH[i], k, d[k][i], f"di luar {lo} s.d. {hi}") for i in d.index[salah]]
        d.loc[salah, k] = np.nan
        baris.append([k, len(d), int(kosong.sum()), int(salah.sum()), d[k].min(), d[k].median(), d[k].max()])
    q = pd.DataFrame(baris, columns=["Kurva", "Jumlah titik", "Kosong", "Dibuang", "Min", "Median", "Maks"])
    # Lonjakan: beda > 0,5 dekade dari median 11 titik. Hanya ditandai, tidak dibuang.
    lr = np.log10(d.RT)
    d["CEK_RT"] = (lr - lr.rolling(11, center=True, min_periods=3).median()).abs() > 0.5
    return d, q, pd.DataFrame(buang, columns=["Kedalaman", "Kurva", "Nilai", "Alasan"])


def hitung(d, p):
    d = d.copy()
    rw = d["RW"].fillna(p["rw"]) if "RW" in d else p["rw"]
    d["ZONA"] = ""
    for nama, atas, bawah in p["zona"]:
        d.loc[(d.DEPTH >= atas) & (d.DEPTH < bawah), "ZONA"] = nama
    igr = ((d.GR - p["gr_bersih"]) / (p["gr_serpih"] - p["gr_bersih"])).clip(0, 1)
    d["VSH"] = 0.33 * (2 ** (2 * igr) - 1)                                     # Larionov, batuan tua
    d["PHIT"] = ((p["rho_ma"] - d.RHOB) / (p["rho_ma"] - p["rho_fl"])).clip(0, 0.45)
    phi_sh = (p["rho_ma"] - p["rho_sh"]) / (p["rho_ma"] - p["rho_fl"])
    d["PHIE"] = (d.PHIT - d.VSH * phi_sh).clip(lower=0)
    pt, pe = d.PHIT.clip(lower=0.01), d.PHIE.clip(lower=0.01)
    d["SW_ARCHIE"] = ((p["a"] * rw / (pt ** p["m"] * d.RT)) ** (1 / p["n"])).clip(upper=1)
    d["SW_INDO"] = ((1 / np.sqrt(d.RT) / (d.VSH ** (1 - d.VSH / 2) / np.sqrt(p["r_sh"])
                    + np.sqrt(pe ** p["m"] / (p["a"] * rw)))) ** (2 / p["n"])).clip(upper=1)
    ok = d[["VSH", "PHIE", "SW_INDO"]].notna().all(axis=1) & (d.ZONA != "")
    d["NET"] = (ok & (d.VSH <= p["cut_vsh"]) & (d.PHIE >= p["cut_phi"])).astype(int)
    d["PAY"] = (d.NET.eq(1) & (d.SW_INDO <= p["cut_sw"])).astype(int)
    return d


def ringkas(d, p):
    h, out = d.DEPTH.diff().median(), []
    for nama, atas, bawah in p["zona"]:
        z = d[d.ZONA == nama]
        n, y = z[z.NET == 1], z[z.PAY == 1]
        out.append([nama, atas, bawah, len(z) * h, len(n) * h, len(y) * h, len(n) / len(z),
                    n.VSH.mean(), n.PHIE.mean(), n.SW_INDO.mean(), y.PHIE.mean(), y.SW_INDO.mean()])
    return pd.DataFrame(out, columns=["Zona", "Atas", "Bawah", "Gross", "Net", "Pay", "N/G", "VSH net",
                                      "PHIE net", "SW net", "PHIE pay", "SW pay"])


def validasi(d, core):
    """Pasangkan tiap sampel core dengan titik log terdekat."""
    h = d.DEPTH.diff().median()
    c = core.rename(columns={"Sw": "SW_CORE", "CPOR": "POR_CORE"})[["DEPTH", "POR_CORE", "SW_CORE"]].copy()
    c[["POR_CORE", "SW_CORE"]] = c[["POR_CORE", "SW_CORE"]].apply(pd.to_numeric, errors="coerce") / 100
    i = np.clip(np.searchsorted(d.DEPTH, c.DEPTH + h / 2, side="right") - 1, 0, len(d) - 1)
    for k in ["PHIT", "PHIE", "SW_ARCHIE", "SW_INDO", "CEK_RT"]:
        c[k] = d[k].to_numpy()[i]
    out = []
    for log, ref in [("PHIT", "POR_CORE"), ("PHIE", "POR_CORE"), ("SW_ARCHIE", "SW_CORE"), ("SW_INDO", "SW_CORE")]:
        x = c.dropna(subset=[log, ref]); e = x[log] - x[ref]
        out.append([log, ref, len(x), x[log].corr(x[ref]), e.mean(), e.abs().mean(), e.median()])
    return c, pd.DataFrame(out, columns=["Log", "Core", "n", "r", "Bias", "MAE", "Median selisih"])


if __name__ == "__main__":
    a = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    a.add_argument("data"); a.add_argument("--core"); a.add_argument("--out", default="hasil")
    a.add_argument("--param", default=str(Path(__file__).with_name("parameter.json")))
    a = a.parse_args()
    p = json.loads(Path(a.param).read_text(encoding="utf-8"))
    out = Path(a.out); out.mkdir(parents=True, exist_ok=True)
    d, q, buang = qc(baca(a.data))
    d = hitung(d, p)
    tabel = {"qc": q, "data_dibuang": buang, "ringkasan_zona": ringkas(d, p), "hasil_per_kedalaman": d}
    if a.core:
        tabel["core_vs_log"], tabel["validasi"] = validasi(d, pd.read_csv(a.core))
    for nama, t in tabel.items():
        t.to_csv(out / f"{nama}.csv", index=False, float_format="%.4f")
        if len(t) < 30:
            print(f"\n== {nama}\n{t.round(3).to_string(index=False)}")
