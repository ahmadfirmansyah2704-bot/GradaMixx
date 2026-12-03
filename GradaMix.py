# -*- coding: utf-8 -*-
"""
GradaMix - Aggregate Gradation Mixing & Optimization
Versi 2.0

Perubahan utama dibanding versi sebelumnya:
- Data HANYA disimpan di sesi browser masing-masing pengguna (tidak ada berkas
  bersama di server), sehingga data tidak "muncul kembali" setelah aplikasi
  ditutup atau dibuka dari akun/browser lain.
- Tabel input memakai data dasar yang stabil sehingga tidak error/reset saat
  mengetik atau menempel (paste) data dari Excel.
- Metode Rothfuchs Tipe A dan Tipe B dibuat sesuai materi (posisi garis saringan
  mengikuti gradasi tengah spesifikasi pada garis diagonal).
"""

from io import BytesIO

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import streamlit as st
from matplotlib.ticker import NullFormatter
from scipy.optimize import linprog, minimize

# ==========================================================
# KONFIGURASI
# ==========================================================

st.set_page_config(page_title="GradaMix", page_icon="📊", layout="wide")

COL_SIEVE = "Ukuran Saringan (mm)"
COL_LOW = "Batas Bawah (%)"
COL_UP = "Batas Atas (%)"
AGG_COLS = ["Agregat A (%)", "Agregat B (%)", "Agregat C (%)"]
AGG_COLORS = ["#d95f02", "#7570b3", "#1b9e77"]
AGG_ROLES = {
    2: ["kasar", "halus"],
    3: ["kasar", "sedang", "halus"],
}
DEFAULT_SIEVES = [63.0, 37.5, 19.0, 9.5, 4.75, 2.36, 1.18, 0.425, 0.075]

MENU = [
    "🏠 Dashboard",
    "📥 Input Data",
    "🧮 Hasil Pencampuran",
    "📈 Grafik Gradasi",
    "📐 Analisis Grafis",
]

XLSX_MIME = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

# Contoh data dari materi (Tabel 3.1 + fraksi A/B, dan Tabel 3.8).
SAMPLE_2 = {
    COL_SIEVE: DEFAULT_SIEVES,
    AGG_COLS[0]: [100, 100, 40, 25, 7, 6, 5, 0, 0],
    AGG_COLS[1]: [100, 100, 100, 80, 65, 35, 30, 20, 7],
    COL_LOW: [100, 100, 65, 45, 27, 18, 11, 6, 0],
    COL_UP: [100, 100, 85, 63, 45, 40, 25, 16, 10],
}
SAMPLE_3 = {
    COL_SIEVE: DEFAULT_SIEVES,
    AGG_COLS[0]: [100, 57.4, 14.7, 4.2, 2.7, 1.6, 1.2, 0.8, 0.5],
    AGG_COLS[1]: [100, 100, 98.8, 28.2, 14.6, 8, 5.8, 4, 2.8],
    AGG_COLS[2]: [100, 100, 100, 97.2, 79.2, 38.3, 20, 9.9, 6.0],
    COL_LOW: [100, 75, 60, 38, 27, 14, 9, 5, 2],
    COL_UP: [100, 100, 85, 65, 40, 24, 18, 12, 8],
}

# ==========================================================
# TAMPILAN (CSS)
# ==========================================================

st.markdown(
    """
<style>
.block-container {padding-top: 1.4rem; max-width: 1300px;}
.gm-hero {
    background: linear-gradient(120deg, #0f3d5e 0%, #1b6ca8 58%, #2a9d8f 100%);
    color: #ffffff; padding: 1.5rem 1.9rem; border-radius: 18px;
    margin-bottom: 1.3rem; box-shadow: 0 6px 18px rgba(15,61,94,.25);
}
.gm-hero h1 {margin: 0; font-size: 2.0rem; color: #ffffff; padding: 0;}
.gm-hero p {margin: .35rem 0 0 0; opacity: .93; font-size: 1.02rem;}
.gm-card {
    border: 1px solid rgba(128,128,128,.28); border-radius: 16px;
    padding: 1.1rem 1.3rem; background: rgba(128,128,128,.06); height: 100%;
}
.gm-card h4 {margin: 0 0 .4rem 0;}
.gm-pill {
    display: inline-block; padding: .15rem .7rem; border-radius: 999px;
    background: rgba(42,157,143,.18); color: #2a9d8f; font-weight: 600;
    font-size: .82rem; margin-bottom: .5rem;
}
[data-testid="stMetric"] {
    border: 1px solid rgba(128,128,128,.28); border-radius: 14px;
    padding: .7rem 1rem; background: rgba(128,128,128,.05);
}
section[data-testid="stSidebar"] {border-right: 1px solid rgba(128,128,128,.2);}
h2, h3 {margin-top: 1.1rem;}
</style>
""",
    unsafe_allow_html=True,
)


def hero(title, subtitle):
    st.markdown(
        f'<div class="gm-hero"><h1>{title}</h1><p>{subtitle}</p></div>',
        unsafe_allow_html=True,
    )


def show_df(df, **kwargs):
    """Tampilkan tabel selebar kontainer (kompatibel beberapa versi Streamlit)."""
    try:
        st.dataframe(df, width="stretch", hide_index=True, **kwargs)
    except Exception:
        st.dataframe(df, use_container_width=True, hide_index=True, **kwargs)


def edit_df(df, **kwargs):
    try:
        return st.data_editor(df, width="stretch", **kwargs)
    except Exception:
        return st.data_editor(df, use_container_width=True, **kwargs)


# ==========================================================
# DATA: TEMPLATE, CONTOH, VALIDASI
# ==========================================================


def fraction_cols(n):
    return AGG_COLS[:n]


def required_columns(n):
    return [COL_SIEVE] + fraction_cols(n) + [COL_LOW, COL_UP]


def create_template(n):
    data = {COL_SIEVE: list(DEFAULT_SIEVES)}
    for c in fraction_cols(n) + [COL_LOW, COL_UP]:
        data[c] = [np.nan] * len(DEFAULT_SIEVES)
    return pd.DataFrame(data).astype(float)


def sample_df(n):
    return pd.DataFrame(SAMPLE_3 if n == 3 else SAMPLE_2).astype(float)


def to_excel_bytes(df, sheet_name="Data Gradasi"):
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
    out.seek(0)
    return out.getvalue()


def clean_and_validate(df, n):
    """Mengembalikan (errors, warnings, data_bersih)."""
    errors, warns = [], []
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    cols = required_columns(n)

    missing = [c for c in cols if c not in df.columns]
    if missing:
        return ["Kolom tidak ditemukan: " + ", ".join(missing)], [], None

    data = df[cols].copy()
    for c in cols:
        if data[c].dtype == object:
            data[c] = (
                data[c].astype(str).str.replace(",", ".", regex=False).str.strip()
            )
        data[c] = pd.to_numeric(data[c], errors="coerce")

    data = data.dropna(how="all")
    if data.empty:
        return ["Tabel masih kosong."], [], None

    incomplete = data[data.isna().any(axis=1)]
    if len(incomplete):
        rows = ", ".join(str(int(i) + 1) for i in incomplete.index[:15])
        errors.append(
            f"Ada sel kosong atau bukan angka pada baris: {rows}. "
            "Lengkapi atau hapus baris tersebut."
        )
        return errors, warns, None

    if len(data) < 3:
        errors.append("Minimal diperlukan 3 ukuran saringan.")

    if (data[COL_SIEVE] <= 0).any():
        errors.append("Ukuran saringan harus lebih besar dari 0.")
    if data[COL_SIEVE].duplicated().any():
        errors.append("Ukuran saringan tidak boleh duplikat.")

    pct_cols = [c for c in cols if c != COL_SIEVE]
    for c in pct_cols:
        if ((data[c] < 0) | (data[c] > 100)).any():
            errors.append(f"{c} harus berada pada rentang 0 sampai 100.")
    if (data[COL_LOW] > data[COL_UP]).any():
        errors.append("Batas bawah spesifikasi tidak boleh melebihi batas atas.")

    if errors:
        return errors, warns, None

    if not data[COL_SIEVE].is_monotonic_decreasing:
        warns.append(
            "Urutan saringan tidak dari besar ke kecil; data diurutkan otomatis."
        )
        data = data.sort_values(COL_SIEVE, ascending=False)

    for c in pct_cols:
        if np.any(np.diff(data[c].to_numpy()) > 1e-9):
            warns.append(
                f"{c}: persen lolos naik pada saringan yang lebih halus. "
                "Periksa kembali data."
            )

    return errors, warns, data.reset_index(drop=True)


# ==========================================================
# STATE SESI (PER PENGGUNA / PER BROWSER)
# ==========================================================


def init_state():
    ss = st.session_state
    ss.setdefault("valid_data", None)
    ss.setdefault("valid_n", None)
    ss.setdefault("editor_version", 0)
    ss.setdefault("fractions_pref", 2)
    for n in (2, 3):
        ss.setdefault(f"base_{n}", create_template(n))


def reset_all():
    ss = st.session_state
    ss["valid_data"] = None
    ss["valid_n"] = None
    ss["editor_version"] = ss.get("editor_version", 0) + 1
    for n in (2, 3):
        ss[f"base_{n}"] = create_template(n)
        ss.pop(f"combo_base_{n}", None)


def load_sample(n):
    ss = st.session_state
    ss[f"base_{n}"] = sample_df(n)
    ss["editor_version"] += 1


def clear_table(n):
    ss = st.session_state
    ss[f"base_{n}"] = create_template(n)
    ss["editor_version"] += 1


def copy_to_manual(df, n):
    ss = st.session_state
    ss[f"base_{n}"] = df.copy()
    ss["editor_version"] += 1
    ss["input_method_widget"] = "✍️ Input manual"


def require_data():
    ss = st.session_state
    df = ss.get("valid_data")
    n = ss.get("valid_n")
    if df is None or n is None:
        st.warning(
            "Belum ada data yang valid. Buka menu **📥 Input Data**, isi tabel "
            "(atau muat contoh data), lalu kembali ke halaman ini."
        )
        st.stop()
    return df.copy(), int(n)


def split_arrays(df, n):
    cols = fraction_cols(n)
    return (
        df[COL_SIEVE].to_numpy(dtype=float),
        df[cols].to_numpy(dtype=float),
        df[COL_LOW].to_numpy(dtype=float),
        df[COL_UP].to_numpy(dtype=float),
    )


# ==========================================================
# UTILITAS GRAFIK
# ==========================================================


def style_sieve_axis(ax, sieves):
    ax.set_xscale("log")
    ax.set_xlim(max(sieves) * 1.2, min(sieves) / 1.2)  # besar -> kecil
    ax.set_xticks(list(sieves))
    ax.set_xticklabels([f"{s:g}" for s in sieves], fontsize=8)
    ax.xaxis.set_minor_formatter(NullFormatter())
    ax.minorticks_off()
    ax.set_ylim(0, 100)
    ax.grid(True, alpha=0.25)


def blend_table(sieves, agg, p, lower, upper):
    contrib = agg * np.asarray(p, dtype=float) / 100.0
    blend = contrib.sum(axis=1)
    out = pd.DataFrame({COL_SIEVE: sieves})
    for j in range(agg.shape[1]):
        out[f"{p[j]:.1f}% × Agregat {chr(65 + j)}"] = contrib[:, j]
    out["Gradasi Campuran (%)"] = blend
    out["Gradasi Tengah (%)"] = (lower + upper) / 2.0
    out[COL_LOW] = lower
    out[COL_UP] = upper
    ok = (blend >= lower - 1e-6) & (blend <= upper + 1e-6)
    out["Status"] = np.where(ok, "Memenuhi", "Tidak Memenuhi")
    return out, blend, ok


# ==========================================================
# OPTIMASI (HASIL PENCAMPURAN)
# ==========================================================


def optimize_blend(X, lower, upper):
    n = X.shape[1]
    target = (lower + upper) / 2.0
    width = np.maximum(upper - lower, 1.0)

    A_ub = np.vstack([X / 100.0, -X / 100.0])
    b_ub = np.concatenate([upper, -lower])
    feas = linprog(
        c=np.zeros(n),
        A_ub=A_ub,
        b_ub=b_ub,
        A_eq=np.ones((1, n)),
        b_eq=[100.0],
        bounds=[(0.0, 100.0)] * n,
        method="highs",
    )
    out = {"feasible": bool(feas.success), "message": str(feas.message)}
    if not feas.success:
        return out

    def objective(p):
        d = (X @ p / 100.0 - target) / width
        return float(np.sum(d ** 2))

    def gradient(p):
        return (2.0 / 100.0) * (X.T @ ((X @ p / 100.0 - target) / (width ** 2)))

    constraints = [
        {"type": "eq", "fun": lambda p: np.sum(p) - 100.0, "jac": lambda p: np.ones(n)},
        {"type": "ineq", "fun": lambda p: X @ p / 100.0 - lower, "jac": lambda p: X / 100.0},
        {"type": "ineq", "fun": lambda p: upper - X @ p / 100.0, "jac": lambda p: -X / 100.0},
    ]

    starts = [feas.x, np.full(n, 100.0 / n)]
    for j in range(n):
        v = np.zeros(n)
        v[j] = 100.0
        starts.append(v)

    candidates, msgs = [], []
    for s in starts:
        trial = minimize(
            objective, s, jac=gradient, method="SLSQP",
            bounds=[(0.0, 100.0)] * n, constraints=constraints,
            options={"maxiter": 3000, "ftol": 1e-12, "disp": False},
        )
        msgs.append(str(trial.message))
        if trial.success and np.isfinite(trial.x).all():
            tp = np.clip(trial.x, 0.0, 100.0)
            tb = X @ tp / 100.0
            if (
                abs(tp.sum() - 100.0) <= 1e-5
                and np.all(tb >= lower - 1e-5)
                and np.all(tb <= upper + 1e-5)
            ):
                candidates.append(tp)

    out.update(
        target=target, width=width, n_starts=len(starts),
        initial_objective=objective(feas.x), last_message=msgs[-1],
    )
    if not candidates:
        out.update(proportions=feas.x, ok=False, objective=objective(feas.x))
        return out

    best = min(candidates, key=objective)
    hessian = (2.0 / 10000.0) * (X.T @ (X / (width ** 2)[:, None]))
    eig = np.linalg.eigvalsh((hessian + hessian.T) / 2.0)
    convex = bool(np.min(eig) >= -1e-9)
    bb = X @ best / 100.0
    final_ok = (
        abs(best.sum() - 100.0) <= 1e-5
        and np.all(bb >= lower - 1e-5)
        and np.all(bb <= upper + 1e-5)
    )
    out.update(
        proportions=best, objective=objective(best),
        convex=convex, ok=bool(final_ok and convex),
    )
    return out


# ==========================================================
# METODE GRAFIS 2 FRAKSI
# ==========================================================


def two_fraction_range(sieves, a, b, lo, hi):
    low, high = 0.0, 100.0
    feasible = True
    intervals, crossings = [], []
    for s, ai, bi, l, h in zip(sieves, a, b, lo, hi):
        delta = ai - bi
        if abs(delta) < 1e-12:
            if not (l - 1e-9 <= bi <= h + 1e-9):
                feasible = False
            p_lo, p_hi = 0.0, 100.0
        else:
            p1 = 100.0 * (l - bi) / delta
            p2 = 100.0 * (h - bi) / delta
            if max(p1, p2) < 0 or min(p1, p2) > 100:
                feasible = False
            p_lo = max(0.0, min(p1, p2))
            p_hi = min(100.0, max(p1, p2))
            low = max(low, p_lo)
            high = min(high, p_hi)
            for bound in (l, h):
                pc = 100.0 * (bound - bi) / delta
                if -1e-9 <= pc <= 100.0 + 1e-9:
                    crossings.append((pc, bound))
        intervals.append((s, p_lo, p_hi))
    if low > high + 1e-9:
        feasible = False
    return low, high, feasible, intervals, crossings


def plot_two_fraction(sieves, a, b, low, high, feasible, crossings):
    fig, ax = plt.subplots(figsize=(8.4, 8.4))
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.set_aspect("equal", adjustable="box")
    ax.set_xticks(np.arange(0, 101, 10))
    ax.set_yticks(np.arange(0, 101, 10))
    ax.grid(True, color="0.85", linewidth=0.7)

    if feasible:
        mid = (low + high) / 2.0
        ax.axvspan(low, high, color="0.6", alpha=0.35,
                   label="Rentang proporsi yang memenuhi spesifikasi")
        ax.axvline(low, color="black", linestyle="--", linewidth=1.3)
        ax.axvline(high, color="black", linestyle="--", linewidth=1.3)
        ax.axvline(mid, color="#c1121f", linewidth=2.0,
                   label=f"Garis tengah = {mid:.2f}% A")

    cmap = plt.get_cmap("tab10")
    for i, (s, ai, bi) in enumerate(zip(sieves, a, b)):
        col = cmap(i % 10)
        ax.plot([0, 100], [bi, ai], linewidth=1.5, color=col, alpha=0.9)
        ax.text(1.0, bi + 1.2, f"{s:g}", fontsize=7.5, color=col,
                bbox=dict(fc="white", ec="none", alpha=0.7, pad=0.6))

    if crossings:
        ax.scatter([c[0] for c in crossings], [c[1] for c in crossings],
                   marker="x", s=46, color="black", linewidths=1.4,
                   label="Titik batas spesifikasi", zorder=5)

    ax.set_xlabel("Proporsi Agregat A (%)  →", labelpad=8)
    ax.set_ylabel("Persen lolos Agregat B (%) (sisi kiri)", labelpad=8)
    ax.set_title("Metode Grafis Pencampuran 2 Fraksi", fontweight="bold", pad=34)
    top = ax.secondary_xaxis("top", functions=(lambda x: 100 - x, lambda x: 100 - x))
    top.set_xlabel("Proporsi Agregat B (%)  (100 → 0)", labelpad=6)
    top.set_xticks(np.arange(0, 101, 10))
    right = ax.secondary_yaxis("right", functions=(lambda y: y, lambda y: y))
    right.set_ylabel("Persen lolos Agregat A (%) (sisi kanan)", labelpad=8)
    right.set_yticks(np.arange(0, 101, 10))
    ax.legend(loc="lower left", fontsize=8, framealpha=0.9)
    fig.tight_layout()
    return fig


# ==========================================================
# METODE GRAFIS 3 FRAKSI - ROTHFUCHS
# ==========================================================
# Geometri diagram (sesuai materi):
#  - Persegi panjang 2 : 1; garis diagonal (0,0)-(100,100) = gradasi tengah.
#  - Garis vertikal tiap saringan berada pada x = % lolos gradasi tengah
#    saringan tersebut (titik potong diagonal pada y = gradasi tengah).
#  - Kurva fraksi A, B, C digambar pada posisi saringan tersebut.


def rothfuchs_geometry(sieves, lower, upper, agg):
    mid = (lower + upper) / 2.0
    order = np.argsort(sieves)  # halus (kiri) -> kasar (kanan)
    return {
        "sieve": sieves[order],
        "x": mid[order],
        "A": agg[order, 0],
        "B": agg[order, 1],
        "C": agg[order, 2],
        "monotone": bool(np.all(np.diff(mid[order]) >= -1e-9)),
    }


def find_crossings(x, y, level=100.0):
    """Posisi x saat kurva (interpolasi linear antar titik saringan) = level."""
    found = []
    for k in range(len(x) - 1):
        d0, d1 = y[k] - level, y[k + 1] - level
        if abs(d0) <= 1e-9:
            found.append(float(x[k]))
        elif d0 * d1 < 0:
            if abs(x[k + 1] - x[k]) < 1e-12:
                found.append(float(x[k]))
            else:
                t = -d0 / (d1 - d0)
                found.append(float(x[k] + t * (x[k + 1] - x[k])))
    if abs(y[-1] - level) <= 1e-9:
        found.append(float(x[-1]))
    uniq = []
    for v in sorted(found):
        if not uniq or abs(v - uniq[-1]) > 1e-7:
            uniq.append(v)
    return uniq


def rothfuchs_type_a(geo):
    """
    Tipe A (garis vertikal):
      kasar : jarak tepi-bawah ke kurva A = jarak tepi-atas ke kurva B
              -> A(x) + B(x) = 100 pada x = x*
              proporsi kasar = jarak dari tepi atas ke diagonal = 100 - x*
      halus : jarak tepi-atas ke kurva C = jarak bawah ke A + jarak bawah ke B
              -> A(x) + B(x) + C(x) = 100 pada x = x**
              proporsi halus = jarak dari tepi bawah ke diagonal = x**
      sedang: 100 - kasar - halus
    """
    x = geo["x"]
    res = {"ok": False, "message": ""}
    c1 = find_crossings(x, geo["A"] + geo["B"])
    c2 = find_crossings(x, geo["A"] + geo["B"] + geo["C"])
    if not c1 or not c2:
        res["message"] = (
            "Garis vertikal Tipe A tidak ditemukan: jumlah kurva (A+B atau "
            "A+B+C) tidak memotong 100% pada rentang saringan. Periksa data "
            "gradasi fraksi dan spesifikasi."
        )
        return res
    pair = None
    for xs in c1:
        for xd in c2:
            if xs + 1e-9 >= xd:
                pair = (xs, xd)
                break
        if pair:
            break
    if pair is None:
        res["message"] = (
            "Konstruksi Tipe A menghasilkan proporsi sedang negatif. "
            "Periksa urutan/karakteristik kurva fraksi."
        )
        return res
    xs, xd = pair
    res.update(
        ok=True, x_star=xs, x_dstar=xd,
        coarse=100.0 - xs, medium=xs - xd, fine=xd,
    )
    return res


def fit_equal_area_line(x, y, low_thr=5.0, high_thr=95.0):
    """
    Garis lurus untuk satu kurva fraksi sehingga luas daerah di kiri dan di
    kanan garis (terhadap kurva) kira-kira sama. Dibaca pada bagian kurva yang
    benar-benar naik (antara plateau bawah dan plateau atas). Dipakai kuadrat
    terkecil kontinu: selisih bersih luas = 0.
    """
    idx_low = np.where(y <= low_thr)[0]
    start = int(idx_low[-1]) if len(idx_low) else 0
    idx_high = np.where(y >= high_thr)[0]
    end = int(idx_high[0]) if len(idx_high) else len(x) - 1
    if end <= start or x[end] - x[start] <= 1e-9:
        start, end = 0, len(x) - 1
    if x[end] - x[start] <= 1e-9:
        return None
    xs = np.linspace(x[start], x[end], 400)
    ys = np.interp(xs, x, y)
    # Regresi jarak horizontal (x = a*y + b): selisih horizontal rata-rata
    # antara kurva dan garis = 0, sehingga daerah di kiri dan kanan garis
    # kira-kira berimbang.
    a, b = np.polyfit(ys, xs, 1)
    x0, x100 = float(b), float(100.0 * a + b)
    if abs(x100 - x0) < 1e-6:
        return None
    m = 100.0 / (x100 - x0)
    c = -m * x0
    order = np.argsort(xs)
    return {
        "m": float(m), "c": float(c), "x0": x0, "x100": x100,
        "start": start, "end": end, "xs": xs[order], "ys": ys[order],
    }


def line_diag_intersection(xb, xt):
    """Garis dari (xb, 0) ke (xt, 100) memotong diagonal y = x di y = ..."""
    denom = 100.0 - (xt - xb)
    if abs(denom) < 1e-9:
        return None
    return 100.0 * xb / denom


def rothfuchs_type_b(geo):
    """
    Tipe B (keseimbangan luas):
      1. Garis lurus untuk setiap fraksi (luas kiri = luas kanan).
      2. Hubungkan titik bawah garis sedang -> titik atas garis halus, dan
         titik bawah garis kasar -> titik atas garis sedang.
      3. Perpotongan garis penghubung dengan diagonal memberi proporsi.
    """
    x = geo["x"]
    res = {"ok": False, "message": ""}
    fits = [fit_equal_area_line(x, geo[k]) for k in ("A", "B", "C")]
    res["fits"] = fits
    if any(f is None for f in fits):
        res["message"] = "Garis lurus keseimbangan luas tidak dapat dibentuk."
        return res
    fa, fb, fc = fits
    y_fine = line_diag_intersection(fb["x0"], fc["x100"])
    y_coarse = line_diag_intersection(fa["x0"], fb["x100"])
    if y_fine is None or y_coarse is None:
        res["message"] = "Garis penghubung sejajar dengan diagonal."
        return res
    fine = y_fine
    coarse = 100.0 - y_coarse
    medium = 100.0 - coarse - fine
    ok = all(-1e-6 <= v <= 100 + 1e-6 for v in (fine, coarse, medium))
    res.update(
        ok=ok, y_fine=y_fine, y_coarse=y_coarse,
        coarse=coarse, medium=medium, fine=fine,
        link_fine=((fb["x0"], 0.0), (fc["x100"], 100.0)),
        link_coarse=((fa["x0"], 0.0), (fb["x100"], 100.0)),
    )
    if not ok:
        res["message"] = (
            "Konstruksi Tipe B menghasilkan proporsi negatif/di luar 0-100%. "
            "Periksa data fraksi."
        )
    return res


def _grouped_labels(x, sieve):
    groups = {}
    for xi, si in zip(x, sieve):
        groups.setdefault(round(float(xi), 6), []).append(f"{si:g}")
    pos = list(groups.keys())
    labels = [" / ".join(v) for v in groups.values()]
    return pos, labels


def _dim_arrow(ax, x, y0, y1, text, color, side=-1):
    ax.annotate(
        "", xy=(x, y1), xytext=(x, y0),
        arrowprops=dict(arrowstyle="<->", color=color, lw=1.6,
                        shrinkA=0, shrinkB=0),
    )
    ax.text(
        x + side * 1.0, (y0 + y1) / 2.0, text, color=color, fontsize=10,
        fontweight="bold", ha="right" if side < 0 else "left", va="center",
        bbox=dict(fc="white", ec="none", alpha=0.8, pad=1.0),
    )


def _right_brace(ax, y0, y1, text, color):
    tr = ax.get_yaxis_transform()
    ax.plot([1.012, 1.024, 1.024, 1.012], [y1, y1, y0, y0], transform=tr,
            color=color, lw=1.7, clip_on=False)
    ax.text(1.036, (y0 + y1) / 2.0, text, transform=tr, rotation=90,
            va="center", ha="left", fontsize=10.5, color=color,
            fontweight="bold", clip_on=False)


def _rothfuchs_base(geo, title):
    fig, ax = plt.subplots(figsize=(13, 7.2))
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.set_box_aspect(0.5)  # perbandingan tinggi : lebar = 1 : 2
    pos, labels = _grouped_labels(geo["x"], geo["sieve"])
    for p in pos:
        ax.axvline(p, color="0.55", linewidth=0.9, zorder=1)
    ax.set_yticks(np.arange(0, 101, 10))
    ax.grid(axis="y", linestyle="--", alpha=0.35)
    ax.plot([0, 100], [0, 100], color="#0b6e4f", linewidth=2.4, zorder=3,
            label="Garis diagonal = gradasi tengah spesifikasi")
    names = ["Kasar (Fraksi A)", "Sedang (Fraksi B)", "Halus (Fraksi C)"]
    for j, key in enumerate(("A", "B", "C")):
        ax.plot(geo["x"], geo[key], "-o", color=AGG_COLORS[j], lw=2.0, ms=4.5,
                zorder=4, label=names[j])
    ax.set_xticks(pos)
    ax.set_xticklabels(labels, rotation=90, fontsize=8.5)
    ax.xaxis.tick_top()
    ax.set_ylabel("% Lolos")
    ax.set_title(title, fontsize=14, fontweight="bold", pad=62)
    ax.text(0.5, 1.30, "Ukuran saringan (mm) — posisi mengikuti gradasi tengah",
            transform=ax.transAxes, ha="center", fontsize=9, color="0.35")
    return fig, ax


def plot_rothfuchs_a(geo, res):
    fig, ax = _rothfuchs_base(
        geo, "Rothfuchs Tipe A — Pencampuran 3 Fraksi Agregat"
    )
    if res["ok"]:
        xs, xd = res["x_star"], res["x_dstar"]
        x = geo["x"]
        ax.axvline(xs, color="#d95f02", linestyle="--", lw=1.9, zorder=2)
        ax.axvline(xd, color="#1b9e77", linestyle="--", lw=1.9, zorder=2)
        ax.axhline(xs, color="#d95f02", linestyle=":", lw=1.2, zorder=2)
        ax.axhline(xd, color="#1b9e77", linestyle=":", lw=1.2, zorder=2)
        ax.scatter([xs], [xs], s=60, color="#d95f02", zorder=6,
                   edgecolor="white")
        ax.scatter([xd], [xd], s=60, color="#1b9e77", zorder=6,
                   edgecolor="white")

        yA, yB = np.interp(xs, x, geo["A"]), np.interp(xs, x, geo["B"])
        _dim_arrow(ax, xs, 0, yA, "a", "#d95f02")
        _dim_arrow(ax, xs, yB, 100, "a", "#d95f02")

        yA2 = np.interp(xd, x, geo["A"])
        yB2 = np.interp(xd, x, geo["B"])
        yC2 = np.interp(xd, x, geo["C"])
        _dim_arrow(ax, xd, yC2, 100, "x", "#1b9e77")
        _dim_arrow(ax, xd - 1.6, 0, yA2, "c", "#d95f02")
        _dim_arrow(ax, xd + 1.6, 0, yB2, "b", "#7570b3", side=1)
        ax.text(xd, -9, "x = b + c", ha="center", fontsize=9, color="#1b9e77")

        _right_brace(ax, xs, 100, f"{res['coarse']:.1f}% F. Kasar", "#d95f02")
        _right_brace(ax, xd, xs, f"{res['medium']:.1f}% F. Sedang", "#7570b3")
        _right_brace(ax, 0, xd, f"{res['fine']:.1f}% F. Halus", "#1b9e77")
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.06), ncol=4,
              fontsize=9, frameon=False)
    return fig


def plot_rothfuchs_b(geo, res):
    fig, ax = _rothfuchs_base(
        geo, "Rothfuchs Tipe B — Pencampuran 3 Fraksi Agregat"
    )
    fits = res.get("fits") or []
    keys = ("A", "B", "C")
    for j, f in enumerate(fits):
        if f is None:
            continue
        ys_line = f["m"] * f["xs"] + f["c"]
        ax.fill_between(f["xs"], f["ys"], ys_line, color=AGG_COLORS[j],
                        alpha=0.20, zorder=2)
        ax.plot([f["x0"], f["x100"]], [0, 100], color="#14213d", lw=1.5,
                zorder=3, label="Garis lurus keseimbangan luas" if j == 0 else None)
    if res.get("link_fine"):
        (x1, y1), (x2, y2) = res["link_fine"]
        ax.plot([x1, x2], [y1, y2], color="#2a9d8f", lw=2.3, zorder=5,
                label="Garis penghubung")
        (x1, y1), (x2, y2) = res["link_coarse"]
        ax.plot([x1, x2], [y1, y2], color="#2a9d8f", lw=2.3, zorder=5)
    if res["ok"]:
        yf, yc = res["y_fine"], res["y_coarse"]
        ax.scatter([yf, yc], [yf, yc], s=60, color="#c1121f", zorder=7,
                   edgecolor="white")
        ax.axhline(yf, color="#1b9e77", linestyle=":", lw=1.2)
        ax.axhline(yc, color="#d95f02", linestyle=":", lw=1.2)
        _right_brace(ax, yc, 100, f"{res['coarse']:.1f}% F. Kasar", "#d95f02")
        _right_brace(ax, yf, yc, f"{res['medium']:.1f}% F. Sedang", "#7570b3")
        _right_brace(ax, 0, yf, f"{res['fine']:.1f}% F. Halus", "#1b9e77")
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.06), ncol=5,
              fontsize=9, frameon=False)
    return fig


def plot_blend_vs_spec(sieves, lower, upper, curves, title):
    """curves: daftar (label, nilai_campuran)."""
    fig, ax = plt.subplots(figsize=(10.5, 5.2))
    mid = (lower + upper) / 2.0
    ax.fill_between(sieves, lower, upper, alpha=0.15, color="gray",
                    label="Rentang spesifikasi")
    ax.plot(sieves, lower, "--", lw=1.1, color="0.35", label="Batas bawah")
    ax.plot(sieves, upper, "--", lw=1.1, color="0.35", label="Batas atas")
    ax.plot(sieves, mid, ":", lw=1.9, color="#0b6e4f", label="Gradasi tengah")
    palette = ["#c1121f", "#1d4ed8", "#9333ea", "#ea580c"]
    for i, (lab, vals) in enumerate(curves):
        ax.plot(sieves, vals, marker="s", lw=2.2, ms=5,
                color=palette[i % len(palette)], label=lab)
    style_sieve_axis(ax, sieves)
    ax.set_xlabel("Ukuran saringan (mm) — skala logaritmik")
    ax.set_ylabel("Persen lolos (%)")
    ax.set_title(title, fontweight="bold")
    ax.legend(fontsize=8)
    fig.tight_layout()
    return fig


# ==========================================================
# SIDEBAR
# ==========================================================

init_state()

with st.sidebar:
    st.markdown("## 📊 GradaMix")
    st.caption("Aggregate Gradation Mixing & Optimization")
    menu = st.radio("Menu", MENU, key="menu", label_visibility="collapsed")
    st.divider()
    _vd, _vn = st.session_state.get("valid_data"), st.session_state.get("valid_n")
    if _vd is not None:
        st.success(f"Data aktif: {_vn} fraksi · {len(_vd)} saringan")
    else:
        st.info("Belum ada data aktif.")
    st.button("🗑️ Hapus semua data sesi", on_click=reset_all,
              use_container_width=True)
    st.caption(
        "Data hanya tersimpan di sesi browser ini dan tidak disimpan di "
        "server. Menutup atau me-refresh halaman mengosongkan data."
    )
    st.caption("GradaMix versi 2.0")


# ==========================================================
# HALAMAN: DASHBOARD
# ==========================================================


def page_dashboard():
    hero(
        "GradaMix",
        "Analisis dan optimasi proporsi pencampuran gradasi agregat "
        "2 dan 3 fraksi dengan metode grafis dan optimasi numerik.",
    )
    c1, c2, c3 = st.columns(3)
    with c1:
        st.markdown(
            '<div class="gm-card"><span class="gm-pill">2 FRAKSI</span>'
            "<h4>Agregat kasar + halus</h4>"
            "<p>Diagram bujur sangkar 10 × 10: garis saringan, rentang "
            "proporsi yang memenuhi spesifikasi, dan garis tengah.</p></div>",
            unsafe_allow_html=True,
        )
    with c2:
        st.markdown(
            '<div class="gm-card"><span class="gm-pill">3 FRAKSI</span>'
            "<h4>Kasar + sedang + halus</h4>"
            "<p>Metode Rothfuchs Tipe A (garis vertikal) dan Tipe B "
            "(keseimbangan luas) pada diagram persegi panjang 1 : 2.</p></div>",
            unsafe_allow_html=True,
        )
    with c3:
        st.markdown(
            '<div class="gm-card"><span class="gm-pill">OPTIMASI</span>'
            "<h4>Proporsi otomatis</h4>"
            "<p>Optimasi kuadratik dengan kendala batas spesifikasi, plus "
            "simulasi beberapa kombinasi proporsi.</p></div>",
            unsafe_allow_html=True,
        )
    st.write("")
    st.subheader("Cara menggunakan")
    st.markdown(
        "1. Buka **📥 Input Data**, pilih 2 atau 3 fraksi, lalu isi tabel atau "
        "muat contoh data dari materi.\n"
        "2. Data yang valid otomatis menjadi *data aktif* (lihat sidebar).\n"
        "3. **🧮 Hasil Pencampuran** untuk proporsi otomatis/manual.\n"
        "4. **📈 Grafik Gradasi** untuk membandingkan beberapa kombinasi.\n"
        "5. **📐 Analisis Grafis** untuk metode grafis 2 fraksi dan Rothfuchs "
        "3 fraksi."
    )
    st.info(
        "Privasi: data tidak disimpan di server. Gunakan tombol unduh Excel "
        "pada halaman Input Data bila ingin menyimpan data Anda sendiri."
    )


# ==========================================================
# HALAMAN: INPUT DATA
# ==========================================================


def page_input():
    ss = st.session_state
    hero(
        "Input Data Gradasi Agregat",
        "Masukkan hasil analisis saringan tiap fraksi dan spesifikasi "
        "gradasi campuran.",
    )

    st.subheader("1 · Jumlah fraksi")
    kw = {} if "nf_widget" in ss else {"index": 0 if ss["fractions_pref"] == 2 else 1}
    n = st.radio(
        "Jumlah fraksi agregat", [2, 3], horizontal=True,
        format_func=lambda v: f"{v} fraksi", key="nf_widget", **kw,
    )
    ss["fractions_pref"] = n
    if n == 2:
        st.caption("Agregat A = kasar, Agregat B = halus.")
    else:
        st.caption("Agregat A = kasar, Agregat B = sedang, Agregat C = halus.")

    st.subheader("2 · Cara memasukkan data")
    methods = ["✍️ Input manual", "📄 Upload Excel"]
    kw2 = {} if "input_method_widget" in ss else {"index": 0}
    method = st.radio(
        "Metode input", methods, horizontal=True,
        key="input_method_widget", label_visibility="collapsed", **kw2,
    )

    st.subheader("3 · Data analisis saringan")

    if method == methods[0]:
        b1, b2, b3 = st.columns([1.3, 1.3, 1])
        b1.button(f"📋 Muat contoh {n} fraksi (dari materi)",
                  on_click=load_sample, args=(n,), use_container_width=True)
        b2.button("🧹 Kosongkan tabel", on_click=clear_table, args=(n,),
                  use_container_width=True)
        st.caption(
            "Tips: salin sel dari Excel (tanpa judul kolom), klik sel pertama "
            "pada tabel, lalu tekan Ctrl+V. Baris bisa ditambah di bagian "
            "bawah tabel. Urutan saringan akan dirapikan otomatis."
        )
        base = ss[f"base_{n}"]
        config = {
            COL_SIEVE: st.column_config.NumberColumn(
                COL_SIEVE, min_value=0.001, format="%.3f",
                help="Diameter bukaan saringan (mm).",
            )
        }
        for c in fraction_cols(n) + [COL_LOW, COL_UP]:
            config[c] = st.column_config.NumberColumn(
                c, min_value=0.0, max_value=100.0, format="%.2f",
                help="Persen lolos 0–100.",
            )
        edited = edit_df(
            base, num_rows="dynamic", hide_index=True,
            key=f"editor_{n}_{ss['editor_version']}", column_config=config,
        )
        source_df = edited
        has_values = (
            edited.drop(columns=[COL_SIEVE], errors="ignore").notna().any().any()
        )
    else:
        st.download_button(
            "⬇️ Unduh template Excel", to_excel_bytes(create_template(n)),
            file_name="Template_GradaMix.xlsx", mime=XLSX_MIME,
        )
        st.caption("Isi template, lalu unggah kembali (sheet bernama “Data Gradasi”).")
        up = st.file_uploader("Pilih file Excel (.xlsx)", type=["xlsx"],
                              key=f"uploader_{n}")
        source_df, has_values = None, False
        if up is not None:
            try:
                xls = pd.ExcelFile(up)
                sheet = ("Data Gradasi" if "Data Gradasi" in xls.sheet_names
                         else xls.sheet_names[0])
                source_df = xls.parse(sheet)
                has_values = True
                st.success(f"File dibaca (sheet “{sheet}”).")
                if n == 2 and "Agregat C (%)" in [str(c).strip() for c in source_df.columns]:
                    st.info("File berisi kolom Agregat C. Pilih “3 fraksi” bila ingin memakainya.")
            except Exception as e:  # noqa: BLE001
                st.error(f"Gagal membaca file Excel: {e}")
                source_df = None

    # ---- validasi otomatis ----
    st.subheader("4 · Status validasi")
    if source_df is not None and has_values:
        errors, warns, clean = clean_and_validate(source_df, n)
        if errors:
            for e in errors:
                st.error(e)
            if ss.get("valid_n") == n:
                ss["valid_data"], ss["valid_n"] = None, None
        else:
            ss["valid_data"], ss["valid_n"] = clean, n
            st.success("Data valid dan otomatis menjadi data aktif.")
            for w in warns:
                st.warning(w)
            if method == methods[1]:
                st.button("✏️ Salin ke tabel manual untuk diedit",
                          on_click=copy_to_manual, args=(clean, n))
    else:
        st.info("Isi tabel (atau muat contoh data) untuk memulai validasi.")

    vd = ss.get("valid_data")
    if vd is not None:
        st.divider()
        st.subheader("Data aktif")
        m1, m2 = st.columns(2)
        m1.metric("Jumlah fraksi", ss["valid_n"])
        m2.metric("Jumlah saringan", len(vd))
        show_df(vd.round(3))
        st.download_button(
            "⬇️ Unduh data aktif (Excel)", to_excel_bytes(vd),
            file_name="Data_GradaMix.xlsx", mime=XLSX_MIME,
        )


# ==========================================================
# HALAMAN: HASIL PENCAMPURAN
# ==========================================================


def page_result():
    hero("Hasil Pencampuran",
         "Perhitungan dan optimasi proporsi gradasi agregat.")
    df, n = require_data()
    sieves, X, lower, upper = split_arrays(df, n)
    target = (lower + upper) / 2.0
    width = np.maximum(upper - lower, 1.0)
    names = [f"Agregat {chr(65 + i)}" for i in range(n)]

    st.subheader("1 · Metode penentuan proporsi")
    mode = st.radio("Pilih metode:", ["Otomatis oleh Software", "Manual oleh Pengguna"],
                    horizontal=True)

    proportions, opt = None, None
    if mode == "Otomatis oleh Software":
        st.info(
            "GradaMix mencari proporsi yang memenuhi seluruh batas spesifikasi "
            "dan paling dekat dengan gradasi tengah."
        )
        opt = optimize_blend(X, lower, upper)
        if not opt["feasible"]:
            st.error(
                "Tidak ditemukan kombinasi proporsi yang memenuhi seluruh batas "
                "spesifikasi. Periksa data agregat dan batas gradasi."
            )
            st.caption(f"Keterangan solver: {opt['message']}")
        else:
            proportions = opt["proportions"]
            if opt["ok"]:
                st.success(
                    "Solver konvergen pada model optimasi konveks; solusi "
                    "terpilih adalah optimum numerik."
                )
            else:
                st.warning(
                    "Hasil belum dapat dinyatakan optimum (pemeriksaan "
                    "kendala/konveksitas belum lolos). Ditampilkan solusi layak."
                )
    else:
        st.info("Masukkan proporsi tiap agregat. Total harus 100%.")
        vals = []
        cols = st.columns(n)
        for i in range(n):
            with cols[i]:
                vals.append(st.number_input(
                    names[i], 0.0, 100.0, value=round(100.0 / n, 2), step=1.0,
                    key=f"manual_prop_{n}_{i}",
                ))
        total = sum(vals)
        st.metric("Total proporsi", f"{total:.2f}%")
        if abs(total - 100.0) <= 1e-6:
            proportions = np.array(vals, dtype=float)
        else:
            st.warning("Total proporsi harus tepat 100%.")

    if proportions is None:
        return

    st.divider()
    st.subheader("2 · Proporsi agregat")
    prop_df = pd.DataFrame({"Nama Fraksi": names, "Proporsi (%)": proportions})
    c1, c2 = st.columns([1.2, 1])
    with c1:
        show_df(prop_df.round(4))
    with c2:
        st.metric("Total proporsi", f"{proportions.sum():.4f}%")

    st.subheader("3 · Gradasi campuran")
    blend = X @ proportions / 100.0
    result = pd.DataFrame({
        COL_SIEVE: sieves, COL_LOW: lower, "Target Tengah (%)": target,
        "Hasil Campuran (%)": blend, COL_UP: upper,
        "Deviasi dari Target (%)": blend - target,
    })
    passed = (blend >= lower - 1e-6) & (blend <= upper + 1e-6)
    result["Status"] = np.where(passed, "Memenuhi", "Tidak Memenuhi")
    show_df(result.round(4))

    st.subheader("4 · Evaluasi kesesuaian")
    if passed.all():
        st.success("Seluruh ukuran saringan memenuhi spesifikasi.")
    else:
        st.error(f"{int(np.sum(~passed))} ukuran saringan belum memenuhi spesifikasi.")

    st.subheader("5 · Grafik kesesuaian gradasi")
    fig = plot_blend_vs_spec(sieves, lower, upper, [("Hasil campuran", blend)],
                             "Kurva Gradasi Campuran terhadap Spesifikasi")
    st.pyplot(fig)
    plt.close(fig)

    if opt is not None and opt.get("ok"):
        st.subheader("6 · Bukti dan evaluasi optimasi")
        k1, k2, k3 = st.columns(3)
        k1.metric("Nilai fungsi tujuan akhir", f"{opt['objective']:.8f}")
        k2.metric("Deviasi ternormalisasi maks.",
                  f"{np.max(np.abs((blend - target) / width)):.6f}")
        k3.metric("Titik awal diuji", str(opt["n_starts"]))
        if opt["initial_objective"] > 1e-12:
            pct = (opt["initial_objective"] - opt["objective"]) / opt["initial_objective"] * 100
            st.metric("Penurunan fungsi tujuan dari solusi awal", f"{pct:.2f}%")
        st.markdown("**Fungsi tujuan**")
        st.latex(r"\min Z=\sum_{i=1}^{n}\left(\frac{P_i-T_i}{D_i}\right)^2,"
                 r"\quad D_i=\max(U_i-L_i,\,1)")
        st.write(
            "Kendala: hasil campuran berada di antara batas spesifikasi, total "
            "proporsi 100%, dan tiap proporsi 0–100%."
        )
        st.caption(
            "Status optimum merupakan bukti numerik (konvergensi solver, "
            "kelayakan, beberapa titik awal, dan sifat konveks), bukan "
            "sertifikat simbolik eksak."
        )
    elif mode == "Manual oleh Pengguna":
        st.caption("Proporsi manual: status hanya menunjukkan kesesuaian spesifikasi, bukan optimasi.")


# ==========================================================
# HALAMAN: GRAFIK GRADASI (SIMULASI KOMBINASI)
# ==========================================================


def page_curves():
    ss = st.session_state
    hero("Grafik Gradasi",
         "Simulasikan dan bandingkan beberapa kombinasi proporsi agregat.")
    df, n = require_data()
    sieves, X, lower, upper = split_arrays(df, n)
    mid = (lower + upper) / 2.0
    agg_names = [f"Agregat {chr(65 + i)} (%)" for i in range(n)]

    st.subheader(f"Simulasi pencampuran {n} fraksi")
    st.caption("Setiap baris = satu kombinasi dan harus berjumlah 100%.")

    key = f"combo_base_{n}"
    if key not in ss:
        share = round(100.0 / n, 2)
        row = {"Nama Kombinasi": "Kombinasi 1"}
        row.update({c: share for c in agg_names})
        ss[key] = pd.DataFrame([row])
    combo_cols = ["Nama Kombinasi"] + agg_names
    edited = edit_df(
        ss[key][combo_cols], num_rows="dynamic", hide_index=True,
        key=f"combo_editor_{n}",
        column_config={
            "Nama Kombinasi": st.column_config.TextColumn("Nama Kombinasi"),
            **{c: st.column_config.NumberColumn(
                c, min_value=0.0, max_value=100.0, step=1.0, format="%.2f")
               for c in agg_names},
        },
    )
    o1, o2 = st.columns(2)
    show_agg = o1.checkbox("Tampilkan kurva tiap agregat", value=True)
    show_spec = o2.checkbox("Tampilkan batas spesifikasi dan gradasi tengah", value=True)

    combos, problems = [], []
    for idx, row in edited.iterrows():
        vals = pd.to_numeric(pd.Series([row[c] for c in agg_names]), errors="coerce").to_numpy(dtype=float)
        name = row["Nama Kombinasi"]
        name = str(name).strip() if pd.notna(name) and str(name).strip() else f"Kombinasi {idx + 1}"
        if not np.isfinite(vals).all():
            if np.isfinite(vals).any():
                problems.append(f"Baris {idx + 1}: ada proporsi yang kosong.")
            continue
        if abs(vals.sum() - 100.0) > 1e-6:
            problems.append(f"Baris {idx + 1} ({name}): total {vals.sum():.2f}%, harus 100%.")
            continue
        blend = X @ vals / 100.0
        ok = (blend >= lower - 1e-6) & (blend <= upper + 1e-6)
        combos.append({"name": name, "p": vals, "blend": blend, "ok": ok})
    for p in problems:
        st.warning(p)
    if not combos:
        st.info("Belum ada kombinasi valid. Atur setiap baris hingga total tepat 100%.")
        return

    fig, ax = plt.subplots(figsize=(11, 6))
    if show_spec:
        ax.fill_between(sieves, lower, upper, alpha=0.13, color="gray",
                        label="Rentang spesifikasi")
        ax.plot(sieves, lower, "--", lw=1.1, color="0.35", label="Batas bawah")
        ax.plot(sieves, upper, "--", lw=1.1, color="0.35", label="Batas atas")
        ax.plot(sieves, mid, ":", lw=1.9, color="#0b6e4f", label="Gradasi tengah")
    if show_agg:
        for j in range(n):
            ax.plot(sieves, X[:, j], marker=".", alpha=0.6, color=AGG_COLORS[j],
                    label=f"Agregat {chr(65 + j)}")
    for c in combos:
        lab = " / ".join(f"{chr(65 + i)} {v:.1f}%" for i, v in enumerate(c["p"]))
        ax.plot(sieves, c["blend"], marker="o", lw=2.2, label=f"{c['name']} ({lab})")
    style_sieve_axis(ax, sieves)
    ax.set_xlabel("Ukuran saringan (mm) — skala logaritmik")
    ax.set_ylabel("Persen lolos (%)")
    ax.set_title(f"Perbandingan Gradasi Campuran — {n} Fraksi", fontweight="bold")
    ax.legend(fontsize=8, loc="best")
    fig.tight_layout()
    st.pyplot(fig)
    plt.close(fig)

    st.subheader("Ringkasan")
    rows, details = [], []
    for c in combos:
        rows.append({
            "Kombinasi": c["name"],
            "Proporsi": ", ".join(f"{chr(65 + i)}={v:.2f}%" for i, v in enumerate(c["p"])),
            "Saringan Memenuhi": f"{int(c['ok'].sum())} dari {len(sieves)}",
            "Status": "Memenuhi seluruh spesifikasi" if c["ok"].all() else "Belum memenuhi",
            "Rata-rata |deviasi| dari tengah (%)": float(np.mean(np.abs(c["blend"] - mid))),
        })
        details.append(pd.DataFrame({
            "Kombinasi": c["name"], COL_SIEVE: sieves,
            "Hasil Campuran (%)": c["blend"], COL_LOW: lower, COL_UP: upper,
            "Status": np.where(c["ok"], "Memenuhi", "Tidak Memenuhi"),
        }))
    show_df(pd.DataFrame(rows).round(3))
    with st.expander("Detail persen lolos setiap kombinasi"):
        show_df(pd.concat(details, ignore_index=True).round(3))


# ==========================================================
# HALAMAN: ANALISIS GRAFIS
# ==========================================================


def graphical_two(df):
    sieves, X, lower, upper = split_arrays(df, 2)
    a, b = X[:, 0], X[:, 1]
    low, high, feasible, intervals, crossings = two_fraction_range(
        sieves, a, b, lower, upper
    )
    st.subheader("Diagram pencampuran 2 fraksi")
    st.caption(
        "Sumbu bawah = proporsi Agregat A (0–100%), sumbu atas = proporsi "
        "Agregat B (100–0%). Sisi kiri = % lolos Agregat B, sisi kanan = % "
        "lolos Agregat A. Tiap garis saringan menghubungkan kedua nilai."
    )
    fig = plot_two_fraction(sieves, a, b, low, high, feasible, crossings)
    left, mid_col, right = st.columns([1, 2.2, 1])
    with mid_col:
        st.pyplot(fig)
    plt.close(fig)

    st.subheader("Pembacaan proporsi dari diagram")
    if not feasible:
        st.error(
            "Tidak ditemukan rentang proporsi bersama yang memenuhi seluruh "
            "batas spesifikasi. Periksa data gradasi agregat dan spesifikasi."
        )
    else:
        mid = (low + high) / 2.0
        st.success(
            f"Rentang proporsi yang memenuhi spesifikasi: Agregat A = "
            f"{low:.2f}–{high:.2f}% dan Agregat B = {100 - high:.2f}–{100 - low:.2f}%."
        )
        m1, m2, m3 = st.columns(3)
        m1.metric("Garis tengah – Agregat A", f"{mid:.2f}%")
        m2.metric("Garis tengah – Agregat B", f"{100 - mid:.2f}%")
        m3.metric("Lebar rentang A", f"{high - low:.2f}%")
        st.caption(
            "Garis tengah = titik tengah rentang proporsi bersama (pembacaan "
            "geometris diagram), bukan hasil optimasi kuadratik."
        )
        st.subheader("Gradasi campuran pada garis tengah")
        pr = np.array([mid, 100 - mid])
        table, blend, ok = blend_table(sieves, X, pr, lower, upper)
        show_df(table.round(2))
        if ok.all():
            st.success("Gradasi campuran memenuhi seluruh batas spesifikasi.")
        else:
            st.warning(f"{int((~ok).sum())} saringan belum memenuhi spesifikasi.")
        fig2 = plot_blend_vs_spec(sieves, lower, upper,
                                  [(f"A={mid:.1f}%, B={100 - mid:.1f}%", blend)],
                                  "Gradasi Campuran 2 Fraksi (Garis Tengah)")
        st.pyplot(fig2)
        plt.close(fig2)

    with st.expander("Rentang proporsi untuk setiap ukuran saringan"):
        show_df(pd.DataFrame(
            intervals,
            columns=[COL_SIEVE, "Proporsi A minimum (%)", "Proporsi A maksimum (%)"],
        ).round(3))


def _proportion_metrics(res):
    c1, c2, c3 = st.columns(3)
    c1.metric("Agregat A / kasar", f"{res['coarse']:.2f}%")
    c2.metric("Agregat B / sedang", f"{res['medium']:.2f}%")
    c3.metric("Agregat C / halus", f"{res['fine']:.2f}%")


def graphical_three(df):
    sieves, X, lower, upper = split_arrays(df, 3)
    geo = rothfuchs_geometry(sieves, lower, upper, X)
    if not geo["monotone"]:
        st.warning(
            "Gradasi tengah spesifikasi tidak naik monoton terhadap ukuran "
            "saringan, sehingga garis saringan pada diagram dapat saling "
            "bersilangan. Periksa batas spesifikasi."
        )
    res_a = rothfuchs_type_a(geo)
    res_b = rothfuchs_type_b(geo)

    st.subheader("Metode Rothfuchs — pencampuran 3 fraksi")
    st.caption(
        "Diagram persegi panjang berperbandingan 1 : 2. Sumbu tegak = % lolos; "
        "diagonal = gradasi tengah spesifikasi; garis vertikal tiap saringan "
        "diletakkan pada x = % lolos gradasi tengah saringan tersebut."
    )
    tab_a, tab_b, tab_c = st.tabs(
        ["Tipe A — garis vertikal", "Tipe B — keseimbangan luas", "Perbandingan A & B"]
    )

    with tab_a:
        if res_a["ok"]:
            _proportion_metrics(res_a)
        else:
            st.warning(res_a["message"])
        fig = plot_rothfuchs_a(geo, res_a)
        st.pyplot(fig)
        plt.close(fig)
        with st.expander("Langkah konstruksi Rothfuchs Tipe A", expanded=False):
            st.markdown(
                "1. Buat persegi panjang 1 : 2; sumbu datar = ukuran saringan, "
                "sumbu tegak = % lolos 0–100.\n"
                "2. Diagonal = garis gradasi tengah; garis vertikal saringan "
                "ditentukan dari % lolos gradasi tengah tiap saringan.\n"
                "3. Gambar kurva gradasi tiap fraksi.\n"
                "4. **Kasar:** tarik garis vertikal sehingga jarak tepi bawah → "
                "kurva kasar (a) = jarak tepi atas → kurva sedang (a). Proporsi "
                "kasar = jarak dari tepi atas ke titik potong garis vertikal "
                "dengan diagonal.\n"
                "5. **Halus:** tarik garis vertikal sehingga jarak tepi atas → "
                "kurva halus (x) = jarak bawah → kurva kasar (c) + bawah → kurva "
                "sedang (b). Proporsi halus = jarak dari tepi bawah ke titik "
                "potong dengan diagonal.\n"
                "6. **Sedang** = 100% − kasar − halus."
            )
        if res_a["ok"]:
            st.caption(
                "Angka dihitung secara numerik dari konstruksi (interpolasi "
                "linear antar titik saringan); gambar manual bisa berbeda tipis "
                "karena pembulatan dan skala."
            )

    with tab_b:
        if res_b["ok"]:
            _proportion_metrics(res_b)
        else:
            st.warning(res_b["message"])
        fig = plot_rothfuchs_b(geo, res_b)
        st.pyplot(fig)
        plt.close(fig)
        with st.expander("Langkah konstruksi Rothfuchs Tipe B", expanded=False):
            st.markdown(
                "1. Tarik garis lurus untuk tiap kurva fraksi sehingga luas "
                "daerah di kiri dan kanan garis (terhadap kurva) kira-kira sama "
                "(daerah berarsir).\n"
                "2. Hubungkan titik awal dan akhir garis-garis tersebut secara "
                "berurutan: titik bawah garis sedang → titik atas garis halus, "
                "dan titik bawah garis kasar → titik atas garis sedang (garis "
                "hijau).\n"
                "3. Perpotongan garis penghubung dengan diagonal menentukan "
                "proporsi tiap fraksi."
            )
        st.caption(
            "Garis lurus keseimbangan luas dihitung numerik (kuadrat terkecil "
            "pada jarak horizontal di bagian kurva yang naik, sehingga luas kiri dan kanan garis berimbang). "
            "Hasilnya setara dengan penarikan garis secara visual."
        )

    with tab_c:
        if res_a["ok"] and res_b["ok"]:
            comp = pd.DataFrame({
                "Fraksi": ["Kasar (A)", "Sedang (B)", "Halus (C)"],
                "Tipe A (%)": [res_a["coarse"], res_a["medium"], res_a["fine"]],
                "Tipe B (%)": [res_b["coarse"], res_b["medium"], res_b["fine"]],
            })
            show_df(comp.round(2))
            pa = np.array([res_a["coarse"], res_a["medium"], res_a["fine"]])
            pb = np.array([res_b["coarse"], res_b["medium"], res_b["fine"]])
            _, ba, _ = blend_table(sieves, X, pa, lower, upper)
            _, bb, _ = blend_table(sieves, X, pb, lower, upper)
            tbl = pd.DataFrame({
                COL_SIEVE: sieves, "Gradasi Tengah (%)": (lower + upper) / 2,
                "Campuran Tipe A (%)": ba, "Campuran Tipe B (%)": bb,
                COL_LOW: lower, COL_UP: upper,
            })
            show_df(tbl.round(2))
            fig = plot_blend_vs_spec(sieves, lower, upper,
                                     [("Campuran Tipe A", ba), ("Campuran Tipe B", bb)],
                                     "Perbandingan Rothfuchs Tipe A dan Tipe B")
            st.pyplot(fig)
            plt.close(fig)
        else:
            st.info("Perbandingan tersedia bila kedua metode menghasilkan proporsi valid.")

    # ---- hasil campuran dari proporsi pilihan ----
    st.divider()
    st.subheader("Hasil campuran dari proporsi grafis")
    options = []
    if res_a["ok"]:
        options.append("Tipe A")
    if res_b["ok"]:
        options.append("Tipe B")
    options.append("Manual")
    source = st.radio("Gunakan proporsi dari:", options, horizontal=True)

    if source == "Tipe A":
        base = res_a
    elif source == "Tipe B":
        base = res_b
    else:
        base = None

    if base is not None:
        def_a = float(round(base["coarse"]))
        def_c = float(round(base["fine"]))
        st.caption(
            f"Proporsi {source} dibulatkan ke persen utuh sebagai nilai awal "
            "(seperti pada materi). Ubah bila perlu menyesuaikan proporsi."
        )
    else:
        def_a, def_c = 33.0, 33.0
    sig = f"{source}_{def_a}_{def_c}_{len(sieves)}"
    p1, p2, p3 = st.columns(3)
    with p1:
        p_a = st.number_input("Agregat A / kasar (%)", 0.0, 100.0, value=def_a,
                              step=1.0, key=f"rf_a_{sig}")
    with p3:
        p_c = st.number_input("Agregat C / halus (%)", 0.0, 100.0, value=def_c,
                              step=1.0, key=f"rf_c_{sig}")
    p_b = 100.0 - p_a - p_c
    with p2:
        st.metric("Agregat B / sedang (%)", f"{p_b:.1f}")
    if p_b < -1e-9:
        st.error("A + C melebihi 100%. Kurangi salah satunya.")
        return

    pr = np.array([p_a, p_b, p_c])
    table, blend, ok = blend_table(sieves, X, pr, lower, upper)
    show_df(table.round(2))
    if ok.all():
        st.success("Proporsi ini memenuhi seluruh batas spesifikasi.")
    else:
        st.warning(f"{int((~ok).sum())} ukuran saringan belum memenuhi spesifikasi. "
                   "Coba sesuaikan proporsi (lihat contoh penyesuaian pada materi).")
    fig = plot_blend_vs_spec(
        sieves, lower, upper,
        [(f"A={p_a:.0f}%, B={p_b:.0f}%, C={p_c:.0f}%", blend)],
        "Hasil Campuran 3 Fraksi — Rothfuchs",
    )
    st.pyplot(fig)
    plt.close(fig)


def page_graphical():
    hero("Analisis Metode Grafis",
         "Penentuan proporsi pencampuran dengan metode grafis sesuai materi "
         "perkuliahan.")
    df, n = require_data()
    if n == 2:
        graphical_two(df)
    else:
        graphical_three(df)


# ==========================================================
# ROUTER
# ==========================================================

if menu == MENU[0]:
    page_dashboard()
elif menu == MENU[1]:
    page_input()
elif menu == MENU[2]:
    page_result()
elif menu == MENU[3]:
    page_curves()
else:
    page_graphical()
