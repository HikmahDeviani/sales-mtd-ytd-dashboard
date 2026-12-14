"""
Perbandingan MTD & YTD: tahun ini vs tahun lalu
Membaca sheet "Database" dari file Excel template GROUP MOVEMENT & SALES TARGET.

Cara pakai:
    pip install -r requirements.txt
    streamlit run app.py
Lalu upload satu atau beberapa file Excel (misalnya file 2026 dan file 2027).
"""

from datetime import date
from io import BytesIO

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

def _stretch():
    try:
        major, minor = (int(x) for x in st.__version__.split(".")[:2])
    except ValueError:
        return {"use_container_width": True}
    return {"width": "stretch"} if (major, minor) >= (1, 46) else {"use_container_width": True}


STRETCH = _stretch()

st.set_page_config(page_title="MTD & YTD vs Tahun Lalu", page_icon="📊", layout="wide")

NAVY = "#1F3864"
ROOM_BLUE = "#2F5597"
BQT_ORANGE = "#C55A11"
LAST_YEAR_GRAY = "#A6A6A6"
MONTHS = ["January", "February", "March", "April", "May", "June", "July",
          "August", "September", "October", "November", "December"]
MONTHS_ID = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]

REQUIRED = ["Business Inquiry", "Status Event", "Sales Person", "Check In", "Start"]


# ---------------------------------------------------------------------------
# Membaca & membersihkan data
# ---------------------------------------------------------------------------
def _find_header_row(raw: pd.DataFrame) -> int:
    """Cari baris yang berisi judul kolom 'Business Inquiry' (template: baris ke-3)."""
    for i in range(min(15, len(raw))):
        values = [str(v).strip() for v in raw.iloc[i].tolist()]
        if "Business Inquiry" in values:
            return i
    raise ValueError("Kolom 'Business Inquiry' tidak ditemukan di sheet Database.")


@st.cache_data(show_spinner=False)
def read_database(file_bytes: bytes, file_name: str) -> pd.DataFrame:
    xls = pd.ExcelFile(BytesIO(file_bytes))
    sheet = next((s for s in xls.sheet_names if s.strip().lower() == "database"), None)
    if sheet is None:
        raise ValueError(f"Sheet 'Database' tidak ada di {file_name}.")
    raw = pd.read_excel(xls, sheet_name=sheet, header=None)
    header_row = _find_header_row(raw)
    df = pd.read_excel(xls, sheet_name=sheet, header=header_row)
    df.columns = [str(c).strip() for c in df.columns]
    missing = [c for c in REQUIRED if c not in df.columns]
    if missing:
        raise ValueError(f"Kolom berikut tidak ditemukan di {file_name}: {', '.join(missing)}")
    df = df[df["Business Inquiry"].fillna("").astype(str).str.strip() != ""].copy()
    df["Sumber File"] = file_name
    return df


def _num(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s, errors="coerce")


def _date(s: pd.Series) -> pd.Series:
    return pd.to_datetime(s, errors="coerce")


def prepare(df: pd.DataFrame, as_of: pd.Timestamp) -> pd.DataFrame:
    """Lengkapi angka yang kosong dengan rumus yang sama seperti di Excel."""
    d = df.copy()
    for c in ["Lead Date", "Check In", "Check Out", "Start", "End"]:
        d[c] = _date(d[c]) if c in d else pd.NaT
    for c in ["Room", "Night", "Total RNP", "Net Room Rate", "Breakfast Cost", "Room Revenue",
              "Pax", "Total Day", "Banquet Rate (Gross)", "Banquet Revenue"]:
        d[c] = _num(d[c]) if c in d else pd.NA

    nights = (d["Check Out"] - d["Check In"]).dt.days.clip(lower=0)
    d["Night"] = d["Night"].fillna(nights)
    d["Total RNP"] = d["Total RNP"].fillna(d["Night"] * d["Room"]).fillna(0)
    adr = (d["Net Room Rate"] / 1.21 - d["Breakfast Cost"].fillna(0) / d["Total RNP"].where(d["Total RNP"] > 0))
    d["Room Revenue"] = d["Room Revenue"].fillna(adr * d["Total RNP"]).fillna(0)

    days = ((d["End"] - d["Start"]).dt.days + 1).clip(lower=0)
    d["Total Day"] = d["Total Day"].fillna(days)
    d["Banquet Revenue"] = d["Banquet Revenue"].fillna(
        d["Banquet Rate (Gross)"] / 1.21 * d["Pax"] * d["Total Day"]).fillna(0)
    d["Pax"] = d["Pax"].fillna(0)

    for c in ["Sales Person", "Business Type", "Room Segment", "Banquet Segment", "Status Event", "Source"]:
        d[c] = d[c].fillna("").astype(str).str.strip().replace({"nan": "", "None": "", "NaT": ""}) if c in d else ""

    # Status dihitung ulang terhadap tanggal acuan supaya tahun lalu & tahun ini adil
    last_day = d[["Check Out", "End"]].max(axis=1)
    definite = d["Status Event"].str.lower() == "definite"
    d["Status Hitung"] = "Lainnya"
    d.loc[definite & last_day.notna() & (last_day < as_of), "Status Hitung"] = "Actual"
    d.loc[definite & last_day.notna() & (last_day >= as_of), "Status Hitung"] = "OTB"

    # Tanggal yang menentukan periode: Room ikut Check In, Banquet ikut Start
    d["Tgl Room"] = d["Check In"]
    d["Tgl Banquet"] = d["Start"]
    d["Tgl Booking"] = d["Check In"].fillna(d["Start"]).fillna(d["Lead Date"])
    return d


# ---------------------------------------------------------------------------
# Perhitungan periode
# ---------------------------------------------------------------------------
def period_bounds(as_of: pd.Timestamp, kind: str, years_back: int = 0):
    y = as_of.year - years_back
    day = min(as_of.day, pd.Timestamp(y, as_of.month, 1).days_in_month)
    end = pd.Timestamp(y, as_of.month, day)
    start = pd.Timestamp(y, as_of.month, 1) if kind == "MTD" else pd.Timestamp(y, 1, 1)
    return start, end


def in_range(s: pd.Series, start, end) -> pd.Series:
    return s.notna() & (s >= start) & (s <= end)


def summarize(d: pd.DataFrame, start, end) -> dict:
    r = in_range(d["Tgl Room"], start, end)
    b = in_range(d["Tgl Banquet"], start, end)
    bk = in_range(d["Tgl Booking"], start, end)
    room_rev = d.loc[r, "Room Revenue"].sum()
    rnp = d.loc[r, "Total RNP"].sum()
    bqt_rev = d.loc[b, "Banquet Revenue"].sum()
    return {
        "Total Revenue": room_rev + bqt_rev,
        "Room Revenue": room_rev,
        "Banquet Revenue": bqt_rev,
        "Room Nights": rnp,
        "ADR": room_rev / rnp if rnp else 0,
        "Pax Banquet": d.loc[b, "Pax"].sum(),
        "Jumlah Booking": int(bk.sum()),
    }


def breakdown(d: pd.DataFrame, by: str, cur, last, metric: str = "Total Revenue") -> pd.DataFrame:
    rows = []
    keys = sorted(set(d[by]) - {""})
    if metric == "Total Revenue" and (d[by] == "").any():
        keys.append("")
    for key in keys:
        sub = d[d[by] == key]
        c, l = summarize(sub, *cur)[metric], summarize(sub, *last)[metric]
        if c == 0 and l == 0:
            continue
        rows.append({by: key or "(kosong)", "Tahun Ini": c, "Tahun Lalu": l,
                     "Selisih": c - l, "Growth %": (c / l - 1) if l else None})
    out = pd.DataFrame(rows)
    return out.sort_values("Tahun Ini", ascending=False) if len(out) else out


def monthly(d: pd.DataFrame, year: int, upto: pd.Timestamp) -> list:
    vals = []
    for m in range(1, 13):
        s = pd.Timestamp(year, m, 1)
        e = s + pd.offsets.MonthEnd(0)
        if m == upto.month:
            e = pd.Timestamp(year, m, min(upto.day, s.days_in_month))
        if m > upto.month:
            vals.append(None)
            continue
        vals.append(summarize(d, s, e)["Total Revenue"])
    return vals


# ---------------------------------------------------------------------------
# Format tampilan
# ---------------------------------------------------------------------------
def rp(x, juta=True):
    if x is None or pd.isna(x):
        return "-"
    return f"Rp {x / 1e6:,.1f} jt" if juta else f"Rp {x:,.0f}"


def fmt_metric(name, v):
    if name in ("Room Nights", "Pax Banquet", "Jumlah Booking"):
        return f"{v:,.0f}"
    if name == "ADR":
        return rp(v, juta=False)
    return rp(v)


def growth_text(cur, last):
    if not last:
        return "tahun lalu 0"
    g = cur / last - 1
    return f"{g:+.1%} vs tahun lalu"


def kpi_block(cur: dict, last: dict):
    names = list(cur.keys())
    for row in (names[:4], names[4:]):
        cols = st.columns(4)
        for col, n in zip(cols, row):
            delta = cur[n] - last[n]
            col.metric(
                n,
                fmt_metric(n, cur[n]),
                delta=growth_text(cur[n], last[n]),
                delta_color="normal" if delta != 0 else "off",
                help=f"Tahun lalu: {fmt_metric(n, last[n])}",
            )


def comparison_table(cur: dict, last: dict) -> pd.DataFrame:
    rows = []
    for n in cur:
        c, l = cur[n], last[n]
        rows.append({"Indikator": n, "Tahun Ini": fmt_metric(n, c), "Tahun Lalu": fmt_metric(n, l),
                     "Selisih": fmt_metric(n, c - l) if n not in ("ADR",) else rp(c - l, juta=False),
                     "Growth %": f"{(c / l - 1):+.1%}" if l else "-"})
    return pd.DataFrame(rows)


def bar_compare(cur: dict, last: dict, cy: int, ly: int, title: str):
    keys = ["Room Revenue", "Banquet Revenue", "Total Revenue"]
    fig = go.Figure()
    fig.add_bar(name=str(ly), x=keys, y=[last[k] / 1e6 for k in keys], marker_color=LAST_YEAR_GRAY,
                text=[f"{last[k] / 1e6:,.1f}" for k in keys], textposition="outside")
    fig.add_bar(name=str(cy), x=keys, y=[cur[k] / 1e6 for k in keys],
                marker_color=[ROOM_BLUE, BQT_ORANGE, NAVY],
                text=[f"{cur[k] / 1e6:,.1f}" for k in keys], textposition="outside")
    fig.update_layout(title=title, barmode="group", yaxis_title="Rp juta", height=380,
                      margin=dict(t=60, b=20, l=10, r=10), legend=dict(orientation="h", y=1.1))
    return fig


def money_table(df: pd.DataFrame):
    if df.empty:
        st.info("Belum ada data untuk periode ini.")
        return
    show = df.copy()
    for c in ("Tahun Ini", "Tahun Lalu", "Selisih"):
        show[c] = show[c].map(lambda v: rp(v))
    show["Growth %"] = show["Growth %"].map(lambda v: "-" if v is None or pd.isna(v) else f"{v:+.1%}")
    st.dataframe(show, hide_index=True, **STRETCH)


@st.cache_data(show_spinner=False)
def demo_database(this_year: int) -> pd.DataFrame:
    """Data contoh acak (bukan data asli) untuk mencoba aplikasi tanpa upload."""
    import numpy as np
    rng = np.random.default_rng(7)
    sales = ["Lily Sudjiati", "Felicia Dwi Candrawati", "Aditya Kurniawan", "Adhe Firmansyah",
             "Shinta Permata", "Lilik", "Amalia"]
    room_seg = ["Government Contract", "Corporate Contract (Below 1 Month)", "MICE Group Corporate",
                "Corporate Group (Below 1 Month)", "Leisure Group"]
    bqt_seg = ["MICE Cor", "MICE Gov", "Social Event Wedding", "Social Event Non Wedding"]
    rows = []
    for year, n, growth in ((this_year - 1, 650, 1.0), (this_year, 720, 1.12)):
        for i in range(n):
            start = pd.Timestamp(year, 1, 1) + pd.Timedelta(days=int(rng.integers(0, 365)))
            kind = rng.choice(["FIT", "GROUP ROOM", "GROUP FULLBOARD", "BANQUET ONLY"], p=[.55, .15, .15, .15])
            nights = int(rng.integers(1, 4))
            rooms = int(rng.integers(1, 3 if kind == "FIT" else 30))
            has_room = kind != "BANQUET ONLY"
            has_bqt = kind in ("GROUP FULLBOARD", "BANQUET ONLY")
            adr = rng.normal(950_000, 120_000) * growth
            pax = int(rng.integers(20, 250)) if has_bqt else 0
            days = int(rng.integers(1, 3)) if has_bqt else 0
            rows.append({
                "Business Inquiry": f"Contoh {year}-{i + 1:03d}", "Business Type": kind,
                "Status Event": "Definite" if rng.random() < .9 else "Lost",
                "Sales Person": rng.choice(sales),
                "Room Segment": rng.choice(room_seg) if has_room else None,
                "Check In": start if has_room else pd.NaT,
                "Check Out": start + pd.Timedelta(days=nights) if has_room else pd.NaT,
                "Total RNP": nights * rooms if has_room else 0,
                "Room Revenue": adr * nights * rooms if has_room else 0,
                "Banquet Segment": rng.choice(bqt_seg) if has_bqt else None,
                "Start": start if has_bqt else pd.NaT,
                "End": start + pd.Timedelta(days=days - 1) if has_bqt else pd.NaT,
                "Pax": pax, "Banquet Revenue": pax * days * rng.normal(350_000, 60_000) * growth if has_bqt else 0,
                "Sumber File": "DATA CONTOH",
            })
    return pd.DataFrame(rows)


# ---------------------------------------------------------------------------
# Halaman
# ---------------------------------------------------------------------------
st.markdown(
    f"<div style='background:{NAVY};padding:14px 20px;border-radius:8px;color:white'>"
    "<h2 style='margin:0;color:white'>MTD & YTD: Tahun Ini vs Tahun Lalu</h2>"
    "<div style='opacity:.85'>Room & Banquet · dibaca dari sheet Database template</div></div>",
    unsafe_allow_html=True,
)
st.write("")

with st.sidebar:
    st.header("1. Upload file")
    files = st.file_uploader(
        "File Excel template (boleh lebih dari satu, misal file 2026 dan 2027)",
        type=["xlsx", "xlsm"], accept_multiple_files=True)

    use_demo = st.toggle("Coba pakai data contoh", value=False,
                         help="Data acak buatan untuk melihat cara kerja aplikasi. Bukan data hotel.")

frames, errors = [], []
for f in files or []:
    try:
        frames.append(read_database(f.getvalue(), f.name))
    except Exception as e:  # noqa: BLE001
        errors.append(str(e))
for e in errors:
    st.error(e)

if not frames and use_demo:
    frames.append(demo_database(date.today().year))
    st.warning("Sedang memakai **DATA CONTOH** (angka acak). Upload file Excel untuk melihat data asli.")

if not frames:
    st.info("Upload file Excel di panel kiri untuk mulai. Kalau data tahun lalu dan tahun ini ada di file "
            "berbeda, upload keduanya sekaligus. Mau lihat cara kerjanya dulu? Nyalakan **Coba pakai data contoh**.")
    st.stop()

data_raw = pd.concat(frames, ignore_index=True)

with st.sidebar:
    st.header("2. Periode & filter")
    today = pd.Timestamp(date.today())
    as_of = pd.Timestamp(st.date_input("Tanggal acuan (sampai tanggal)", value=today.date(),
                                       help="MTD = tgl 1 bulan ini s/d tanggal ini. YTD = 1 Januari s/d tanggal ini."))
    data = prepare(data_raw, as_of)

    basis = st.radio("Booking yang dihitung",
                     ["Definite (Actual + OTB)", "Actual saja", "Semua status"],
                     help="Actual = booking Definite yang sudah lewat tanggal acuan. "
                          "OTB = booking Definite yang belum lewat.")
    sales_opts = sorted(s for s in data["Sales Person"].unique() if s)
    sales = st.multiselect("Sales", sales_opts, placeholder="Semua sales")
    bt_opts = sorted(s for s in data["Business Type"].unique() if s)
    btype = st.multiselect("Business Type", bt_opts, placeholder="Semua business type")
    st.caption(f"{len(data):,} baris dibaca dari {len(frames)} file.")

d = data
if basis == "Definite (Actual + OTB)":
    d = d[d["Status Hitung"].isin(["Actual", "OTB"])]
elif basis == "Actual saja":
    d = d[d["Status Hitung"] == "Actual"]
if sales:
    d = d[d["Sales Person"].isin(sales)]
if btype:
    d = d[d["Business Type"].isin(btype)]

cy, ly = as_of.year, as_of.year - 1
mtd_cur, mtd_last = period_bounds(as_of, "MTD"), period_bounds(as_of, "MTD", 1)
ytd_cur, ytd_last = period_bounds(as_of, "YTD"), period_bounds(as_of, "YTD", 1)

st.caption(
    f"Tanggal acuan **{as_of:%d %b %Y}** · MTD {cy}: {mtd_cur[0]:%d %b}–{mtd_cur[1]:%d %b %Y} vs "
    f"{mtd_last[0]:%d %b}–{mtd_last[1]:%d %b %Y} · YTD {cy}: {ytd_cur[0]:%d %b}–{ytd_cur[1]:%d %b %Y} vs "
    f"{ytd_last[0]:%d %b}–{ytd_last[1]:%d %b %Y}")

years_present = set(d["Tgl Booking"].dt.year.dropna().astype(int))
for y in (cy, ly):
    if y not in years_present:
        st.warning(f"Belum ada data booking untuk tahun {y} di file yang di-upload "
                   f"(dengan filter saat ini). Angka {y} akan tampil 0.")

tab_mtd, tab_ytd, tab_month, tab_detail = st.tabs(
    ["📅 MTD", "📈 YTD", "🗓️ Per bulan", "🔎 Rincian"])

for tab, kind, cur_rng, last_rng in ((tab_mtd, "MTD", mtd_cur, mtd_last), (tab_ytd, "YTD", ytd_cur, ytd_last)):
    with tab:
        cur, last = summarize(d, *cur_rng), summarize(d, *last_rng)
        st.subheader(f"{kind} {cy} vs {kind} {ly}")
        kpi_block(cur, last)
        c1, c2 = st.columns([3, 2])
        c1.plotly_chart(bar_compare(cur, last, cy, ly, f"Revenue {kind} (Rp juta)"), **STRETCH)
        c2.markdown("**Tabel perbandingan**")
        c2.dataframe(comparison_table(cur, last), hide_index=True, **STRETCH)

        st.markdown("**Total Revenue per Sales**")
        money_table(breakdown(d, "Sales Person", cur_rng, last_rng))
        s1, s2 = st.columns(2)
        with s1:
            st.markdown("**Room Revenue per Room Segment**")
            money_table(breakdown(d, "Room Segment", cur_rng, last_rng, "Room Revenue"))
        with s2:
            st.markdown("**Banquet Revenue per Banquet Segment**")
            money_table(breakdown(d, "Banquet Segment", cur_rng, last_rng, "Banquet Revenue"))

with tab_month:
    st.subheader(f"Total revenue per bulan: {cy} vs {ly} (s/d {as_of:%d %b})")
    cur_m, last_m = monthly(d, cy, as_of), monthly(d, ly, pd.Timestamp(ly, 12, 31))
    fig = go.Figure()
    fig.add_bar(name=str(ly), x=MONTHS_ID, y=[v / 1e6 if v is not None else None for v in last_m],
                marker_color=LAST_YEAR_GRAY)
    fig.add_bar(name=str(cy), x=MONTHS_ID, y=[v / 1e6 if v is not None else None for v in cur_m],
                marker_color=NAVY)
    fig.update_layout(barmode="group", yaxis_title="Rp juta", height=420,
                      legend=dict(orientation="h", y=1.08), margin=dict(t=30, b=20, l=10, r=10))
    st.plotly_chart(fig, **STRETCH)
    tbl = pd.DataFrame({"Bulan": MONTHS, str(ly): last_m, str(cy): cur_m})
    tbl["Selisih"] = [(c - l) if c is not None and l is not None else None for c, l in zip(cur_m, last_m)]
    tbl["Growth %"] = [(c / l - 1) if c is not None and l else None for c, l in zip(cur_m, last_m)]
    show = tbl.copy()
    for c in (str(ly), str(cy), "Selisih"):
        show[c] = show[c].map(lambda v: rp(v))
    show["Growth %"] = show["Growth %"].map(lambda v: "-" if v is None or pd.isna(v) else f"{v:+.1%}")
    st.dataframe(show, hide_index=True, **STRETCH)
    st.caption(f"Bulan {MONTHS[as_of.month - 1]} {cy} dihitung sampai tanggal {as_of.day} (MTD). "
               f"Tahun {ly} ditampilkan penuh per bulan.")

with tab_detail:
    st.subheader("Data yang dihitung")
    period = st.radio("Periode", ["YTD tahun ini", "YTD tahun lalu", "MTD tahun ini", "MTD tahun lalu"],
                      horizontal=True)
    rng = {"YTD tahun ini": ytd_cur, "YTD tahun lalu": ytd_last,
           "MTD tahun ini": mtd_cur, "MTD tahun lalu": mtd_last}[period]
    mask = in_range(d["Tgl Room"], *rng) | in_range(d["Tgl Banquet"], *rng)
    cols = ["Business Inquiry", "Business Type", "Status Event", "Status Hitung", "Sales Person",
            "Room Segment", "Check In", "Check Out", "Total RNP", "Room Revenue",
            "Banquet Segment", "Start", "End", "Pax", "Banquet Revenue", "Sumber File"]
    detail = d.loc[mask, [c for c in cols if c in d.columns]].sort_values("Check In")
    st.dataframe(detail, hide_index=True, **STRETCH)
    if "Caution" in d.columns:
        incomplete = d.loc[mask & d["Caution"].astype(str).str.startswith("Belum")]
        if len(incomplete):
            st.warning(f"{len(incomplete)} booking di periode ini formnya belum lengkap (kolom Caution).")
    st.download_button("Download data periode ini (CSV)", detail.to_csv(index=False).encode("utf-8"),
                       file_name=f"data_{period.replace(' ', '_')}.csv", mime="text/csv")
