# IMPORT LIBRARY
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go

import sqlite3
import re
import unicodedata
import base64

from pathlib import Path
from datetime import date, datetime

# 1. KONFIGURASI
st.set_page_config(
    page_title="Customer Insight | Waroeng Soerabi",
    page_icon="🍽️",
    layout="wide",
    initial_sidebar_state="expanded"
)

BASE_DIR = Path(__file__).resolve().parent
ASSET_DIR = BASE_DIR / "assets" / "menu_images"
DB_PATH = BASE_DIR / "keuangan_waroeng.db"

ASSET_DIR.mkdir(parents=True, exist_ok=True)

FILES = {
    "menu_excel": BASE_DIR / "Menu Warung Setiabudhi.xlsx",
    "hasil_excel": BASE_DIR / "hasil_analisis_penelitian.xlsx",
    "menu_csv": BASE_DIR / "dataset_menu_final.csv",
    "integrasi_csv": BASE_DIR / "hasil_integrasi_indobert_bertopic.csv",
    "topik_csv": BASE_DIR / "informasi_topik.csv",
    "sentimen_topik_csv": BASE_DIR / "sentimen_berdasarkan_topik.csv",
    "ulasan_topik_csv": BASE_DIR / "hasil_ulasan_bertopik.csv"
}

IMAGE_EXTENSIONS = [".jpg", ".jpeg", ".png", ".webp"]

# 2. WARNA SOREA
COLORS = {
    "green": "#294638",
    "sage": "#718B75",
    "cream": "#F7F6F0",
    "positive": "#718B75",
    "neutral": "#D8B66C",
    "negative": "#C77D70",
    "brown": "#A77C50"
}

# 3. MEMUAT FOTO BACKGROUND
background_path = None

background_folders = [
    BASE_DIR,
    BASE_DIR / "assets",
    ASSET_DIR
]

for folder in background_folders:
    for extension in IMAGE_EXTENSIONS:
        candidate = folder / f"background{extension}"

        if candidate.exists():
            background_path = candidate
            break

    if background_path is not None:
        break

background_style = ""

if background_path is not None:
    with open(background_path, "rb") as image_file:
        encoded_image = base64.b64encode(
            image_file.read()
        ).decode("utf-8")

    mime_type = {
        ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg",
        ".png": "image/png",
        ".webp": "image/webp"
    }[background_path.suffix.lower()]

    background_style = f"""
        background-image:
            linear-gradient(
                rgba(247, 246, 240, 0.38),
                rgba(247, 246, 240, 0.48)
            ),
            url("data:{mime_type};base64,{encoded_image}");

        background-size: cover;
        background-position: center;
        background-repeat: no-repeat;
        background-attachment: fixed;
    """
else:
    background_style = """
        background-color: #F7F6F0;
    """

# 4. TAMPILAN SOREA
st.markdown(f"""
<style>

@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&display=swap');

:root {{
    --page: #F7F6F0;
    --surface: #FFFFFF;
    --ink: #294638;
    --muted: #718B75;
    --line: #E4E9E1;
    --green: #294638;
    --sage: #718B75;
}}

.stApp {{
    {background_style}
    color: var(--ink);
    font-family: 'DM Sans', sans-serif;
}}

[data-testid="stAppViewContainer"] {{
    background: transparent !important;
}}

[data-testid="stMain"] {{
    background: transparent !important;
}}

[data-testid="stMainBlockContainer"] {{
    background: transparent !important;
}}

header[data-testid="stHeader"] {{
    background: rgba(247, 246, 240, 0.10) !important;
}}

.block-container {{
    max-width: 1600px;
    padding: 1.5rem 1.45rem 2.2rem;
}}

h1, h2, h3, h4 {{
    color: var(--ink);
    font-family: 'DM Sans', sans-serif;
    font-weight: 700;
}}

p, label, .stMarkdown {{
    font-family: 'DM Sans', sans-serif;
}}

[data-testid="stSidebar"] {{
    background: linear-gradient(
        180deg,
        #294638,
        #1F352B
    );
    border-right: 1px solid rgba(255,255,255,0.15);
}}

[data-testid="stSidebar"] * {{
    color: #F7F6F0;
}}

[data-testid="stMetric"] {{
    background: rgba(255, 255, 255, 0.88);
    border: 1px solid rgba(255, 255, 255, 0.8);
    border-radius: 15px;
    padding: 14px 16px;
    box-shadow: 0 4px 15px rgba(41, 70, 56, 0.08);
    backdrop-filter: blur(8px);
}}

[data-testid="stMetricValue"] {{
    color: var(--green);
    font-weight: 800;
}}

[data-testid="stMetricLabel"] {{
    color: var(--sage);
}}

[data-testid="stVerticalBlockBorderWrapper"] {{
    background: rgba(255, 255, 255, 0.97) !important;
    border: 2px solid #A8B9A8 !important;
    border-radius: 16px !important;
    box-shadow: 0 3px 12px rgba(41, 70, 56, 0.12) !important;
    backdrop-filter: blur(8px);
    padding: 13px !important;
    transition: border-color 0.2s ease, box-shadow 0.2s ease, transform 0.2s ease;
}}

[data-testid="stVerticalBlockBorderWrapper"]:hover {{
    border-color: #294638 !important;
    box-shadow: 0 7px 18px rgba(41, 70, 56, 0.19) !important;
    transform: translateY(-2px);
}}

[data-testid="stVerticalBlockBorderWrapper"] [data-testid="stImage"] img {{
    width: 100%;
    aspect-ratio: 4 / 3;
    object-fit: cover;
    border-radius: 10px;
}}

.stButton > button {{
    border-radius: 9px;
    font-weight: 650;
    border: 1px solid #718B75;
    transition: 0.2s ease;
}}

.stButton > button:hover {{
    background: #294638;
    color: white;
    border-color: #294638;
}}

.stTextInput input,
.stNumberInput input,
.stSelectbox div[data-baseweb="select"] {{
    border-radius: 9px;
}}

[data-testid="stDataFrame"] {{
    background: rgba(255, 255, 255, 0.92);
    border-radius: 12px;
}}

.dash-brand {{
    font-size: 1.48rem;
    font-weight: 800;
    color: #294638;
}}

.dash-sub {{
    font-size: .72rem;
    color: #718B75;
}}

#MainMenu,
footer {{
    visibility: hidden;
}}

</style>
""", unsafe_allow_html=True)

if background_path is None:
    st.info(
        "Background foto belum dipasang. Aplikasi tetap dapat digunakan "
        "dengan warna dasar krem."
    )

# 5. FUNGSI UMUM
def rupiah(value):
    """Mengubah angka menjadi format mata uang Rupiah."""
    try:
        return "Rp " + f"{float(value):,.0f}".replace(",", ".")
    except (TypeError, ValueError):
        return "Rp 0"


def bersihkan_nama_topik(nama):
    """Membersihkan nama topik BERTopic."""
    if pd.isna(nama):
        return "Tidak diketahui"

    nama = str(nama).strip()

    nama = re.sub(
        r"^\s*-?\d+\s*[_\-:.)]?\s*",
        "",
        nama
    )

    nama = nama.replace("_", " ")
    nama = re.sub(r"\s+", " ", nama).strip()

    if nama.lower() in ["", "nan", "none"]:
        return "Tidak diketahui"

    return nama


def ambil_id_topik(nama):
    """Mengambil ID angka dari nama topik jika tersedia."""
    if pd.isna(nama):
        return None

    hasil = re.match(
        r"^\s*(-?\d+)",
        str(nama).strip()
    )

    if hasil:
        return int(hasil.group(1))

    return None


def normalize_filename(value):
    """Membersihkan nama file agar mudah dicocokkan dengan nama menu."""
    if value is None or pd.isna(value):
        return ""

    value = str(value).strip().lower()
    value = unicodedata.normalize("NFKD", value)

    value = "".join(
        char
        for char in value
        if not unicodedata.combining(char)
    )

    return re.sub(r"[^a-z0-9]", "", value)


def find_col(df, candidates):
    """Mencari nama kolom berdasarkan beberapa kemungkinan nama."""
    if df is None or df.empty:
        return None

    lookup = {
        str(col).strip().lower(): col
        for col in df.columns
    }

    for candidate in candidates:
        key = str(candidate).strip().lower()

        if key in lookup:
            return lookup[key]

    for candidate in candidates:
        key = str(candidate).strip().lower()

        for col in df.columns:
            col_name = str(col).strip().lower()

            if key in col_name:
                return col

    return None


def make_unique_columns(df):
    """Menghindari nama kolom duplikat."""
    df = df.copy()

    new_columns = []
    used = {}

    for col in df.columns:
        name = str(col).strip()

        if name not in used:
            used[name] = 0
            new_columns.append(name)
        else:
            used[name] += 1
            new_columns.append(f"{name}_{used[name]}")

    df.columns = new_columns
    return df


def read_csv_safe(path):
    """Membaca CSV dengan beberapa pilihan encoding."""
    if not path.exists():
        return None

    for encoding in ["utf-8-sig", "utf-8", "latin-1"]:
        try:
            df = pd.read_csv(path, encoding=encoding)

            if df.empty and len(df.columns) == 0:
                continue

            return make_unique_columns(df)

        except Exception:
            continue

    return None


def show_chart(fig, height=360):
    """Mengatur tampilan grafik agar konsisten."""
    fig.update_layout(
        template="plotly_white",
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(
            family="DM Sans",
            color="#29382F"
        ),
        margin=dict(l=20, r=20, t=45, b=25),
        height=height,
        legend_title_text=""
    )

    st.plotly_chart(
        fig,
        use_container_width=True
    )


def safe_dataframe(df, **kwargs):
    """Menampilkan tabel dengan nama kolom unik."""
    if df is None:
        st.info("Data belum tersedia.")
        return

    display = make_unique_columns(df)

    st.dataframe(
        display,
        use_container_width=True,
        **kwargs
    )

# 6. FUNGSI FOTO MENU
def get_menu_image(menu_code, menu_name):
    """Mencari foto berdasarkan nama atau kode menu."""
    if not ASSET_DIR.exists():
        return None

    image_files = [
        file
        for file in ASSET_DIR.iterdir()
        if (
            file.is_file()
            and file.suffix.lower() in IMAGE_EXTENSIONS
        )
    ]

    target_name = normalize_filename(menu_name)

    for file in image_files:
        if normalize_filename(file.stem) == target_name:
            return str(file)

    target_code = normalize_filename(menu_code)

    if target_code:
        for file in image_files:
            if normalize_filename(file.stem) == target_code:
                return str(file)

    return None


def save_menu_image(menu_name, photo):
    """Menyimpan foto menu ke folder assets."""
    safe_name = normalize_filename(menu_name)

    if not safe_name:
        raise ValueError("Nama menu tidak valid.")

    extension = Path(photo.name).suffix.lower()

    if extension not in IMAGE_EXTENSIONS:
        raise ValueError("Format foto tidak didukung.")

    ASSET_DIR.mkdir(parents=True, exist_ok=True)

    for old_file in ASSET_DIR.iterdir():
        if (
            old_file.is_file()
            and old_file.suffix.lower() in IMAGE_EXTENSIONS
            and normalize_filename(old_file.stem) == safe_name
        ):
            old_file.unlink()

    target = ASSET_DIR / f"{safe_name}{extension}"
    target.write_bytes(photo.getbuffer())

    return target

# 7. MEMUAT DATA MENU
@st.cache_data
def load_menu_data():
    menu_path = FILES["menu_excel"]

    if not menu_path.exists():
        alternate = BASE_DIR / "Menu Warung Setiabudhi(1).xlsx"

        if alternate.exists():
            menu_path = alternate

    df = None

    if menu_path.exists():
        try:
            df = pd.read_excel(menu_path)
        except Exception:
            df = None

    if df is None:
        df = read_csv_safe(FILES["menu_csv"])

    if df is None or df.empty:
        return pd.DataFrame(
            columns=["Kode", "Nama", "Jenis", "Kategori", "Harga"]
        )

    df = make_unique_columns(df)

    df.columns = (
        df.columns.astype(str).str.strip()
    )

    rename = {}

    for col in df.columns:
        key = str(col).lower().strip()

        if key in ["nama menu", "nama", "menu", "menu name"]:
            rename[col] = "Nama"
        elif key in ["jenis menu", "jenis", "tipe menu", "type"]:
            rename[col] = "Jenis"
        elif key in ["kategori", "category", "kategori menu"]:
            rename[col] = "Kategori"
        elif key in ["harga jual", "harga", "price", "harga (rp)"]:
            rename[col] = "Harga"
        elif key in ["kode menu", "kode", "id menu", "kode_menu"]:
            rename[col] = "Kode"

    df = df.rename(columns=rename)

    for col in ["Kode", "Nama", "Jenis", "Kategori", "Harga"]:
        if col not in df.columns:
            df[col] = None

    df["Nama"] = df["Nama"].astype("string").str.strip()
    df["Jenis"] = df["Jenis"].astype("string").str.strip()
    df["Kategori"] = df["Kategori"].astype("string").str.strip()

    df["Kategori"] = df["Kategori"].fillna(df["Jenis"])
    df["Kategori"] = (
        df["Kategori"].replace("", pd.NA).fillna("Lainnya")
    )

    df["Harga"] = pd.to_numeric(
        df["Harga"].astype("string").str.replace(
            r"[^0-9]", "", regex=True
        ),
        errors="coerce"
    )

    df = df.dropna(subset=["Nama", "Harga"]).copy()
    df = df[df["Nama"].astype(str).str.strip() != ""]
    df = df.drop_duplicates(subset=["Nama"], keep="first")

    df["Kategori"] = df["Kategori"].replace({
        "Makanan berat": "Makanan Berat",
        "Makanan Berat": "Makanan Berat",
        "Tambahan Topping": "Tambahan/Topping"
    })

    return df.reset_index(drop=True)

# 8. MEMUAT DATA PENELITIAN
@st.cache_data
def load_research_data():
    result = {}

    if FILES["hasil_excel"].exists():
        try:
            book = pd.ExcelFile(FILES["hasil_excel"])

            mapping = {
                "integrasi": "Data Integrasi",
                "topik": "Daftar Topik",
                "sentimen_topik": "Sentimen Topik",
                "periode": "Sentimen Periode",
                "persentase_periode": "Persentase Periode",
                "kategori": "Sentimen Kategori"
            }

            for key, sheet in mapping.items():
                if sheet in book.sheet_names:
                    result[key] = make_unique_columns(
                        pd.read_excel(
                            book,
                            sheet_name=sheet
                        )
                    )

        except Exception as e:
            st.warning(
                f"Sebagian data Excel tidak dapat dibaca: {e}"
            )

    csv_mapping = {
        "integrasi": "integrasi_csv",
        "topik": "topik_csv",
        "sentimen_topik": "sentimen_topik_csv",
        "ulasan_topik": "ulasan_topik_csv"
    }

    for key, file_key in csv_mapping.items():
        if key not in result:
            result[key] = read_csv_safe(FILES[file_key])

    return result


def get_sentiment_column(df):
    """Mencari kolom hasil analisis sentimen."""
    return find_col(
        df,
        [
            "hasil_sentimen",
            "prediksi_sentimen",
            "sentimen",
            "sentiment",
            "label_sentimen"
        ]
    )


def get_review_column(df):
    """Mencari kolom teks ulasan."""
    return find_col(
        df,
        [
            "ulasan_bersih",
            "snippet",
            "ulasan",
            "review",
            "komentar",
            "text"
        ]
    )


def clean_sentiment(series):
    """Menyeragamkan label sentimen."""
    mapping = {
        "positif": "Positif",
        "positive": "Positif",
        "netral": "Netral",
        "neutral": "Netral",
        "negatif": "Negatif",
        "negative": "Negatif"
    }

    return (
        series.astype("string")
        .str.strip()
        .str.lower()
        .map(mapping)
        .fillna("Tidak diketahui")
    )

# 9. DATABASE KEUANGAN
def init_database():
    """Membuat database dan tabel transaksi jika belum tersedia."""
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS transactions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                tanggal TEXT NOT NULL,
                jenis TEXT NOT NULL,
                kategori TEXT NOT NULL,
                keterangan TEXT,
                jumlah REAL NOT NULL,
                metode TEXT,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP
            )
        """)
        conn.commit()


def read_transactions():
    """Mengambil seluruh riwayat transaksi."""
    init_database()

    with sqlite3.connect(DB_PATH) as conn:
        df = pd.read_sql_query(
            """
            SELECT
                id,
                tanggal,
                jenis,
                kategori,
                keterangan,
                jumlah,
                metode
            FROM transactions
            ORDER BY tanggal DESC, id DESC
            """,
            conn
        )

    if not df.empty:
        df["tanggal"] = pd.to_datetime(
            df["tanggal"], errors="coerce"
        )
        df["jumlah"] = pd.to_numeric(
            df["jumlah"], errors="coerce"
        ).fillna(0)
        df["jenis"] = df["jenis"].astype("string").str.strip()
        df["kategori"] = df["kategori"].astype("string").str.strip()
        df = df.dropna(subset=["tanggal"]).copy()

    return df


def save_transaction(
    tanggal,
    jenis,
    kategori,
    keterangan,
    jumlah,
    metode
):
    """Menyimpan transaksi pemasukan atau pengeluaran."""
    if float(jumlah) <= 0:
        raise ValueError("Jumlah transaksi harus lebih dari nol.")

    init_database()

    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            """
            INSERT INTO transactions
            (
                tanggal,
                jenis,
                kategori,
                keterangan,
                jumlah,
                metode
            )
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                tanggal.isoformat(),
                jenis,
                kategori,
                keterangan,
                float(jumlah),
                metode
            )
        )
        conn.commit()


def delete_transaction(transaction_id):
    """Menghapus transaksi berdasarkan ID."""
    init_database()

    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            """
            DELETE FROM transactions
            WHERE id = ?
            """,
            (int(transaction_id),)
        )
        conn.commit()

# 10. MEMUAT SELURUH DATA
menu_df = load_menu_data()
research = load_research_data()

# 10.1 MEMBERSIHKAN NAMA TOPIK
for key in [
    "integrasi",
    "topik",
    "sentimen_topik",
    "ulasan_topik"
]:
    df = research.get(key)

    if df is None or df.empty:
        continue

    df = make_unique_columns(df.copy())

    df.columns = (
        df.columns.astype(str).str.strip()
    )

    kolom_nama_topik = find_col(
        df,
        ["Nama_Topik", "Nama Topik", "topic_name"]
    )

    if kolom_nama_topik is None:
        kandidat_topic = find_col(df, ["Topic", "Topik"])

        if kandidat_topic is not None:
            contoh = (
                df[kandidat_topic]
                .dropna()
                .astype(str)
                .head(5)
            )

            if contoh.str.contains(r"[_]", regex=True).any():
                kolom_nama_topik = kandidat_topic

    if kolom_nama_topik is not None:

        # Simpan ID topik sebelum nama topik dibersihkan.
        id_col = find_col(
            df,
            [
                "Topic_ID",
                "Topic ID",
                "ID_Topik",
                "ID Topik",
                "topic_id"
            ]
        )

        if id_col is None:
            df["ID_Topik"] = (
                df[kolom_nama_topik]
                .apply(ambil_id_topik)
                .astype("Int64")
            )

        df[kolom_nama_topik] = (
            df[kolom_nama_topik]
            .apply(bersihkan_nama_topik)
        )

    research[key] = df

# 10.2 MENYIAPKAN DATA ULASAN DAN TRANSAKSI
reviews = research.get("integrasi")
transactions = read_transactions()

# 11. HEADER DAN NAVIGASI
col_header1, col_header2 = st.columns([3, 1])

with col_header1:
    st.title("🍽️ WAROENG SOREA")
    st.caption(
        "Business Intelligence & Customer Analytics · Bandung"
    )

with col_header2:
    st.write("")
    st.success("● Sistem Aktif")

# 11.1 DAFTAR HALAMAN
pages = [
    "Dashboard",
    "Katalog Menu",
    "Promo Bundling",
    "Dataset & Ulasan",
    "Sentiment Analysis",
    "Topic Modeling",
    "Customer Insights",
    "Keuangan",
    "Riwayat Transaksi"
]

if (
    "page" not in st.session_state
    or st.session_state.page not in pages
):
    st.session_state.page = "Dashboard"

# 11.2 SIDEBAR NAVIGASI
with st.sidebar:
    st.markdown("**WSB**")
    st.caption("WAROENG SOREA")
    st.divider()

    selected = st.radio(
        "MENU UTAMA",
        pages,
        index=pages.index(st.session_state.page)
    )

    st.session_state.page = selected
    st.divider()

    st.caption("Data penelitian dan transaksi usaha")
    st.caption("© WAROENG SOREA · 2026")

# 11.3 HALAMAN AKTIF
page = st.session_state.page
st.divider()

# 12. DASHBOARD
if page == "Dashboard":

    st.title("Dashboard")

    tx = read_transactions()
    today = date.today()

    if tx.empty or tx["tanggal"].dropna().empty:
        date_from = date(today.year, today.month, 1)
        date_to = today
    else:
        latest = tx["tanggal"].max().date()
        date_from = date(latest.year, latest.month, 1)
        date_to = latest

    col1, col2 = st.columns(2)

    start_date = col1.date_input(
        "Dari tanggal",
        value=date_from
    )

    end_date = col2.date_input(
        "Sampai tanggal",
        value=date_to
    )

    if start_date > end_date:
        st.error(
            "Tanggal awal tidak boleh melebihi tanggal akhir."
        )
        filtered_tx = tx.iloc[0:0].copy()

    elif not tx.empty:
        filtered_tx = tx[
            (tx["tanggal"].dt.date >= start_date)
            & (tx["tanggal"].dt.date <= end_date)
        ].copy()
    else:
        filtered_tx = tx.copy()

    income = filtered_tx.loc[
        filtered_tx["jenis"] == "Pemasukan",
        "jumlah"
    ].sum()

    expense = filtered_tx.loc[
        filtered_tx["jenis"] == "Pengeluaran",
        "jumlah"
    ].sum()

    profit = income - expense
    margin = profit / income * 100 if income else 0

    review_total = len(reviews) if reviews is not None else 0

    k = st.columns(5)

    k[0].metric("Pemasukan", rupiah(income))
    k[1].metric("Pengeluaran", rupiah(expense))
    k[2].metric("Laba Bersih", rupiah(profit))
    k[3].metric("Margin Bersih", f"{margin:.1f}%")
    k[4].metric(
        "Total Ulasan",
        f"{review_total:,}".replace(",", ".")
    )

    if not filtered_tx.empty:

        daily = filtered_tx.assign(
            Tanggal=filtered_tx["tanggal"].dt.date
        ).groupby(
            ["Tanggal", "jenis"],
            as_index=False
        )["jumlah"].sum()

        st.subheader("Tren Pemasukan dan Pengeluaran")

        show_chart(
            px.line(
                daily,
                x="Tanggal",
                y="jumlah",
                color="jenis",
                markers=True,
                title="Grafik Transaksi Harian"
            )
        )

        monthly = filtered_tx.assign(
            Bulan=filtered_tx["tanggal"].dt.to_period("M").astype(str)
        ).pivot_table(
            index="Bulan",
            columns="jenis",
            values="jumlah",
            aggfunc="sum",
            fill_value=0
        ).reset_index()

        for col in ["Pemasukan", "Pengeluaran"]:
            if col not in monthly.columns:
                monthly[col] = 0

        monthly["Laba Bersih"] = (
            monthly["Pemasukan"] - monthly["Pengeluaran"]
        )

        st.subheader("Laba Bersih per Bulan")

        show_chart(
            px.bar(
                monthly,
                x="Bulan",
                y="Laba Bersih",
                title="Perkembangan Laba Bersih"
            )
        )

        safe_dataframe(monthly, hide_index=True)

        expenses = filtered_tx[
            filtered_tx["jenis"] == "Pengeluaran"
        ].groupby(
            "kategori",
            as_index=False
        )["jumlah"].sum()

        if not expenses.empty:
            st.subheader("Pengeluaran Berdasarkan Kategori")

            show_chart(
                px.pie(
                    expenses,
                    names="kategori",
                    values="jumlah",
                    hole=0.5
                )
            )

    else:
        st.info("Belum ada transaksi pada periode ini.")

    st.subheader("Ringkasan Sentimen Pelanggan")

    if reviews is not None and not reviews.empty:
        sentiment_col = get_sentiment_column(reviews)

        if sentiment_col:
            sentiment_counts = clean_sentiment(
                reviews[sentiment_col]
            ).value_counts()

            sentiment_display = (
                sentiment_counts
                .rename_axis("Sentimen")
                .reset_index(name="Jumlah")
            )

            safe_dataframe(sentiment_display, hide_index=True)

            show_chart(
                px.pie(
                    sentiment_display,
                    names="Sentimen",
                    values="Jumlah",
                    hole=0.5,
                    title="Distribusi Sentimen Pelanggan"
                )
            )
        else:
            st.warning("Kolom sentimen tidak ditemukan.")
    else:
        st.info("Dataset ulasan belum tersedia.")
        
# 13. KATALOG MENU
elif page == "Katalog Menu":

    st.title("Katalog Menu")

    st.caption(
        "Daftar menu dan harga berdasarkan file Excel. "
        "Foto dapat ditambahkan melalui bagian bawah halaman."
    )

    if menu_df.empty:
        st.warning(
            "Data menu belum ditemukan. Pastikan file Excel "
            "berada satu folder dengan app.py."
        )

    else:
        categories = ["Semua"] + sorted(
            menu_df["Kategori"]
            .dropna()
            .astype(str)
            .loc[lambda values: values.str.strip() != ""]
            .unique()
            .tolist()
        )

        col1, col2 = st.columns([1, 2])

        category_filter = col1.selectbox(
            "Kategori menu",
            categories
        )

        keyword = col2.text_input(
            "Cari nama menu",
            placeholder="Ketik nama menu..."
        )

        view = menu_df.copy()

        if category_filter != "Semua":
            view = view[
                view["Kategori"].astype(str) == category_filter
            ]

        if keyword.strip():
            view = view[
                view["Nama"].astype(str).str.contains(
                    keyword.strip(),
                    case=False,
                    na=False
                )
            ]

        image_count = sum(
            get_menu_image(row["Kode"], row["Nama"]) is not None
            for _, row in view.iterrows()
        )

        st.caption(
            f"Menampilkan {len(view)} menu · "
            f"{image_count} foto ditemukan."
        )

        cols = st.columns(4)

        for idx, (_, row) in enumerate(view.iterrows()):
            with cols[idx % 4]:
                image_path = get_menu_image(
                    row["Kode"],
                    row["Nama"]
                )

                with st.container(border=True):
                    if image_path:
                        st.image(
                            image_path,
                            use_container_width=True
                        )
                    else:
                        st.markdown(
                            """
                            <div style="
                                height:145px;
                                border-radius:10px;
                                background:#E9EFE8;
                                display:flex;
                                align-items:center;
                                justify-content:center;
                                font-size:42px;">
                                🍽️
                            </div>
                            """,
                            unsafe_allow_html=True
                        )
                        st.caption("Foto belum ditambahkan")

                    st.markdown(f"**{row['Nama']}**")
                    st.caption(
                        f"{row['Kategori']} · Kode {row['Kode']}"
                    )
                    st.markdown(f"**{rupiah(row['Harga'])}**")

        st.divider()
        st.subheader("Tambah atau Perbarui Foto Menu")

        st.caption(
            "Foto akan disimpan ke folder assets/menu_images "
            "menggunakan nama menu."
        )

        selected_menu = st.selectbox(
            "Pilih menu",
            menu_df["Nama"].astype(str).tolist(),
            key="photo_menu"
        )

        photo = st.file_uploader(
            "Pilih foto menu",
            type=["jpg", "jpeg", "png", "webp"],
            key="menu_photo_upload"
        )

        if photo is not None:
            st.image(
                photo,
                caption=f"Pratinjau foto: {selected_menu}",
                width=250
            )

            if st.button("Simpan Foto Menu", type="primary"):
                try:
                    target = save_menu_image(selected_menu, photo)
                    st.success(
                        f"Foto berhasil disimpan: {target.name}"
                    )
                    st.rerun()
                except Exception as error:
                    st.error(
                        f"Gagal menyimpan foto: {error}"
                    )

# 14. PROMO BUNDLING
elif page == "Promo Bundling":

    st.title("Promo Bundling")

    st.caption(
        "Buat paket menu dan rekomendasi promo berdasarkan "
        "momen perayaan atau periode tertentu."
    )

    if menu_df.empty:
        st.warning("Data menu belum tersedia.")

    else:
        promo_options = {
            "Natal": {
                "diskon": 15,
                "deskripsi": "Paket kebersamaan untuk merayakan Natal."
            },
            "Lebaran": {
                "diskon": 15,
                "deskripsi": "Paket menu untuk silaturahmi dan kumpul keluarga."
            },
            "Tahun Baru": {
                "diskon": 20,
                "deskripsi": "Paket spesial malam pergantian tahun."
            },
            "Ramadan": {
                "diskon": 10,
                "deskripsi": "Paket berbuka puasa bersama."
            },
            "Akhir Pekan": {
                "diskon": 10,
                "deskripsi": "Promo santai untuk akhir pekan."
            },
            "Promo Bebas": {
                "diskon": 0,
                "deskripsi": "Buat promo sesuai kebutuhan usaha."
            }
        }

        st.subheader("1. Pilih Tema Promo")

        selected_promo = st.selectbox(
            "Tema promo",
            list(promo_options.keys())
        )

        promo_info = promo_options[selected_promo]
        st.info(promo_info["deskripsi"])

        col1, col2 = st.columns(2)

        promo_start = col1.date_input(
            "Tanggal mulai promo",
            value=date.today(),
            key="promo_start"
        )

        promo_end = col2.date_input(
            "Tanggal berakhir promo",
            value=date.today(),
            key="promo_end"
        )

        food = menu_df.copy()
        food["Harga"] = pd.to_numeric(
            food["Harga"],
            errors="coerce"
        )
        food = food.dropna(subset=["Harga"])

        st.divider()
        st.subheader("2. Rekomendasi Paket Promo")

        categories = sorted(
            food["Kategori"].dropna().astype(str).unique()
        )

        if categories:
            selected_category = st.selectbox(
                "Pilih kategori rekomendasi",
                categories
            )

            recommended = food[
                food["Kategori"].astype(str) == selected_category
            ].nsmallest(3, "Harga")

            if len(recommended) >= 2:
                st.write(
                    f"Rekomendasi paket kategori {selected_category}:"
                )

                safe_dataframe(
                    recommended[["Nama", "Harga"]],
                    hide_index=True
                )

                if st.button("Gunakan Rekomendasi Paket"):
                    st.session_state["promo_items"] = (
                        recommended["Nama"].astype(str).tolist()
                    )
                    st.rerun()
            else:
                st.info(
                    "Belum cukup menu dalam kategori ini "
                    "untuk membuat rekomendasi."
                )

        st.divider()
        st.subheader("3. Pilih Menu Bundling")

        menu_options = food["Nama"].astype(str).tolist()

        selected_items = st.multiselect(
            "Pilih minimal dua menu",
            menu_options,
            key="promo_items"
        )

        st.subheader("4. Atur Diskon")

        discount = st.slider(
            "Diskon bundling (%)",
            min_value=0,
            max_value=50,
            value=promo_info["diskon"],
            step=5
        )

        if len(selected_items) >= 2:
            bundle = food[
                food["Nama"].isin(selected_items)
            ].copy()

            normal_total = float(bundle["Harga"].sum())
            saving = normal_total * discount / 100
            promo_total = normal_total - saving

            col1, col2, col3 = st.columns(3)

            col1.metric("Harga Normal", rupiah(normal_total))
            col2.metric("Potongan Harga", rupiah(saving))
            col3.metric("Harga Promo", rupiah(promo_total))

            st.subheader("Rincian Paket")

            safe_dataframe(
                bundle[["Nama", "Kategori", "Harga"]],
                hide_index=True
            )

            st.success(
                f"Paket {selected_promo}: {len(bundle)} menu "
                f"dengan diskon {discount}%."
            )

            if promo_start > promo_end:
                st.error(
                    "Tanggal mulai tidak boleh melebihi "
                    "tanggal berakhir."
                )
            else:
                st.caption(
                    f"Periode promo: "
                    f"{promo_start.strftime('%d-%m-%Y')} "
                    f"sampai {promo_end.strftime('%d-%m-%Y')}"
                )

            promo_text = (
                f"PROMO SPESIAL {selected_promo.upper()}!\n\n"
                f"Yuk nikmati paket spesial Waroeng Soerabi dan Bakso Setiabudhi!\n"
                f"Menu: {', '.join(bundle['Nama'].astype(str))}\n"
                f"Harga normal: {rupiah(normal_total)}\n"
                f"Diskon: {discount}%\n"
                f"Harga promo: {rupiah(promo_total)}\n"
                f"Periode: {promo_start.strftime('%d-%m-%Y')} "
                f"sampai {promo_end.strftime('%d-%m-%Y')}\n\n"
                "Buruan nikmati promo spesialnya!"
            )

            st.text_area(
                "Teks promosi siap digunakan",
                value=promo_text,
                height=180
            )

            st.download_button(
                "Unduh Informasi Promo",
                data=promo_text.encode("utf-8"),
                file_name=(
                    f"promo_{normalize_filename(selected_promo)}.txt"
                ),
                mime="text/plain"
            )

        else:
            st.info(
                "Pilih minimal dua menu untuk melihat "
                "perhitungan harga bundling."
            )

# 15. DATASET DAN PENCARIAN ULASAN
elif page == "Dataset & Ulasan":

    st.title("Dataset dan Pencarian Ulasan")

    if reviews is None or reviews.empty:
        st.warning("Dataset ulasan belum tersedia.")

    else:
        st.metric(
            "Jumlah Ulasan",
            f"{len(reviews):,}".replace(",", ".")
        )

        review_col = get_review_column(reviews)
        rating_col = find_col(
            reviews,
            ["rating_review", "rating"]
        )
        sentiment_col = get_sentiment_column(reviews)
        topic_col = find_col(
            reviews,
            ["nama_topik", "topic", "topik"]
        )

        keyword = st.text_input(
            "Cari kata atau kalimat dalam ulasan"
        )

        f1, f2, f3 = st.columns(3)

        sentiments = ["Semua"]

        if sentiment_col:
            sentiments += sorted(
                reviews[sentiment_col]
                .dropna()
                .astype(str)
                .unique()
                .tolist()
            )

        sentiment_filter = f1.selectbox(
            "Sentimen",
            sentiments
        )

        ratings = ["Semua"]

        if rating_col:
            ratings += sorted(
                reviews[rating_col].dropna().unique().tolist(),
                reverse=True
            )

        rating_filter = f2.selectbox(
            "Rating",
            ratings
        )

        topics_filter = ["Semua"]

        if topic_col:
            topics_filter += sorted(
                reviews[topic_col]
                .dropna()
                .astype(str)
                .unique()
                .tolist()
            )

        topic_filter = f3.selectbox(
            "Topik",
            topics_filter
        )

        result = reviews.copy()

        if keyword.strip():
            if review_col:
                result = result[
                    result[review_col].astype(str).str.contains(
                        keyword.strip(),
                        case=False,
                        na=False
                    )
                ]
            else:
                st.warning("Kolom teks ulasan tidak ditemukan.")

        if sentiment_filter != "Semua" and sentiment_col:
            if sentiment_filter in ["Positif", "Netral", "Negatif"]:
                result = result[
                    clean_sentiment(result[sentiment_col])
                    == sentiment_filter
                ]
            else:
                result = result[
                    result[sentiment_col].astype(str)
                    == sentiment_filter
                ]

        if rating_filter != "Semua" and rating_col:
            result = result[
                result[rating_col].astype(str)
                == str(rating_filter)
            ]

        if topic_filter != "Semua" and topic_col:
            result = result[
                result[topic_col].astype(str) == topic_filter
            ]

        st.caption(f"Ditemukan {len(result)} ulasan.")

        safe_dataframe(
            result.head(500),
            height=430,
            hide_index=True
        )

        st.download_button(
            "Unduh hasil pencarian CSV",
            data=result.to_csv(index=False).encode("utf-8-sig"),
            file_name="hasil_pencarian_ulasan.csv",
            mime="text/csv"
        )

# 16. SENTIMENT ANALYSIS INDOBERT
elif page == "Sentiment Analysis":

    st.title("Analisis Sentimen IndoBERT")

    st.caption(
        "Menampilkan hasil prediksi IndoBERT dari dataset "
        "yang sudah diproses dan diekspor."
    )

    if reviews is None or reviews.empty:
        st.warning("Data hasil IndoBERT belum ditemukan.")

    else:
        sentiment_col = get_sentiment_column(reviews)
        review_col = get_review_column(reviews)
        rating_col = find_col(
            reviews,
            ["rating_review", "rating"]
        )

        if sentiment_col is None:
            st.error("Kolom sentimen tidak ditemukan.")

        else:
            sentiment = clean_sentiment(
                reviews[sentiment_col]
            )

            positive = (sentiment == "Positif").sum()
            neutral = (sentiment == "Netral").sum()
            negative = (sentiment == "Negatif").sum()

            total = len(reviews)

            c1, c2, c3, c4 = st.columns(4)

            c1.metric("Total Ulasan", total)
            c2.metric("Positif", int(positive))
            c3.metric("Netral", int(neutral))
            c4.metric("Negatif", int(negative))

            chart_data = pd.DataFrame({
                "Sentimen": ["Positif", "Netral", "Negatif"],
                "Jumlah": [positive, neutral, negative]
            })

            left, right = st.columns(2)

            with left:
                show_chart(
                    px.pie(
                        chart_data,
                        names="Sentimen",
                        values="Jumlah",
                        hole=0.55,
                        color="Sentimen",
                        color_discrete_map={
                            "Positif": COLORS["positive"],
                            "Netral": COLORS["neutral"],
                            "Negatif": COLORS["negative"]
                        },
                        title="Distribusi Sentimen"
                    )
                )

            with right:
                chart_data["Persentase"] = (
                    chart_data["Jumlah"] / total * 100
                    if total else 0
                )

                safe_dataframe(
                    chart_data,
                    hide_index=True
                )

                if rating_col:
                    show_chart(
                        px.histogram(
                            reviews,
                            x=rating_col,
                            title="Distribusi Rating"
                        )
                    )

            if review_col:
                st.subheader("Contoh Hasil Prediksi")

                prediction_display = pd.DataFrame({
                    "Ulasan": reviews[review_col].astype(str),
                    "Sentimen": sentiment
                })

                if rating_col:
                    prediction_display["Rating"] = (
                        reviews[rating_col].values
                    )

                safe_dataframe(
                    prediction_display.head(30),
                    hide_index=True
                )

# 17. TOPIC MODELING BERTOPIC
elif page == "Topic Modeling":

    st.title("Topic Modeling BERTopic")

    st.caption(
        "Pengelompokan ulasan pelanggan berdasarkan kemiripan "
        "kata dan tema menggunakan metode BERTopic."
    )

    topics = research.get("topik")
    topic_reviews = research.get("ulasan_topik")

    if topic_reviews is None or topic_reviews.empty:
        topic_reviews = research.get("integrasi")

    # 17.1 INFORMASI TOPIK
    if topics is None or topics.empty:
        st.warning("Informasi topik belum tersedia.")

    else:
        topics = make_unique_columns(topics.copy())

        topics.columns = (
            topics.columns.astype(str).str.strip()
        )

        topic_id = find_col(
            topics,
            [
                "Topic_ID",
                "Topic ID",
                "ID_Topik",
                "No.",
                "No",
                "topic_id",
                "Topic"
            ]
        )

        count_col = find_col(
            topics,
            [
                "Count",
                "jumlah_ulasan",
                "jumlah",
                "Total"
            ]
        )

        name_topic_col = find_col(
            topics,
            [
                "Nama_Topik",
                "Nama Topik",
                "topic_name"
            ]
        )

        if name_topic_col:

            topics["Nama_Topik_Bersih"] = (
                topics[name_topic_col]
                .apply(bersihkan_nama_topik)
            )

            if topic_id is None:
                topics["ID_Topik_Bersih"] = (
                    topics[name_topic_col]
                    .apply(ambil_id_topik)
                )
                topic_id = "ID_Topik_Bersih"

        elif topic_id:

            nilai_topic = topics[topic_id].astype("string")

            if nilai_topic.str.contains(
                r"^\s*-?\d+[_\-:.)]",
                regex=True,
                na=False
            ).any():

                topics["Nama_Topik_Bersih"] = (
                    nilai_topic.apply(bersihkan_nama_topik)
                )

                topics["ID_Topik_Bersih"] = (
                    nilai_topic.apply(ambil_id_topik)
                )

                topic_id = "ID_Topik_Bersih"

            else:
                topics["Nama_Topik_Bersih"] = (
                    "Topik " + nilai_topic
                )

        else:
            topics["Nama_Topik_Bersih"] = "Tidak diketahui"

        topics["_topic_number"] = pd.to_numeric(
            topics[topic_id],
            errors="coerce"
        ) if topic_id else pd.Series(
            pd.NA,
            index=topics.index
        )

        if count_col:
            topics["_count_number"] = pd.to_numeric(
                topics[count_col],
                errors="coerce"
            ).fillna(0)
        else:
            topics["_count_number"] = 0

        outlier_mask = topics["_topic_number"] == -1

        main_topics = topics.loc[
            ~outlier_mask
        ].copy()

        outlier_reviews = int(
            topics.loc[
                outlier_mask,
                "_count_number"
            ].sum()
        )

        total_reviews = int(
            topics["_count_number"].sum()
        )

        total_main_reviews = int(
            main_topics["_count_number"].sum()
        )

        st.subheader("Ringkasan Topic Modeling")

        c1, c2, c3 = st.columns(3)

        c1.metric(
            "Jumlah Topik Utama",
            len(main_topics)
        )

        c2.metric(
            "Jumlah Ulasan Topik Utama",
            f"{total_main_reviews:,}".replace(",", ".")
        )

        c3.metric(
            "Ulasan Outlier",
            f"{outlier_reviews:,}".replace(",", ".")
        )

        st.caption(
            "Total ulasan berdasarkan informasi topik: "
            f"{total_reviews:,}".replace(",", ".")
        )

        # 17.2 DISTRIBUSI JUMLAH ULASAN PER TOPIK
        st.divider()

        st.subheader(
            "1. Distribusi Jumlah Ulasan per Topik"
        )

        if count_col and not main_topics.empty:

            chart_topics = main_topics.copy()

            chart_topics["Label Topik"] = (
                "Topik "
                + chart_topics["_topic_number"]
                .astype("Int64")
                .astype(str)
                + " - "
                + chart_topics["Nama_Topik_Bersih"].astype(str)
            )

            fig = px.bar(
                chart_topics,
                x="Label Topik",
                y="_count_number",
                title="Jumlah Ulasan pada Setiap Topik",
                color_discrete_sequence=[COLORS["sage"]],
                labels={
                    "Label Topik": "Nama Topik",
                    "_count_number": "Jumlah Ulasan"
                },
                hover_data={
                    "_topic_number": True
                }
            )

            fig.update_layout(
                xaxis_tickangle=-35,
                xaxis_title="Topik",
                yaxis_title="Jumlah Ulasan"
            )

            show_chart(fig, height=430)

        else:
            st.info(
                "Grafik belum dapat ditampilkan. "
                "Pastikan kolom jumlah ulasan tersedia."
            )

        # 17.3 TABEL INFORMASI TOPIK
        st.divider()
        st.subheader("2. Informasi Topik")

        display_topics = topics.copy()

        if name_topic_col:
            display_topics[name_topic_col] = (
                display_topics["Nama_Topik_Bersih"]
            )
        else:
            display_topics["Nama_Topik"] = (
                display_topics["Nama_Topik_Bersih"]
            )

        display_topics = display_topics.drop(
            columns=[
                "_topic_number",
                "_count_number",
                "Nama_Topik_Bersih",
                "ID_Topik_Bersih"
            ],
            errors="ignore"
        )

        safe_dataframe(
            display_topics,
            hide_index=True
        )

        st.caption(
            "Topik -1 merupakan kelompok outlier yang tidak "
            "masuk ke dalam perhitungan topik utama."
        )

    # 17.4 CONTOH ULASAN BERDASARKAN TOPIK
    st.divider()
    st.subheader("3. Contoh Ulasan Berdasarkan Topik")

    if topic_reviews is not None and not topic_reviews.empty:

        topic_reviews = make_unique_columns(
            topic_reviews.copy()
        )

        review_col = get_review_column(topic_reviews)

        review_topic_col = find_col(
            topic_reviews,
            [
                "Nama_Topik",
                "Nama Topik",
                "Nama_Topik_Bersih",
                "topic_name"
            ]
        )

        review_sentiment_col = get_sentiment_column(
            topic_reviews
        )

        review_id_col = find_col(
            topic_reviews,
            [
                "Topic_ID",
                "Topic ID",
                "ID_Topik",
                "No.",
                "No",
                "topic_id",
                "Topic"
            ]
        )

        if review_topic_col:

            topic_reviews["Nama_Topik_Bersih"] = (
                topic_reviews[review_topic_col]
                .apply(bersihkan_nama_topik)
            )

        elif review_id_col:

            topic_reviews["Nama_Topik_Bersih"] = (
                "Topik "
                + topic_reviews[review_id_col].astype("string")
            )

        if review_col:

            display_reviews = pd.DataFrame()

            display_reviews["Ulasan"] = (
                topic_reviews[review_col].astype(str)
            )

            if review_id_col:
                display_reviews["No."] = pd.to_numeric(
                    topic_reviews[review_id_col],
                    errors="coerce"
                ).astype("Int64")

            if "Nama_Topik_Bersih" in topic_reviews.columns:
                display_reviews["Nama_Topik"] = (
                    topic_reviews["Nama_Topik_Bersih"]
                )

            if review_sentiment_col:
                display_reviews["Sentimen"] = clean_sentiment(
                    topic_reviews[review_sentiment_col]
                )

            display_reviews = display_reviews[
                display_reviews["Ulasan"].str.strip() != ""
            ]

            if not display_reviews.empty:
                safe_dataframe(
                    display_reviews.head(100),
                    hide_index=True
                )
            else:
                st.info(
                    "Belum terdapat teks ulasan yang dapat ditampilkan."
                )

        else:
            st.warning(
                "Kolom teks ulasan tidak ditemukan pada dataset integrasi."
            )

    else:
        st.warning(
            "Data ulasan belum ditemukan. "
            "Periksa kembali file hasil integrasi IndoBERT dan BERTopic."
        )

# 18. CUSTOMER INSIGHTS
elif page == "Customer Insights":

    st.title("Customer Insights")

    st.caption(
        "Analisis sentimen, topik pembicaraan, kategori menu, "
        "periode ulasan, dan masukan pelanggan."
    )

    if reviews is None or reviews.empty:
        st.warning("Data ulasan belum tersedia.")

    else:
        insight_df = make_unique_columns(reviews.copy())

        sentiment_col = get_sentiment_column(insight_df)
        review_col = get_review_column(insight_df)

        topic_col = find_col(
            insight_df,
            [
                "Nama_Topik",
                "Nama Topik",
                "topic_name"
            ]
        )

        topic_id_col = find_col(
            insight_df,
            [
                "Topic_ID",
                "Topic ID",
                "ID_Topik",
                "ID Topik",
                "No.",
                "No",
                "topic_id",
                "id_topik"
            ]
        )

        if topic_col is None:

            possible_topic = find_col(
                insight_df,
                ["Topic", "topik"]
            )

            if possible_topic:

                sample = (
                    insight_df[possible_topic]
                    .dropna()
                    .astype(str)
                    .head(20)
                )

                if sample.str.contains(
                    r"[_\-]",
                    regex=True
                ).any():
                    topic_col = possible_topic

                elif topic_id_col is None:
                    topic_id_col = possible_topic

        period_col = find_col(
            insight_df,
            [
                "periode_khusus",
                "periode",
                "bulan"
            ]
        )

        category_col = find_col(
            insight_df,
            [
                "kategori_menu",
                "teks_kategori",
                "kategori"
            ]
        )

        # MEMBERSIHKAN DATA TOPIK
        if topic_col:

            insight_df["Nama_Topik_Bersih"] = (
                insight_df[topic_col]
                .apply(bersihkan_nama_topik)
            )

            if topic_id_col:

                topic_id_values = pd.to_numeric(
                    insight_df[topic_id_col],
                    errors="coerce"
                )

                topic_id_from_name = insight_df[topic_col].apply(
                    ambil_id_topik
                )

                insight_df["No_Topik"] = (
                    topic_id_values
                    .fillna(topic_id_from_name)
                    .astype("Int64")
                )

            else:

                insight_df["No_Topik"] = (
                    insight_df[topic_col]
                    .apply(ambil_id_topik)
                    .astype("Int64")
                )

        elif topic_id_col:

            insight_df["No_Topik"] = pd.to_numeric(
                insight_df[topic_id_col],
                errors="coerce"
            ).astype("Int64")

            insight_df["Nama_Topik_Bersih"] = (
                "Topik "
                + insight_df["No_Topik"].astype("string")
            )

        # MEMBERSIHKAN SENTIMEN
        if sentiment_col is None:

            st.warning(
                "Kolom sentimen tidak ditemukan dalam dataset."
            )

        else:

            insight_df["Sentimen_Bersih"] = clean_sentiment(
                insight_df[sentiment_col]
            )

            sentiment_order = [
                "Positif",
                "Netral",
                "Negatif"
            ]

            # 18.1 RINGKASAN SENTIMEN
            st.divider()
            st.subheader("1. Ringkasan Sentimen Pelanggan")

            positive = (
                insight_df["Sentimen_Bersih"] == "Positif"
            ).sum()

            neutral = (
                insight_df["Sentimen_Bersih"] == "Netral"
            ).sum()

            negative = (
                insight_df["Sentimen_Bersih"] == "Negatif"
            ).sum()

            total_sentimen = positive + neutral + negative

            if total_sentimen > 0:

                c1, c2, c3 = st.columns(3)

                c1.metric(
                    "Sentimen Positif",
                    f"{positive / total_sentimen * 100:.1f}%"
                )

                c2.metric(
                    "Sentimen Netral",
                    f"{neutral / total_sentimen * 100:.1f}%"
                )

                c3.metric(
                    "Sentimen Negatif",
                    f"{negative / total_sentimen * 100:.1f}%"
                )

                sentiment_summary = pd.DataFrame({
                    "Sentimen": sentiment_order,
                    "Jumlah": [
                        positive,
                        neutral,
                        negative
                    ]
                })

                show_chart(
                    px.pie(
                        sentiment_summary,
                        names="Sentimen",
                        values="Jumlah",
                        hole=0.5,
                        color="Sentimen",
                        color_discrete_map={
                            "Positif": COLORS["positive"],
                            "Netral": COLORS["neutral"],
                            "Negatif": COLORS["negative"]
                        },
                        title="Distribusi Sentimen Pelanggan"
                    )
                )

            else:
                st.info(
                    "Belum ada data sentimen yang dapat dihitung."
                )

            # 18.2 SENTIMEN BERDASARKAN TOPIK
            if (
                "Nama_Topik_Bersih" in insight_df.columns
                and "No_Topik" in insight_df.columns
            ):

                st.divider()
                st.subheader("2. Sentimen Berdasarkan Topik")

                topic_analysis = insight_df[
                    insight_df["No_Topik"] != -1
                ].copy()

                topic_analysis = topic_analysis.dropna(
                    subset=["Nama_Topik_Bersih"]
                )

                if not topic_analysis.empty:

                    cross = pd.crosstab(
                        index=[
                            topic_analysis["No_Topik"],
                            topic_analysis["Nama_Topik_Bersih"]
                        ],
                        columns=topic_analysis["Sentimen_Bersih"]
                    )

                    cross.index.names = [
                        "No.",
                        "Nama_Topik"
                    ]

                    cross = cross.reindex(
                        columns=sentiment_order,
                        fill_value=0
                    )

                    cross_display = (
                        cross.reset_index()
                        .sort_values(
                            "No.",
                            ascending=True,
                            na_position="last"
                        )
                    )

                    safe_dataframe(
                        cross_display,
                        hide_index=True
                    )

                    melted = (
                        cross.reset_index()
                        .melt(
                            id_vars=["No.", "Nama_Topik"],
                            var_name="Sentimen",
                            value_name="Jumlah"
                        )
                    )

                    fig = px.bar(
                        melted,
                        x="Nama_Topik",
                        y="Jumlah",
                        color="Sentimen",
                        barmode="group",
                        title="Perbandingan Sentimen per Topik",
                        color_discrete_map={
                            "Positif": COLORS["positive"],
                            "Netral": COLORS["neutral"],
                            "Negatif": COLORS["negative"]
                        },
                        hover_data=["No."]
                    )

                    fig.update_layout(
                        xaxis_title="Nama Topik",
                        yaxis_title="Jumlah Ulasan",
                        xaxis_tickangle=-35
                    )

                    show_chart(fig, height=430)

                    # 18.3 TOPIK DENGAN SENTIMEN NEGATIF
                    st.subheader(
                        "3. Topik dengan Ulasan Negatif Terbanyak"
                    )

                    negative_topics = (
                        cross["Negatif"]
                        .reset_index(name="Jumlah")
                        .sort_values(
                            "Jumlah",
                            ascending=False
                        )
                    )

                    negative_topics = negative_topics[
                        negative_topics["Jumlah"] > 0
                    ].head(10)

                    if not negative_topics.empty:

                        fig_negative = px.bar(
                            negative_topics,
                            x="Jumlah",
                            y="Nama_Topik",
                            orientation="h",
                            title=(
                                "10 Topik dengan Ulasan "
                                "Negatif Terbanyak"
                            ),
                            color_discrete_sequence=[
                                COLORS["negative"]
                            ],
                            hover_data=["No."]
                        )

                        fig_negative.update_layout(
                            xaxis_title="Jumlah Ulasan Negatif",
                            yaxis_title="Nama Topik",
                            yaxis={
                                "categoryorder": "total ascending"
                            }
                        )

                        show_chart(fig_negative)

                    else:
                        st.info(
                            "Belum terdapat ulasan negatif "
                            "pada topik utama."
                        )

                else:
                    st.info(
                        "Belum ada data topik utama untuk dianalisis."
                    )

            # 18.4 SENTIMEN BERDASARKAN KATEGORI MENU
            if category_col:

                st.divider()
                st.subheader(
                    "4. Sentimen Berdasarkan Kategori Menu"
                )

                category_data = insight_df[
                    [category_col, "Sentimen_Bersih"]
                ].dropna().copy()

                category_data[category_col] = (
                    category_data[category_col]
                    .astype(str)
                    .str.split(",")
                )

                category_data = category_data.explode(
                    category_col
                )

                category_data[category_col] = (
                    category_data[category_col]
                    .astype(str)
                    .str.strip()
                )

                category_data = category_data[
                    category_data[category_col] != ""
                ]

                if not category_data.empty:

                    category_cross = pd.crosstab(
                        category_data[category_col],
                        category_data["Sentimen_Bersih"],
                        normalize="index"
                    ) * 100

                    category_cross = category_cross.reindex(
                        columns=sentiment_order,
                        fill_value=0
                    )

                    category_melted = (
                        category_cross.reset_index()
                        .melt(
                            id_vars=[category_col],
                            var_name="Sentimen",
                            value_name="Persentase"
                        )
                    )

                    fig_category = px.bar(
                        category_melted,
                        x=category_col,
                        y="Persentase",
                        color="Sentimen",
                        barmode="group",
                        title="Persentase Sentimen per Kategori",
                        color_discrete_map={
                            "Positif": COLORS["positive"],
                            "Netral": COLORS["neutral"],
                            "Negatif": COLORS["negative"]
                        }
                    )

                    fig_category.update_layout(
                        xaxis_title="Kategori Menu",
                        yaxis_title="Persentase (%)"
                    )

                    show_chart(fig_category)

                else:
                    st.info(
                        "Data kategori menu belum tersedia."
                    )

            # 18.5 SENTIMEN BERDASARKAN PERIODE
            if period_col:

                st.divider()
                st.subheader(
                    "5. Sentimen Berdasarkan Periode"
                )

                period_data = insight_df[
                    [period_col, "Sentimen_Bersih"]
                ].dropna().copy()

                if not period_data.empty:

                    period_cross = pd.crosstab(
                        period_data[period_col],
                        period_data["Sentimen_Bersih"]
                    )

                    period_cross = period_cross.reindex(
                        columns=sentiment_order,
                        fill_value=0
                    )

                    period_melted = (
                        period_cross.reset_index()
                        .melt(
                            id_vars=[period_col],
                            var_name="Sentimen",
                            value_name="Jumlah"
                        )
                    )

                    fig_period = px.bar(
                        period_melted,
                        x=period_col,
                        y="Jumlah",
                        color="Sentimen",
                        barmode="group",
                        title="Perbandingan Sentimen per Periode",
                        color_discrete_map={
                            "Positif": COLORS["positive"],
                            "Netral": COLORS["neutral"],
                            "Negatif": COLORS["negative"]
                        }
                    )

                    fig_period.update_layout(
                        xaxis_title="Periode",
                        yaxis_title="Jumlah Ulasan"
                    )

                    show_chart(fig_period)

                else:
                    st.info(
                        "Data periode belum tersedia."
                    )

            # 18.6 CONTOH ULASAN NEGATIF
            st.divider()
            st.subheader("6. Contoh Masukan Negatif")

            negative_reviews = insight_df[
                insight_df["Sentimen_Bersih"] == "Negatif"
            ].copy()

            if not negative_reviews.empty:

                negative_reviews = negative_reviews.head(100)

                negative_display = pd.DataFrame()

                if review_col:
                    negative_display["Ulasan"] = (
                        negative_reviews[review_col].astype(str)
                    )

                if "No_Topik" in negative_reviews.columns:
                    negative_display["No."] = (
                        negative_reviews["No_Topik"].astype("Int64")
                    )

                if "Nama_Topik_Bersih" in negative_reviews.columns:
                    negative_display["Nama_Topik"] = (
                        negative_reviews["Nama_Topik_Bersih"]
                        .fillna("Tidak diketahui")
                        .astype(str)
                    )

                negative_display["Sentimen"] = (
                    negative_reviews["Sentimen_Bersih"]
                )

                safe_dataframe(
                    negative_display,
                    hide_index=True
                )

            else:
                st.info(
                    "Belum ada ulasan negatif pada dataset."
                )

# 19. KEUANGAN
elif page == "Keuangan":

    st.title("Pencatatan Keuangan")

    st.caption(
        "Catat pemasukan dan pengeluaran usaha. "
        "Data tersimpan dalam database lokal."
    )

    with st.form(
        "transaction_form",
        clear_on_submit=True
    ):

        st.subheader("Tambah Transaksi")

        c1, c2, c3 = st.columns(3)

        transaction_date = c1.date_input(
            "Tanggal transaksi",
            value=date.today()
        )

        transaction_type = c2.selectbox(
            "Jenis transaksi",
            ["Pemasukan", "Pengeluaran"]
        )

        amount = c3.number_input(
            "Jumlah (Rp)",
            min_value=1000,
            step=1000,
            value=10000
        )

        c4, c5 = st.columns(2)

        if transaction_type == "Pemasukan":
            category_options = [
                "Penjualan makanan",
                "Penjualan minuman",
                "Penjualan paket",
                "Pendapatan lain"
            ]
        else:
            category_options = [
                "Bahan baku",
                "Gaji",
                "Listrik dan air",
                "Sewa",
                "Operasional",
                "Peralatan",
                "Pengeluaran lain"
            ]

        category = c4.selectbox(
            "Kategori",
            category_options
        )

        method = c5.selectbox(
            "Metode pembayaran",
            [
                "Tunai",
                "QRIS",
                "Transfer",
                "Debit/Kredit",
                "Lainnya"
            ]
        )

        description = st.text_input(
            "Keterangan",
            placeholder="Contoh: penjualan shift malam"
        )

        submitted = st.form_submit_button(
            "Simpan Transaksi",
            type="primary"
        )

        if submitted:
            try:
                save_transaction(
                    transaction_date,
                    transaction_type,
                    category,
                    description,
                    amount,
                    method
                )

                st.success("Transaksi berhasil disimpan.")
                st.rerun()

            except Exception as error:
                st.error(
                    f"Gagal menyimpan transaksi: {error}"
                )

    transactions = read_transactions()

    if not transactions.empty:

        st.divider()
        st.subheader("Ringkasan Keuangan")

        months = sorted(
            transactions["tanggal"]
            .dt.strftime("%Y-%m")
            .dropna()
            .unique()
            .tolist(),
            reverse=True
        )

        month = st.selectbox(
            "Periode ringkasan",
            ["Semua Periode"] + months
        )

        summary = transactions.copy()

        if month != "Semua Periode":
            summary = summary[
                summary["tanggal"].dt.strftime("%Y-%m") == month
            ]

        income = summary.loc[
            summary["jenis"] == "Pemasukan",
            "jumlah"
        ].sum()

        expense = summary.loc[
            summary["jenis"] == "Pengeluaran",
            "jumlah"
        ].sum()

        profit = income - expense

        a, b, c = st.columns(3)

        a.metric("Total Pemasukan", rupiah(income))
        b.metric("Total Pengeluaran", rupiah(expense))
        c.metric("Laba Bersih", rupiah(profit))

        st.info(
            "Laba bersih = total pemasukan − total pengeluaran."
        )

        daily = summary.copy()
        daily["Tanggal"] = daily["tanggal"].dt.date

        daily_chart = daily.groupby(
            ["Tanggal", "jenis"],
            as_index=False
        )["jumlah"].sum()

        if not daily_chart.empty:
            show_chart(
                px.line(
                    daily_chart,
                    x="Tanggal",
                    y="jumlah",
                    color="jenis",
                    markers=True,
                    title="Grafik Pemasukan dan Pengeluaran"
                )
            )

        expense_category = summary[
            summary["jenis"] == "Pengeluaran"
        ].groupby(
            "kategori",
            as_index=False
        )["jumlah"].sum()

        if not expense_category.empty:
            show_chart(
                px.pie(
                    expense_category,
                    names="kategori",
                    values="jumlah",
                    hole=0.55,
                    title="Komposisi Pengeluaran"
                )
            )

    else:
        st.info(
            "Belum ada transaksi. Tambahkan transaksi "
            "melalui formulir di atas."
        )

# 20. RIWAYAT TRANSAKSI
elif page == "Riwayat Transaksi":

    st.title("Riwayat Transaksi")

    transactions = read_transactions()

    if transactions.empty:
        st.info("Belum ada riwayat transaksi.")

    else:
        f1, f2 = st.columns(2)

        type_filter = f1.selectbox(
            "Jenis transaksi",
            ["Semua", "Pemasukan", "Pengeluaran"]
        )

        category_filter = f2.selectbox(
            "Kategori",
            ["Semua"] + sorted(
                transactions["kategori"]
                .dropna()
                .astype(str)
                .unique()
                .tolist()
            )
        )

        history = transactions.copy()

        if type_filter != "Semua":
            history = history[
                history["jenis"] == type_filter
            ]

        if category_filter != "Semua":
            history = history[
                history["kategori"] == category_filter
            ]

        display_df = history.copy()

        display_df["tanggal"] = (
            display_df["tanggal"].dt.strftime("%d-%m-%Y")
        )

        display_df["jumlah"] = (
            display_df["jumlah"].apply(rupiah)
        )

        safe_dataframe(
            display_df,
            hide_index=True
        )

        st.download_button(
            "Unduh Riwayat CSV",
            data=history.to_csv(index=False).encode("utf-8-sig"),
            file_name="riwayat_transaksi.csv",
            mime="text/csv"
        )

        st.divider()
        st.subheader("Hapus Transaksi")

        st.warning(
            "Penghapusan transaksi bersifat permanen."
        )

        transaction_options = {
            (
                f"ID {row.id} | "
                f"{row.tanggal.strftime('%d-%m-%Y')} | "
                f"{row.jenis} | "
                f"{rupiah(row.jumlah)}"
            ): int(row.id)
            for row in history.itertuples()
        }

        if transaction_options:
            selected_label = st.selectbox(
                "Pilih transaksi",
                list(transaction_options.keys())
            )

            if st.button("Hapus Transaksi Terpilih"):
                delete_transaction(
                    transaction_options[selected_label]
                )

                st.success("Transaksi berhasil dihapus.")
                st.rerun()

# 21. FOOTER
st.divider()

st.caption(
    "© 2026 Waroeng SOREA Bandung"
)

st.caption(
    "Customer Analytics & Financial Dashboard"
)