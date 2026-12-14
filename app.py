
import streamlit as st
import pandas as pd
import numpy as np
import plotly.graph_objects as go
from io import BytesIO

# =========================================================
# 1. KONFIGURASI APLIKASI
# =========================================================

st.set_page_config(
    page_title="Forecast Malang",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# =========================================================
# 2. CSS TAMPILAN
# =========================================================

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&family=Manrope:wght@500;600;700;800&display=swap');

.stApp {
    background: #f6f8fb;
    color: #1c2b40;
    font-family: 'DM Sans', sans-serif;
}

h1, h2, h3 {
    color: #172b46;
    font-family: 'Manrope', sans-serif;
}

section[data-testid="stSidebar"] {
    background: #172b46;
}

section[data-testid="stSidebar"] > div {
    padding: 22px 17px;
}

section[data-testid="stSidebar"] * {
    color: white;
}

section[data-testid="stSidebar"] [data-testid="stRadio"] > label {
    color: #a8b8cb;
    font-size: 11px;
    font-weight: 700;
    margin-bottom: 10px;
}

section[data-testid="stSidebar"] [data-testid="stRadio"] > div {
    gap: 5px;
}

section[data-testid="stSidebar"] [data-testid="stRadio"] label {
    background: transparent;
    border-radius: 8px;
    padding: 9px 11px;
    margin: 0;
}

section[data-testid="stSidebar"] [data-testid="stRadio"] label:hover {
    background: #284360;
}

section[data-testid="stSidebar"] [data-testid="stRadio"] label p {
    font-size: 13px;
    font-weight: 600;
    margin: 0;
}

section[data-testid="stSidebar"] hr {
    border-color: #354a63;
    margin: 17px 0;
}

.stButton button,
.stDownloadButton button {
    background: #3267d6;
    color: white;
    border: none;
    border-radius: 8px;
    padding: 10px 17px;
    font-weight: 600;
}

.stButton button:hover,
.stDownloadButton button:hover {
    background: #244fae;
    color: white;
}

div[data-testid="stMetric"] {
    background: white;
    padding: 20px;
    border: 1px solid #e8edf3;
    border-radius: 12px;
    box-shadow: 0 3px 12px rgba(20,43,70,.025);
}

div[data-testid="stFileUploader"] {
    background: white;
    border: 1px dashed #aabbd2;
    padding: 15px;
    border-radius: 10px;
}

div[data-testid="stDataFrame"] {
    background: white;
    border-radius: 10px;
}

hr {
    border-color: #e8edf3;
}
</style>
""", unsafe_allow_html=True)


# =========================================================
# 3. KONSTANTA BULAN
# =========================================================

MONTHS = {
    "januari": 1, "jan": 1,
    "februari": 2, "feb": 2,
    "maret": 3, "mar": 3,
    "april": 4, "apr": 4,
    "mei": 5,
    "juni": 6, "jun": 6,
    "juli": 7, "jul": 7,
    "agustus": 8, "agu": 8, "ags": 8,
    "september": 9, "sep": 9,
    "oktober": 10, "okt": 10,
    "november": 11, "nov": 11,
    "desember": 12, "des": 12
}

MONTH_NAMES = {
    1: "Januari",
    2: "Februari",
    3: "Maret",
    4: "April",
    5: "Mei",
    6: "Juni",
    7: "Juli",
    8: "Agustus",
    9: "September",
    10: "Oktober",
    11: "November",
    12: "Desember"
}


# =========================================================
# 4. FUNGSI MEMBACA ANGKA
# =========================================================

def to_number(value):
    if pd.isna(value):
        return np.nan

    s = str(value).strip()

    if s in ["", "-"]:
        return np.nan

    s = s.replace(" ", "")

    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")

    elif "," in s:
        s = s.replace(",", ".")

    else:
        parts = s.split(".")
        if len(parts) > 1 and all(
            len(part) == 3 for part in parts[1:]
        ):
            s = "".join(parts)

    try:
        return float(s)
    except ValueError:
        return np.nan


# =========================================================
# 5. MEMBACA FILE CSV DAN EXCEL
# =========================================================

def read_file(file):
    filename = file.name.lower()

    if filename.endswith(".xlsx"):
        return pd.read_excel(file)

    if filename.endswith(".csv"):
        return pd.read_csv(
            file,
            sep=None,
            engine="python"
        )

    raise ValueError("Format file harus CSV atau XLSX.")


# =========================================================
# 6. PENGOLAHAN DATASET
# =========================================================

def process_dataset(df):
    df = df.copy()

    df.columns = [
        str(c)
        .replace("\ufeff", "")
        .strip()
        .lower()
        .replace("_", " ")
        for c in df.columns
    ]

    def find_column(keys):
        for i, col in enumerate(df.columns):
            for key in keys:
                if col == key or key in col:
                    return i
        return None

    date_col = find_column(["periode", "tanggal", "date"])
    year_col = find_column(["tahun", "year"])
    month_col = find_column(["bulan", "month"])

    value_col = find_column([
        "jumlah wisatawan",
        "jumlah",
        "wisatawan",
        "pengunjung",
        "visitor",
        "nilai"
    ])

    records = []

    # FORMAT PANJANG
    if date_col is not None and value_col is not None:
        for _, row in df.iterrows():
            date = pd.to_datetime(
                row.iloc[date_col],
                errors="coerce"
            )

            value = to_number(row.iloc[value_col])

            if pd.notna(date) and pd.notna(value):
                records.append({
                    "Tanggal": pd.Timestamp(
                        date.year,
                        date.month,
                        1
                    ),
                    "Wisatawan": value
                })

    # FORMAT TAHUN-BULAN
    elif (
        year_col is not None
        and month_col is not None
        and value_col is not None
    ):
        for _, row in df.iterrows():
            year = pd.to_numeric(
                row.iloc[year_col],
                errors="coerce"
            )

            month_value = str(
                row.iloc[month_col]
            ).strip().lower()

            month = (
                int(month_value)
                if month_value.isdigit()
                else MONTHS.get(month_value, 0)
            )

            value = to_number(row.iloc[value_col])

            if (
                pd.notna(year)
                and 1900 < year < 2100
                and 1 <= month <= 12
                and pd.notna(value)
            ):
                records.append({
                    "Tanggal": pd.Timestamp(
                        int(year),
                        month,
                        1
                    ),
                    "Wisatawan": value
                })

    # FORMAT LEBAR
    else:
        year_columns = {}

        for i, col in enumerate(df.columns):
            if str(col).isdigit() and len(str(col)) == 4:
                year_columns[i] = int(col)

        if not year_columns:
            raise ValueError(
                "Format kolom tidak dikenali. "
                "Gunakan format panjang, tahun-bulan, "
                "atau format lebar."
            )

        for _, row in df.iterrows():
            month_value = str(row.iloc[0]).strip().lower()
            month = MONTHS.get(month_value, 0)

            if month == 0:
                continue

            for i, year in year_columns.items():
                value = to_number(row.iloc[i])

                if pd.notna(value):
                    records.append({
                        "Tanggal": pd.Timestamp(
                            year,
                            month,
                            1
                        ),
                        "Wisatawan": value
                    })

    if not records:
        raise ValueError(
            "Tidak ditemukan data valid dalam file."
        )

    result = pd.DataFrame(records)

    result = (
        result.groupby("Tanggal", as_index=False)["Wisatawan"]
        .sum()
        .sort_values("Tanggal")
        .reset_index(drop=True)
    )

    if len(result) < 36:
        raise ValueError(
            "Minimal 36 bulan data diperlukan untuk "
            "training dan pengujian MAPE 12 bulan."
        )

    if (result["Wisatawan"] <= 0).any():
        raise ValueError(
            "Jumlah wisatawan harus lebih besar dari nol."
        )

    expected = pd.date_range(
        result["Tanggal"].min(),
        result["Tanggal"].max(),
        freq="MS"
    )

    actual_dates = pd.DatetimeIndex(result["Tanggal"])

    if not actual_dates.equals(expected):
        raise ValueError(
            "Ada bulan yang hilang atau tidak berurutan. "
            "Periksa kembali dataset."
        )

    return result


# =========================================================
# 7. METODE DEKOMPOSISI MULTIPLIKATIF
# SESUAI PERHITUNGAN GOOGLE COLAB
# =========================================================

def decomposition(data, forecast_period=12):
    df = data.copy().reset_index(drop=True)

    y = df["Wisatawan"].astype(float).values
    n = len(y)

    if n < 24:
        raise ValueError(
            "Minimal diperlukan 24 bulan data."
        )

    if np.any(y <= 0):
        raise ValueError(
            "Data aktual harus lebih besar dari nol."
        )

    # -----------------------------------------------------
    # 1. MOVING AVERAGE 4 PERIODE
    # MA pertama ditempatkan pada indeks ke-3
    # -----------------------------------------------------

    ma = np.full(n, np.nan)

    for i in range(n - 3):
        ma[i + 3] = np.mean(y[i:i + 4])

    # -----------------------------------------------------
    # 2. CENTERED MOVING AVERAGE
    # CMA ditempatkan pada indeks ke-2
    # -----------------------------------------------------

    cma = np.full(n, np.nan)

    for i in range(n - 4):
        cma[i + 2] = (
            ma[i + 3] + ma[i + 4]
        ) / 2

    # -----------------------------------------------------
    # 3. TREND / CMAT
    # CMAT = a + bX, X dimulai dari 0
    # -----------------------------------------------------

    valid = np.isfinite(cma)
    x = np.arange(n)

    if valid.sum() < 2:
        raise ValueError(
            "Data tidak cukup untuk menghitung trend."
        )

    slope, intercept = np.polyfit(
        x[valid],
        cma[valid],
        1
    )

    trend = intercept + slope * x

    if np.any(trend <= 0):
        raise ValueError(
            "Nilai trend tidak positif. Periksa data."
        )

    # -----------------------------------------------------
    # 4. CYCLE FACTOR
    # C = CMA / CMAT
    # -----------------------------------------------------

    cycle = np.full(n, np.nan)
    cycle[valid] = cma[valid] / trend[valid]

    # -----------------------------------------------------
    # 5. RATIO
    # Ratio = Y / CMA
    # -----------------------------------------------------

    ratio = np.full(n, np.nan)
    ratio[valid] = y[valid] / cma[valid]

    # -----------------------------------------------------
    # 6. SEASONAL INDEX
    # CFA = rata-rata Ratio bulan yang sama
    # SI = CFA / jumlah CFA x 12
    # -----------------------------------------------------

    month_number = df["Tanggal"].dt.month

    ratio_df = pd.DataFrame({
        "Bulan": month_number,
        "Ratio": ratio
    })

    cfa = (
        ratio_df.groupby("Bulan")["Ratio"]
        .mean()
        .reindex(range(1, 13))
    )

    if cfa.isna().any():
        raise ValueError(
            "Seasonal Index belum lengkap. "
            "Pastikan seluruh bulan memiliki nilai Ratio."
        )

    si = cfa / cfa.sum() * 12

    seasonal = month_number.map(si).values

    # -----------------------------------------------------
    # 7. IRREGULAR
    # I = Y / (T x S x C)
    # -----------------------------------------------------

    irregular = np.full(n, np.nan)

    irregular[valid] = (
        y[valid]
        / (
            trend[valid]
            * seasonal[valid]
            * cycle[valid]
        )
    )

    # -----------------------------------------------------
    # MENYIMPAN HASIL KOMPONEN
    # -----------------------------------------------------

    df["MA_4"] = ma
    df["CMA"] = cma
    df["Trend"] = trend
    df["Cycle"] = cycle
    df["Ratio"] = ratio
    df["Seasonal_Index"] = seasonal
    df["Irregular"] = irregular

    # -----------------------------------------------------
    # CYCLE TERAKHIR UNTUK FORECAST
    # -----------------------------------------------------

    valid_cycle = cycle[np.isfinite(cycle)]

    if len(valid_cycle) == 0:
        raise ValueError("Cycle tidak dapat dihitung.")

    last_cycle = valid_cycle[-1]

    # -----------------------------------------------------
    # 8. FORECAST MASA DEPAN
    # F = T x S x C
    # -----------------------------------------------------

    future_dates = pd.date_range(
        df["Tanggal"].max() + pd.offsets.MonthBegin(1),
        periods=forecast_period,
        freq="MS"
    )

    future_x = np.arange(n, n + forecast_period)

    future_trend = intercept + slope * future_x

    future_si = np.array([
        si.loc[d.month]
        for d in future_dates
    ])

    future_cycle = np.full(
        forecast_period,
        last_cycle
    )

    forecast = (
        future_trend
        * future_si
        * future_cycle
    )

    forecast_df = pd.DataFrame({
        "Tanggal": future_dates,
        "Trend": future_trend,
        "Seasonal_Index": future_si,
        "Cycle": future_cycle,
        "Forecast": forecast
    })

    return (
        df,
        forecast_df,
        si,
        slope,
        intercept
    )


# =========================================================
# 8. EVALUASI MAPE 12 BULAN TERAKHIR
# =========================================================

def evaluate_mape(data, test_period=12):
    if len(data) <= test_period:
        raise ValueError(
            "Data tidak cukup untuk pengujian MAPE."
        )

    # DATA TRAINING
    train = data.iloc[:-test_period].copy()

    # DATA TESTING
    test = data.iloc[-test_period:].copy()

    # Model dibentuk hanya dari data training
    _, predicted, _, _, _ = decomposition(
        train,
        test_period
    )

    comparison = pd.DataFrame({
        "Tanggal": test["Tanggal"].values,
        "Aktual": test["Wisatawan"].values,
        "Prediksi": predicted["Forecast"].values
    })

    comparison["APE (%)"] = (
        abs(
            comparison["Aktual"]
            - comparison["Prediksi"]
        )
        / comparison["Aktual"]
    ) * 100

    mape = comparison["APE (%)"].mean()

    return comparison, mape


# =========================================================
# 9. FUNGSI EXPORT EXCEL
# =========================================================

def create_excel(data, result, forecast_df, comparison, si, mape):
    output = BytesIO()

    si_df = pd.DataFrame({
        "Bulan": [
            MONTH_NAMES[i] for i in si.index
        ],
        "CFA": [
            np.nan
        ] * len(si),
        "Seasonal Index": si.values
    })

    ringkasan_df = pd.DataFrame({
        "Keterangan": [
            "Jumlah data aktual",
            "Jumlah data training",
            "Jumlah data testing",
            "MAPE (%)",
            "Akurasi komplemen (%)"
        ],
        "Nilai": [
            len(data),
            len(data) - 12,
            12,
            mape,
            100 - mape
        ]
    })

    with pd.ExcelWriter(
        output,
        engine="xlsxwriter",
        datetime_format="dd mmmm yyyy",
        date_format="dd mmmm yyyy"
    ) as writer:

        data.to_excel(
            writer,
            sheet_name="Data Aktual",
            index=False
        )

        result.to_excel(
            writer,
            sheet_name="Dekomposisi",
            index=False
        )

        si_df.to_excel(
            writer,
            sheet_name="Seasonal Index",
            index=False
        )

        comparison.to_excel(
            writer,
            sheet_name="Evaluasi MAPE",
            index=False
        )

        forecast_df.to_excel(
            writer,
            sheet_name="Forecast",
            index=False
        )

        ringkasan_df.to_excel(
            writer,
            sheet_name="Ringkasan",
            index=False
        )

        for sheet_name, worksheet in writer.sheets.items():
            worksheet.set_column("A:A", 20)
            worksheet.set_column("B:Z", 18)
            worksheet.freeze_panes(1, 0)
            worksheet.set_row(0, 25)

    output.seek(0)
    return output.getvalue()


# =========================================================
# 10. SESSION STATE
# =========================================================

if "dataset" not in st.session_state:
    st.session_state.dataset = None

if "filename" not in st.session_state:
    st.session_state.filename = None


# =========================================================
# 11. SIDEBAR FORECAST MALANG
# =========================================================

with st.sidebar:

    col_logo, col_brand = st.columns(
        [1, 3],
        vertical_alignment="center"
    )

    with col_logo:
        st.markdown("""
        <div style="
            background:#16a17e;
            width:42px;
            height:42px;
            border-radius:11px;
            display:flex;
            align-items:center;
            justify-content:center;
            color:white;
            font-size:15px;
            font-weight:800;
        ">WM</div>
        """, unsafe_allow_html=True)

    with col_brand:
        st.markdown("**Forecast Malang**")
        st.caption("Metode Dekomposisi")

    st.markdown("---")

    menu = st.radio(
        "MENU UTAMA",
        [
            "Dashboard",
            "Upload Dataset",
            "Data Aktual",
            "Hasil Perhitungan",
            "Hasil Forecast"
        ],
        label_visibility="visible"
    )

    st.markdown("---")
    st.caption("PROJECT AKHIR")
    st.markdown("**Forecasting Wisatawan Nusantara**")


# =========================================================
# 12. HALAMAN UPLOAD DATASET
# =========================================================

if menu == "Upload Dataset":

    st.title("Upload data")

    st.caption(
        "Masukkan file Excel atau CSV untuk memulai perhitungan."
    )

    st.markdown("### Unggah dataset wisatawan")

    st.write(
        "File .xlsx atau .csv. Sistem mendukung format "
        "tabel bulanan seperti file data Kota Malang."
    )

    uploaded = st.file_uploader(
        "Pilih file dari komputer",
        type=["xlsx", "csv"]
    )

    if st.button("Upload dan proses data", type="primary"):

        if uploaded is None:
            st.error("Pilih file terlebih dahulu.")

        else:
            try:
                raw = read_file(uploaded)
                processed = process_dataset(raw)

                st.session_state.dataset = processed
                st.session_state.filename = uploaded.name

                st.success(
                    "Dataset berhasil diunggah dan diproses."
                )

                st.rerun()

            except Exception as e:
                st.error(str(e))

    st.markdown("---")
    st.subheader("Format file yang didukung")

    c1, c2, c3 = st.columns(3)

    with c1:
        st.markdown("**Format panjang**")
        st.caption("Periode | Jumlah Wisatawan")
        st.code("2019-01 | 313416")

    with c2:
        st.markdown("**Format tahun-bulan**")
        st.caption("Tahun | Bulan | Jumlah Wisatawan")
        st.code("2019 | Januari | 313416")

    with c3:
        st.markdown("**Format lebar**")
        st.caption("Bulan | 2019 | 2020 | 2021")
        st.code("Januari | 313416 | 470010")

    st.caption(
        "Minimal 36 bulan data untuk training dan pengujian MAPE. "
        "Data harus berurutan dan tidak memiliki bulan yang hilang."
    )

    st.markdown("---")
    st.subheader("Dataset saat ini")

    if st.session_state.dataset is not None:

        st.success(
            f"File: {st.session_state.filename} | "
            f"{len(st.session_state.dataset)} data bulanan."
        )

        if st.button("Hapus Dataset", type="secondary"):
            st.session_state.dataset = None
            st.session_state.filename = None
            st.rerun()

    else:
        st.info("Belum ada dataset yang diunggah.")


# =========================================================
# 13. CEK DATASET
# =========================================================

data = st.session_state.dataset

if data is None and menu != "Upload Dataset":

    st.title("Forecast Malang")

    st.warning(
        "Belum ada dataset. Silakan unggah data terlebih dahulu."
    )

    st.stop()


# =========================================================
# 14. DASHBOARD
# =========================================================

if menu == "Dashboard":

    st.title("Dashboard")

    st.caption(
        "Perjalanan Wisatawan Nusantara Menurut "
        "Kota Malang Tujuan di Jawa Timur"
    )

    col1, col2, col3 = st.columns(3)

    col1.metric("Jumlah Data", f"{len(data)} Bulan")

    col2.metric(
        "Wisatawan Terakhir",
        f"{data['Wisatawan'].iloc[-1]:,.0f}"
    )

    col3.metric(
        "Total Wisatawan",
        f"{data['Wisatawan'].sum():,.0f}"
    )

    st.markdown("---")

    fig = go.Figure()

    fig.add_trace(
        go.Scatter(
            x=data["Tanggal"],
            y=data["Wisatawan"],
            mode="lines+markers",
            name="Data Aktual",
            line=dict(width=2)
        )
    )

    fig.update_layout(
        title="Perkembangan Wisatawan Kota Malang",
        xaxis_title="Periode",
        yaxis_title="Jumlah Wisatawan",
        template="plotly_white",
        height=430
    )

    st.plotly_chart(fig, use_container_width=True)


# =========================================================
# 15. DATA AKTUAL
# =========================================================

elif menu == "Data Aktual":

    st.title("Data Aktual")

    st.caption("Data wisatawan yang telah diunggah.")

    st.dataframe(
        data,
        use_container_width=True,
        hide_index=True
    )

    st.download_button(
        "Download Data Aktual CSV",
        data=data.to_csv(index=False).encode("utf-8"),
        file_name="data_aktual_wisatawan.csv",
        mime="text/csv"
    )


# =========================================================
# 16. HASIL PERHITUNGAN
# =========================================================

elif menu == "Hasil Perhitungan":

    st.title("Hasil Perhitungan Dekomposisi")

    try:
        result, forecast_df, si, slope, intercept = (
            decomposition(data)
        )

        st.subheader("Komponen Dekomposisi")

        st.caption(
            "Perhitungan menggunakan MA 4 periode "
            "sesuai susunan perhitungan Google Colab."
        )

        st.dataframe(
            result.round(4),
            use_container_width=True,
            hide_index=True
        )

        st.subheader("Seasonal Index")

        si_df = pd.DataFrame({
            "Bulan": [
                MONTH_NAMES[i] for i in si.index
            ],
            "Seasonal Index": si.values
        })

        st.dataframe(
            si_df.round(4),
            use_container_width=True,
            hide_index=True
        )

        st.metric(
            "Jumlah Seasonal Index",
            f"{si.sum():.4f}"
        )

        st.subheader("Grafik Seasonal Index")

        fig_si = go.Figure()

        fig_si.add_trace(
            go.Bar(
                x=si_df["Bulan"],
                y=si_df["Seasonal Index"],
                name="Seasonal Index"
            )
        )

        fig_si.add_hline(
            y=1,
            line_dash="dash",
            line_color="red",
            annotation_text="Indeks Normal (1)"
        )

        fig_si.update_layout(
            title="Seasonal Index Wisatawan Kota Malang",
            xaxis_title="Bulan",
            yaxis_title="Seasonal Index",
            template="plotly_white",
            height=400
        )

        st.plotly_chart(fig_si, use_container_width=True)

        st.subheader("Persamaan Trend")

        st.latex(
            f"T = {intercept:.4f} + ({slope:.4f})X"
        )

        st.caption("Kode X dimulai dari 0.")

        st.subheader("Ringkasan Irregular")

        valid_irregular = result["Irregular"].dropna()

        col1, col2 = st.columns(2)

        col1.metric(
            "Rata-rata Irregular",
            f"{valid_irregular.mean():.4f}"
        )

        col2.metric(
            "Standar Deviasi Irregular",
            f"{valid_irregular.std():.4f}"
        )

        st.subheader("Grafik Irregular")

        fig_irregular = go.Figure()

        fig_irregular.add_trace(
            go.Scatter(
                x=result["Tanggal"],
                y=result["Irregular"],
                mode="lines+markers",
                name="Irregular"
            )
        )

        fig_irregular.add_hline(
            y=1,
            line_dash="dash",
            line_color="red",
            annotation_text="Garis Normal (1)"
        )

        fig_irregular.update_layout(
            title="Perkembangan Komponen Irregular",
            xaxis_title="Periode",
            yaxis_title="Nilai Irregular",
            template="plotly_white",
            height=400
        )

        st.plotly_chart(
            fig_irregular,
            use_container_width=True
        )

    except Exception as e:
        st.error(str(e))


# =========================================================
# 17. HASIL FORECAST DAN MAPE
# =========================================================

elif menu == "Hasil Forecast":

    st.title("Hasil Forecast")

    st.caption(
        "Peramalan dan evaluasi akurasi metode dekomposisi."
    )

    try:

        # ---------------------------------------------
        # EVALUASI MAPE
        # ---------------------------------------------

        st.subheader("Evaluasi Akurasi Peramalan")

        st.write(
            "Pengujian menggunakan 12 bulan terakhir "
            "sebagai data testing."
        )

        comparison, mape = evaluate_mape(
            data,
            test_period=12
        )

        col1, col2, col3 = st.columns(3)

        col1.metric("MAPE", f"{mape:.2f}%")

        col2.metric("Jumlah Data Testing", "12 Bulan")

        col3.metric(
            "Periode Pengujian",
            comparison["Tanggal"].iloc[0].strftime("%b %Y")
            + " - "
            + comparison["Tanggal"].iloc[-1].strftime("%b %Y")
        )

        st.markdown("### Perbandingan Aktual dan Prediksi")

        st.dataframe(
            comparison.round(2),
            use_container_width=True,
            hide_index=True
        )

        fig_test = go.Figure()

        fig_test.add_trace(
            go.Scatter(
                x=comparison["Tanggal"],
                y=comparison["Aktual"],
                mode="lines+markers",
                name="Data Aktual"
            )
        )

        fig_test.add_trace(
            go.Scatter(
                x=comparison["Tanggal"],
                y=comparison["Prediksi"],
                mode="lines+markers",
                name="Prediksi Testing",
                line=dict(dash="dash")
            )
        )

        fig_test.update_layout(
            title="Grafik Pengujian Model",
            xaxis_title="Periode",
            yaxis_title="Jumlah Wisatawan",
            template="plotly_white",
            height=430
        )

        st.plotly_chart(
            fig_test,
            use_container_width=True
        )

        st.info(
            f"Nilai MAPE sebesar {mape:.2f}% merupakan "
            "rata-rata kesalahan persentase absolut "
            "dari 12 periode pengujian."
        )

        st.markdown("---")

        # ---------------------------------------------
        # FORECAST MASA DEPAN
        # ---------------------------------------------

        st.subheader("Peramalan Periode Mendatang")

        periode = st.selectbox(
            "Pilih jumlah periode forecast",
            [3, 6, 12, 18, 24],
            index=2
        )

        result, forecast_df, si, slope, intercept = (
            decomposition(data, periode)
        )

        st.dataframe(
            forecast_df.round(2),
            use_container_width=True,
            hide_index=True
        )

        fig = go.Figure()

        fig.add_trace(
            go.Scatter(
                x=data["Tanggal"],
                y=data["Wisatawan"],
                mode="lines+markers",
                name="Data Aktual"
            )
        )

        fig.add_trace(
            go.Scatter(
                x=forecast_df["Tanggal"],
                y=forecast_df["Forecast"],
                mode="lines+markers",
                name="Forecast",
                line=dict(dash="dash")
            )
        )

        fig.add_vline(
            x=data["Tanggal"].iloc[-1].timestamp() * 1000,
            line_dash="dot",
            line_color="gray"
        )

        fig.update_layout(
            title="Grafik Aktual dan Forecast Masa Depan",
            xaxis_title="Periode",
            yaxis_title="Jumlah Wisatawan",
            template="plotly_white",
            height=430
        )

        st.plotly_chart(
            fig,
            use_container_width=True
        )

        # ---------------------------------------------
        # DOWNLOAD HASIL EXCEL
        # ---------------------------------------------

        excel_data = create_excel(
            data,
            result,
            forecast_df,
            comparison,
            si,
            mape
        )

        st.download_button(
            "Download Hasil Perhitungan Excel",
            data=excel_data,
            file_name="hasil_forecasting_wisatawan.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        st.error(str(e))
