import calendar
from datetime import date

import pandas as pd
import streamlit as st


st.set_page_config(
    page_title="Laporan Laba Bersih",
    page_icon="🚲",
    layout="wide",
)


st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Manrope:wght@400;600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Manrope', sans-serif;
    }

    .stApp {
        background: #f4f7f6;
    }

    [data-testid="stHeader"] {
        background: transparent;
    }

    .report-title {
        color: #132b27;
        font-size: 2rem;
        font-weight: 800;
        margin: 0.25rem 0 0.15rem;
        letter-spacing: -0.03em;
    }

    .report-subtitle {
        color: #71817d;
        margin: 0 0 1.25rem;
    }

    .metric-card {
        background: #ffffff;
        border: 1px solid #e6ecea;
        border-radius: 18px;
        padding: 1.15rem 1.25rem;
        min-height: 126px;
        box-shadow: 0 8px 24px rgba(19, 43, 39, 0.06);
    }

    .metric-card.accent {
        background: linear-gradient(135deg, #1f7a61 0%, #155c49 100%);
        border: none;
        color: white;
    }

    .metric-label {
        color: #7a8b87;
        font-size: 0.78rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.06em;
        margin-bottom: 0.5rem;
    }

    .accent .metric-label {
        color: #d9eee7;
    }

    .metric-value {
        color: #16352e;
        font-size: 1.55rem;
        font-weight: 800;
        letter-spacing: -0.03em;
    }

    .accent .metric-value {
        color: #ffffff;
    }

    .metric-note {
        color: #91a09c;
        font-size: 0.78rem;
        margin-top: 0.35rem;
    }

    .accent .metric-note {
        color: #cce9df;
    }

    .section-card {
        background: #ffffff;
        border: 1px solid #e6ecea;
        border-radius: 18px;
        padding: 1.1rem 1.25rem;
        box-shadow: 0 8px 24px rgba(19, 43, 39, 0.04);
        margin-bottom: 1rem;
    }

    .section-title {
        color: #19352f;
        font-size: 1rem;
        font-weight: 800;
        margin-bottom: 0.8rem;
    }

    div[data-testid="stMetric"] {
        background: #ffffff;
        border: 1px solid #e6ecea;
        border-radius: 16px;
        padding: 1rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def rupiah(value: float) -> str:
    return f"Rp {value:,.0f}".replace(",", ".")


def calculate_row(row: pd.Series) -> pd.Series:
    total_sales = float(row["Total Tagihan"])
    cogs = float(row["HPP"])
    gross_profit = total_sales - cogs
    operating_cost = float(row["Biaya Operasional"])
    net_profit = gross_profit - operating_cost
    row["Pendapatan"] = total_sales
    row["Laba Kotor"] = gross_profit
    row["Laba Bersih"] = net_profit
    row["Margin"] = (net_profit / total_sales * 100) if total_sales else 0
    return row


if "report_data" not in st.session_state:
    st.session_state.report_data = pd.DataFrame(
        [
            {
                "Tanggal": date(2026, 12, 7),
                "Bulan": "2026-12",
                "Total Tagihan": 1_034_000,
                "HPP": 645_000,
                "Biaya Operasional": 20_000,
            }
        ]
    )


st.markdown('<div class="report-title">Ringkasan Laba Bersih</div>', unsafe_allow_html=True)
st.markdown(
    '<div class="report-subtitle">Ikhtisar hasil usaha dalam tampilan ringkas dan mudah dibaca.</div>',
    unsafe_allow_html=True,
)

df = st.session_state.report_data.copy()
df = df.apply(calculate_row, axis=1)

filter_col, action_col = st.columns([3, 1], vertical_alignment="bottom")
with filter_col:
    available_months = sorted(df["Bulan"].unique(), reverse=True)
    selected_month = st.selectbox("Periode laporan", available_months)
with action_col:
    st.markdown("<div style='height: 8px'></div>", unsafe_allow_html=True)
    download = st.download_button(
        "Unduh laporan",
        data=df[df["Bulan"] == selected_month].to_csv(index=False).encode("utf-8"),
        file_name=f"laporan-laba-{selected_month}.csv",
        mime="text/csv",
        use_container_width=True,
    )

period_df = df[df["Bulan"] == selected_month]
total_sales = period_df["Pendapatan"].sum()
total_cogs = period_df["HPP"].sum()
gross_profit = period_df["Laba Kotor"].sum()
operating_cost = period_df["Biaya Operasional"].sum()
net_profit = period_df["Laba Bersih"].sum()
net_margin = net_profit / total_sales * 100 if total_sales else 0

cards = st.columns(4)
card_data = [
    ("Pendapatan", rupiah(total_sales), f"{len(period_df)} transaksi"),
    ("Laba Kotor", rupiah(gross_profit), "Pendapatan dikurangi HPP"),
    ("Biaya Operasional", rupiah(operating_cost), "Biaya bulanan transaksi"),
    ("Laba Bersih", rupiah(net_profit), f"Margin bersih {net_margin:.1f}%"),
]

for index, (label, value, note) in enumerate(card_data):
    accent = " accent" if label == "Laba Bersih" else ""
    cards[index].markdown(
        f"""
        <div class="metric-card{accent}">
            <div class="metric-label">{label}</div>
            <div class="metric-value">{value}</div>
            <div class="metric-note">{note}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

st.markdown("<div style='height: 1rem'></div>", unsafe_allow_html=True)

left, right = st.columns([1.25, 1], gap="large")

with left:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">Ringkasan perhitungan</div>', unsafe_allow_html=True)

    summary_rows = [
        ("Pendapatan", rupiah(total_sales), "+"),
        ("HPP", rupiah(total_cogs), "-"),
        ("Laba kotor", rupiah(gross_profit), "="),
        ("Biaya operasional", rupiah(operating_cost), "-"),
        ("Laba bersih", rupiah(net_profit), "="),
    ]

    for label, value, sign in summary_rows:
        c1, c2, c3 = st.columns([0.12, 2.4, 1])
        c1.markdown(f"**{sign}**")
        c2.markdown(label)
        c3.markdown(f"**{value}**")

    st.markdown("</div>", unsafe_allow_html=True)

with right:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">Komposisi pendapatan</div>', unsafe_allow_html=True)

    composition = pd.DataFrame(
        {
            "Komponen": ["Laba bersih", "HPP", "Biaya operasional"],
            "Nilai": [max(net_profit, 0), total_cogs, operating_cost],
        }
    )
    st.bar_chart(composition.set_index("Komponen"), horizontal=True, height=220)
    st.markdown("</div>", unsafe_allow_html=True)

st.markdown('<div class="section-card">', unsafe_allow_html=True)
st.markdown('<div class="section-title">Total keseluruhan</div>', unsafe_allow_html=True)

grand_profit = df["Laba Bersih"].sum()
grand_sales = df["Pendapatan"].sum()
grand_margin = grand_profit / grand_sales * 100 if grand_sales else 0

total_a, total_b, total_c = st.columns(3)
total_a.metric("Akumulasi pendapatan", rupiah(grand_sales))
total_b.metric("Akumulasi laba bersih", rupiah(grand_profit))
total_c.metric("Margin laba keseluruhan", f"{grand_margin:.1f}%")
st.markdown("</div>", unsafe_allow_html=True)

with st.expander("Kelola data transaksi"):
    edit_df = st.data_editor(
        df[["Tanggal", "Bulan", "Total Tagihan", "HPP", "Biaya Operasional"]],
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "Tanggal": st.column_config.DateColumn("Tanggal"),
            "Bulan": st.column_config.TextColumn("Bulan"),
            "Total Tagihan": st.column_config.NumberColumn("Pendapatan", format="Rp %d"),
            "HPP": st.column_config.NumberColumn("HPP", format="Rp %d"),
            "Biaya Operasional": st.column_config.NumberColumn("Biaya operasional", format="Rp %d"),
        },
        key="report_editor",
    )
    if st.button("Simpan perubahan", use_container_width=True):
        st.session_state.report_data = edit_df
        st.rerun()