from __future__ import annotations

import calendar
import html
import json
import re
from datetime import date
from io import BytesIO
from pathlib import Path
from typing import Any
from uuid import uuid4

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

from business_logic import calculate_transaction, default_extra_for_unit, summarize_month


ROOT = Path(__file__).resolve().parent
with (ROOT / "parts_catalog.json").open(encoding="utf-8") as catalog_file:
    PART_CATALOG = json.load(catalog_file)

MONTH_NAMES = [
    "Januari", "Februari", "Maret", "April", "Mei", "Juni",
    "Juli", "Agustus", "September", "Oktober", "November", "Desember",
]
BIKE_TYPES = [
    "Road", "Urban", "Mountain Bike", "Gravel", "Folding", "BMX",
    "Fixie", "Commuter", "Custom", "Lainnya",
]
ORDER_STATUSES = ["Menunggu", "On Progress", "Siap diambil", "Selesai", "Dibatalkan"]
PART_COLUMNS = [
    "Komponen",
    "Catatan",
    "Merek",
    "Model / spesifikasi",
    "Qty",
    "Modal / unit",
    "Tambahan otomatis",
    "Tambahan manual",
]
ORDER_FIELD_KEYS = [
    "customer", "phone", "order_date", "address", "order_no", "status",
    "bike_type", "wheel_size", "frame_brand", "frame_size", "bike_color",
    "serial", "usage", "handover", "notes", "labor", "repaint", "shipping",
    "operations", "markup", "final_price_manual", "final_price_input", "part_sales_input",
    "part_sales_manual",
]


st.set_page_config(
    page_title="Roopa Cycling Workshop",
    page_icon=str(ROOT / "roopa-logo.png"),
    layout="wide",
)

st.markdown(
    """
    <style>
    html, body, [class*="css"] { font-family: 'Segoe UI', Arial, sans-serif; }
    .stApp { background: #fff7f9; color: #34202f; }
    .stApp h1, .stApp h2, .stApp h3, .stApp p,
    .stApp label, [data-testid="stWidgetLabel"] p,
    [data-testid="stMarkdownContainer"] { color: #34202f; }
    [data-testid="stCaptionContainer"] p,
    .stApp small { color: #5c4a56 !important; }
    [data-testid="stHeader"] { background: transparent; }
    [data-testid="stSidebar"] { background: #fff0f3; }
    [data-testid="stSidebar"] p,
    [data-testid="stSidebar"] label { color: #34202f !important; }
    [data-testid="stMetric"] {
      background: #fff; color: #34202f; border: 1px solid #d8cbd3; border-radius: 14px;
      padding: 14px 16px; box-shadow: 0 8px 24px rgba(88, 35, 69, .04);
    }
    [data-testid="stMetricLabel"] { color: #55414f !important; }
    [data-testid="stMetricValue"] { color: #34202f !important; }
    div[data-testid="stExpander"] {
      border: 1px solid #d8cbd3; border-radius: 12px; background: #fff;
    }
    [data-testid="stExpander"] summary,
    [data-testid="stExpander"] summary p { color: #34202f !important; }
    .stButton > button[kind="secondary"],
    [data-testid="stDownloadButton"] > button {
      background: #fff !important; color: #34202f !important;
      border: 1px solid #897382 !important;
    }
    .stButton > button[kind="primary"] {
      background: #bd0d3d !important; color: #fff !important;
      border: 1px solid #9c0a32 !important;
    }
    .stButton > button[kind="primary"] p,
    .stButton > button[kind="primary"] span { color: #fff !important; }
    .stButton > button[kind="primary"]:hover {
      background: #9c0a32 !important; color: #fff !important;
    }
    .stButton > button[kind="secondary"]:hover,
    [data-testid="stDownloadButton"] > button:hover {
      background: #fff0f3 !important; color: #34202f !important;
      border-color: #bd0d3d !important;
    }
    .stButton > button:disabled,
    [data-testid="stDownloadButton"] > button:disabled {
      background: #eee8ec !important; color: #5c4a56 !important;
      border-color: #cbbdc6 !important; opacity: 1 !important;
    }
    .brand-name { color: #34202f; font-size: 1.15rem; font-weight: 800; }
    .brand-tagline {
      color: #5c4a56; font-size: .75rem; font-weight: 600;
      letter-spacing: .06em; text-transform: uppercase;
    }
    [data-baseweb="input"] input,
    [data-baseweb="textarea"] textarea,
    [data-testid="stDateInput"] input,
    [data-baseweb="select"] > div {
      background: #fff !important; color: #34202f !important;
      border-color: #897382 !important;
    }
    [data-baseweb="input"] input::placeholder,
    [data-baseweb="textarea"] textarea::placeholder {
      color: #746370 !important; opacity: 1;
    }
    .stApp input:focus, .stApp textarea:focus,
    .stApp [data-baseweb="select"]:focus-within {
      border-color: #f0154b !important;
      box-shadow: 0 0 0 3px rgba(240, 21, 75, .18) !important;
    }
    a { color: #9c0a32 !important; }
    </style>
    """,
    unsafe_allow_html=True,
)


def rupiah(value: float | int) -> str:
    return f"Rp{float(value):,.0f}".replace(",", ".")


def current_month() -> str:
    today = date.today()
    return f"{today.year:04d}-{today.month:02d}"


def month_label(month: str) -> str:
    year, month_number = month.split("-")
    return f"{MONTH_NAMES[int(month_number) - 1]} {year}"


def nonnegative_number(value: Any) -> float:
    if value is None or pd.isna(value):
        return 0
    try:
        return max(0, float(value))
    except (TypeError, ValueError):
        return 0


def initialize_part_data() -> dict[str, pd.DataFrame]:
    result = {}
    for group in PART_CATALOG:
        result[group["category"]] = pd.DataFrame(
            [
                {
                    "Komponen": part,
                    "Catatan": "",
                    "Merek": "",
                    "Model / spesifikasi": "",
                    "Qty": 1,
                    "Modal / unit": 0,
                    "Tambahan otomatis": True,
                    "Tambahan manual": 0,
                }
                for part in group["parts"]
            ],
            columns=PART_COLUMNS,
        )
    return result


def initialize_state() -> None:
    st.session_state.setdefault("transactions", [])
    st.session_state.setdefault("monthly_costs", {})
    st.session_state.setdefault("next_invoice_number", 1)
    if "parts_by_category" not in st.session_state:
        st.session_state["parts_by_category"] = initialize_part_data()
    st.session_state.setdefault(
        "mechanics_editor_data",
        pd.DataFrame([{"Nama mekanik": "", "Jam kerja (jam)": 0.0}]),
    )
    st.session_state.setdefault("order_date", date.today())
    st.session_state.setdefault(
        "order_no", f"RC-{st.session_state.next_invoice_number:03d}"
    )
    st.session_state.setdefault("markup", 25)
    st.session_state.setdefault("labor", 0)
    st.session_state.setdefault("repaint", 0)
    st.session_state.setdefault("shipping", 0)
    st.session_state.setdefault("operations", 0)


def reset_transaction() -> None:
    for key in ORDER_FIELD_KEYS:
        st.session_state.pop(key, None)
    st.session_state.pop("mechanics_editor", None)
    st.session_state.pop("part_search", None)
    for key in list(st.session_state.keys()):
        if key.startswith("parts_") and key != "parts_by_category":
            st.session_state.pop(key, None)
    st.session_state["parts_by_category"] = initialize_part_data()
    st.session_state["mechanics_editor_data"] = pd.DataFrame(
        [{"Nama mekanik": "", "Jam kerja (jam)": 0.0}]
    )
    st.session_state["order_date"] = date.today()
    st.session_state["order_no"] = (
        f"RC-{st.session_state.next_invoice_number:03d}"
    )
    st.session_state["markup"] = 25
    st.session_state["labor"] = 0
    st.session_state["repaint"] = 0
    st.session_state["shipping"] = 0
    st.session_state["operations"] = 0


def render_brand_header() -> None:
    logo_path = ROOT / "roopa-logo.png"
    logo_col, title_col = st.columns([0.16, 1], vertical_alignment="center")
    if logo_path.exists():
        logo_col.image(str(logo_path), width=54)
    title_col.markdown(
        '<div class="brand-name">Roopa Cycling Workshop</div>'
        '<div class="brand-tagline">Bengkel sepeda · Form rakitan</div>',
        unsafe_allow_html=True,
    )
    st.divider()


def rows_from_part_data() -> list[dict[str, Any]]:
    parts = []
    for category, frame in st.session_state.parts_by_category.items():
        for row in frame.to_dict("records"):
            quantity = nonnegative_number(row["Qty"])
            unit_price = nonnegative_number(row["Modal / unit"])
            manual_extra = not bool(row["Tambahan otomatis"])
            extra_amount = (
                nonnegative_number(row["Tambahan manual"])
                if manual_extra
                else default_extra_for_unit(unit_price)
            )
            extra_cost = (
                extra_amount
                if 0 < unit_price < 50_000
                else quantity * extra_amount
            ) if quantity > 0 else 0
            total = quantity * unit_price + extra_cost
            parts.append(
                {
                    "category": category,
                    "name": row["Komponen"],
                    "note": "" if pd.isna(row["Catatan"]) else str(row["Catatan"]),
                    "brand": "" if pd.isna(row["Merek"]) else str(row["Merek"]),
                    "model": "" if pd.isna(row["Model / spesifikasi"]) else str(row["Model / spesifikasi"]),
                    "quantity": quantity,
                    "unit_price": unit_price,
                    "extra_manual": manual_extra,
                    "extra_amount": extra_amount,
                    "extra_cost": extra_cost,
                    "total": total,
                }
            )
    return parts


def mechanics_from_editor() -> tuple[list[dict[str, Any]], bool]:
    entries = []
    incomplete = False
    frame = st.session_state.mechanics_editor_data
    for row in frame.to_dict("records"):
        raw_name = row.get("Nama mekanik", "")
        name = "" if raw_name is None or pd.isna(raw_name) else str(raw_name).strip()
        raw_hours = row.get("Jam kerja (jam)", 0)
        hours = nonnegative_number(raw_hours)
        if not name and hours <= 0:
            continue
        if not name or hours <= 0:
            incomplete = True
            continue
        entries.append({"name": name, "hours": hours})
    return entries, incomplete


def style_sheet(sheet: Any) -> None:
    sheet.freeze_panes = "A2"
    if sheet.max_row > 1:
        sheet.auto_filter.ref = sheet.dimensions
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="BD0D3D")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    for column_cells in sheet.columns:
        letter = column_cells[0].column_letter
        max_length = max(
            (len(str(cell.value)) for cell in column_cells if cell.value is not None),
            default=10,
        )
        sheet.column_dimensions[letter].width = min(max(max_length + 2, 12), 42)


def workbook_bytes(sheets: list[tuple[str, list[list[Any]]]]) -> bytes:
    workbook = Workbook()
    first_sheet = workbook.active
    workbook.remove(first_sheet)
    for title, rows in sheets:
        sheet = workbook.create_sheet(title=title[:31])
        for row in rows:
            sheet.append(row)
        style_sheet(sheet)
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def transaction_workbook(record: dict[str, Any]) -> bytes:
    details = [
        [
            "No.", "Kategori", "Nama komponen / part", "Catatan", "Merek",
            "Model / spesifikasi", "Qty", "Modal/unit (Rp)",
            "Biaya tambahan (Rp)", "HPP baris (Rp)",
        ]
    ]
    for index, part in enumerate(
        [part for part in record["parts"] if part["total"] > 0], start=1
    ):
        details.append(
            [
                index, part["category"], part["name"], part["note"], part["brand"],
                part["model"], part["quantity"], part["unit_price"],
                part["extra_cost"], part["total"],
            ]
        )

    fields = record["fields"]
    costs = record["costs"]
    order_info = [
        ["FORM PENCATATAN RAKITAN 1 UNIT SEPEDA"],
        ["Nama pelanggan", fields["customer"], "No. handphone / WhatsApp", fields["phone"]],
        ["Alamat", fields["address"], "Tanggal order", fields["order_date"]],
        ["No. order / invoice", fields["order_no"], "Status pengerjaan", fields["status"]],
        ["Jenis sepeda", fields["bike_type"], "Ukuran roda", fields["wheel_size"]],
        ["Brand / frame", fields["frame_brand"], "Ukuran frame", fields["frame_size"]],
        ["Warna", fields["bike_color"], "Tipe penggunaan", fields["usage"]],
        ["Nomor seri frame", fields["serial"], "Target selesai", fields["handover"]],
        ["Catatan pelanggan", fields["notes"]],
    ]
    summary = [
        ["REKAP HPP, PENJUALAN & LABA"],
        ["Total harga part / modal", costs["part_base_cost"]],
        ["Total biaya tambahan part", costs["part_extra_cost"]],
        ["Total HPP part", costs["hpp"]],
        ["Harga impas transaksi (HPP + operasional)", costs["total_costs"]],
        ["Markup harga part dari HPP + operasional", f'{fields["markup"]}%'],
        ["Harga jual part rekomendasi", costs["recommended_part_sales"]],
        ["Pendapatan jasa rakit", costs["labor"]],
        ["Pendapatan jasa repaint", costs["repaint"]],
        ["Pendapatan ongkir", costs["shipping"]],
        ["TOTAL TAGIHAN REKOMENDASI", costs["recommended"]],
        ["Total tagihan final pelanggan", costs["final"]],
        ["Harga jual part final", costs["part_sales"]],
        ["Penyesuaian tagihan (tagihan - rincian)", costs["revenue_adjustment"]],
        ["Keuntungan part (harga jual part - HPP)", costs["part_profit"]],
        ["Laba kotor transaksi (tagihan - HPP)", costs["gross_profit"]],
        ["Biaya operasional bengkel", -costs["operational"]],
        ["LABA TRANSAKSI SEBELUM BIAYA BULANAN", costs["net_profit"]],
    ]
    mechanics = [["Nama mekanik", "Jam kerja (jam)"]]
    mechanics.extend(
        [[item["name"], item["hours"]] for item in record["mechanics"]]
        or [["", ""]]
    )
    return workbook_bytes(
        [
            ("Data Order", order_info),
            ("Rincian Komponen", details),
            ("Rekap HPP", summary),
            ("Jam Mekanik", mechanics),
        ]
    )


def template_workbook() -> bytes:
    order_template = [
        ["FORM PENCATATAN RAKITAN 1 UNIT SEPEDA"],
        ["A. DATA PEMILIK / CUSTOMER"],
        ["Nama pelanggan", "", "No. handphone / WhatsApp", ""],
        ["Alamat", "", "Tanggal order", ""],
        ["No. order / invoice", "", "Status pengerjaan", ""],
        [],
        ["B. IDENTITAS & SPESIFIKASI SEPEDA"],
        ["Jenis sepeda", "", "Ukuran roda", ""],
        ["Brand / frame", "", "Ukuran frame", ""],
        ["Warna", "", "Tipe penggunaan", ""],
        ["Nomor seri frame", ""],
        ["Target selesai / serah terima", ""],
        [],
        ["Catatan pelanggan", ""],
    ]
    part_template = [
        [
            "No.", "Kategori", "Nama komponen / part", "Catatan", "Merek",
            "Model / spesifikasi", "Qty", "Modal/unit (Rp)",
            "Biaya tambahan (Rp)", "HPP baris (Rp)",
        ]
    ]
    index = 0
    for group in PART_CATALOG:
        for name in group["parts"]:
            index += 1
            part_template.append([index, group["category"], name, "", "", "", 1, 0, 0, 0])
    summary_template = [
        ["REKAP HPP, PENJUALAN & LABA"],
        ["Total HPP part", ""],
        ["Harga impas transaksi (HPP + operasional)", ""],
        ["Markup harga part dari HPP + operasional", "25%"],
        ["Harga jual part rekomendasi", ""],
        ["Pendapatan jasa rakit", ""],
        ["Pendapatan jasa repaint", ""],
        ["Pendapatan ongkir", ""],
        ["TOTAL TAGIHAN REKOMENDASI", ""],
        ["Total tagihan final pelanggan", ""],
        ["Harga jual part final", ""],
        ["Penyesuaian tagihan", ""],
        ["Keuntungan part", ""],
        ["Laba kotor transaksi", ""],
        ["Biaya operasional bengkel", ""],
        ["LABA TRANSAKSI SEBELUM BIAYA BULANAN", ""],
    ]
    return workbook_bytes(
        [
            ("Data Order", order_template),
            ("Rincian Komponen", part_template),
            ("Rekap HPP", summary_template),
            ("Jam Mekanik", [["Nama mekanik", "Jam kerja (jam)"], ["", ""]]),
        ]
    )


def receipt_html(record: dict[str, Any]) -> str:
    fields = record["fields"]
    costs = record["costs"]
    items = [part for part in record["parts"] if part["quantity"] > 0 and part["total"] > 0]
    item_rows = "".join(
        "<tr>"
        f"<td>{html.escape(part['name'])}</td>"
        f"<td>{html.escape(' / '.join(value for value in (part['brand'], part['model']) if value) or '—')}</td>"
        f"<td>{part['quantity']:g}</td>"
        f"<td class='amount'>{rupiah(part['total'])}</td>"
        "</tr>"
        for part in items
    ) or "<tr><td colspan='4'>Tidak ada komponen dengan harga yang tercatat.</td></tr>"
    details = [
        ("Tanggal", fields["order_date"]),
        ("Pelanggan", fields["customer"]),
        ("No. WhatsApp", fields["phone"]),
        ("Alamat", fields["address"]),
        ("Status", fields["status"]),
        ("Jenis sepeda", fields["bike_type"]),
        ("Frame", " ".join(value for value in (fields["frame_brand"], fields["frame_size"]) if value)),
        ("Warna", fields["bike_color"]),
        ("Ukuran roda", fields["wheel_size"]),
        ("Nomor seri", fields["serial"]),
    ]
    detail_rows = "".join(
        f"<div><span>{html.escape(label)}</span><strong>{html.escape(str(value))}</strong></div>"
        for label, value in details
        if value
    )
    service_rows = "".join(
        f"<div class='cost'><span>{label}</span><strong>{rupiah(value)}</strong></div>"
        for label, value in (
            ("Jasa rakit", costs["labor"]),
            ("Jasa repaint", costs["repaint"]),
            ("Ongkir / pengiriman", costs["shipping"]),
        )
        if value > 0
    )
    notes = (
        f"<h3>Catatan</h3><p>{html.escape(fields['notes']).replace(chr(10), '<br>')}</p>"
        if fields["notes"]
        else ""
    )
    return f"""<!doctype html>
<html lang="id"><meta charset="utf-8"><meta name="viewport" content="width=device-width">
<title>Nota {html.escape(fields["order_no"])}</title>
<style>
body{{font:14px/1.5 Arial,sans-serif;color:#28212a;background:#fff7f9;margin:0;padding:24px}}
article{{max-width:760px;margin:auto;background:#fff;padding:28px}}
header{{display:flex;justify-content:space-between;gap:20px;border-bottom:2px solid #bd0d3d;padding-bottom:16px}}
h1{{color:#bd0d3d;font-size:22px;margin:0}} h2{{margin:0;font-size:18px}}
.meta{{display:grid;grid-template-columns:1fr 1fr;gap:10px 20px;margin:18px 0}}
.meta span{{display:block;color:#746b72;font-size:10px;text-transform:uppercase}}
table{{width:100%;border-collapse:collapse;table-layout:fixed}}th,td{{padding:7px 6px;border:1px solid #e8e1e6;text-align:left;overflow-wrap:anywhere}}
th{{background:#fff0f3}}.amount{{text-align:right;white-space:nowrap}}.cost{{display:flex;justify-content:space-between;padding:5px 0}}
.total{{display:flex;justify-content:space-between;margin-top:18px;padding:13px 0;border-top:2px solid #bd0d3d;font-size:17px;font-weight:bold}}
@media print{{body{{background:#fff;padding:0}}article{{max-width:none;padding:0}}}}
</style>
<article>
<header><div><h1>Roopa Cycling Workshop</h1><p>Bukti transaksi rakitan / servis sepeda</p></div>
<div style="text-align:right"><h2>NOTA TRANSAKSI</h2><p>{html.escape(fields["order_no"])}</p></div></header>
<section class="meta">{detail_rows}</section>
<h3>Part yang digunakan</h3>
<table><thead><tr><th>Part / komponen</th><th>Merek / spesifikasi</th><th>Qty</th><th>Harga total</th></tr></thead><tbody>{item_rows}</tbody></table>
<h3>Jasa dan pengiriman</h3><section>{service_rows}</section>
{notes}
<div class="total"><span>TOTAL TAGIHAN</span><strong>{rupiah(costs["final"])}</strong></div>
<p style="text-align:center;color:#746b72">Terima kasih telah memilih Roopa Cycling Workshop.</p>
</article></html>"""


def monthly_workbook(summary: dict[str, Any], expenses: dict[str, Any], month: str) -> bytes:
    records = summary["records"]
    total = lambda key: sum(float(record.get(key, 0)) for record in records)
    monthly_expense_input = (
        float(expenses.get("electricity", 0))
        + float(expenses.get("rent", 0))
        + (
            float(expenses.get("equipment", 0))
            if expenses.get("equipment_manual")
            else 0
        )
    )
    overview = [
        ["RANGKUMAN HASIL BULANAN"],
        ["Bulan", month],
        ["Jumlah transaksi", len(records)],
        [],
        ["Rincian hasil", "Rumus", "Nilai (Rp)"],
        ["Total tagihan pelanggan", "Σ harga jual final", total("sales")],
        ["Harga jual part", "Σ harga jual part", total("part_sales")],
        ["Total HPP part", "Σ modal part + biaya tambahan", summary["parts_cost"]],
        ["Keuntungan part", "harga jual part − HPP part", summary["part_profit"]],
        ["Penyesuaian tagihan", "tagihan − rincian harga jual", total("revenue_adjustment")],
        ["Laba kotor transaksi", "total tagihan − HPP part", total("gross_profit")],
        ["Pendapatan jasa rakit", "Σ jasa rakit", total("labor")],
        ["Pendapatan jasa repaint", "Σ jasa repaint", total("repaint")],
        ["Pendapatan ongkir", "Σ ongkir", total("shipping")],
        ["Total pendapatan jasa + ongkir", "rakit + repaint + ongkir", total("service_revenue")],
        ["Biaya operasional transaksi", "Σ biaya operasional transaksi", summary["transaction_operations"]],
        ["Laba transaksi sebelum biaya bulanan & bagi hasil", "tagihan − HPP − operasional", summary["transaction_profit"]],
        ["Biaya bulanan yang diinput", "listrik + sewa + alokasi manual", monthly_expense_input],
        ["Biaya bulanan yang dikurangkan", "diterapkan setelah bulan selesai", summary["monthly_expenses"]],
        ["Jasa untuk pool mekanik", "jasa dari transaksi dengan jam mekanik", summary["service_revenue"]],
        ["Operasional jasa untuk pool mekanik", "operasional transaksi yang memenuhi syarat", summary["service_operations"]],
        ["Laba jasa bersih sebelum bagi hasil", "jasa − operasional jasa − biaya bulanan", summary["service_net"]],
        ["Pool mekanik", "maks(0, laba jasa bersih) × 100%", summary["mechanic_pool"]],
        ["Laba usaha setelah biaya bulanan", "laba transaksi − biaya bulanan", summary["business_net"]],
        ["Laba bersih bengkel setelah bagi hasil", "laba usaha − pool mekanik", summary["workshop_net"]],
    ]
    transactions = [[
        "No.", "ID transaksi", "Tanggal", "Pelanggan", "Total tagihan (Rp)",
        "Harga jual part (Rp)", "HPP part (Rp)", "Keuntungan part (Rp)",
        "Penyesuaian tagihan (Rp)", "Laba kotor (Rp)", "Jasa rakit (Rp)",
        "Repaint (Rp)", "Ongkir (Rp)", "Operasional (Rp)",
        "Laba transaksi (Rp)", "Mekanik dan jam",
    ]]
    for index, record in enumerate(records, start=1):
        names_hours = "; ".join(
            f'{item["name"]}: {item["hours"]:g} jam'
            for item in record.get("mechanics", [])
        )
        transactions.append(
            [
                index, record["id"], record["date"], record["fields"]["customer"],
                record["sales"], record["part_sales"], record["hpp"],
                record["part_profit"], record["revenue_adjustment"],
                record["gross_profit"], record["labor"], record["repaint"],
                record["shipping"], record["operational"], record["net_profit"],
                names_hours,
            ]
        )
    mechanic_rows = [
        ["Mekanik", "Total jam", "Bagian hasil (Rp)"],
        *[
            [item["name"], item["hours"], item["payout"]]
            for item in summary["allocations"]
        ],
        ["Total pool mekanik", "", summary["mechanic_pool"]],
    ]
    return workbook_bytes(
        [
            ("Rangkuman", overview),
            ("Transaksi", transactions),
            ("Bagian Mekanik", mechanic_rows),
        ]
    )


def record_from_form(
    fields: dict[str, Any],
    parts: list[dict[str, Any]],
    costs: dict[str, float],
    mechanics: list[dict[str, Any]],
    existing_id: str | None = None,
) -> dict[str, Any]:
    return {
        "id": existing_id or str(uuid4()),
        "date": fields["order_date"],
        "fields": fields,
        "parts": parts,
        "costs": costs,
        "mechanics": mechanics,
        "sales": costs["final"],
        "part_sales": costs["part_sales"],
        "hpp": costs["hpp"],
        "part_profit": costs["part_profit"],
        "revenue_adjustment": costs["revenue_adjustment"],
        "gross_profit": costs["gross_profit"],
        "labor": costs["labor"],
        "repaint": costs["repaint"],
        "shipping": costs["shipping"],
        "service_revenue": costs["service_revenue"],
        "operational": costs["operational"],
        "net_profit": costs["net_profit"],
    }


def form_page() -> None:
    if st.button("＋ Transaksi baru", key="new_transaction"):
        reset_transaction()
        st.rerun()

    st.title("Rakit sepeda, catat rapi.")
    st.caption("Form transaksi untuk satu pelanggan dan satu unit sepeda.")

    with st.container(border=True):
        st.subheader("01 · Data pelanggan & order")
        col1, col2, col3 = st.columns([2, 1, 1])
        customer = col1.text_input("Nama pelanggan *", key="customer")
        phone = col2.text_input("No. handphone / WhatsApp", key="phone")
        order_date = col3.date_input("Tanggal order", key="order_date")
        col1, col2, col3 = st.columns([2, 1, 1])
        address = col1.text_input("Alamat", key="address")
        order_no = col2.text_input("No. order / invoice", key="order_no")
        status = col3.selectbox(
            "Status pengerjaan",
            [""] + ORDER_STATUSES,
            key="status",
        )

    with st.container(border=True):
        st.subheader("02 · Identitas & spesifikasi sepeda")
        col1, col2, col3, col4 = st.columns(4)
        bike_type = col1.selectbox("Jenis sepeda", [""] + BIKE_TYPES, key="bike_type")
        wheel_size = col2.text_input("Ukuran roda", placeholder="Contoh: 700c", key="wheel_size")
        frame_brand = col3.text_input("Brand / frame", key="frame_brand")
        frame_size = col4.text_input("Ukuran frame", placeholder="Contoh: M / 52 cm", key="frame_size")
        col1, col2, col3, col4 = st.columns(4)
        bike_color = col1.text_input("Warna", key="bike_color")
        serial = col2.text_input("Nomor seri frame", key="serial")
        usage = col3.text_input("Tipe penggunaan", key="usage")
        handover = col4.date_input("Target selesai / serah terima", value=None, key="handover")

    st.subheader("03 · Rincian komponen & HPP rakitan")
    st.caption(
        "Tambahan otomatis per part: Rp5.000 (<Rp50.000), Rp15.000 "
        "(Rp50.000–Rp250.000), Rp20.000 (>Rp250.000–Rp500.000), "
        "Rp25.000 (>Rp500.000–Rp1.000.000), Rp50.000 (>Rp1.000.000–<Rp5.000.000), "
        "atau Rp100.000 (≥Rp5.000.000). Tarif untuk part di bawah Rp50.000 "
        "dikenakan sekali per part; tarif lainnya dikali jumlah."
    )
    search = st.text_input("Cari komponen", key="part_search").strip().casefold()
    for group_index, group in enumerate(PART_CATALOG):
        category = group["category"]
        full_frame = st.session_state.parts_by_category[category].copy()
        filtered = (
            full_frame[
                full_frame["Komponen"].str.casefold().str.contains(search, regex=False)
            ].copy()
            if search
            else full_frame
        )
        if filtered.empty:
            continue
        with st.expander(f'{category} · {len(filtered)} komponen'):
            edited = st.data_editor(
                filtered,
                key=f"parts_{group_index}_{re.sub(r'[^a-z0-9]', '', search)[:20]}",
                num_rows="fixed",
                hide_index=True,
                width="stretch",
                column_config={
                    "Komponen": st.column_config.TextColumn(disabled=True),
                    "Catatan": st.column_config.TextColumn(),
                    "Merek": st.column_config.TextColumn(),
                    "Model / spesifikasi": st.column_config.TextColumn(),
                    "Qty": st.column_config.NumberColumn(min_value=0, step=1, format="%d"),
                    "Modal / unit": st.column_config.NumberColumn(
                        min_value=0, step=1000, format="Rp %d"
                    ),
                    "Tambahan otomatis": st.column_config.CheckboxColumn(),
                    "Tambahan manual": st.column_config.NumberColumn(
                        min_value=0, step=1000, format="Rp %d"
                    ),
                },
            )
            merged = full_frame.set_index("Komponen")
            changed = edited.set_index("Komponen")
            merged.loc[changed.index, changed.columns] = changed
            st.session_state.parts_by_category[category] = merged.reset_index()[PART_COLUMNS]

    parts = rows_from_part_data()
    part_search_results = [
        part
        for part in parts
        if part["quantity"] > 0 and (part["unit_price"] > 0 or part["extra_cost"] > 0)
    ]
    hpp_preview = sum(part["total"] for part in parts)

    with st.container(border=True):
        st.subheader("04 · Jasa, biaya, dan mekanik")
        col1, col2, col3, col4 = st.columns(4)
        labor = col1.number_input(
            "Tagihan jasa rakit (Rp)", min_value=0, step=1000, key="labor"
        )
        repaint = col2.number_input(
            "Tagihan jasa repaint (Rp)", min_value=0, step=1000, key="repaint"
        )
        shipping = col3.number_input(
            "Tagihan ongkir / pengiriman (Rp)", min_value=0, step=1000, key="shipping"
        )
        operational = col4.number_input(
            "Biaya operasional bengkel (Rp)", min_value=0, step=1000, key="operations"
        )
        st.caption(
            "Panduan operasional: Full Rakit & Repaint Rp165.000 · "
            "Full Rakit & Restorasi Rp100.000 · Service Rp20.000 per transaksi. "
            "Jasa rakit: Rp75.000–Rp150.000 · Repaint: Rp350.000–Rp500.000."
        )
        st.markdown("**Jam kerja mekanik per sepeda**")
        st.caption("Isi nama dan jam kerja untuk membagi laba jasa secara proporsional.")
        editor_data = st.data_editor(
            st.session_state.mechanics_editor_data,
            key="mechanics_editor",
            num_rows="dynamic",
            hide_index=True,
            width="stretch",
            column_config={
                "Nama mekanik": st.column_config.TextColumn(),
                "Jam kerja (jam)": st.column_config.NumberColumn(
                    min_value=0, step=0.25, format="%.2f"
                ),
            },
        )
        st.session_state.mechanics_editor_data = editor_data
        notes = st.text_area(
            "Catatan permintaan pelanggan / pekerjaan tambahan",
            height=110,
            key="notes",
        )

    mechanics, mechanics_incomplete = mechanics_from_editor()
    markup = st.slider(
        "Markup harga part dari HPP + biaya operasional",
        min_value=0,
        max_value=100,
        step=1,
        key="markup",
        format="%d%%",
    )
    recommended = calculate_transaction(
        parts, labor, repaint, shipping, operational, markup
    )

    st.subheader("Ringkasan transaksi")
    manual_final_price = st.checkbox(
        "Sesuaikan total tagihan final secara manual",
        key="final_price_manual",
    )
    if manual_final_price:
        if "final_price_input" not in st.session_state:
            st.session_state["final_price_input"] = int(recommended["recommended"])
        if st.button("Gunakan total tagihan rekomendasi", key="use_recommended"):
            st.session_state["final_price_input"] = int(recommended["recommended"])
            st.session_state["part_sales_manual"] = False
            st.session_state["part_sales_input"] = int(
                max(0, recommended["recommended"] - recommended["service_revenue"])
            )
        final_price = st.number_input(
            "Total tagihan final pelanggan (Rp)",
            min_value=0,
            step=1000,
            key="final_price_input",
        )
    else:
        final_price = int(recommended["recommended"])
        st.info(f"Total tagihan rekomendasi: **{rupiah(final_price)}**")
    manual_part_sales = st.checkbox(
        "Atur rincian harga jual part secara manual",
        key="part_sales_manual",
    )
    if manual_part_sales:
        if "part_sales_input" not in st.session_state:
            st.session_state["part_sales_input"] = max(
                0, int(final_price - recommended["service_revenue"])
            )
        part_sales = st.number_input(
            "Harga jual part final (Rp)",
            min_value=0,
            step=1000,
            key="part_sales_input",
        )
    else:
        part_sales = max(0, int(final_price - recommended["service_revenue"]))
        st.caption(f"Harga jual part otomatis: **{rupiah(part_sales)}**")
        st.session_state["part_sales_input"] = part_sales

    costs = calculate_transaction(
        parts,
        labor,
        repaint,
        shipping,
        operational,
        markup,
        final_price=final_price,
        part_sales=part_sales,
    )
    metrics = st.columns(4)
    metrics[0].metric("Total HPP part", rupiah(costs["hpp"]))
    metrics[1].metric("Laba kotor transaksi", rupiah(costs["gross_profit"]))
    metrics[2].metric("Biaya operasional", rupiah(costs["operational"]))
    metrics[3].metric(
        "Estimasi laba bersih",
        rupiah(costs["net_profit"]),
        delta="Rugi" if costs["net_profit"] < 0 else None,
        delta_color="inverse",
    )
    if costs["total_costs"] > 0 and costs["net_profit"] < 0:
        st.warning("Harga jual berada di bawah harga impas; transaksi ini merugi.")
    st.write(
        f"**Harga impas:** {rupiah(costs['total_costs'])} · "
        f"**Rekomendasi total:** {rupiah(costs['recommended'])} · "
        f"**Keuntungan part:** {rupiah(costs['part_profit'])} · "
        f"**Penyesuaian tagihan:** {rupiah(costs['revenue_adjustment'])}"
    )

    fields = {
        "customer": customer.strip(),
        "phone": phone.strip(),
        "order_date": order_date.isoformat(),
        "address": address.strip(),
        "order_no": order_no.strip(),
        "status": status,
        "bike_type": bike_type,
        "wheel_size": wheel_size.strip(),
        "frame_brand": frame_brand.strip(),
        "frame_size": frame_size.strip(),
        "bike_color": bike_color.strip(),
        "serial": serial.strip(),
        "usage": usage.strip(),
        "handover": handover.isoformat() if handover else "",
        "notes": notes.strip(),
        "markup": markup,
    }
    current_record = record_from_form(fields, parts, costs, mechanics)

    action_col, template_col = st.columns(2)
    with action_col:
        if st.button("✓ Simpan transaksi ke grafik bulanan", type="primary"):
            if not fields["customer"]:
                st.error("Nama pelanggan wajib diisi.")
            elif not fields["order_date"]:
                st.error("Tanggal order wajib diisi.")
            elif costs["final"] <= 0:
                st.error("Isi total tagihan final sebelum menyimpan.")
            elif mechanics_incomplete:
                st.error("Lengkapi nama dan jam kerja mekanik, atau hapus baris yang kosong sebagian.")
            elif labor + repaint > 0 and not mechanics:
                st.error("Catat setidaknya satu mekanik untuk transaksi jasa rakit atau repaint.")
            else:
                matching_index = next(
                    (
                        index
                        for index, item in enumerate(st.session_state.transactions)
                        if fields["order_no"]
                        and item["fields"]["order_no"] == fields["order_no"]
                    ),
                    None,
                )
                if matching_index is None:
                    st.session_state.transactions.append(current_record)
                    st.session_state.next_invoice_number += 1
                else:
                    current_record["id"] = st.session_state.transactions[matching_index]["id"]
                    st.session_state.transactions[matching_index] = current_record
                st.success("Transaksi berhasil disimpan ke grafik bulanan pada sesi ini.")

    with template_col:
        st.download_button(
            "↓ Unduh template Excel kosong",
            data=template_workbook(),
            file_name="Template_Roopa_Cycling_Workshop.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )

    export_col, receipt_col = st.columns(2)
    safe_order = re.sub(
        r'[<>:"/\\|?*]+', "-", fields["order_no"] or fields["customer"] or "transaksi"
    ).replace(" ", "_")
    with export_col:
        st.download_button(
            "⬇ Unduh transaksi Excel",
            data=transaction_workbook(current_record),
            file_name=f"Roopa_Cycling_Workshop_{safe_order}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            disabled=not fields["customer"],
            width="stretch",
        )
    with receipt_col:
        st.download_button(
            "🧾 Unduh nota untuk dicetak",
            data=receipt_html(current_record).encode("utf-8"),
            file_name=f"Nota_{safe_order}.html",
            mime="text/html",
            disabled=not fields["customer"] or costs["final"] <= 0,
            width="stretch",
        )

    st.caption(
        f"{len(part_search_results)} komponen memiliki nilai biaya pada form ini. "
        "Data transaksi hanya tersimpan di sesi browser yang sedang aktif; "
        "unduh Excel untuk menyimpan salinan."
    )

    if st.session_state.transactions:
        with st.expander(f"Transaksi tersimpan pada sesi ini ({len(st.session_state.transactions)})"):
            transaction_rows = [
                {
                    "No. order": item["fields"]["order_no"],
                    "Tanggal": item["date"],
                    "Pelanggan": item["fields"]["customer"],
                    "Total tagihan": item["sales"],
                    "Laba bersih": item["net_profit"],
                }
                for item in st.session_state.transactions
            ]
            st.dataframe(pd.DataFrame(transaction_rows), hide_index=True, width="stretch")


def available_months() -> list[str]:
    months = {current_month()}
    months.update(str(record["date"])[:7] for record in st.session_state.transactions)
    return sorted(months, reverse=True)


def dashboard_page() -> None:
    st.title("Grafik bulanan")
    st.caption("Pantau hasil transaksi sebelum biaya bulanan dan pembagian mekanik.")
    month = st.selectbox(
        "Pilih bulan laporan",
        available_months(),
        format_func=month_label,
        key="chart_month",
    )
    records = [
        record
        for record in st.session_state.transactions
        if str(record["date"]).startswith(month)
    ]
    total = lambda key: sum(float(record.get(key, 0)) for record in records)
    profit = total("net_profit")
    metrics = st.columns(3)
    metrics[0].metric("Total tagihan pelanggan", rupiah(total("sales")))
    metrics[1].metric("Total HPP komponen", rupiah(total("hpp")))
    metrics[2].metric("Keuntungan part", rupiah(total("part_profit")))
    metrics = st.columns(3)
    metrics[0].metric("Laba kotor transaksi", rupiah(total("gross_profit")))
    metrics[1].metric("Total biaya operasional", rupiah(total("operational")))
    metrics[2].metric("Pendapatan jasa, repaint & ongkir", rupiah(total("service_revenue")))
    metrics = st.columns(3)
    metrics[0].metric("Laba transaksi sebelum biaya bulanan", rupiah(profit))
    metrics[1].metric("Transaksi tersimpan", str(len(records)))
    metrics[2].metric("Rata-rata laba transaksi", rupiah(profit / len(records) if records else 0))

    days_in_month = calendar.monthrange(int(month[:4]), int(month[5:7]))[1]
    daily = {day: 0 for day in range(1, days_in_month + 1)}
    for record in records:
        day = int(str(record["date"])[8:10])
        daily[day] += float(record.get("net_profit", 0))
    st.subheader(f"Laba transaksi harian · {month_label(month)}")
    if records:
        chart_frame = pd.DataFrame(
            {"Hari": list(daily), "Laba transaksi": list(daily.values())}
        )
        st.bar_chart(chart_frame, x="Hari", y="Laba transaksi", width="stretch")
        table = pd.DataFrame(
            [
                {
                    "Tanggal": record["date"],
                    "No. order": record["fields"]["order_no"],
                    "Pelanggan": record["fields"]["customer"],
                    "Total tagihan": rupiah(record["sales"]),
                    "HPP": rupiah(record["hpp"]),
                    "Laba bersih transaksi": rupiah(record["net_profit"]),
                }
                for record in sorted(records, key=lambda item: item["date"])
            ]
        )
        st.dataframe(table, hide_index=True, width="stretch")
    else:
        st.info("Belum ada transaksi pada bulan ini. Simpan transaksi dari halaman Form transaksi.")

    st.info(
        "Laba transaksi = total tagihan − HPP part − biaya operasional transaksi. "
        "Angka ini belum dikurangi biaya bulanan dan pembagian mekanik."
    )


def monthly_calculator_page() -> None:
    st.title("Kalkulator laba bersih & bagi hasil")
    st.caption("Biaya bulanan baru dikurangkan setelah bulan terpilih selesai.")
    month = st.selectbox(
        "Pilih bulan",
        available_months(),
        format_func=month_label,
        key="profit_calc_month",
    )
    monthly_costs = st.session_state.monthly_costs
    expenses = monthly_costs.get(
        month,
        {
            "electricity": 0,
            "equipment": 0,
            "equipment_manual": False,
            "rent": 600_000,
        },
    )
    month_records = [
        record
        for record in st.session_state.transactions
        if str(record["date"]).startswith(month)
    ]
    transaction_operations = sum(
        float(record.get("operational", 0)) for record in month_records
    )
    st.subheader("Biaya bulanan")
    col1, col2, col3 = st.columns(3)
    electricity = col1.number_input(
        "Biaya listrik (Rp/bulan)",
        min_value=0,
        step=1000,
        value=int(expenses["electricity"]),
        key=f"electricity_{month}",
    )
    rent = col2.number_input(
        "Sewa bengkel (Rp/bulan)",
        min_value=0,
        step=1000,
        value=int(expenses["rent"]),
        key=f"rent_{month}",
    )
    manual_equipment = col3.checkbox(
        "Isi alokasi peralatan secara manual",
        value=bool(expenses["equipment_manual"]),
        key=f"equipment_manual_{month}",
    )
    if manual_equipment:
        equipment = st.number_input(
            "Alokasi penyusutan / perawatan peralatan (Rp/bulan)",
            min_value=0,
            step=1000,
            value=int(expenses["equipment"]),
            key=f"equipment_{month}",
        )
    else:
        equipment = transaction_operations
        st.caption(
            f"Alokasi otomatis mengikuti total biaya operasional transaksi: "
            f"**{rupiah(equipment)}**. Nilai otomatis tidak dikurangi lagi agar "
            "biaya tidak terpotong dua kali."
        )
    expenses = {
        "electricity": electricity,
        "equipment": equipment,
        "equipment_manual": manual_equipment,
        "rent": rent,
    }
    st.session_state.monthly_costs[month] = expenses

    summary = summarize_month(
        st.session_state.transactions,
        expenses,
        month,
        current_month(),
    )
    if month >= current_month():
        st.info("Bulan berjalan atau bulan mendatang belum dikenai pengurangan biaya bulanan.")
    st.subheader("Rangkuman hasil")
    rows = [
        ("Transaksi bulan ini", str(len(summary["records"]))),
        ("Jasa terdata untuk bagi hasil", rupiah(summary["service_revenue"])),
        ("Total HPP part terdata", rupiah(summary["parts_cost"])),
        ("Keuntungan part terdata", rupiah(summary["part_profit"])),
        ("Operasional transaksi terdata", rupiah(summary["transaction_operations"])),
        ("Biaya bulanan yang dikurangkan", rupiah(summary["monthly_expenses"])),
        ("Laba bersih jasa sebelum bagi hasil", rupiah(summary["service_net"])),
        ("Pool bagian mekanik", rupiah(summary["mechanic_pool"])),
        ("Laba usaha setelah biaya bulanan", rupiah(summary["business_net"])),
        ("Laba bersih bengkel setelah bagi hasil", rupiah(summary["workshop_net"])),
    ]
    for start in range(0, len(rows), 5):
        metric_cols = st.columns(5)
        for column, (label, value) in zip(metric_cols, rows[start:start + 5]):
            column.metric(label, value)

    if summary["legacy_count"]:
        st.warning(
            f'{summary["legacy_count"]} transaksi belum memiliki rincian jasa; '
            "transaksi tetap masuk laba usaha tetapi tidak dihitung dalam pool mekanik."
        )
    if summary["missing_hours_count"]:
        st.warning(
            f'{summary["missing_hours_count"]} transaksi jasa belum memiliki jam mekanik; '
            "jasa dan operasionalnya tidak dimasukkan ke pool agar pembagian tidak salah."
        )

    st.subheader("Pembagian mekanik menurut jam kerja")
    if summary["allocations"]:
        st.dataframe(
            pd.DataFrame(
                [
                    {
                        "Mekanik": item["name"],
                        "Total jam": item["hours"],
                        "Bagian hasil": rupiah(item["payout"]),
                    }
                    for item in summary["allocations"]
                ]
            ),
            hide_index=True,
            width="stretch",
        )
    else:
        st.info("Belum ada jam kerja mekanik untuk transaksi jasa pada bulan ini.")

    st.caption(
        "Seluruh laba jasa bersih yang positif menjadi pool mekanik (100%), lalu "
        "dibagi proporsional menurut jam kerja. Jika laba jasa bersih nol atau "
        "negatif, bagian mekanik Rp0."
    )
    st.download_button(
        "⬇ Unduh rangkuman hasil Excel",
        data=monthly_workbook(summary, expenses, month),
        file_name=f"Rangkuman_Laba_{month}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        width="stretch",
    )


initialize_state()

with st.sidebar:
    logo_path = ROOT / "roopa-logo.png"
    if logo_path.exists():
        st.image(str(logo_path), width=72)
    st.title("Roopa Cycling Workshop")
    page = st.radio(
        "Menu",
        ["Form transaksi", "Grafik bulanan", "Kalkulator laba bersih"],
        label_visibility="collapsed",
    )
    st.divider()
    st.caption(
        "Data pelanggan hanya berada pada sesi aplikasi ini. "
        "Unduh file Excel sebagai salinan; data sesi tidak dijamin tersimpan "
        "setelah sesi atau server berakhir."
    )

render_brand_header()

if page == "Form transaksi":
    form_page()
elif page == "Grafik bulanan":
    dashboard_page()
else:
    monthly_calculator_page()
