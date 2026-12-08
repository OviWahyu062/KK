from __future__ import annotations

from io import BytesIO
import json
from pathlib import Path
import re
import time

import numpy as np
import pandas as pd
import plotly.express as px
import requests
import streamlit as st


# ============================================================
# KONFIGURASI APLIKASI
# ============================================================
st.set_page_config(
    page_title="Inventory Movement Dashboard",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="expanded",
)

REAL_STATUS = "Real (Pemakaian Aktual)"
REVERSAL_STATUS = "Reversal - matched"
CANCELLED_STATUS = "Cancelled by reversal"
CLASS_ORDER = [
    "F (Fast Moving)",
    "M (Medium Moving)",
    "S (Slow Moving)",
    "N (Non Moving)",
]

RAW_COLUMNS = [
    "Material",
    "Deskripsi Material",
    "Plant",
    "Nama Plant",
    "Movement Type",
    "No Reservasi",
    "Posting Date",
    "Qty (GI)",
    "Nilai GI (Rp)",
]

INVENTORY_COLUMNS = [
    "Material",
    "Deskripsi Material",
    "Plant",
    "Nama Plant",
]

INVENTORY_ALIASES = {
    "Material": ["material", "materialcode", "kode material"],
    "Deskripsi Material": [
        "deskripsimaterial", "materialdescription", "description", "materialdesc"
    ],
    "Plant": ["plant", "plantcode", "kodeplant"],
    "Nama Plant": ["namaplant", "plantname", "plantdescription"],
}

ALIASES = {
    "Material": ["material", "materialcode", "kode material"],
    "Deskripsi Material": [
        "deskripsimaterial", "materialdescription", "description", "materialdesc"
    ],
    "Plant": ["plant", "plantcode", "kodeplant"],
    "Nama Plant": ["namaplant", "plantname", "plantdescription"],
    "Movement Type": ["movementtype", "movement", "movetype"],
    "No Reservasi": [
        "noreservasi", "reservation", "reservationnumber", "reservationno"
    ],
    "Posting Date": ["postingdate", "postingdategi", "tanggalposting"],
    "Qty (GI)": ["qtygi", "quantitygi", "quantity", "qty"],
    "Nilai GI (Rp)": [
        "nilaigir p", "nilaigirp", "nilai gi", "amountgi", "valuegi", "amount"
    ],
}


# ============================================================
# STYLE
# ============================================================
st.markdown(
    """
    <style>
    .block-container {padding-top: 1.5rem; padding-bottom: 2rem;}
    [data-testid="stMetric"] {
        background: #ffffff;
        border: 1px solid #e5e7eb;
        padding: 14px 16px;
        border-radius: 12px;
    }
    .hero {
        padding: 1.25rem 1.4rem;
        border-radius: 16px;
        background: linear-gradient(115deg, #10243a 0%, #1e4964 100%);
        color: white;
        margin-bottom: 1rem;
    }
    .hero h1 {color: white; margin: 0; font-size: 1.8rem;}
    .hero p {color: #d9e7f1; margin: .35rem 0 0 0;}
    .small-note {color: #64748b; font-size: .86rem;}
    </style>
    """,
    unsafe_allow_html=True,
)


# ============================================================
# UTILITAS PEMBACAAN FILE
# ============================================================
def normalize_header(value: object) -> str:
    text = str(value or "").strip().lower()
    text = text.replace("\u00a0", " ")
    return re.sub(r"[^a-z0-9]", "", text)


def find_column_mapping(columns) -> dict[str, str] | None:
    normalized = {normalize_header(col): col for col in columns}
    mapping: dict[str, str] = {}

    for canonical, aliases in ALIASES.items():
        candidates = [normalize_header(canonical)] + [normalize_header(a) for a in aliases]
        found = next((normalized[x] for x in candidates if x in normalized), None)
        if found is None:
            return None
        mapping[canonical] = found

    return mapping


def find_inventory_column_mapping(columns) -> dict[str, str | None] | None:
    """Petakan empat kolom master Inventory; Material dan Plant wajib."""
    normalized = {normalize_header(col): col for col in columns}
    mapping: dict[str, str | None] = {}

    for canonical, aliases in INVENTORY_ALIASES.items():
        candidates = [normalize_header(canonical)] + [
            normalize_header(alias) for alias in aliases
        ]
        found = next((normalized[item] for item in candidates if item in normalized), None)
        if found is None and canonical in {"Material", "Plant"}:
            return None
        mapping[canonical] = found

    return mapping


def read_csv_with_header_detection(file_bytes: bytes, required: bool = True) -> pd.DataFrame:
    last_error = None
    for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
        for skip in range(0, 5):
            try:
                candidate = pd.read_csv(
                    BytesIO(file_bytes),
                    sep=None,
                    engine="python",
                    encoding=encoding,
                    skiprows=skip,
                )
                if not required or find_column_mapping(candidate.columns):
                    return candidate
            except Exception as exc:  # mencoba encoding/header berikutnya
                last_error = exc
    if last_error:
        raise ValueError(f"CSV tidak dapat dibaca: {last_error}")
    raise ValueError("Header CSV tidak cocok dengan sembilan kolom RAW_GI.")


def has_master_columns(columns) -> bool:
    normalized = {normalize_header(col) for col in columns}
    return "material" in normalized and "plant" in normalized


def read_excel_with_header_detection(file_bytes: bytes, required: bool = True, master: bool = False) -> pd.DataFrame:
    try:
        xls = pd.ExcelFile(BytesIO(file_bytes), engine="openpyxl")
    except Exception as exc:
        raise ValueError(f"File Excel tidak dapat dibuka: {exc}")

    preferred = "Kombinasi_MP" if master else "RAW_GI"
    if preferred in xls.sheet_names:
        sheet_candidates = [preferred]
    else:
        sheet_candidates = list(xls.sheet_names)

    header_candidates = [3, 2, 0, 1, 4]
    for sheet in sheet_candidates:
        for header in header_candidates:
            try:
                preview = pd.read_excel(
                    xls,
                    sheet_name=sheet,
                    header=header,
                    nrows=5,
                    engine="openpyxl",
                )
                if required:
                    valid_header = find_column_mapping(preview.columns) is not None
                elif master:
                    valid_header = has_master_columns(preview.columns)
                else:
                    valid_header = True
                if valid_header:
                    return pd.read_excel(
                        xls,
                        sheet_name=sheet,
                        header=header,
                        engine="openpyxl",
                    )
            except Exception:
                continue

    if not required:
        return pd.read_excel(xls, sheet_name=sheet_candidates[0], header=0)
    raise ValueError(
        "Header tidak ditemukan. Pastikan file memiliki kolom yang dibutuhkan "
        "atau unggah workbook dengan sheet RAW_GI."
    )


def read_inventory_from_workbook(file_bytes: bytes) -> pd.DataFrame:
    """
    Baca hanya worksheet bernama Inventory dari workbook yang sama dengan RAW_GI.
    Jika sheet tidak tersedia, kembalikan DataFrame kosong.
    """
    try:
        xls = pd.ExcelFile(BytesIO(file_bytes), engine="openpyxl")
    except Exception as exc:
        raise ValueError(f"Workbook Inventory tidak dapat dibuka: {exc}")

    if "Inventory" not in xls.sheet_names:
        return pd.DataFrame(columns=INVENTORY_COLUMNS)

    for header in [0, 3, 2, 1, 4]:
        try:
            preview = pd.read_excel(
                xls, sheet_name="Inventory", header=header, nrows=5, engine="openpyxl"
            )
            if find_inventory_column_mapping(preview.columns):
                return pd.read_excel(
                    xls, sheet_name="Inventory", header=header, engine="openpyxl"
                )
        except Exception:
            continue

    raise ValueError(
        'Sheet "Inventory" ditemukan, tetapi header Material dan Plant tidak ditemukan. '
        "Pastikan sheet memiliki kolom Material, Deskripsi Material, Plant, dan Nama Plant."
    )


def read_uploaded_table(uploaded_file, required: bool = True, master: bool = False) -> pd.DataFrame:
    if uploaded_file is None:
        raise ValueError("File belum dipilih.")
    content = uploaded_file.getvalue()
    suffix = Path(uploaded_file.name).suffix.lower()
    if suffix == ".csv":
        return read_csv_with_header_detection(content, required=required)
    if suffix == ".xlsx":
        return read_excel_with_header_detection(content, required=required, master=master)
    raise ValueError("Format file belum didukung. Gunakan .xlsx atau .csv.")


def clean_text(value: object) -> str:
    if pd.isna(value):
        return ""
    if isinstance(value, (int, np.integer)):
        return str(int(value))
    if isinstance(value, (float, np.floating)) and float(value).is_integer():
        return str(int(value))
    return str(value).strip()


def parse_number(value: object) -> float:
    if pd.isna(value) or value == "":
        return 0.0
    if isinstance(value, (int, float, np.integer, np.floating)):
        return float(value)

    text = str(value).strip()
    text = text.replace("Rp", "").replace("rp", "").replace(" ", "")
    text = text.replace("(", "-").replace(")", "")
    text = re.sub(r"[^0-9,\.\-]", "", text)
    if not text or text in {"-", ".", ","}:
        return 0.0

    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        decimals = len(text.split(",")[-1])
        text = text.replace(",", ".") if decimals in (1, 2) else text.replace(",", "")
    elif "." in text:
        decimals = len(text.split(".")[-1])
        if decimals == 3:
            text = text.replace(".", "")

    try:
        return float(text)
    except ValueError:
        return 0.0


def parse_date_series(series: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(series):
        # Excel serial date fallback.
        return pd.to_datetime(series, unit="D", origin="1899-12-30", errors="coerce")
    return pd.to_datetime(series, errors="coerce", dayfirst=True)


def normalize_raw(raw: pd.DataFrame) -> pd.DataFrame:
    mapping = find_column_mapping(raw.columns)
    if not mapping:
        missing = []
        normalized = {normalize_header(c) for c in raw.columns}
        for canonical, aliases in ALIASES.items():
            names = [normalize_header(canonical)] + [normalize_header(a) for a in aliases]
            if not any(x in normalized for x in names):
                missing.append(canonical)
        raise ValueError("Kolom wajib tidak ditemukan: " + ", ".join(missing))

    data = pd.DataFrame({canonical: raw[source] for canonical, source in mapping.items()})
    data = data.dropna(how="all").copy()

    for col in ["Material", "Deskripsi Material", "Plant", "Nama Plant", "Movement Type", "No Reservasi"]:
        data[col] = data[col].map(clean_text)

    data["Qty (GI)"] = data["Qty (GI)"].map(parse_number)
    data["Nilai GI (Rp)"] = data["Nilai GI (Rp)"].map(parse_number)
    data["Posting Date"] = parse_date_series(data["Posting Date"])

    invalid_key = data["Material"].eq("") | data["Plant"].eq("")
    if invalid_key.any():
        examples = data.loc[invalid_key, RAW_COLUMNS].head(5)
        raise ValueError(
            f"Terdapat {int(invalid_key.sum()):,} baris dengan Material atau Plant kosong. "
            "Perbaiki data tersebut sebelum diproses. Contoh:\n" + examples.to_string(index=False)
        )

    invalid_date = data["Posting Date"].isna()
    if invalid_date.any():
        raise ValueError(
            f"Terdapat {int(invalid_date.sum()):,} baris dengan Posting Date kosong/tidak valid. "
            "Periksa format tanggal pada file sumber."
        )

    data["Movement Type"] = data["Movement Type"].str.replace(r"\.0$", "", regex=True)
    data = data[RAW_COLUMNS].copy()
    return data


def normalize_inventory(inventory: pd.DataFrame | None) -> pd.DataFrame:
    """Bersihkan data Inventory tanpa menghapus baris valid dari sumber."""
    if inventory is None or inventory.empty:
        return pd.DataFrame(columns=INVENTORY_COLUMNS)

    mapping = find_inventory_column_mapping(inventory.columns)
    if not mapping:
        raise ValueError(
            "Sheet Inventory wajib memiliki kolom Material dan Plant. "
            "Kolom Deskripsi Material dan Nama Plant dapat dikosongkan."
        )

    output = {}
    for canonical in INVENTORY_COLUMNS:
        source = mapping.get(canonical)
        output[canonical] = inventory[source] if source is not None else ""

    data = pd.DataFrame(output).dropna(how="all").copy()
    for col in INVENTORY_COLUMNS:
        data[col] = data[col].map(clean_text)

    invalid_key = data["Material"].eq("") | data["Plant"].eq("")
    if invalid_key.any():
        examples = data.loc[invalid_key, INVENTORY_COLUMNS].head(5)
        raise ValueError(
            f"Sheet Inventory memiliki {int(invalid_key.sum()):,} baris tanpa Material atau Plant. "
            "Perbaiki data tersebut sebelum diproses. Contoh:\\n"
            + examples.to_string(index=False)
        )

    return data[INVENTORY_COLUMNS].reset_index(drop=True)


def load_inventory(raw_upload=None) -> tuple[pd.DataFrame, str]:
    """Ambil worksheet Inventory dari workbook yang sama dengan RAW_GI."""
    if raw_upload is None or Path(raw_upload.name).suffix.lower() != ".xlsx":
        return pd.DataFrame(columns=INVENTORY_COLUMNS), "Sheet Inventory tidak tersedia"

    inventory_raw = read_inventory_from_workbook(raw_upload.getvalue())
    if inventory_raw.empty:
        return pd.DataFrame(columns=INVENTORY_COLUMNS), "Sheet Inventory tidak ditemukan"

    inventory = normalize_inventory(inventory_raw)
    return inventory, f"Sheet Inventory dari {raw_upload.name}"


def normalize_master(master: pd.DataFrame) -> pd.DataFrame:
    if master is None or master.empty:
        return pd.DataFrame(columns=["Material", "Plant", "Nama Plant", "Deskripsi Material"])

    mapping = find_column_mapping(master.columns)
    if mapping:
        out = pd.DataFrame({canonical: master[source] for canonical, source in mapping.items()})
        out = out[["Material", "Plant", "Nama Plant", "Deskripsi Material"]]
    else:
        # Master hanya wajib mempunyai Material dan Plant.
        cols = {normalize_header(c): c for c in master.columns}
        material_col = cols.get("material")
        plant_col = cols.get("plant")
        if not material_col or not plant_col:
            raise ValueError("Master kombinasi wajib memiliki kolom Material dan Plant.")
        out = pd.DataFrame({
            "Material": master[material_col],
            "Plant": master[plant_col],
            "Nama Plant": master[cols["namaplant"]] if "namaplant" in cols else "",
            "Deskripsi Material": master[cols["deskripsimaterial"]] if "deskripsimaterial" in cols else "",
        })

    for col in ["Material", "Plant", "Nama Plant", "Deskripsi Material"]:
        out[col] = out[col].map(clean_text)
    out = out[(out["Material"] != "") & (out["Plant"] != "")].copy()
    out = out.drop_duplicates(subset=["Material", "Plant"], keep="first")
    return out


def load_master(raw_upload=None) -> tuple[pd.DataFrame, str]:
    """
    Tidak ada master kombinasi bawaan di repository.

    Jika file Excel RAW_GI yang diunggah juga memiliki sheet Kombinasi_MP,
    sheet tersebut dipakai sebagai spine analisis. Jika tidak, Kombinasi_MP
    dibentuk dari seluruh pasangan unik Material + Plant di file RAW_GI.
    """
    if raw_upload is not None and Path(raw_upload.name).suffix.lower() == ".xlsx":
        try:
            workbook_bytes = raw_upload.getvalue()
            workbook = pd.ExcelFile(
                BytesIO(workbook_bytes),
                engine="openpyxl",
            )
            if "Kombinasi_MP" in workbook.sheet_names:
                master_raw = read_excel_with_header_detection(
                    workbook_bytes,
                    required=False,
                    master=True,
                )
                master = normalize_master(master_raw)
                if not master.empty:
                    return master, f"Sheet Kombinasi_MP dari {raw_upload.name}"
        except Exception:
            # Workbook mungkin hanya berisi data RAW_GI tanpa sheet master.
            pass

    return (
        pd.DataFrame(
            columns=[
                "Material",
                "Plant",
                "Nama Plant",
                "Deskripsi Material",
            ]
        ),
        "Dibentuk dari seluruh kombinasi unik RAW_GI",
    )


# ============================================================
# LOGIKA ANALISIS (MENGIKUTI RUMUS WORKBOOK SUMBER)
# ============================================================
def first_nonempty(series: pd.Series) -> str:
    for value in series:
        text = clean_text(value)
        if text:
            return text
    return ""


def inclusive_months(start_date, end_date) -> int:
    return max(1, (end_date.year - start_date.year) * 12 + end_date.month - start_date.month + 1)


def calculate_results(
    raw_input: pd.DataFrame,
    master_input: pd.DataFrame,
    start_date,
    end_date,
    period_months: int,
    days_per_month: int,
    fast_limit: float,
    medium_limit: float,
    level_a_months: float,
    abc_a_cumulative: float,
    abc_b_cumulative: float,
    level_b_months: float,
    cost_per_order: float,
    holding_cost_rate: float,
    inventory_input: pd.DataFrame | None = None,
):
    # Sesuai RAW_GI Excel, data dianalisis dalam rentang tanggal terpilih.
    raw = raw_input.loc[
        raw_input["Posting Date"].dt.date.between(start_date, end_date)
    ].copy()

    # Jika rentang terpilih tidak memiliki transaksi, kombinasi tetap dibentuk
    # dari master atau seluruh RAW_GI dan akan memperoleh GI = 0 pada periode itu.
    raw["Match Key (Material|Plant)"] = raw["Material"] + "^^" + raw["Plant"]

    # Formula Excel RAW_GI kolom K:
    # SUMIFS(Nilai GI, No Reservasi, No Reservasi baris, Match Key, Match Key baris)
    reservation_sum = raw.groupby(
        ["No Reservasi", "Match Key (Material|Plant)"],
        dropna=False,
    )["Nilai GI (Rp)"].transform("sum")

    is_matched_reversal = reservation_sum.to_numpy(dtype=float) == 0.0
    is_201 = raw["Movement Type"].eq("201").to_numpy()
    raw["Status GI"] = np.select(
        [is_matched_reversal, is_201],
        [REVERSAL_STATUS, REAL_STATUS],
        default=CANCELLED_STATUS,
    )

    # Bentuk master dinamis dari SELURUH file RAW_GI, bukan hanya tanggal terpilih.
    # Dengan demikian, kombinasi yang memiliki transaksi di luar periode terpilih
    # tetap masuk spine dan dapat diklasifikasikan N/S sesuai hasil dalam periode.
    raw_meta = raw_input.groupby(["Material", "Plant"], as_index=False, sort=False).agg(
        **{
            "Nama Plant": ("Nama Plant", first_nonempty),
            "Deskripsi Material": ("Deskripsi Material", first_nonempty),
        }
    )

    # Inventory menjadi sumber master tambahan. Urutan prioritas metadata:
    # master Kombinasi_MP (jika ada), Inventory, lalu metadata dari RAW_GI.
    master = normalize_master(master_input)
    inventory = normalize_inventory(inventory_input)
    inventory_meta = normalize_master(inventory)

    combinations = pd.concat(
        [master, inventory_meta, raw_meta],
        ignore_index=True,
    )
    combinations = combinations.drop_duplicates(
        subset=["Material", "Plant"], keep="first"
    ).copy()

    # Isi metadata yang kosong dari Inventory terlebih dahulu, lalu RAW_GI.
    metadata = pd.concat([inventory_meta, raw_meta], ignore_index=True)
    if not metadata.empty:
        metadata = metadata.groupby(
            ["Material", "Plant"], as_index=False, sort=False
        ).agg({
            "Nama Plant": first_nonempty,
            "Deskripsi Material": first_nonempty,
        })
        metadata_index = metadata.set_index(["Material", "Plant"])

        for col in ["Nama Plant", "Deskripsi Material"]:
            blank = combinations[col].eq("")
            if blank.any():
                idx = pd.MultiIndex.from_frame(
                    combinations.loc[blank, ["Material", "Plant"]]
                )
                combinations.loc[blank, col] = (
                    metadata_index[col].reindex(idx).fillna("").to_numpy()
                )

    combinations = combinations.sort_values(
        ["Material", "Plant"], kind="stable"
    ).reset_index(drop=True)
    combinations["Material^^Plant"] = combinations["Material"] + "^^" + combinations["Plant"]

    # Agregasi per Material + Plant.
    agg_raw = raw.groupby(["Material", "Plant"], as_index=False, sort=False).agg(
        **{
            "Jumlah Transaksi GI": ("Material", "size"),
            "Jumlah Reversal (202)": ("Movement Type", lambda x: int(x.eq("202").sum())),
            "Sum Qty": ("Qty (GI)", "sum"),
            "Sum Nilai": ("Nilai GI (Rp)", "sum"),
            "Jumlah Transaksi GI (Net)": ("Status GI", lambda x: int(x.eq(REAL_STATUS).sum())),
        }
    )

    gi = combinations.merge(agg_raw, on=["Material", "Plant"], how="left")
    numeric_cols = [
        "Jumlah Transaksi GI",
        "Jumlah Reversal (202)",
        "Sum Qty",
        "Sum Nilai",
        "Jumlah Transaksi GI (Net)",
    ]
    gi[numeric_cols] = gi[numeric_cols].fillna(0)

    # Mengikuti rumus mayoritas GI_Aggregat Excel:
    # Total Qty Net = -SUMIFS(Qty); Total Nilai Net = -SUMIFS(Nilai).
    gi["Total Qty GI (Net)"] = -gi["Sum Qty"]
    gi["Total Nilai GI (Net, Rp)"] = -gi["Sum Nilai"]
    gi["Rata2 Interval (Net, Hari)"] = np.where(
        gi["Jumlah Transaksi GI (Net)"].eq(0),
        period_months * days_per_month,
        period_months * days_per_month / gi["Jumlah Transaksi GI (Net)"],
    )
    gi["Frekuensi GI Tahunan (Net, kali/thn)"] = (
        gi["Jumlah Transaksi GI (Net)"] * (12 / period_months)
    )
    gi["Material^^Plant"] = gi["Material"] + "^^" + gi["Plant"]
    gi["Jumlah Match Key"] = gi["Jumlah Transaksi GI"]

    gi_aggregate = gi[[
        "Material",
        "Plant",
        "Jumlah Transaksi GI",
        "Jumlah Reversal (202)",
        "Total Qty GI (Net)",
        "Total Nilai GI (Net, Rp)",
        "Jumlah Transaksi GI (Net)",
        "Rata2 Interval (Net, Hari)",
        "Frekuensi GI Tahunan (Net, kali/thn)",
        "Material^^Plant",
        "Jumlah Match Key",
    ]].copy()

    # RAW_GI kolom L pada workbook adalah COUNTIFS terhadap key di GI_Aggregat.
    raw["Jumlah Match"] = 1
    raw_output = raw[[
        "Material",
        "Deskripsi Material",
        "Plant",
        "Nama Plant",
        "Movement Type",
        "No Reservasi",
        "Posting Date",
        "Qty (GI)",
        "Nilai GI (Rp)",
        "Match Key (Material|Plant)",
        "Status GI",
        "Jumlah Match",
    ]].copy()
    raw_output = raw_output.sort_values(
        ["Material", "Plant", "Posting Date"], kind="stable"
    ).reset_index(drop=True)

    # FSN mengambil nilai dari GI_Aggregat berdasarkan Material + Plant.
    fsn = gi[[
        "Material",
        "Plant",
        "Deskripsi Material",
        "Jumlah Transaksi GI (Net)",
        "Frekuensi GI Tahunan (Net, kali/thn)",
        "Rata2 Interval (Net, Hari)",
        "Material^^Plant",
    ]].copy()
    fsn = fsn.rename(columns={
        "Jumlah Transaksi GI (Net)": "Jumlah Transaksi GI",
        "Frekuensi GI Tahunan (Net, kali/thn)": "Frekuensi GI Tahunan (kali/thn)",
        "Rata2 Interval (Net, Hari)": "Rata2 Interval GI (Hari)",
    })
    fsn["Rata2 Interval GI (Bulan)"] = fsn["Rata2 Interval GI (Hari)"] / days_per_month

    freq = fsn["Frekuensi GI Tahunan (kali/thn)"]
    interval_month = fsn["Rata2 Interval GI (Bulan)"]
    fsn["Pola Pergerakan Final (F/M/S/N)"] = np.select(
        [
            freq.eq(0),
            (freq > fast_limit) & (interval_month < level_a_months * 3),
            (freq >= medium_limit) & (interval_month <= level_a_months * 6),
        ],
        [
            "N (Non Moving)",
            "F (Fast Moving)",
            "M (Medium Moving)",
        ],
        default="S (Slow Moving)",
    )

    fsn = fsn[[
        "Material",
        "Plant",
        "Deskripsi Material",
        "Jumlah Transaksi GI",
        "Frekuensi GI Tahunan (kali/thn)",
        "Rata2 Interval GI (Hari)",
        "Rata2 Interval GI (Bulan)",
        "Pola Pergerakan Final (F/M/S/N)",
        "Material^^Plant",
    ]]

    combinations_output = combinations[[
        "Material", "Plant", "Nama Plant", "Deskripsi Material", "Material^^Plant"
    ]].copy()
    inventory_output = inventory[INVENTORY_COLUMNS].copy()

    parameters = {
        "awal_periode": start_date,
        "akhir_periode": end_date,
        "periode_bulan": period_months,
        "hari_per_bulan": days_per_month,
        "batas_fast": fast_limit,
        "batas_medium": medium_limit,
        "batas_a_bulan": level_a_months,
        "batas_b_bulan": level_b_months,
        "abc_a_kumulatif": abc_a_cumulative,
        "abc_b_kumulatif": abc_b_cumulative,
        "biaya_pemesanan": cost_per_order,
        "biaya_penyimpanan": holding_cost_rate,
    }

    return raw_output, inventory_output, combinations_output, gi_aggregate, fsn, parameters


# ============================================================
# EXPORT EXCEL
# ============================================================
def build_excel(raw_df, inventory_df, combinations_df, gi_df, fsn_df, params) -> bytes:
    output = BytesIO()

    with pd.ExcelWriter(
        output,
        engine="xlsxwriter",
        datetime_format="dd/mm/yyyy",
        date_format="dd/mm/yyyy",
    ) as writer:
        workbook = writer.book
        title_fmt = workbook.add_format({
            "bold": True, "font_size": 13, "font_color": "white",
            "bg_color": "17365D", "valign": "vcenter"
        })
        note_fmt = workbook.add_format({"font_color": "666666", "text_wrap": True, "valign": "top"})
        header_fmt = workbook.add_format({
            "bold": True, "font_color": "white", "bg_color": "1F4E78",
            "border": 0, "text_wrap": True, "valign": "vcenter"
        })
        number_fmt = workbook.add_format({"num_format": "#,##0.00"})
        integer_fmt = workbook.add_format({"num_format": "#,##0"})
        currency_fmt = workbook.add_format({"num_format": 'Rp #,##0.00'})
        date_fmt = workbook.add_format({"num_format": "dd/mm/yyyy"})

        def write_sheet(name, frame, header_row, title, note, widths=None):
            frame.to_excel(writer, sheet_name=name, startrow=header_row - 1, index=False)
            ws = writer.sheets[name]
            last_col = max(0, len(frame.columns) - 1)
            ws.merge_range(0, 0, 0, last_col, title, title_fmt)
            if note:
                ws.merge_range(1, 0, 1, last_col, note, note_fmt)
                ws.set_row(1, 32)
            ws.set_row(header_row - 1, 32, header_fmt)
            ws.freeze_panes(header_row, 0)
            if len(frame):
                ws.autofilter(header_row - 1, 0, header_row - 1 + len(frame), last_col)
            if widths:
                for col_idx, width in enumerate(widths):
                    ws.set_column(col_idx, col_idx, width)
            ws.hide_gridlines(2)
            return ws

        # Parameter: struktur mengikuti sheet Parameter pada workbook sumber.
        ws = workbook.add_worksheet("Parameter")
        section_fmt = workbook.add_format({
            "bold": True, "bg_color": "D9E2F3", "font_color": "17365D",
            "valign": "vcenter", "border": 1
        })
        yellow_num_fmt = workbook.add_format({
            "bg_color": "FFFF00", "border": 1, "num_format": "0.00"
        })
        yellow_int_fmt = workbook.add_format({
            "bg_color": "FFFF00", "border": 1, "num_format": "0"
        })
        yellow_pct_fmt = workbook.add_format({
            "bg_color": "FFFF00", "border": 1, "num_format": "0.0%"
        })
        yellow_currency_fmt = workbook.add_format({
            "bg_color": "FFFF00", "border": 1, "num_format": '"Rp" #,##0.00'
        })
        auto_fmt = workbook.add_format({
            "bg_color": "E7E6E6", "border": 1, "font_color": "404040"
        })
        auto_date_fmt = workbook.add_format({
            "bg_color": "E7E6E6", "border": 1, "num_format": "dd/mm/yyyy"
        })
        auto_int_fmt = workbook.add_format({
            "bg_color": "E7E6E6", "border": 1, "num_format": "0"
        })
        label_fmt = workbook.add_format({"border": 1, "valign": "vcenter"})
        desc_fmt = workbook.add_format({
            "border": 1, "font_color": "666666", "italic": True,
            "text_wrap": True, "valign": "vcenter"
        })
        service_note_fmt = workbook.add_format({
            "border": 1, "font_color": "666666", "text_wrap": True,
            "valign": "vcenter"
        })

        ws.merge_range(6, 0, 6, 2, "Parameter Kertas Kerja Persediaan", title_fmt)
        ws.merge_range(
            7, 0, 7, 2,
            "Ubah nilai input berwarna kuning. Bagian D mengikuti mekanisme Periode Data yang sudah ada pada dashboard.",
            note_fmt
        )
        for col, heading in enumerate(["Parameter", "Nilai", "Keterangan"]):
            ws.write(9, col, heading, header_fmt)
        ws.set_row(9, 28)

        parameter_sections = {
            11: "A. Ambang Tingkat Pemakaian (ABC) - Tabel 6",
            14: "B. Ambang Tingkat Ketersediaan (Lead Time) - Tabel 5",
            18: "C. Ambang Pola Pergerakan (FSN) - Tabel 7",
            21: "D. Periode Observasi Data GI (otomatis)",
            26: "E. Parameter Perhitungan SS / ROP / EOQ / Max Stock / RO (Bab VIII)",
        }
        for row_num, section_title in parameter_sections.items():
            ws.merge_range(row_num - 1, 0, row_num - 1, 2, section_title, section_fmt)
            ws.set_row(row_num - 1, 22)

        parameter_rows = [
            (12, "Batas atas kumulatif % Tingkat A", params["abc_a_kumulatif"], "Kontribusi nilai pemakaian tahunan sampai batas ini => Tingkat A", yellow_num_fmt),
            (13, "Batas atas kumulatif % Tingkat B", params["abc_b_kumulatif"], "Kontribusi nilai pemakaian tahunan di atas Tingkat A sampai batas ini => Tingkat B; sisanya => Tingkat C", yellow_num_fmt),
            (15, "Batas Tingkat A (bulan)", params["batas_a_bulan"], "Waktu ketersediaan sampai dengan batas ini => Tingkat A", yellow_num_fmt),
            (16, "Batas Tingkat B (bulan)", params["batas_b_bulan"], "Waktu ketersediaan di atas Tingkat A sampai batas ini => Tingkat B; di atasnya => Tingkat C", yellow_num_fmt),
            (17, "Hari per bulan (konversi hari->bulan)", params["hari_per_bulan"], "Digunakan untuk mengonversi rata-rata Lead Time (hari) ke satuan bulan", yellow_int_fmt),
            (19, "Batas bawah frekuensi Fast Moving (kali/tahun)", params["batas_fast"], "Frekuensi GI tahunan > nilai ini => Fast Moving", yellow_num_fmt),
            (20, "Batas bawah frekuensi Medium Moving (kali/tahun)", params["batas_medium"], "Frekuensi GI tahunan >= nilai ini (dan <= batas Fast) => Medium Moving; < nilai ini => Slow Moving", yellow_num_fmt),
            (22, "Awal periode data GI", params["awal_periode"], "Diturunkan otomatis dari rentang Posting Date yang dipilih", auto_date_fmt),
            (23, "Akhir periode data GI", params["akhir_periode"], "Diturunkan otomatis dari rentang Posting Date yang dipilih", auto_date_fmt),
            (24, "Lama periode observasi (bulan)", params["periode_bulan"], "Nilai default mengikuti rentang Posting Date; dipakai untuk annualisasi frekuensi GI", auto_int_fmt),
        ]
        for row_num, label, value, description, value_fmt in parameter_rows:
            ws.write(row_num - 1, 0, label, label_fmt)
            if row_num in (22, 23):
                ws.write_datetime(row_num - 1, 1, pd.Timestamp(value).to_pydatetime(), value_fmt)
            else:
                ws.write(row_num - 1, 1, value, value_fmt)
            ws.write(row_num - 1, 2, description, desc_fmt)
            ws.set_row(row_num - 1, 28 if row_num in (13, 20) else 22)

        # Service Factor tidak menjadi input manual; nilainya ditentukan dari target Service Level.
        ws.write(26, 0, "Service Factor (z) - Safety Stock", label_fmt)
        ws.merge_range(
            26, 1, 26, 2,
            "Ditentukan berdasarkan target Service Level sesuai kombinasi klasifikasi persediaan (DEV, Ketersediaan, Pemakaian, dan FSN), kemudian dikonversi menjadi Z-score distribusi normal standar.",
            service_note_fmt
        )
        ws.set_row(26, 52)

        ws.write(27, 0, "Biaya per Kali Pemesanan (K), dalam Rp", label_fmt)
        ws.write_number(27, 1, params["biaya_pemesanan"], yellow_currency_fmt)
        ws.write(27, 2, "Isi berdasarkan data Finance/Procurement (rata-rata biaya administrasi per PO). Nilai awal mengikuti template sumber.", desc_fmt)
        ws.set_row(27, 34)

        ws.write(28, 0, "Persentase Biaya Penyimpanan per Tahun (i)", label_fmt)
        ws.write_number(28, 1, params["biaya_penyimpanan"], yellow_pct_fmt)
        ws.write(28, 2, "Isi sebagai pecahan/fraksi, contoh 0,05 untuk 5% per tahun.", desc_fmt)
        ws.set_row(28, 30)

        ws.set_column("A:A", 54)
        ws.set_column("B:B", 22)
        ws.set_column("C:C", 92)
        ws.freeze_panes(10, 0)
        ws.hide_gridlines(2)

        # FSN
        ws = write_sheet(
            "FSN", fsn_df, 10,
            "Penggolongan Pola Pergerakan (FSN)",
            "Frekuensi GI tahunan menjadi parameter utama dan rata-rata interval GI menjadi indikator pendukung. Klasifikasi mengikuti formula workbook sumber.",
            [20, 12, 42, 18, 22, 20, 22, 25, 28],
        )
        ws.set_column("D:G", 18, number_fmt)
        ws.set_column("D:D", 16, integer_fmt)

        # GI Aggregat
        ws = write_sheet(
            "GI_Aggregat", gi_df, 4,
            "Agregat GI per Material-Plant (Otomatis)",
            "Jumlah transaksi, reversal, Qty dan nilai GI dihitung dari RAW_GI. Interval = periode observasi x hari per bulan / jumlah transaksi GI net. Frekuensi tahunan = transaksi GI net x (12 / periode bulan).",
            [20, 12, 18, 18, 20, 24, 22, 22, 28, 28, 18],
        )
        ws.write(2, 0, "Periode Observasi (bulan)=")
        ws.write(2, 1, params["periode_bulan"])
        ws.set_column("C:D", 16, integer_fmt)
        ws.set_column("E:E", 18, number_fmt)
        ws.set_column("F:F", 22, currency_fmt)
        ws.set_column("G:G", 18, integer_fmt)
        ws.set_column("H:I", 22, number_fmt)
        ws.set_column("K:K", 16, integer_fmt)

        # Kombinasi master
        write_sheet(
            "Kombinasi_MP", combinations_df, 4,
            "Kombinasi Material x Plant (Unit Analisis)",
            "Master kombinasi Material + Plant. Kombinasi master tetap dipertahankan meskipun tidak memiliki transaksi GI pada periode analisis.",
            [20, 12, 36, 48, 30],
        )

        # RAW GI
        ws = write_sheet(
            "RAW_GI", raw_df, 4,
            "RAW GI - Data Mentah Goods Issue (Pemakaian)",
            "Data transaksi yang telah diproses pada rentang tanggal terpilih. Match Key, Status GI, dan Jumlah Match dihitung otomatis.",
            [20, 42, 12, 36, 16, 18, 18, 14, 22, 32, 30, 14],
        )
        ws.set_column("G:G", 16, date_fmt)
        ws.set_column("H:H", 14, number_fmt)
        ws.set_column("I:I", 20, currency_fmt)

        # Inventory mentah: dipertahankan sebagai sumber master Material + Plant.
        write_sheet(
            "Inventory", inventory_df, 4,
            "Inventory - Data Master Material dan Plant",
            "Data master Inventory. Pasangan Material + Plant digabungkan dengan RAW_GI untuk membentuk Kombinasi_MP.",
            [20, 48, 14, 36],
        )

        workbook.set_properties({
            "title": "Kertas Kerja Penggolongan Pola Pergerakan",
            "subject": "Analisis Goods Issue dan FSN",
            "author": "Inventory Movement Dashboard",
        })

    return output.getvalue()



# ============================================================
# GOOGLE SHEETS INTEGRATION
# ============================================================
GOOGLE_SHEETS_URL = (
    "https://docs.google.com/spreadsheets/d/"
    "14ySOyv4daIDG5ZE7Ok3zgUyOTQZkyvo7YAtDWP6l2_Y/edit"
)

def get_google_sheets_config():
    """Ambil URL Web App dan token dari Streamlit Secrets."""
    try:
        config = st.secrets.get("google_sheets", {})
        web_app_url = str(config.get("web_app_url", "")).strip()
        api_token = str(config.get("api_token", "")).strip()
    except Exception:
        return None

    if not web_app_url or not api_token:
        return None

    return {"web_app_url": web_app_url, "api_token": api_token}


# Pengaturan pengiriman data besar.
# 5.000 baris per request mengurangi jumlah panggilan HTTP dibanding 1.000,
# sedangkan batas byte mencegah payload terlalu besar jika deskripsi panjang.
GOOGLE_SHEETS_MAX_CHUNK_ROWS = 5000
GOOGLE_SHEETS_MIN_CHUNK_ROWS = 250
GOOGLE_SHEETS_MAX_PAYLOAD_BYTES = 4 * 1024 * 1024  # 4 MiB, konservatif
GOOGLE_SHEETS_CONNECT_TIMEOUT = 30
GOOGLE_SHEETS_READ_TIMEOUT = 240  # di bawah batas eksekusi Apps Script 6 menit
GOOGLE_SHEETS_MAX_RETRIES = 3


class GoogleSheetsTimeoutError(RuntimeError):
    """Timeout khusus agar pengirim dapat mengecilkan ukuran chunk otomatis."""


def _google_sheets_request(config, payload, timeout=None, max_attempts=None):
    """Kirim JSON ke Apps Script dengan retry untuk gangguan sementara.

    Untuk write_chunk, retry aman karena start_row tetap sama sehingga data
    ditulis ulang pada rentang yang sama, bukan ditambahkan sebagai baris baru.
    """
    body = dict(payload)
    body["token"] = config["api_token"]

    timeout = timeout or GOOGLE_SHEETS_READ_TIMEOUT
    max_attempts = max_attempts or GOOGLE_SHEETS_MAX_RETRIES
    body_bytes = json.dumps(
        body,
        ensure_ascii=False,
        separators=(",", ":"),
        allow_nan=False,
    ).encode("utf-8")

    if len(body_bytes) > GOOGLE_SHEETS_MAX_PAYLOAD_BYTES:
        raise ValueError(
            f"Payload terlalu besar ({len(body_bytes) / (1024 * 1024):.2f} MiB). "
            "Ukuran chunk harus diperkecil."
        )

    headers = {"Content-Type": "application/json; charset=utf-8"}
    retryable_statuses = {408, 429, 500, 502, 503, 504}
    last_error = None

    for attempt in range(1, max_attempts + 1):
        response = None
        try:
            response = requests.post(
                config["web_app_url"],
                data=body_bytes,
                headers=headers,
                timeout=(GOOGLE_SHEETS_CONNECT_TIMEOUT, timeout),
                allow_redirects=True,
            )
        except requests.Timeout as exc:
            # Jangan mengulang payload besar secara membabi buta. Pemanggil
            # akan mengecilkan chunk lalu mengirim ulang rentang yang sama.
            raise GoogleSheetsTimeoutError(
                f"Google Apps Script tidak merespons dalam {timeout} detik. "
                "Ukuran chunk akan diperkecil otomatis."
            ) from exc
        except requests.ConnectionError as exc:
            last_error = exc
            if attempt < max_attempts:
                time.sleep(min(2 ** attempt, 10))
                continue
            raise RuntimeError(
                "Koneksi ke Google Apps Script gagal setelah "
                f"{max_attempts} percobaan. Detail: {exc}"
            ) from exc
        except requests.RequestException as exc:
            raise RuntimeError(
                "Tidak dapat mengirim permintaan ke Google Apps Script. "
                f"Periksa URL Web App dan koneksi internet. Detail: {exc}"
            ) from exc

        if response.status_code in retryable_statuses:
            status_detail = response.text[:300]
            if attempt < max_attempts:
                response.close()
                time.sleep(min(2 ** attempt, 10))
                continue
            raise RuntimeError(
                "Google Apps Script masih mengalami gangguan setelah "
                f"{max_attempts} percobaan (HTTP {response.status_code}). "
                f"Detail: {status_detail}"
            )

        if response.status_code != 200:
            raise RuntimeError(
                f"Google Apps Script mengembalikan HTTP {response.status_code}: "
                f"{response.text[:500]}"
            )

        try:
            result = response.json()
        except ValueError as exc:
            raise RuntimeError(
                "Respons Google Apps Script bukan JSON. Pastikan URL yang digunakan "
                "adalah URL deployment Web App yang berakhiran /exec, bukan URL editor."
            ) from exc

        if not result.get("ok"):
            raise RuntimeError(
                result.get("error", "Google Apps Script gagal memproses permintaan.")
            )

        return result

    raise RuntimeError(f"Permintaan Google Apps Script gagal: {last_error}")


def _to_sheets_value(value):
    """Ubah nilai Pandas/NumPy menjadi tipe JSON yang aman untuk Google Sheets."""
    if value is None:
        return None

    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass

    if isinstance(value, (pd.Timestamp,)):
        return value.strftime("%Y-%m-%d")

    if hasattr(value, "isoformat") and not isinstance(value, (str, bytes)):
        try:
            return value.isoformat()
        except Exception:
            pass

    if isinstance(value, (np.integer,)):
        return int(value)

    if isinstance(value, (np.floating,)):
        return float(value)

    if isinstance(value, (np.bool_,)):
        return bool(value)

    if isinstance(value, (int, float, bool, str)):
        return value

    return str(value)


def _dataframe_to_sheets_rows(frame):
    """Konversi DataFrame menjadi list dua dimensi untuk setValues()."""
    if frame.empty:
        return []
    values = frame.astype(object).values.tolist()
    return [[_to_sheets_value(value) for value in row] for row in values]


def _send_dataframe_in_chunks(
    config,
    sheet_name,
    frame,
    first_data_row,
    progress_callback=None,
    completed_rows=0,
    total_rows_all_sheets=1,
):
    """Kirim tabel dengan chunk adaptif: maksimum 5.000 baris dan 4 MiB.

    Jika request timeout atau payload terlalu besar, ukuran chunk dipotong
    menjadi setengah dan dicoba kembali pada offset yang sama. Ukuran yang
    lebih kecil dipertahankan untuk sisa sheet agar tidak mengulang timeout.
    """
    if frame.empty:
        return completed_rows

    total_rows = len(frame)
    offset = 0
    current_chunk_rows = GOOGLE_SHEETS_MAX_CHUNK_ROWS

    while offset < total_rows:
        rows_to_send = min(current_chunk_rows, total_rows - offset)
        chunk_frame = frame.iloc[offset:offset + rows_to_send]
        chunk = _dataframe_to_sheets_rows(chunk_frame)
        start_row = first_data_row + offset
        payload = {
            "action": "write_chunk",
            "sheet_name": sheet_name,
            "start_row": start_row,
            "values": chunk,
        }

        # Periksa ukuran payload aktual, termasuk nama sheet dan token.
        encoded_size = len(json.dumps(
            {**payload, "token": config["api_token"]},
            ensure_ascii=False,
            separators=(",", ":"),
            allow_nan=False,
        ).encode("utf-8"))

        if encoded_size > GOOGLE_SHEETS_MAX_PAYLOAD_BYTES:
            if current_chunk_rows <= GOOGLE_SHEETS_MIN_CHUNK_ROWS:
                raise RuntimeError(
                    f"Payload {sheet_name} masih terlalu besar pada ukuran minimum "
                    f"{GOOGLE_SHEETS_MIN_CHUNK_ROWS} baris. Periksa panjang teks/deskripsi."
                )
            current_chunk_rows = max(
                GOOGLE_SHEETS_MIN_CHUNK_ROWS,
                current_chunk_rows // 2,
            )
            continue

        try:
            write_result = _google_sheets_request(config, payload)
        except GoogleSheetsTimeoutError:
            if current_chunk_rows <= GOOGLE_SHEETS_MIN_CHUNK_ROWS:
                raise RuntimeError(
                    f"Penulisan {sheet_name} tetap timeout pada ukuran minimum "
                    f"{GOOGLE_SHEETS_MIN_CHUNK_ROWS} baris. Periksa Apps Script Executions "
                    "dan koneksi Google Sheets."
                )
            current_chunk_rows = max(
                GOOGLE_SHEETS_MIN_CHUNK_ROWS,
                current_chunk_rows // 2,
            )
            time.sleep(3)
            continue

        rows_written = int(write_result.get("rows_written", 0))
        if rows_written != len(chunk):
            raise RuntimeError(
                f"Verifikasi penulisan {sheet_name} gagal: "
                f"seharusnya {len(chunk):,} baris, tetapi Apps Script melaporkan "
                f"{rows_written:,} baris."
            )

        offset += rows_written
        completed_rows += rows_written

        if progress_callback:
            progress_callback(
                min(completed_rows / max(total_rows_all_sheets, 1), 0.99),
                f"Menyimpan {sheet_name}: {offset:,} / {total_rows:,} baris "
                f"(chunk {current_chunk_rows:,})",
            )

    return completed_rows


def sync_results_to_google_sheets(
    raw_df,
    inventory_df,
    combinations_df,
    gi_df,
    fsn_df,
    params,
    progress_callback=None,
):
    """Kirim lima tabel data dan parameter ke template Google Sheets."""
    config = get_google_sheets_config()
    if config is None:
        raise RuntimeError(
            "Integrasi Google Sheets belum dikonfigurasi. "
            "Deploy Apps Script terlebih dahulu, lalu isi [google_sheets] "
            "di Streamlit Cloud Secrets."
        )

    sheet_frames = [
        ("RAW_GI", raw_df),
        ("Inventory", inventory_df),
        ("Kombinasi_MP", combinations_df),
        ("GI_Aggregat", gi_df),
        ("FSN", fsn_df),
    ]
    total_rows_all_sheets = sum(len(frame) for _, frame in sheet_frames)

    parameter_payload = {
        "abc_a_cumulative": float(params["abc_a_kumulatif"]),
        "abc_b_cumulative": float(params["abc_b_kumulatif"]),
        "level_a_months": float(params["batas_a_bulan"]),
        "level_b_months": float(params["batas_b_bulan"]),
        "days_per_month": int(params["hari_per_bulan"]),
        "fast_limit": float(params["batas_fast"]),
        "medium_limit": float(params["batas_medium"]),
        "cost_per_order": float(params["biaya_pemesanan"]),
        "holding_cost_rate": float(params["biaya_penyimpanan"]),
        "start_date": params["awal_periode"].strftime("%Y-%m-%d"),
        "end_date": params["akhir_periode"].strftime("%Y-%m-%d"),
        "period_months": int(params["periode_bulan"]),
    }
    row_counts = {name: int(len(frame)) for name, frame in sheet_frames}

    if progress_callback:
        progress_callback(0.0, "Memeriksa kapasitas spreadsheet dan menyiapkan template...")

    begin_result = _google_sheets_request(
        config,
        {
            "action": "begin_sync",
            "parameters": parameter_payload,
            "row_counts": row_counts,
        },
    )

    data_rows = begin_result.get("data_start_rows", {})
    completed_rows = 0

    for sheet_name, frame in sheet_frames:
        if sheet_name not in data_rows:
            raise RuntimeError(
                f"Apps Script tidak mengembalikan posisi awal data untuk sheet {sheet_name}."
            )

        completed_rows = _send_dataframe_in_chunks(
            config=config,
            sheet_name=sheet_name,
            frame=frame,
            first_data_row=int(data_rows[sheet_name]),
            progress_callback=progress_callback,
            completed_rows=completed_rows,
            total_rows_all_sheets=total_rows_all_sheets,
        )

    if progress_callback:
        progress_callback(0.995, "Merapikan format dan menyelesaikan sinkronisasi...")

    finish_result = _google_sheets_request(
        config,
        {
            "action": "finish_sync",
            "row_counts": row_counts,
        },
    )

    # Sertakan hasil pemeriksaan kapasitas agar pengguna dapat memantau
    # pertumbuhan spreadsheet dari satu periode ke periode berikutnya.
    finish_result["capacity"] = begin_result.get("capacity", {})

    if progress_callback:
        progress_callback(1.0, "Sinkronisasi selesai.")

    return finish_result


# ============================================================
# TAMPILAN DASHBOARD
# ============================================================
st.markdown(
    """
    <div class="hero">
      <h1>Inventory Movement Dashboard</h1>
      <p>Analisis Goods Issue, agregasi Material-Plant, dan klasifikasi Fast, Medium, Slow, serta Non Moving.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

with st.sidebar:
    st.header("Data Entry")
    st.caption(
        "Upload workbook Excel yang memuat sheet RAW_GI dan Inventory. "
        "Keduanya dibaca otomatis untuk membentuk Kombinasi_MP dan hasil analisis."
    )
    raw_upload = st.file_uploader(
        "Upload workbook RAW_GI + Inventory",
        type=["xlsx", "csv"],
        help=(
            "Sheet RAW_GI wajib memiliki sembilan kolom transaksi. "
            "Jika workbook memiliki sheet Inventory dengan kolom Material, "
            "Deskripsi Material, Plant, dan Nama Plant, data tersebut otomatis "
            "ditambahkan ke master Kombinasi_MP. Sheet Inventory boleh tidak tersedia."
        ),
    )
    st.divider()
    st.header("Parameter Analisis")
    st.caption(
        "Nilai awal mengikuti sheet Parameter pada workbook. Ubah hanya parameter "
        "yang diperlukan. Bagian D tetap mengikuti mekanisme Periode Data yang sudah ada."
    )

    with st.expander("A. Ambang Tingkat Pemakaian (ABC)", expanded=True):
        abc_a_pct = st.number_input(
            "Batas atas kumulatif % Tingkat A",
            min_value=0.0, max_value=100.0, value=80.0, step=1.0,
            format="%.1f", key="abc_a_pct",
            help="Nilai 80 berarti batas kumulatif 80%."
        )
        abc_b_pct = st.number_input(
            "Batas atas kumulatif % Tingkat B",
            min_value=0.0, max_value=100.0, value=95.0, step=1.0,
            format="%.1f", key="abc_b_pct",
            help="Nilai 95 berarti batas kumulatif 95%."
        )

    with st.expander("B. Ambang Tingkat Ketersediaan (Lead Time)", expanded=True):
        level_a_months = st.number_input(
            "Batas Tingkat A (bulan)",
            min_value=0.1, max_value=24.0, value=1.0, step=0.5,
            format="%.1f", key="level_a_months"
        )
        level_b_months = st.number_input(
            "Batas Tingkat B (bulan)",
            min_value=0.1, max_value=36.0, value=3.0, step=0.5,
            format="%.1f", key="level_b_months"
        )
        days_per_month = st.number_input(
            "Hari per bulan (konversi hari ke bulan)",
            min_value=1, max_value=31, value=30, step=1,
            key="days_per_month"
        )

    with st.expander("C. Ambang Pola Pergerakan (FSN)", expanded=True):
        fast_limit = st.number_input(
            "Batas bawah frekuensi Fast Moving (kali/tahun)",
            min_value=0.0, max_value=100.0, value=4.0, step=0.5,
            format="%.1f", key="fast_limit"
        )
        medium_limit = st.number_input(
            "Batas bawah frekuensi Medium Moving (kali/tahun)",
            min_value=0.0, max_value=100.0, value=2.0, step=0.5,
            format="%.1f", key="medium_limit"
        )

    with st.expander("E. Parameter SS / ROP / EOQ / Max Stock / RO", expanded=False):
        cost_per_order = st.number_input(
            "Biaya per Kali Pemesanan (K), dalam Rp",
            min_value=0.0, max_value=1_000_000_000_000.0,
            value=0.05, step=1000.0, format="%.2f",
            key="cost_per_order",
            help="Nilai awal 0,05 mengikuti workbook sumber. Ganti dengan biaya aktual per PO dalam Rupiah."
        )
        holding_cost_rate = st.number_input(
            "Persentase Biaya Penyimpanan per Tahun (i)",
            min_value=0.0, max_value=1.0, value=0.05, step=0.01,
            format="%.3f", key="holding_cost_rate",
            help="Masukkan sebagai pecahan: 0,05 berarti 5% per tahun."
        )

    if abc_a_pct >= abc_b_pct:
        st.error("Batas Tingkat A harus lebih kecil daripada batas Tingkat B.")
        st.stop()
    if level_a_months >= level_b_months:
        st.error("Batas Lead Time Tingkat A harus lebih kecil daripada Tingkat B.")
        st.stop()
    if medium_limit > fast_limit:
        st.error("Batas Medium Moving tidak boleh lebih besar daripada batas Fast Moving.")
        st.stop()

    abc_a_cumulative = float(abc_a_pct) / 100.0
    abc_b_cumulative = float(abc_b_pct) / 100.0

    st.caption(
        "Catatan: parameter ABC, Lead Time, K, dan i disimpan pada sheet Parameter. "
        "Perhitungan yang saat ini berjalan di dashboard tetap berfokus pada analisis GI dan FSN."
    )

if raw_upload is None:
    st.info(
        "Unggah workbook Excel yang memiliki sheet RAW_GI dan, bila tersedia, "
        "sheet Inventory. CSV RAW_GI juga tetap didukung."
    )
    st.markdown("**Kolom wajib RAW_GI:**")
    st.code(" | ".join(RAW_COLUMNS), language="text")
    st.markdown("**Kolom Inventory:**")
    st.code(" | ".join(INVENTORY_COLUMNS), language="text")
    st.markdown(
        "**Alur:** RAW_GI + Inventory → Kombinasi_MP → GI_Aggregat → FSN → Google Sheets."
    )
    st.stop()

try:
    with st.spinner("Membaca dan memvalidasi RAW_GI serta Inventory..."):
        raw_uploaded_df = read_uploaded_table(raw_upload, required=True, master=False)
        raw_input_df = normalize_raw(raw_uploaded_df)
        inventory_input_df, inventory_source = load_inventory(raw_upload)
except Exception as exc:
    st.error(str(exc))
    st.stop()

min_posting = raw_input_df["Posting Date"].min().date()
max_posting = raw_input_df["Posting Date"].max().date()

with st.sidebar:
    st.divider()
    st.header("Periode Data")
    selected_range = st.date_input(
        "Rentang Posting Date",
        value=(min_posting, max_posting),
        min_value=min_posting,
        max_value=max_posting,
        format="DD/MM/YYYY",
    )

if isinstance(selected_range, (tuple, list)) and len(selected_range) == 2:
    start_date, end_date = selected_range
else:
    start_date = end_date = selected_range

if start_date > end_date:
    st.error("Tanggal awal tidak boleh lebih besar daripada tanggal akhir.")
    st.stop()

period_default = inclusive_months(start_date, end_date)
with st.sidebar:
    period_months = st.number_input(
        "Lama periode observasi (bulan)",
        min_value=1,
        max_value=240,
        value=int(period_default),
        step=1,
        help="Periode ini digunakan untuk annualisasi frekuensi GI. Untuk meniru workbook sumber, periode Jan 2025 sampai Agustus 2026 adalah 20 bulan.",
    )
    with st.expander("D. Periode Observasi Data GI", expanded=False):
        st.caption("Nilai periode ditampilkan mengikuti kontrol Periode Data yang sudah ada.")
        st.write(f"Awal periode: **{start_date.strftime('%d/%m/%Y')}**")
        st.write(f"Akhir periode: **{end_date.strftime('%d/%m/%Y')}**")
        st.write(f"Lama observasi: **{int(period_months)} bulan**")

try:
    with st.spinner("Memuat sumber kombinasi Material + Plant..."):
        master_df, master_source = load_master(raw_upload)
except Exception as exc:
    st.error(f"Master kombinasi tidak dapat dibaca: {exc}")
    st.stop()

try:
    with st.spinner("Menghitung status GI, agregasi, dan klasifikasi FSN..."):
        (
            raw_result,
            inventory_result,
            combinations_result,
            gi_result,
            fsn_result,
            parameters,
        ) = calculate_results(
            raw_input=raw_input_df,
            master_input=master_df,
            inventory_input=inventory_input_df,
            start_date=start_date,
            end_date=end_date,
            period_months=int(period_months),
            days_per_month=int(days_per_month),
            fast_limit=float(fast_limit),
            medium_limit=float(medium_limit),
            level_a_months=float(level_a_months),
            abc_a_cumulative=float(abc_a_cumulative),
            abc_b_cumulative=float(abc_b_cumulative),
            level_b_months=float(level_b_months),
            cost_per_order=float(cost_per_order),
            holding_cost_rate=float(holding_cost_rate),
        )
except Exception as exc:
    st.error(f"Proses analisis gagal: {exc}")
    st.stop()

raw_combinations = raw_result[["Material", "Plant"]].drop_duplicates().shape[0]
master_missing_raw = max(0, len(combinations_result) - raw_combinations)

inventory_pair_count = (
    inventory_result[["Material", "Plant"]].drop_duplicates().shape[0]
    if not inventory_result.empty else 0
)

if not inventory_result.empty:
    st.success(
        f"Inventory aktif: {len(inventory_result):,} baris sumber dan "
        f"{inventory_pair_count:,} pasangan unik. "
        f"Master Kombinasi_MP menggabungkan Inventory, RAW_GI, "
        f"serta master Kombinasi_MP bila tersedia. Sumber Inventory: {inventory_source}."
    )
elif not master_df.empty:
    st.info(
        f"Sheet Inventory tidak ditemukan atau kosong. Master Kombinasi_MP tetap "
        f"menggunakan {len(master_df):,} kombinasi dari {master_source}, lalu "
        "ditambah seluruh pasangan unik RAW_GI."
    )
else:
    st.info(
        "Sheet Inventory tidak ditemukan atau kosong. Kombinasi_MP tetap dibentuk "
        "dari seluruh pasangan unik RAW_GI. Untuk memasukkan material yang tidak "
        "pernah muncul pada RAW_GI, unggah workbook yang memiliki sheet Inventory."
    )

st.caption(
    f"File: {raw_upload.name} · Transaksi RAW_GI dianalisis: {len(raw_result):,} · "
    f"Baris Inventory: {len(inventory_result):,} · "
    f"Kombinasi Material + Plant: {len(combinations_result):,} · "
    f"Rentang GI: {start_date:%d/%m/%Y}–{end_date:%d/%m/%Y} · "
    f"Periode: {period_months} bulan"
)

# Ringkasan metrik
real_count = int(raw_result["Status GI"].eq(REAL_STATUS).sum())
reversal_count = int(raw_result["Status GI"].eq(REVERSAL_STATUS).sum())
cancelled_count = int(raw_result["Status GI"].eq(CANCELLED_STATUS).sum())
material_count = int(combinations_result["Material"].nunique())
plant_count = int(combinations_result["Plant"].nunique())

m1, m2, m3, m4, m5, m6 = st.columns(6)
m1.metric("Total Transaksi GI", f"{len(raw_result):,}")
m2.metric("Data Inventory", f"{len(inventory_result):,}")
m3.metric("Material", f"{material_count:,}")
m4.metric("Kombinasi Material-Plant", f"{len(combinations_result):,}")
m5.metric("GI Real", f"{real_count:,}")
m6.metric("Reversal Matched", f"{reversal_count:,}")

class_counts = (
    fsn_result["Pola Pergerakan Final (F/M/S/N)"]
    .value_counts()
    .reindex(CLASS_ORDER, fill_value=0)
    .rename_axis("Klasifikasi")
    .reset_index(name="Jumlah Material-Plant")
)

# Tab dashboard
summary_tab, fsn_tab, aggregate_tab, raw_tab, inventory_tab, download_tab, sheets_tab = st.tabs([
    "Ringkasan",
    "Analisis FSN",
    "GI Aggregat",
    "RAW_GI",
    "Inventory",
    "Download",
    "Google Sheets",
])

with summary_tab:
    left, right = st.columns([1.05, 1])
    with left:
        st.subheader("Distribusi Pola Pergerakan")
        fig = px.bar(
            class_counts,
            x="Klasifikasi",
            y="Jumlah Material-Plant",
            color="Klasifikasi",
            category_orders={"Klasifikasi": CLASS_ORDER},
            color_discrete_sequence=["#16A34A", "#3B82F6", "#F59E0B", "#64748B"],
            text_auto=",.0f",
        )
        fig.update_layout(showlegend=False, height=370, margin=dict(l=10, r=10, t=20, b=10))
        st.plotly_chart(fig, use_container_width=True)
    with right:
        st.subheader("Ringkasan Klasifikasi")
        display_counts = class_counts.copy()
        display_counts["Persentase"] = (
            display_counts["Jumlah Material-Plant"] / max(1, len(fsn_result)) * 100
        ).round(2)
        st.dataframe(display_counts, use_container_width=True, hide_index=True)
        st.metric("Transaksi Cancelled by Reversal", f"{cancelled_count:,}")
        st.metric("Kombinasi tanpa transaksi dalam periode", f"{master_missing_raw:,}")

    st.subheader("10 Material dengan Frekuensi GI Tahunan Tertinggi")
    top_fsn = fsn_result.sort_values(
        "Frekuensi GI Tahunan (kali/thn)", ascending=False
    ).head(10)
    st.dataframe(
        top_fsn[[
            "Material", "Plant", "Deskripsi Material",
            "Jumlah Transaksi GI", "Frekuensi GI Tahunan (kali/thn)",
            "Pola Pergerakan Final (F/M/S/N)",
        ]],
        use_container_width=True,
        hide_index=True,
    )

with fsn_tab:
    st.subheader("Hasil Klasifikasi FSN")
    f1, f2, f3 = st.columns([1, 1, 2])
    with f1:
        selected_classes = st.multiselect("Pola Pergerakan", CLASS_ORDER, default=CLASS_ORDER)
    with f2:
        plant_options = sorted(fsn_result["Plant"].dropna().unique().tolist())
        selected_plants = st.multiselect("Plant", plant_options)
    with f3:
        search_material = st.text_input("Cari Material / Deskripsi", placeholder="Masukkan kode atau deskripsi material")

    view_fsn = fsn_result[fsn_result["Pola Pergerakan Final (F/M/S/N)"].isin(selected_classes)].copy()
    if selected_plants:
        view_fsn = view_fsn[view_fsn["Plant"].isin(selected_plants)]
    if search_material:
        q = search_material.strip().lower()
        view_fsn = view_fsn[
            view_fsn["Material"].str.lower().str.contains(q, na=False)
            | view_fsn["Deskripsi Material"].str.lower().str.contains(q, na=False)
        ]
    st.caption(f"Menampilkan {len(view_fsn):,} dari {len(fsn_result):,} kombinasi.")
    st.dataframe(view_fsn.head(5000), use_container_width=True, hide_index=True, height=520)
    st.download_button(
        "Download hasil FSN (CSV)",
        data=view_fsn.to_csv(index=False).encode("utf-8-sig"),
        file_name="hasil_fsn.csv",
        mime="text/csv",
    )

with aggregate_tab:
    st.subheader("Agregasi Goods Issue per Material + Plant")
    plant_filter = st.multiselect(
        "Filter Plant",
        sorted(gi_result["Plant"].dropna().unique().tolist()),
        key="agg_plant_filter",
    )
    view_gi = gi_result.copy()
    if plant_filter:
        view_gi = view_gi[view_gi["Plant"].isin(plant_filter)]
    st.caption(f"Menampilkan {len(view_gi):,} kombinasi.")
    st.dataframe(view_gi.head(5000), use_container_width=True, hide_index=True, height=520)
    st.download_button(
        "Download GI Aggregat (CSV)",
        data=view_gi.to_csv(index=False).encode("utf-8-sig"),
        file_name="gi_aggregat.csv",
        mime="text/csv",
    )

with raw_tab:
    st.subheader("Data Mentah dengan Status GI")
    st.caption("Kolom Match Key, Status GI, dan Jumlah Match dihitung otomatis oleh aplikasi.")
    raw_search = st.text_input("Cari Material pada RAW_GI", key="raw_search")
    view_raw = raw_result
    if raw_search:
        view_raw = view_raw[view_raw["Material"].str.contains(raw_search.strip(), case=False, na=False)]
    st.caption(f"Menampilkan maksimal 5.000 dari {len(view_raw):,} baris hasil pencarian.")
    st.dataframe(view_raw.head(5000), use_container_width=True, hide_index=True, height=520)
    st.download_button(
        "Download RAW_GI hasil pemrosesan (CSV)",
        data=view_raw.to_csv(index=False).encode("utf-8-sig"),
        file_name="raw_gi_processed.csv",
        mime="text/csv",
    )

with inventory_tab:
    st.subheader("Data Mentah Inventory")
    st.caption(
        "Inventory dipertahankan sebagai sumber master Material + Plant. "
        "Data ini tidak dihitung sebagai transaksi Goods Issue."
    )
    if inventory_result.empty:
        st.info("Workbook yang diunggah tidak memiliki sheet Inventory.")
    else:
        inventory_search = st.text_input(
            "Cari Material / Deskripsi pada Inventory",
            key="inventory_search",
        )
        view_inventory = inventory_result
        if inventory_search:
            q = inventory_search.strip().lower()
            view_inventory = view_inventory[
                view_inventory["Material"].str.lower().str.contains(q, na=False)
                | view_inventory["Deskripsi Material"].str.lower().str.contains(q, na=False)
            ]
        st.caption(
            f"Menampilkan maksimal 5.000 dari {len(view_inventory):,} baris Inventory."
        )
        st.dataframe(
            view_inventory.head(5000),
            use_container_width=True,
            hide_index=True,
            height=520,
        )
        st.download_button(
            "Download Inventory (CSV)",
            data=view_inventory.to_csv(index=False).encode("utf-8-sig"),
            file_name="inventory_processed.csv",
            mime="text/csv",
        )

with download_tab:
    st.subheader("Unduh Workbook Analisis")
    st.write(
        "Workbook Excel berisi enam sheet: Parameter, FSN, GI_Aggregat, "
        "Kombinasi_MP, RAW_GI, dan Inventory. Inventory digabungkan dengan RAW_GI "
        "untuk membentuk seluruh pasangan unik Material + Plant."
    )
    st.info(
        f"Workbook akan berisi {len(raw_result):,} transaksi RAW_GI, "
        f"{len(inventory_result):,} baris Inventory, dan "
        f"{len(combinations_result):,} kombinasi Material + Plant."
    )
    if st.button("Buat workbook Excel", type="primary"):
        with st.spinner("Menyusun workbook Excel. Proses dapat memerlukan beberapa saat untuk data besar..."):
            st.session_state["excel_export_bytes"] = build_excel(
                raw_result,
                inventory_result,
                combinations_result,
                gi_result,
                fsn_result,
                parameters,
            )
            st.session_state["excel_export_name"] = "Kertas_Kerja_Penggolongan_Pola_Pergerakan.xlsx"
        st.success("Workbook berhasil dibuat. Klik tombol unduh di bawah.")

    if st.session_state.get("excel_export_bytes"):
        st.download_button(
            "Download Excel lengkap",
            data=st.session_state["excel_export_bytes"],
            file_name=st.session_state.get("excel_export_name", "hasil_analisis_fsn.xlsx"),
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

with sheets_tab:
    st.subheader("Simpan hasil ke Google Sheets")
    st.write(
        "Kirim RAW_GI, Inventory, Kombinasi_MP, GI_Aggregat, dan FSN ke template "
        "Google Sheets. Judul, header, catatan, format template, dan parameter lain "
        "tetap dipertahankan. Data lama pada lima sheet data akan diganti dengan hasil terbaru."
    )
    st.markdown(f"**Spreadsheet tujuan:** [{GOOGLE_SHEETS_URL}]({GOOGLE_SHEETS_URL})")

    sheets_configured = get_google_sheets_config() is not None
    if not sheets_configured:
        st.warning(
            "Integrasi belum aktif. Pasang kode Apps Script dari file Code.gs ke spreadsheet tujuan, "
            "deploy sebagai Web App, lalu masukkan URL Web App dan token ke Streamlit Cloud → "
            "Manage app → Settings → Secrets."
        )
    else:
        st.success("Konfigurasi Google Sheets terdeteksi.")
        confirm_sync = st.checkbox(
            "Saya memahami bahwa data lama pada lima sheet data (RAW_GI, Inventory, Kombinasi_MP, GI_Aggregat, dan FSN) akan diganti dengan hasil analisis terbaru.",
            value=False,
            key="confirm_google_sheets_sync",
        )
        if st.button(
            "Simpan hasil ke Google Sheets",
            type="primary",
            disabled=not confirm_sync,
            key="save_results_to_google_sheets",
        ):
            progress = st.progress(0.0, text="Memulai sinkronisasi...")
            try:
                def update_sync_progress(value, message):
                    progress.progress(float(value), text=message)

                sync_summary = sync_results_to_google_sheets(
                    raw_df=raw_result,
                    inventory_df=inventory_result,
                    combinations_df=combinations_result,
                    gi_df=gi_result,
                    fsn_df=fsn_result,
                    params=parameters,
                    progress_callback=update_sync_progress,
                )
                st.success(
                    "Hasil analisis berhasil disimpan ke Google Sheets. "
                    f"Baris RAW_GI: {len(raw_result):,}; "
                    f"Inventory: {len(inventory_result):,}; "
                    f"Kombinasi_MP: {len(combinations_result):,}; "
                    f"GI_Aggregat: {len(gi_result):,}; FSN: {len(fsn_result):,}."
                )
                capacity = sync_summary.get("capacity", {})
                if capacity:
                    used_cells = int(capacity.get("projected_cells", 0))
                    max_cells = int(capacity.get("max_cells", 0))
                    usage_pct = float(capacity.get("usage_percent", 0))
                    st.caption(
                        f"Proyeksi penggunaan grid Google Sheets: "
                        f"{used_cells:,} / {max_cells:,} sel ({usage_pct:.2f}%)."
                    )
                    if usage_pct >= 85:
                        st.warning(
                            "Spreadsheet mendekati batas kapasitas. Pertimbangkan "
                            "mengarsipkan RAW_GI lama sebelum periode data berikutnya ditambahkan."
                        )
                st.link_button("Buka Google Sheets", GOOGLE_SHEETS_URL)
            except Exception as exc:
                st.error(f"Sinkronisasi gagal: {exc}")
                st.caption(
                    "Jika gagal di tengah proses, periksa kembali isi sheet. "
                    "Jalankan sinkronisasi ulang setelah memperbaiki penyebab error."
                )

st.divider()
with st.expander("Rumus dan metode perhitungan yang digunakan"):
    st.markdown(
        """
        **RAW_GI**
        - Match Key = `Material & "^^" & Plant`.
        - Status GI = jika `SUMIFS(Nilai GI, No Reservasi, No Reservasi baris, Match Key, Match Key baris) = 0`,
          maka `Reversal - matched`; jika tidak dan Movement Type = `201`, maka `Real (Pemakaian Aktual)`;
          selain itu `Cancelled by reversal`.
        - Jumlah Match = jumlah baris pada GI_Aggregat dengan Match Key yang sama.

        **Inventory**
        - Dibaca otomatis dari worksheet `Inventory` pada workbook yang sama dengan RAW_GI.
        - Empat kolom sumber: Material, Deskripsi Material, Plant, dan Nama Plant.
        - Data Inventory ditulis kembali ke sheet `Inventory` Google Sheets sebagai data mentah yang telah dinormalisasi.
        - Inventory bukan transaksi GI karena tidak memiliki Movement Type, Posting Date, Qty GI, atau Nilai GI.

        **Kombinasi_MP**
        - Spine analisis merupakan gabungan pasangan Material + Plant dari master `Kombinasi_MP` (jika tersedia), Inventory, dan seluruh RAW_GI.
        - Pasangan Material + Plant dideduplikasi; metadata diprioritaskan dari master, lalu Inventory, lalu RAW_GI.
        - Kombinasi Inventory yang tidak memiliki transaksi GI tetap masuk GI_Aggregat dan FSN dengan nilai transaksi/frekuensi nol sehingga diklasifikasikan Non Moving.

        **GI_Aggregat**
        - Jumlah Transaksi GI = `COUNTIFS(Material, Material baris, Plant, Plant baris)`.
        - Jumlah Reversal = `COUNTIFS(Material, Material baris, Plant, Plant baris, Movement Type, "202")`.
        - Total Qty GI (Net) = `-SUMIFS(Qty GI, Material, Material baris, Plant, Plant baris)`.
        - Total Nilai GI (Net) = `-SUMIFS(Nilai GI, Material, Material baris, Plant, Plant baris)`.
        - Jumlah Transaksi GI (Net) = `COUNTIFS(Material, Material baris, Plant, Plant baris, Status GI, "Real (Pemakaian Aktual)")`.
        - Rata-rata Interval (Net, Hari) = jika transaksi net = 0, `periode bulan × 30`; selain itu `(periode bulan × 30) / transaksi net`.
        - Frekuensi GI Tahunan (Net) = `transaksi net × (12 / periode bulan)`.

        **FSN**
        - Jumlah Transaksi, frekuensi, dan interval diambil dari GI_Aggregat berdasarkan Material + Plant.
        - Rata-rata Interval GI (Bulan) = `Rata-rata Interval GI (Hari) / hari per bulan`.
        - Non Moving jika frekuensi = 0.
        - Fast Moving jika frekuensi > batas Fast dan interval bulan < batas Tingkat A × 3.
        - Medium Moving jika frekuensi >= batas Medium dan interval bulan <= batas Tingkat A × 6.
        - Selain itu Slow Moving.
        """
    )

st.caption(
    "Catatan metode: rumus diimplementasikan sebagai perhitungan Python dan hasilnya ditampilkan sebagai nilai. "
    "Periode tanggal dipilih pada sidebar. Kombinasi Material + Plant yang tidak pernah muncul di RAW_GI "
    "tetap dipertahankan apabila tersedia pada sheet Inventory atau master Kombinasi_MP."
)
