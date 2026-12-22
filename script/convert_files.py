from pathlib import Path
from decimal import Decimal
from datetime import datetime
import re

import pdfplumber
import pandas as pd


# Config
REPORT_CONFIG = {
    "inbound_kantung": {
        "title": "Inbound Kantung Rekap",
        "headers": ["Negara", "Cat", "Class", "Berat", "Jml. Item"],
        "country_col": "Negara",
        "weight_cols": ["Berat"],
        "item_col": "Jml. Item",
        "output_name": "Inbound_Kantung",
        "source": "Inbound Kantung Rekap"},
    "outbound_despatch": {
        "title": "Outbound Despatch",
        "headers": ["Country", "Category", "Class", "Des.Kg", "Items", "Recs.Kg"],
        "country_col": "Country",
        "weight_cols": ["Des.Kg", "Recs.Kg"],
        "item_col": "Items",
        "output_name": "Outbound_Despatch",
        "source": "Outbound Despatc"},
    "inbound_range_ems": {
        "title": "Inbound Kantung Rincian Range (EMS)",
        "headers": ["CC", "Tgl. Terima", "Kantung", "Type", "Item", "Berat",
                    "Tgl. Kirim", "Null", "Range_1", "Range_2", "Range_3", "Range_4"],
        "country_col": "CC",
        "weight_cols": ["Berat"],
        "item_col": "Item",
        "date_cols": ["Tgl. Terima", "Tgl. Kirim"],
        "integer_cols": ["Item", "Null"],
        "range_cols": ["Range_1", "Range_2", "Range_3", "Range_4"],
        "output_name": "Inbound_Range_EMS"},
}

REPORT_LABELS = {k: v["title"] for k, v in REPORT_CONFIG.items()}


def detect_report_type(filename):
    name = filename.lower()
    if "range" in name and "ems" in name:
        return "inbound_range_ems"
    if "outbound" in name:
        return "outbound_despatch"
    if "inbound" in name and "rekap" in name:
        return "inbound_kantung"
    return None


# Helpers
def clean(value):
    return re.sub(r"\s+", " ", str(value or "")).strip()


def is_header(row, config):
    normalize = lambda v: re.sub(r"[^a-z0-9]", "", clean(v).lower())
    return [normalize(c) for c in row] == [normalize(c) for c in config["headers"]]


_last_strategy = {}


def get_rows(page, page_number, config):
    page = page.dedupe_chars(tolerance=1)
    key = config["output_name"]
    first = _last_strategy.get(key, "lines")
    for strategy in (first, "text" if first == "lines" else "lines"):
        settings = {"vertical_strategy": strategy, "horizontal_strategy": strategy}
        for table in page.extract_tables(table_settings=settings):
            for idx, row in enumerate(table):
                if is_header(row, config):
                    _last_strategy[key] = strategy
                    return table[idx + 1:]
    raise ValueError(f"Header tabel tidak ditemukan di halaman {page_number}.")


def parse_number(value):
    text = clean(value)
    if not text:
        return None
    if not re.fullmatch(r"\d+\.\d{1,3}", text):
        raise ValueError(f"Format angka tidak valid: {value!r}")
    return Decimal(text)


def parse_item(value):
    text = clean(value)
    if not text:
        return None
    if not re.fullmatch(r"\d+", text):
        raise ValueError(f"Jumlah item tidak valid: {value!r}")
    return int(text)


def parse_datetime(value):
    text = clean(value).rstrip(":")
    return datetime.strptime(text, "%m/%d/%Y %H:%M") if text else None


def parse_range(value):
    text = clean(value)
    if not text:
        return None
    match = re.fullmatch(r"(\d+)#(\d+(?:\.\d+)?)", text)
    if not match:
        raise ValueError(f"Format range tidak valid: {value!r}")
    return int(match.group(1)), Decimal(match.group(2))


def metadata_from(text):
    def find(pattern):
        match = re.search(pattern, text, flags=re.IGNORECASE)
        return match.group(1) if match else None

    def to_date(value):
        return datetime.strptime(value, "%d/%m/%Y %H:%M") if value else None

    date_pattern = r"\s*\*?\s*:\s*(\d{2}/\d{2}/\d{4}\s+\d{2}:\d{2})"
    return {
        "Tanggal_Awal": to_date(find(r"Tanggal\s+Awal" + date_pattern)),
        "Tanggal_Akhir": to_date(find(r"Tanggal\s+Akhir" + date_pattern)),
        "Elements_in_list": find(r"Elements\s+in\s+list\s*:\s*(\d+)"),
    }


def fmt_weight(value, col, weight_cols):
    return f"{value:.3f}" if col in weight_cols and value is not None else value


def _format_columns(ws, df, columns, formatter):
    for name in columns:
        if name not in df.columns:
            continue
        col_idx = df.columns.get_loc(name) + 1
        for row in range(2, ws.max_row + 1):
            cell = ws.cell(row, col_idx)
            if cell.value not in (None, ""):
                formatter(cell)


def format_excel_weight(ws, df, columns):
    def f(cell):
        cell.value = float(cell.value)
        cell.number_format = "0.000"
    _format_columns(ws, df, columns, f)


def format_excel_integer(ws, df, columns):
    def f(cell):
        cell.value = int(cell.value)
        cell.number_format = "0"
    _format_columns(ws, df, columns, f)


def format_excel_datetime(ws, df, columns):
    def f(cell):
        cell.number_format = "mm/dd/yyyy hh:mm"
    _format_columns(ws, df, columns, f)


# Extraction
def extract(pdf_path, config):
    details, subtotals, checks, full_rows = [], [], [], []
    country, grand_found = None, False
    country_col, weight_cols, item_col = config["country_col"], config["weight_cols"], config["item_col"]
    numeric_cols = weight_cols + [item_col]

    def new_totals():
        return {c: Decimal(0) if c in weight_cols else 0 for c in numeric_cols}

    group_totals, total_totals = new_totals(), new_totals()
    group_missing, total_missing = dict.fromkeys(numeric_cols, 0), dict.fromkeys(numeric_cols, 0)

    def validate(tipe, negara, values, totals, missing):
        result = {"Tipe": tipe, country_col: negara}
        has_diff = has_missing = False
        for c in numeric_cols:
            pdf_val, calc = values[c], totals[c]
            result[f"{c}_PDF"] = fmt_weight(pdf_val, c, weight_cols)
            result[f"{c}_Hitung"] = fmt_weight(calc, c, weight_cols)
            result[f"{c}_Detail_Kosong"] = missing[c]
            if pdf_val is None or missing[c] > 0:
                has_missing = True
            elif pdf_val != calc:
                has_diff = True
        result["Status"] = "SELISIH" if has_diff else "TIDAK_DAPAT_DIVERIFIKASI" if has_missing else "OK"
        checks.append(result)

    with pdfplumber.open(pdf_path) as pdf:
        meta = metadata_from(pdf.pages[0].dedupe_chars(tolerance=1).extract_text() or "")

        for page_number, page in enumerate(pdf.pages, start=1):
            for row in get_rows(page, page_number, config):
                if len(row) != len(config["headers"]):
                    raise ValueError(f"Halaman {page_number}: jumlah kolom tidak sesuai.")
                row = list(map(clean, row))
                if not any(row) or is_header(row, config):
                    continue

                record = dict(zip(config["headers"], row))
                full_rows.append(record.copy())
                negara = record[country_col]
                values = {c: parse_number(record[c]) for c in weight_cols}
                values[item_col] = parse_item(record[item_col])

                # Grand total
                if re.match(r"^GRAND\s+TOTAL\b", negara, re.IGNORECASE):
                    if grand_found or country is not None:
                        raise ValueError("GRAND TOTAL ganda / kelompok belum ditutup.")
                    validate("Grand Total", "SEMUA", values, total_totals, total_missing)
                    grand_found = True
                    continue

                if grand_found:
                    raise ValueError("Ada baris data setelah GRAND TOTAL.")

                # Subtotal
                if re.match(r"^SUB\s*TOTAL\b", negara, re.IGNORECASE):
                    if country is None:
                        raise ValueError(f"Halaman {page_number}: subtotal tanpa detail.")
                    sub_country = re.sub(r"^(?:SUB\s*TOTAL|SUBT)\s*", "", negara,
                                         flags=re.IGNORECASE).strip().upper()
                    if sub_country and sub_country != country.upper():
                        raise ValueError(f"Halaman {page_number}: subtotal {sub_country} tidak sesuai {country}.")

                    subtotals.append({country_col: country, "Halaman": page_number,
                                      **{c: fmt_weight(values[c], c, weight_cols) for c in numeric_cols}})
                    validate("Subtotal", country, values, group_totals, group_missing)
                    country = None
                    group_totals, group_missing = new_totals(), dict.fromkeys(numeric_cols, 0)
                    continue

                # Detail
                if negara:
                    if country is not None and negara != country:
                        raise ValueError(f"Negara {country} tidak memiliki subtotal.")
                    country = negara
                if country is None:
                    raise ValueError(f"Halaman {page_number}: negara tidak dapat ditentukan.")

                category_col, class_col = config["headers"][1:3]
                if not record[category_col] or not record[class_col]:
                    raise ValueError(f"Halaman {page_number}: Category/Class kosong.")

                record[country_col] = country
                for c in numeric_cols:
                    value = values[c]
                    record[c] = fmt_weight(value, c, weight_cols)
                    if value is None:
                        group_missing[c] += 1
                        total_missing[c] += 1
                    else:
                        group_totals[c] += value
                        total_totals[c] += value
                details.append(record)

    if country is not None:
        raise ValueError(f"Negara {country} belum memiliki subtotal.")
    if not grand_found:
        raise ValueError("GRAND TOTAL tidak ditemukan.")

    detail_df, subtotal_df = pd.DataFrame(details), pd.DataFrame(subtotals)
    validasi_df = pd.DataFrame(checks)
    full_df = pd.DataFrame(full_rows, columns=config["headers"])

    for df in (detail_df, subtotal_df):
        if item_col in df.columns:
            df[item_col] = pd.to_numeric(df[item_col], errors="raise").astype("Int64")

    return detail_df, subtotal_df, validasi_df, meta, full_df


def extract_range_ems(pdf_path, config):
    details, subtotals, checks, full_rows = [], [], [], []
    country, grand_found = None, False
    country_col, weight_cols, item_col = config["country_col"], config["weight_cols"], config["item_col"]
    date_cols = config["date_cols"]
    numeric_cols = ["Kantung", item_col, *weight_cols, "Null"]

    def new_totals():
        return {c: Decimal(0) if c in weight_cols else 0 for c in numeric_cols}

    group_totals, total_totals = new_totals(), new_totals()
    group_missing, total_missing = dict.fromkeys(numeric_cols, 0), dict.fromkeys(numeric_cols, 0)

    def validate(tipe, negara, values, totals, missing):
        result = {"Tipe": tipe, country_col: negara}
        has_diff = has_missing = False
        for c in numeric_cols:
            pdf_val, calc = values[c], totals[c]
            result[f"{c}_PDF"] = fmt_weight(pdf_val, c, weight_cols)
            result[f"{c}_Hitung"] = fmt_weight(calc, c, weight_cols)
            result[f"{c}_Detail_Kosong"] = missing[c]
            if pdf_val is None or missing[c] > 0:
                has_missing = True
            if pdf_val is not None and pdf_val != calc:
                has_diff = True
        result["Status"] = "SELISIH" if has_diff else "TIDAK_DAPAT_DIVERIFIKASI" if has_missing else "OK"
        checks.append(result)

    with pdfplumber.open(pdf_path) as pdf:
        meta = metadata_from(pdf.pages[0].dedupe_chars(tolerance=1).extract_text() or "")

        for page_number, page in enumerate(pdf.pages, start=1):
            for row in get_rows(page, page_number, config):
                if len(row) != len(config["headers"]):
                    raise ValueError(f"Halaman {page_number}: jumlah kolom tidak sesuai.")
                row = list(map(clean, row))
                if not any(row) or is_header(row, config):
                    continue

                record = dict(zip(config["headers"], row))
                full_rows.append(record.copy())
                negara = record[country_col]

                is_grand = bool(re.match(r"^(GRAND\s*TOTAL|GRA)\b", negara, re.IGNORECASE))
                is_subtotal = bool(re.match(r"^(SUB\s*TOTAL|SUBT)\b", negara, re.IGNORECASE))

                values = {
                    item_col: parse_item(record[item_col]),
                    "Berat": parse_number(record["Berat"]),
                    "Null": parse_item(record["Null"]),
                }
                # Di baris total, kolom Kantung berisi jumlah baris
                if is_grand or is_subtotal:
                    values["Kantung"] = parse_item(record["Kantung"])

                # Grand total
                if is_grand:
                    if grand_found or country is not None:
                        raise ValueError("GRAND TOTAL ganda / kelompok belum ditutup.")
                    validate("Grand Total", "SEMUA", values, total_totals, total_missing)
                    grand_found = True
                    continue

                if grand_found:
                    raise ValueError("Ada baris data setelah GRAND TOTAL.")

                # Subtotal
                if is_subtotal:
                    if country is None:
                        raise ValueError(f"Halaman {page_number}: subtotal tanpa detail.")
                    subtotals.append({country_col: country, "Halaman": page_number,
                                      **{c: fmt_weight(values[c], c, weight_cols) for c in numeric_cols}})
                    validate("Subtotal", country, values, group_totals, group_missing)
                    country = None
                    group_totals, group_missing = new_totals(), dict.fromkeys(numeric_cols, 0)
                    continue

                # Detail
                if negara:
                    if country is not None and negara != country:
                        raise ValueError(f"Negara {country} tidak memiliki subtotal.")
                    country = negara
                if country is None:
                    raise ValueError(f"Halaman {page_number}: negara tidak dapat ditentukan.")
                if not record["Kantung"]:
                    raise ValueError(f"Halaman {page_number}: kode Kantung kosong.")

                record[country_col] = country
                for c in date_cols:
                    record[c] = parse_datetime(record[c])

                group_totals["Kantung"] += 1
                total_totals["Kantung"] += 1

                for c in [item_col, *weight_cols, "Null"]:
                    value = values[c]
                    record[c] = fmt_weight(value, c, weight_cols)
                    if value is None:
                        group_missing[c] += 1
                        total_missing[c] += 1
                    else:
                        group_totals[c] += value
                        total_totals[c] += value
                details.append(record)

    if country is not None:
        raise ValueError(f"Negara {country} belum memiliki subtotal.")
    if not grand_found:
        raise ValueError("GRAND TOTAL tidak ditemukan.")

    detail_df, subtotal_df = pd.DataFrame(details), pd.DataFrame(subtotals)
    validasi_df = pd.DataFrame(checks)
    full_df = pd.DataFrame(full_rows, columns=config["headers"])

    for c in [item_col, "Null"]:
        if c in detail_df.columns:
            detail_df[c] = pd.to_numeric(detail_df[c], errors="raise").astype("Int64")
    for c in ["Kantung", item_col, "Null"]:
        if c in subtotal_df.columns:
            subtotal_df[c] = pd.to_numeric(subtotal_df[c], errors="raise").astype("Int64")

    return detail_df, subtotal_df, validasi_df, meta, full_df


# Cleaning EMS: pecah Range_1..4 jadi 1 baris per isian range
def clean_range_ems(detail_df, config):
    range_cols = config["range_cols"]
    base_cols = [c for c in detail_df.columns if c not in range_cols]
    rows = []
    for _, row in detail_df.iterrows():
        base = row[base_cols].to_dict()
        found = False
        for col in range_cols:
            parsed = parse_range(row[col])
            if parsed:
                found = True
                rows.append({**base, "Range": col,
                             "Range_Item": parsed[0], "Range_Berat": f"{parsed[1]:.3f}"})
        if not found:
            rows.append({**base, "Range": None, "Range_Item": None, "Range_Berat": None})

    df = pd.DataFrame(rows, columns=base_cols + ["Range", "Range_Item", "Range_Berat"])
    df["Range_Item"] = pd.to_numeric(df["Range_Item"]).astype("Int64")
    return df


# Export
def export_report(report_type, pdf_path, output_dir):
    config = REPORT_CONFIG[report_type]
    filename = f"{pdf_path.stem} - Converted"
    is_ems = report_type == "inbound_range_ems"

    extractor = extract_range_ems if is_ems else extract
    detail, subtotal, validasi, meta, full = extractor(pdf_path, config)
    clean_data = clean_range_ems(detail, config) if is_ems else None

    info = pd.DataFrame([{
        "File": pdf_path.name,
        "Jenis_Laporan": config["title"],
        **meta,
        "Jumlah_Detail": len(detail),
        "Jumlah_Subtotal": len(subtotal),
    }])

    # Kolom Sumber Data (inbound & outbound)
    source = config.get("source")
    if source:
        for df in (full, detail, subtotal, validasi, info):
            df["Sumber Data"] = source

    detail.to_csv(output_dir / f"{filename}_Detail.csv", index=False, encoding="utf-8-sig",
                  date_format="%m/%d/%Y %H:%M" if is_ems else None)
    full.to_csv(output_dir / f"{filename}_Full.csv", index=False, encoding="utf-8-sig")

    excel_path = output_dir / f"{filename}_Rekap.xlsx"
    sheets = [("Full", full), ("Detail", detail), ("Subtotal", subtotal),
              ("Validasi", validasi), ("Metadata", info)]
    if clean_data is not None:
        sheets.insert(2, ("Clean Data", clean_data))

    with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
        for name, df in sheets:
            df.to_excel(writer, sheet_name=name, index=False)
            ws = writer.sheets[name]

            weight_columns = (
                [f"{c}_{s}" for c in config["weight_cols"] for s in ("PDF", "Hitung")]
                if name == "Validasi" else config["weight_cols"]
            )
            format_excel_weight(ws, df, weight_columns)

            if name == "Full":
                format_excel_integer(ws, df, ["Item", "Null"] if is_ems else [config["item_col"]])
            if is_ems and name == "Detail":
                format_excel_datetime(ws, df, config["date_cols"])
            if name == "Clean Data":
                format_excel_weight(ws, df, ["Range_Berat"])
                format_excel_datetime(ws, df, config["date_cols"])

    return {
        "report_type": report_type,
        "file": pdf_path.name,
        "excel": excel_path,
        "detail_rows": len(detail),
        "subtotal_rows": len(subtotal),
        "elements_in_list": meta["Elements_in_list"],
        "has_warning": bool((validasi["Status"] != "OK").any()),
    }


def convert_file(pdf_path, report_type, output_dir, log=print):
    pdf_path, output_dir = Path(pdf_path), Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    log(f"Memproses: {pdf_path.name}")
    result = export_report(report_type, pdf_path, output_dir)
    if result["has_warning"]:
        log("PERINGATAN: Periksa sheet Validasi.")
    log(f"Selesai: {result['detail_rows']} detail, {result['subtotal_rows']} subtotal.")
    log(f"Elements in list: {result['elements_in_list']}")
    log(f"Output: {result['excel']}")
    return output_dir, result


if __name__ == "__main__":
    convert_file("contoh.pdf", "inbound_kantung", ".")