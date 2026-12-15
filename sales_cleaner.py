"""
SAP Sales Excel Cleaner
-----------------------
Select an SAP sales Excel/CSV file from anywhere on your PC.
Creates:
  1) <source>_cleaned.xlsx     - cleaned source fields as an Excel Table
  2) <source>_validation.xlsx  - row-level validation results and exceptions

Requirements:
    python -m pip install pandas numpy xlsxwriter openpyxl

For genuine binary .xls files only:
    pip install python-calamine xlrd

SAP Unicode text exports saved with an .xls extension are read directly.
"""

from pathlib import Path
import re
import math
import tkinter as tk
from tkinter import filedialog, messagebox

import multiprocessing
from concurrent.futures import ProcessPoolExecutor

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from datetime import datetime


CONFIG_FILE = Path(__file__).with_name("Sales_Cleaner_Rules.xlsx")


def read_configuration(path=CONFIG_FILE):
    """Load user-editable classification rules from the adjacent workbook."""
    if not path.exists():
        raise FileNotFoundError(
            f"Rules workbook not found: {path.name}. Keep it beside this script."
        )
    book = load_workbook(path, read_only=True, data_only=True)

    def table(sheet_name):
        rows = book[sheet_name].iter_rows(values_only=True)
        headers = [str(v or "").strip() for v in next(rows)]
        return [dict(zip(headers, row)) for row in rows if any(v is not None for v in row)]

    settings = {
        str(row.get("Setting", "")).strip(): row.get("Value")
        for row in table("Settings")
    }
    classification = [r for r in table("Party Rules") if str(r.get("Active", "Yes")).strip().casefold() == "yes" and r.get("Match Value")]
    nature = [r for r in table("Nature Rules") if str(r.get("Active", "Yes")).strip().casefold() == "yes" and r.get("Match Value")]
    categories = [r for r in table("Code Rules") if str(r.get("Active", "Yes")).strip().casefold() == "yes" and r.get("Prefix")]
    book.close()
    return settings, classification, nature, categories


def matches_rule(series, value, match_type):
    value = str(value).strip().casefold()
    normalized = series.fillna("").astype(str).str.strip().str.casefold()
    kind = str(match_type or "Exact").strip().casefold()
    if kind == "contains":
        return normalized.str.contains(re.escape(value), regex=True, na=False)
    if kind == "starts with":
        return normalized.str.startswith(value, na=False)
    if kind == "regex":
        return normalized.str.match(str(value), na=False)
    return normalized.eq(value)


def rule_priority(rule):
    """Use ascending numeric priority; missing priorities run last."""
    value = to_number(rule.get("Priority"))
    return value if value is not None else math.inf


TARGET_COLUMNS = [
    "Document Type",
    "Party Code",
    "Party Name",
    "Sale Classification",  # calculated: Inter-Branch Sale / Commercial Sale
    "Branch",
    "Invoice No",
    "Sale Type",             # calculated from invoice prefix and customer credit memos
    "Sale Nature",           # calculated: Sample / Commercial
    "Sale Category",         # calculated from Code: Scrap Sales / Marketing / Commercial
    "Invoice Date",
    "Invoice Month",
    "Code",
    "Family",
    "HSNcode",
    "Serial/Batch No.",
    "Quantity",
    "UOM",
    "Amount",
    "CGSTAmt",
    "CGSTRate",
    "SGSTAmt",
    "SGSTRate",
    "IGSTAmt",
    "IGSTRate",
    "Total GST Rate",       # calculated
    "Total Amount",
    "Division",
    "AR Credit Memo No & dt",
]

SOURCE_REQUIRED = [c for c in TARGET_COLUMNS if c not in ("Invoice Month", "Total GST Rate", "Sale Classification", "Sale Type", "Sale Nature", "Sale Category")]
# Source-only fields used for Sale Category classification; not included in final output.
CATEGORY_SOURCE_COLUMNS = ["PARTY ORDER NO", "SO No", "SO Date", "PI NO", "PI Date"]
SOURCE_REQUIRED.extend(CATEGORY_SOURCE_COLUMNS)

TEXT_COLUMNS = [
    "Document Type", "Party Code", "Party Name", "Branch",
    "Invoice No", "Code", "Family", "HSNcode", "Serial/Batch No.", "UOM",
    "Division", "AR Credit Memo No & dt",
]
NUMERIC_COLUMNS = [
    "Quantity", "Amount", "CGSTAmt", "CGSTRate", "SGSTAmt", "SGSTRate",
    "IGSTAmt", "IGSTRate", "Total Amount",
]
GST_COMPONENTS = [
    ("CGST", "CGSTRate", "CGSTAmt"),
    ("SGST", "SGSTRate", "SGSTAmt"),
    ("IGST", "IGSTRate", "IGSTAmt"),
]


def clean_header(value):
    """Normalize header names for matching without changing output labels."""
    return re.sub(r"[^a-z0-9]", "", str(value).strip().lower())


def to_text(value):
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return None
    text = str(value).strip()
    if text.lower() in ("nan", "none", "nat"):
        return None
    return re.sub(r"\s+", " ", text)


def to_number(value):
    """Convert numeric-looking Excel/CSV values; return None if blank/invalid."""
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text or text.lower() in ("nan", "none", "nat"):
        return None
    text = text.replace(",", "").replace("₹", "").strip()
    if text.endswith("%"):
        text = text[:-1].strip()
    # Support accounting-style negative values, e.g. (125.50)
    if text.startswith("(") and text.endswith(")"):
        text = "-" + text[1:-1]
    try:
        return float(text)
    except ValueError:
        return None


def is_zero(value):
    return value is not None and abs(value) < 1e-9


def to_text_series(s):
    """Vectorised equivalent of s.map(to_text): same results, far faster."""
    missing = s.isna()
    t = s.astype(str).str.strip().str.replace(r"\s+", " ", regex=True)
    t = t.astype(object)
    t[missing | t.str.lower().isin(("nan", "none", "nat"))] = None
    return t


def to_number_series(s):
    """Vectorised equivalent of s.map(to_number). Returns float64 with NaN for blanks/invalid."""
    result = pd.to_numeric(s, errors="coerce").astype("float64")
    # Slow path only for values the fast parser rejected (commas, %, rupee sign, (123) negatives).
    todo = result.isna() & s.notna()
    if todo.any():
        t = (
            s[todo].astype(str).str.strip()
            .str.replace(",", "", regex=False)
            .str.replace("\u20b9", "", regex=False)
            .str.strip()
            .str.replace(r"%$", "", regex=True)
            .str.strip()
            .str.replace(r"^\((.*)\)$", r"-\1", regex=True)
        )
        result.loc[todo] = pd.to_numeric(t, errors="coerce").to_numpy()
    return result


def read_source(path):
    """
    Read native Excel files, CSV files, and SAP Unicode text exports.
    SAP commonly exports UTF-16 tab-delimited text using an .xls extension.
    Prefer TAB explicitly for SAP exports; do not guess comma/semicolon when
    those characters occur inside descriptions or numeric/text fields.
    """
    from io import StringIO
    import csv

    with open(path, "rb") as fh:
        head = fh.read(8)

    # Native .xlsx/.xlsm files are ZIP containers.
    # Try the optional calamine engine first and fall back to openpyxl.
    if head.startswith(b"PK"):
        try:
            return pd.read_excel(path, sheet_name=0, dtype=object, engine="calamine")
        except Exception:
            return pd.read_excel(path, sheet_name=0, dtype=object, engine="openpyxl")

    # Genuine binary .xls files use the OLE Compound File signature.
    if head.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):
        errors = []
        for engine in ("calamine", "xlrd"):
            try:
                return pd.read_excel(path, sheet_name=0, dtype=object, engine=engine)
            except Exception as exc:
                errors.append(f"{engine}: {exc}")
        raise ValueError(
            "This appears to be a genuine binary .xls workbook but could not be opened. "
            "Install readers with:\n"
            "python -m pip install python-calamine xlrd\n\n"
            + "\n".join(errors)
        )

    # Text exports: only now load the whole file.
    raw = path.read_bytes()

    # Decode text exports. SAP Unicode is commonly UTF-16 LE.
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        encodings = ["utf-16"]
    elif raw.startswith(b"\xef\xbb\xbf"):
        encodings = ["utf-8-sig", "utf-16"]
    elif raw[:4096].count(b"\x00") > max(2, len(raw[:4096]) // 10):
        encodings = ["utf-16-le", "utf-16", "utf-8-sig", "cp1252"]
    else:
        encodings = ["utf-8-sig", "cp1252", "latin1", "utf-16-le"]

    decoded = None
    encoding_used = None
    for encoding in encodings:
        try:
            candidate = raw.decode(encoding)
            if candidate.count("\x00") > max(2, len(candidate) // 10):
                continue
            decoded = candidate.lstrip("\ufeff").replace("\x00", "")
            encoding_used = encoding
            break
        except (UnicodeDecodeError, UnicodeError):
            continue

    if decoded is None:
        raise ValueError("Could not decode the file as a supported text encoding.")

    decoded = decoded.replace("\r\n", "\n").replace("\r", "\n")
    nonempty_lines = [line for line in decoded.splitlines() if line.strip()]
    if not nonempty_lines:
        raise ValueError("The selected file is empty.")

    # SAP text export: tab is the expected column separator.
    tab_count = sum(line.count("\t") for line in nonempty_lines[:20])
    if tab_count > 0:
        parse_errors = []
        # First attempt normal tab parsing. If a stray quote causes a parser
        # error, retry with quoting disabled because SAP exports can contain
        # literal quotation marks in descriptions.
        for quoting in (csv.QUOTE_MINIMAL, csv.QUOTE_NONE):
            try:
                parsed = pd.read_csv(
                    StringIO(decoded),
                    sep="\t",
                    dtype=object,
                    engine="c",
                    keep_default_na=False,
                    quoting=quoting,
                    on_bad_lines="error",
                )
                if parsed.shape[1] > 1:
                    return parsed
                parse_errors.append("Tab parsing returned only one column.")
            except Exception as exc:
                parse_errors.append(str(exc))

        raise ValueError(
            "The file appears to be a tab-delimited SAP text export "
            f"(encoding: {encoding_used}), but tab parsing failed. "
            "The script did not switch to comma/semicolon because that could "
            "split values incorrectly. Parser details:\n- "
            + "\n- ".join(parse_errors)
        )

    # Non-SAP delimited text fallback (CSV/semicolon/pipe).
    sample = "\n".join(nonempty_lines[:12])
    delimiter_counts = {
        ";": sample.count(";"),
        ",": sample.count(","),
        "|": sample.count("|"),
    }
    delimiter = max(delimiter_counts, key=delimiter_counts.get)
    if delimiter_counts[delimiter] > 0:
        try:
            parsed = pd.read_csv(
                StringIO(decoded),
                sep=delimiter,
                dtype=object,
                engine="python",
                keep_default_na=False,
                quoting=csv.QUOTE_MINIMAL,
                on_bad_lines="error",
            )
            if parsed.shape[1] > 1:
                return parsed
        except Exception as exc:
            raise ValueError(
                f"Text file detected ({encoding_used}), but parsing failed "
                f"with delimiter {repr(delimiter)}: {exc}"
            )

    # HTML table fallback.
    lower_sample = decoded[:5000].lower()
    if "<html" in lower_sample or "<!doctype html" in lower_sample or "<table" in lower_sample:
        try:
            tables = pd.read_html(StringIO(decoded), header=0)
            if tables:
                return tables[0].astype(object)
        except Exception as exc:
            raise ValueError("HTML table detected but could not be read: " + str(exc))

    raise ValueError(
        f"The file was decoded as text ({encoding_used}), but no tab or other "
        "supported column delimiter was detected."
    )


def apply_excel_table(path, sheet_name, table_name):
    wb = load_workbook(path)
    ws = wb[sheet_name]
    if ws.max_row >= 2 and ws.max_column >= 1:
        ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
        tab = Table(displayName=table_name, ref=ref)
        tab.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        ws.add_table(tab)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.row_dimensions[1].height = 30
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    for col_cells in ws.columns:
        letter = col_cells[0].column_letter
        header = str(col_cells[0].value or "")
        max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col_cells[:250])
        ws.column_dimensions[letter].width = min(max(max_len + 2, len(header) + 2, 12), 32)
    wb.save(path)



def write_fast_excel_table(dataframe, output_path, sheet_name, table_name):
    """
    Write an Excel Table with XlsxWriter. This avoids openpyxl's slow
    cell-by-cell save and the previous second pass that reopened/saved
    the workbook only to apply formatting.
    """
    import datetime
    import numpy as np
    import xlsxwriter

    row_count, col_count = dataframe.shape
    if row_count + 1 > 1_048_576:
        raise ValueError(
            f"{output_path.name} has {row_count:,} data rows, exceeding Excel's "
            "1,048,575-row worksheet limit."
        )

    workbook = xlsxwriter.Workbook(str(output_path), {
        "constant_memory": False,
        "strings_to_urls": False,
        "strings_to_formulas": False,
    })
    try:
        worksheet = workbook.add_worksheet(sheet_name)
        header_format = workbook.add_format({
            "bold": True, "font_color": "white", "bg_color": "#1F4E78",
            "text_wrap": True, "valign": "vcenter",
        })
        date_format = workbook.add_format({"num_format": "dd-mm-yyyy"})
        money_format = workbook.add_format({"num_format": '#,##0.00;-#,##0.00'})
        rate_format = workbook.add_format({"num_format": "General"})
        text_format = workbook.add_format({"num_format": "@"})

        headers = [str(c) for c in dataframe.columns]
        # Header-only table, then typed column writes. Calling write_string /
        # write_number directly skips XlsxWriter's per-cell type dispatch, and the
        # column-wise conversion replaces the old per-cell pd.isna/isinstance loop.
        worksheet.add_table(0, 0, row_count, col_count - 1, {
            "name": table_name,
            "style": "Table Style Medium 2",
            "autofilter": True,
            "columns": [{"header": h} for h in headers],
        })
        for col_num, name in enumerate(dataframe.columns):
            col = dataframe[name]
            if pd.api.types.is_datetime64_any_dtype(col):
                values = [None if v is pd.NaT else v.to_pydatetime() for v in col]
                writer = worksheet.write_datetime
            else:
                # astype(object) yields native Python scalars; NaN/NaT -> None.
                values = col.astype(object).where(col.notna(), None).tolist()
                if pd.api.types.is_bool_dtype(col):
                    writer = worksheet.write_boolean
                elif pd.api.types.is_numeric_dtype(col):
                    writer = worksheet.write_number
                elif all(type(v) is str for v in values if v is not None):
                    writer = worksheet.write_string
                else:
                    writer = worksheet.write  # mixed types: let XlsxWriter decide
            for row_num, value in enumerate(values, start=1):
                if value is not None:
                    writer(row_num, col_num, value)
        worksheet.freeze_panes(1, 0)
        worksheet.set_row(0, 30, header_format)

        # Set useful widths and number formats without reopening the workbook.
        for col_num, header in enumerate(headers):
            sample = dataframe.iloc[:min(row_count, 300), col_num]
            sample_lengths = [
                len(str(v)) for v in sample.tolist()
                if v is not None and not pd.isna(v)
            ]
            width = min(max([len(header) + 2] + sample_lengths + [12]), 32)
            worksheet.set_column(col_num, col_num, width)

            if header == "Invoice Date":
                worksheet.set_column(col_num, col_num, width, date_format)
            elif header in (
                "Quantity", "Amount", "CGSTAmt", "SGSTAmt",
                "IGSTAmt", "Total Amount", "Reconciliation Difference",
            ):
                worksheet.set_column(col_num, col_num, width, money_format)
            elif header in ("CGSTRate", "SGSTRate", "IGSTRate", "Total GST Rate"):
                worksheet.set_column(col_num, col_num, width, rate_format)
            elif header in TEXT_COLUMNS or header in (
                "Invoice No", "Party Code", "Code", "HSNcode",
                "Serial/Batch No.", "AR Credit Memo No & dt",
            ):
                worksheet.set_column(col_num, col_num, width, text_format)

        worksheet.set_default_row(15)
    finally:
        workbook.close()


def main():
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    input_file = filedialog.askopenfilename(
        title="Select SAP Sales File",
        filetypes=[
            ("Supported files", "*.xlsx *.xlsm *.xls *.csv *.txt"),
            ("Excel files", "*.xlsx *.xlsm *.xls"),
            ("CSV / text files", "*.csv *.txt"),
            ("All files", "*.*"),
        ],
    )
    if not input_file:
        return

    source_path = Path(input_file)
    try:
        settings, party_rules, nature_rules, code_rules = read_configuration()
        default_classification = str(settings.get("Default classification") or "Commercial Sale")
        default_nature = str(settings.get("Default sale nature") or "Commercial")
        default_sale_type = str(settings.get("Default sale type") or "Domestic")
        export_prefixes = tuple(
            part.strip().upper() for part in str(settings.get("Export invoice prefixes") or "").split(";") if part.strip()
        )
        credit_memo_type = str(settings.get("Credit memo document type") or "A/R Credit Memo").strip().casefold()
        reconciliation_tolerance = to_number(settings.get("Reconciliation tolerance"))
        if reconciliation_tolerance is None or reconciliation_tolerance < 0:
            reconciliation_tolerance = 0.01
        df = read_source(source_path)
        if df.empty:
            raise ValueError("The selected file contains no data rows.")

        # Match source columns without depending on capitalization/spaces.
        source_map = {}
        for col in df.columns:
            source_map[clean_header(col)] = col

        missing = [
            col for col in SOURCE_REQUIRED
            if clean_header(col) not in source_map
        ]
        if missing:
            raise ValueError(
                "These required source columns were not found:\n\n"
                + "\n".join(missing)
                + "\n\nPlease check that the first row contains the expected headers."
            )

        # Build output in the exact requested order.
        out = pd.DataFrame(index=df.index)
        for col in SOURCE_REQUIRED:
            source_col = source_map[clean_header(col)]
            out[col] = df[source_col]

        # Normalize text fields; keep identifiers as text.
        for col in TEXT_COLUMNS:
            out[col] = to_text_series(out[col])

        # Party Name rules live in the editable rules workbook.
        out["Sale Classification"] = default_classification
        party_names = out["Party Name"]
        claimed = pd.Series(False, index=out.index)
        for rule in sorted(party_rules, key=rule_priority):
            mask = matches_rule(party_names, rule.get("Match Value"), rule.get("Match Type")) & ~claimed
            out.loc[mask, "Sale Classification"] = str(rule.get("Result") or default_classification)
            claimed |= mask

        # Initial Sale Type classification from invoice number.
        invoice_prefix = (
            out["Invoice No"].fillna("").astype(str).str.strip().str.upper()
        )
        is_export_invoice = invoice_prefix.str.startswith(export_prefixes) if export_prefixes else pd.Series(False, index=out.index)
        out["Sale Type"] = is_export_invoice.map({
            True: "Export",
            False: default_sale_type,
        })

        # If a customer has at least one export invoice, classify that
        # customer's A/R Credit Memo documents as Export as well.
        # Party Code is used as the customer key (rather than display name).
        export_customer_codes = set(
            out.loc[
                is_export_invoice & out["Party Code"].notna()
                & out["Party Code"].astype(str).str.strip().ne(""),
                "Party Code",
            ].astype(str).str.strip()
        )
        document_type_normalized = (
            out["Document Type"].fillna("").astype(str).str.strip().str.casefold()
        )
        party_code_normalized = (
            out["Party Code"].fillna("").astype(str).str.strip()
        )
        is_customer_credit_memo = (
            document_type_normalized.eq(credit_memo_type)
            & party_code_normalized.isin(export_customer_codes)
        )
        out.loc[is_customer_credit_memo, "Sale Type"] = "Export"

        out["Sale Nature"] = default_nature
        claimed = pd.Series(False, index=out.index)
        for rule in sorted(nature_rules, key=rule_priority):
            mask = matches_rule(out["Party Name"], rule.get("Match Value"), rule.get("Match Type")) & ~claimed
            out.loc[mask, "Sale Nature"] = str(rule.get("Result") or default_nature)
            claimed |= mask

        # Categorize sales from item Code and source-document reference fields.
        item_code = out["Code"].fillna("").astype(str).str.strip().str.upper()
        family = out["Family"].fillna("").astype(str).str.strip()
        party_order_no = out["PARTY ORDER NO"].fillna("").astype(str).str.strip()
        so_no = out["SO No"].fillna("").astype(str).str.strip()
        so_date = out["SO Date"].fillna("").astype(str).str.strip()
        pi_no = out["PI NO"].fillna("").astype(str).str.strip()
        pi_date = out["PI Date"].fillna("").astype(str).str.strip()

        code_blank = item_code.eq("")
        family_blank = family.eq("")
        no_code_or_family = code_blank & family_blank

        out["Sale Category"] = "Commercial"
        claimed = pd.Series(False, index=out.index)
        for rule in sorted(code_rules, key=rule_priority):
            mask = item_code.str.startswith(str(rule.get("Prefix")).strip().upper(), na=False) & ~claimed
            out.loc[mask, "Sale Category"] = str(rule.get("Category") or "Commercial")
            claimed |= mask

        # Blank Code and Family with a Party Order No. indicates Bank Charges.
        is_bank_charge = no_code_or_family & party_order_no.ne("")
        out.loc[is_bank_charge, "Sale Category"] = "Bank Charges"

        # Blank Code and Family with no Party Order / SO / PI references indicates Marketing.
        no_document_references = (
            party_order_no.eq("") & so_no.eq("") & so_date.eq("")
            & pi_no.eq("") & pi_date.eq("")
        )
        is_unreferenced_marketing = no_code_or_family & no_document_references
        out.loc[is_unreferenced_marketing, "Sale Category"] = "Marketing"

        # Convert numeric fields while retaining invalid/blank values as blanks.
        for col in NUMERIC_COLUMNS:
            out[col] = to_number_series(out[col])

        # Date conversion and derived Invoice Month.
        parsed_dates = pd.to_datetime(out["Invoice Date"], errors="coerce", dayfirst=True)
        out["Invoice Date"] = parsed_dates
        out["Invoice Month"] = parsed_dates.dt.strftime("%b-%Y")
        out.loc[parsed_dates.isna(), "Invoice Month"] = None

        # Vectorized validation: avoids slow Python iteration over every transaction.
        n = len(out)
        issue_lists = [[] for _ in range(n)]
        component_status = {}

        # Required identity/date checks.
        required_cols = ("Invoice No", "Invoice Date", "Party Code", "Party Name", "HSNcode")
        for col in required_cols:
            values = out[col]
            missing = values.isna()
            if values.dtype == object:
                missing = missing | values.astype(str).str.strip().eq("")
            for i in missing.to_numpy().nonzero()[0]:
                issue_lists[i].append(f"Missing {col}")

        # Validate each GST component. GST amount is authoritative:
        # if amount is zero, cleaned GST rate is forced to zero.
        corrected_rates = {rate: out[rate].copy() for _, rate, _ in GST_COMPONENTS}
        for label, rate_col, amount_col in GST_COMPONENTS:
            rate = pd.to_numeric(out[rate_col], errors="coerce")
            amount = pd.to_numeric(out[amount_col], errors="coerce")
            rate_missing = rate.isna()
            amount_missing = amount.isna()
            amount_zero = amount.abs().lt(1e-9) & ~amount_missing
            rate_zero = rate.abs().lt(1e-9) & ~rate_missing
            amount_nonzero = ~amount_zero & ~amount_missing

            status = pd.Series("Pass", index=out.index, dtype=object)
            status.loc[amount_missing] = "Review - GST amount blank"
            corrected = amount_zero & (rate_missing | ~rate_zero)
            status.loc[corrected] = "Corrected - rate set to 0"
            status.loc[amount_nonzero & rate_missing] = "Review - GST rate blank"
            status.loc[amount_nonzero & rate_zero] = "Review - rate is 0"
            component_status[label] = status

            corrected_rates[rate_col] = corrected_rates[rate_col].where(~amount_zero, 0.0)

            for i in amount_missing.to_numpy().nonzero()[0]:
                issue_lists[i].append(f"{label}: GST amount blank")
            for i in corrected.to_numpy().nonzero()[0]:
                issue_lists[i].append(
                    f"{label}: amount is 0 but rate was blank/non-zero; rate set to 0"
                )
            for i in (amount_nonzero & rate_missing).to_numpy().nonzero()[0]:
                issue_lists[i].append(f"{label}: GST amount is non-zero but rate is blank")
            for i in (amount_nonzero & rate_zero).to_numpy().nonzero()[0]:
                issue_lists[i].append(f"{label}: GST amount is non-zero but rate is 0")

        # Flag nonblank source values that could not be converted to numbers.
        for col in NUMERIC_COLUMNS:
            source_col = source_map[clean_header(col)]
            original = df[source_col]
            converted_missing = out[col].isna()
            original_nonblank = original.notna() & original.astype(str).str.strip().ne("")
            invalid = converted_missing & original_nonblank
            for i in invalid.to_numpy().nonzero()[0]:
                issue_lists[i].append(f"Invalid numeric value in {col}")

        # Negative values are retained, but flagged.
        for col in ("Quantity", "Amount", "Total Amount"):
            negative = out[col].notna() & out[col].lt(0)
            for i in negative.to_numpy().nonzero()[0]:
                issue_lists[i].append(f"Negative {col} retained")

        # Build report columns in bulk.
        validation = pd.DataFrame({
            "Source Excel Row": range(2, n + 2),
            "Invoice No": out["Invoice No"].to_numpy(),
            "Invoice Date": out["Invoice Date"].to_numpy(),
            "Party Code": out["Party Code"].to_numpy(),
            "Code": out["Code"].to_numpy(),
            "Serial/Batch No.": out["Serial/Batch No."].to_numpy(),
            "CGST Validation": component_status["CGST"].to_numpy(),
            "SGST Validation": component_status["SGST"].to_numpy(),
            "IGST Validation": component_status["IGST"].to_numpy(),
            "Validation Status": ["Review" if x else "Pass" for x in issue_lists],
            "Validation Details": ["; ".join(x) for x in issue_lists],
            "Original CGSTRate": out["CGSTRate"].to_numpy(),
            "Original SGSTRate": out["SGSTRate"].to_numpy(),
            "Original IGSTRate": out["IGSTRate"].to_numpy(),
        })

        # Apply authoritative GST amount correction to the cleaned output.
        for rate_col, values in corrected_rates.items():
            out[rate_col] = values

        # Calculated total GST rate, after rate corrections.
        out["Total GST Rate"] = out[["CGSTRate", "SGSTRate", "IGSTRate"]].fillna(0).sum(axis=1)

        # Reorder exactly as specified (Total GST Rate after IGSTRate).
        out = out[TARGET_COLUMNS]

        # Duplicate and reconciliation checks (vectorized).
        duplicate_key = ["Invoice No", "Code", "Serial/Batch No."]
        duplicate_mask = out.duplicated(subset=duplicate_key, keep=False)
        validation["Duplicate Invoice/Item"] = duplicate_mask.to_numpy()

        if duplicate_mask.any():
            validation.loc[duplicate_mask, "Validation Status"] = "Review"
            validation.loc[duplicate_mask, "Validation Details"] = (
                validation.loc[duplicate_mask, "Validation Details"].fillna("").astype(str)
                .str.strip("; ") + "; Duplicate invoice/code/batch combination retained"
            ).str.strip("; ")

        expected = out[["Amount", "CGSTAmt", "SGSTAmt", "IGSTAmt"]].sum(axis=1, min_count=1)
        actual = out["Total Amount"]
        difference = actual - expected
        comparable = expected.notna() & actual.notna()
        validation["Reconciliation Difference"] = difference.where(comparable)
        mismatch = comparable & difference.abs().gt(reconciliation_tolerance)

        if mismatch.any():
            validation.loc[mismatch, "Validation Status"] = "Review"
            validation.loc[mismatch, "Validation Details"] = (
                validation.loc[mismatch, "Validation Details"].fillna("").astype(str)
                .str.strip("; ")
                + "; Total Amount reconciliation difference: "
                + difference.loc[mismatch].map(lambda x: f"{x:.2f}")
            ).str.strip("; ")

        # Add a clear validation outcome summary.
        validation["Validation Status"] = validation["Validation Status"].fillna("Pass")

        # Save outputs beside the selected input file. Add a timestamp so
        # each run creates a separate pair of files without overwriting prior runs.
        output_dir = source_path.parent
        base = source_path.stem
        run_timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        cleaned_path = output_dir / f"{base}_cleaned_{run_timestamp}.xlsx"
        validation_path = output_dir / f"{base}_validation_{run_timestamp}.xlsx"

        # Fast output: XlsxWriter creates the Excel Table directly.
        # This avoids the slow openpyxl save and the extra workbook rewrite.
        # The two workbooks are independent: write them in parallel processes
        # (XlsxWriter is pure Python, so threads would not help). Falls back to
        # sequential writing if multiprocessing is unavailable.
        try:
            with ProcessPoolExecutor(max_workers=2) as pool:
                futures = [
                    pool.submit(write_fast_excel_table, out, cleaned_path, "Cleaned Data", "SalesCleanedTable"),
                    pool.submit(write_fast_excel_table, validation, validation_path, "Validation", "SalesValidationTable"),
                ]
                for fut in futures:
                    fut.result()
        except ValueError:
            raise  # genuine data/limit error: surface it
        except Exception:
            # Pool unavailable (e.g. frozen exe, restricted environment): write sequentially.
            write_fast_excel_table(out, cleaned_path, "Cleaned Data", "SalesCleanedTable")
            write_fast_excel_table(validation, validation_path, "Validation", "SalesValidationTable")

        review_count = int((validation["Validation Status"] == "Review").sum())
        messagebox.showinfo(
            "Conversion complete",
            f"Files created successfully:\n\n"
            f"Cleaned data:\n{cleaned_path}\n\n"
            f"Validation report:\n{validation_path}\n\n"
            f"Source records: {len(out):,}\n"
            f"Records requiring review: {review_count:,}\n\n"
            "No source records were deleted.",
        )

    except ImportError as exc:
        messagebox.showerror(
            "Missing package",
            f"{exc}\n\nInstall required packages using:\n"
            "python -m pip install pandas xlsxwriter\n"
            "For .xls files also run:\npython -m pip install xlrd",
        )
    except Exception as exc:
        messagebox.showerror("Processing error", str(exc))


if __name__ == "__main__":
    multiprocessing.freeze_support()
    main()

