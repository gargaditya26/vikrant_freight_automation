"""Freight calculation engine migrated from the original desktop application.

Business rules are intentionally retained: match by BP/customer code + billing
location + shipping location; use 10-ton rate when present, otherwise 15-ton;
apply fixed freight up to selected capacity and quantity * per-ton above it.
"""
from pathlib import Path
from openpyxl import load_workbook

MONTH_REQUIRED_HEADERS = (
    "Customer/Vendor Code", "Billing Location", "Shipping Location", "Quantity",
)
MASTER_REQUIRED_HEADERS = (
    "BP Code", "Billing Location", "Shipping Location", "fixed", "10 Ton", "15 Ton",
)


def normalize(value):
    if value is None:
        return ""
    return str(value).strip().lower()


def to_number(value):
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    try:
        return float(str(value).replace(",", "").strip())
    except Exception:
        return None


def get_headers(ws):
    headers = {}
    for cell in ws[1]:
        if cell.value is not None:
            header = str(cell.value).strip().lower()
            if header:
                headers[header] = cell.column
    return headers


def find_required_header(headers, header_name):
    key = header_name.strip().lower()
    if key not in headers:
        raise ValueError(f"Required header not found: '{header_name}'")
    return headers[key]


def validate_source_headers(month_file, master_file):
    month_wb = master_wb = None
    try:
        month_wb = load_workbook(month_file, read_only=True, data_only=True)
        master_wb = load_workbook(master_file, read_only=True, data_only=True)
        month_headers = get_headers(month_wb.active)
        master_headers = get_headers(master_wb.active)
        missing_month = [h for h in MONTH_REQUIRED_HEADERS if h.lower() not in month_headers]
        missing_master = [h for h in MASTER_REQUIRED_HEADERS if h.lower() not in master_headers]
        messages = []
        if missing_month:
            messages.append("Month Dump is missing: " + ", ".join(missing_month))
        if missing_master:
            messages.append("Master File is missing: " + ", ".join(missing_master))
        if messages:
            raise ValueError("\n".join(messages))
    finally:
        if month_wb is not None:
            month_wb.close()
        if master_wb is not None:
            master_wb.close()


def process_files(month_file, master_file, output_file):
    month_file = Path(month_file)
    master_file = Path(master_file)
    output_file = Path(output_file)

    validate_source_headers(month_file, master_file)
    month_wb = load_workbook(month_file, keep_vba=month_file.suffix.lower() == ".xlsm")
    master_wb = load_workbook(master_file, data_only=True, read_only=True)
    try:
        month_ws = month_wb.active
        master_ws = master_wb.active
        month_headers = get_headers(month_ws)
        master_headers = get_headers(master_ws)

        month_customer_col = find_required_header(month_headers, "Customer/Vendor Code")
        month_billing_col = find_required_header(month_headers, "Billing Location")
        month_shipping_col = find_required_header(month_headers, "Shipping Location")
        month_quantity_col = find_required_header(month_headers, "Quantity")

        master_bp_col = find_required_header(master_headers, "BP Code")
        master_billing_col = find_required_header(master_headers, "Billing Location")
        master_shipping_col = find_required_header(master_headers, "Shipping Location")
        master_fixed_col = find_required_header(master_headers, "fixed")
        master_10ton_col = find_required_header(master_headers, "10 Ton")
        master_15ton_col = find_required_header(master_headers, "15 Ton")

        # Retain original first-match-wins behavior for duplicate master keys.
        master_data = {}
        for row in range(2, master_ws.max_row + 1):
            bp_code = master_ws.cell(row, master_bp_col).value
            billing_location = master_ws.cell(row, master_billing_col).value
            shipping_location = master_ws.cell(row, master_shipping_col).value
            fixed = master_ws.cell(row, master_fixed_col).value
            rate_10 = master_ws.cell(row, master_10ton_col).value
            rate_15 = master_ws.cell(row, master_15ton_col).value
            key = (normalize(bp_code), normalize(billing_location), normalize(shipping_location))
            if key == ("", "", ""):
                continue
            if key not in master_data:
                master_data[key] = {"fixed": fixed, "rate10": rate_10, "rate15": rate_15}

        start_col = month_ws.max_column + 1
        status_col = start_col
        per_ton_col = start_col + 1
        total_freight_col = start_col + 2
        freight_as_per_transport_col = start_col + 3
        difference_col = start_col + 4

        month_ws.cell(1, status_col).value = "Status"
        month_ws.cell(1, per_ton_col).value = "Per ton"
        month_ws.cell(1, total_freight_col).value = "Total Freight"
        month_ws.cell(1, freight_as_per_transport_col).value = "Freight As Per Transport"
        month_ws.cell(1, difference_col).value = "Difference"

        processed = 0
        not_found = 0
        total_rows = max(month_ws.max_row - 1, 0)

        for row in range(2, month_ws.max_row + 1):
            customer_code = month_ws.cell(row, month_customer_col).value
            billing_location = month_ws.cell(row, month_billing_col).value
            shipping_location = month_ws.cell(row, month_shipping_col).value
            quantity = month_ws.cell(row, month_quantity_col).value
            key = (normalize(customer_code), normalize(billing_location), normalize(shipping_location))

            if key not in master_data:
                month_ws.cell(row, per_ton_col).value = "Not Found"
                month_ws.cell(row, status_col).value = "Not Found"
                month_ws.cell(row, total_freight_col).value = "Not Found"
                not_found += 1
            else:
                master_record = master_data[key]
                fixed = master_record["fixed"]
                rate10 = master_record["rate10"]
                rate15 = master_record["rate15"]
                quantity_num = to_number(quantity)
                rate10_num = to_number(rate10)
                rate15_num = to_number(rate15)

                if rate10_num is not None:
                    per_ton_value, capacity = rate10, 10
                elif rate15_num is not None:
                    per_ton_value, capacity = rate15, 15
                else:
                    per_ton_value, capacity = "", None

                if quantity_num is None or capacity is None:
                    total_value, status_value = "", ""
                elif quantity_num <= capacity:
                    total_value, status_value = fixed, "Fixed"
                else:
                    rate_num = to_number(per_ton_value)
                    total_value = quantity_num * rate_num if rate_num is not None else ""
                    status_value = "Variable"

                month_ws.cell(row, per_ton_col).value = per_ton_value
                month_ws.cell(row, status_col).value = status_value
                month_ws.cell(row, total_freight_col).value = total_value
                month_ws.cell(row, freight_as_per_transport_col).value = ""
                month_ws.cell(row, difference_col).value = ""
                processed += 1

        widths = {
            status_col: 14, per_ton_col: 14, total_freight_col: 14,
            freight_as_per_transport_col: 26, difference_col: 14,
        }
        for col, width in widths.items():
            month_ws.column_dimensions[month_ws.cell(1, col).column_letter].width = width

        output_file.parent.mkdir(parents=True, exist_ok=True)
        month_wb.save(output_file)
        return {"matched": processed, "not_found": not_found, "total": total_rows}
    finally:
        month_wb.close()
        master_wb.close()
