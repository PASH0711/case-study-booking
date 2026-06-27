import pandas as pd
import shutil
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Configuration ────────────────────────────────────────────────────────────
SOURCE_FILE  = "MO - Case Study (2).xlsx"
OUTPUT_FILE  = "output/Booking_File_Completed.xlsx"
TARGET_DATE  = pd.Timestamp("2025-10-16")
TARGET_TAG   = "CRRD"

# ── Style helpers ────────────────────────────────────────────────────────────
BLUE_FILL  = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
GREEN_FILL = PatternFill(start_color="E6F4EA", end_color="E6F4EA", fill_type="solid")
RED_FILL   = PatternFill(start_color="FFE6E6", end_color="FFE6E6", fill_type="solid")
thin       = Side(style="thin", color="CCCCCC")
BORDER     = Border(left=thin, right=thin, top=thin, bottom=thin)

def load_data(path):
    xl = pd.ExcelFile(path)
    trading  = pd.read_excel(xl, sheet_name="Trading_File")
    isin_map = pd.read_excel(xl, sheet_name="ISIN_Mapping")
    return trading, isin_map

def filter_trades(trading, target_date, target_tag):
    mask = (
        (trading["Tag"].str.strip() == target_tag) &
        (trading["TD"] == target_date)
    )
    filtered = trading[mask].copy()
    print(f"Filtered {len(filtered)} {target_tag} trades for {target_date.date()}")
    return filtered

def build_booking(trades, isin_lookup):
    rows = []
    for _, row in trades.iterrows():
        bbg = row["bbg_code"].strip() if isinstance(row["bbg_code"], str) else row["bbg_code"]
        qty = row["Qty"]
        px  = row["PxLCU"]
        td  = row["TD"]
        sd  = row["SD"]

        isin = isin_lookup.get(bbg)
        if isin is None:
            print(f"  WARNING: No ISIN found for {bbg}")
            isin = "NOT FOUND"

        rows.append({
            "TransactionType":      "TRAD",
            "OrderType":            "RVP" if qty > 0 else "DVP",
            "SafekeepingFrom":      "AU",
            "TradeDate":            td.strftime("%d/%m/%Y") if pd.notna(td) else "",
            "SettlementDate":       sd.strftime("%d/%m/%Y") if pd.notna(sd) else "",
            "IdentificationScheme": "ISIN",
            "SecuritiesIdentifier": isin,
            "SettlementBasis":      "UNIT",
            "SettlementQuantity":   qty,
            "SettlementCurrency":   "AUD",
            "SettlementAmount":     round(px * qty, 6),
            "CounterPartyType":     "CHESS",
            "CounterParty":         str(int(row["BrkrCode"])) if pd.notna(row["BrkrCode"]) else "",
        })
    return pd.DataFrame(rows)

def write_output(booking_df, source_path, output_path):
    shutil.copy(source_path, output_path)
    wb = load_workbook(output_path)
    ws = wb["Booking_File"]

    # Clear existing data
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=13):
        for cell in row:
            cell.value = None

    # Style header
    for cell in ws[1]:
        cell.fill      = BLUE_FILL
        cell.font      = Font(name="Arial", bold=True, color="FFFFFF", size=10)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border    = BORDER

    # Write data rows
    for r_idx, row_data in enumerate(booking_df.itertuples(index=False), start=2):
        fill = GREEN_FILL if row_data.OrderType == "RVP" else RED_FILL
        for c_idx, val in enumerate(list(row_data), start=1):
            cell            = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.fill       = fill
            cell.font       = Font(name="Arial", size=10)
            cell.border     = BORDER
            cell.alignment  = Alignment(
                horizontal="right" if c_idx in (9, 11) else "center" if c_idx in (4, 5) else "left",
                vertical="center"
            )

    # Column widths
    widths = [18,12,18,14,16,22,20,18,20,20,20,18,14]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Notes in column R
    notes = [
        f"Filtered Trading_File: Tag='{TARGET_TAG}', TradeDate={TARGET_DATE.date()}",
        "OrderType: RVP = buy (positive Qty), DVP = sell (negative Qty)",
        "SettlementDate uses existing SD column from Trading_File (TD + T days)",
        "SecuritiesIdentifier: ISIN looked up from ISIN_Mapping tab via bbg_code",
        "SettlementAmount = PxLCU * Qty (negative for sells)",
        "CounterParty = BrkrCode from Trading_File",
        f"Total: {len(booking_df)} trades | RVP: {(booking_df['OrderType']=='RVP').sum()} | DVP: {(booking_df['OrderType']=='DVP').sum()}",
        "Script reusable: update TARGET_DATE and TARGET_TAG at top of file",
    ]
    for i, note in enumerate(notes, start=2):
        ws.cell(row=i, column=18, value=note).font = Font(
            name="Arial", size=9, italic=True, color="555555"
        )

    wb.save(output_path)

if __name__ == "__main__":
    # 1. Load
    trading, isin_map = load_data(SOURCE_FILE)
    isin_lookup = dict(zip(isin_map["bbg_code"].str.strip(), isin_map["ISIN"]))

    # 2. Filter
    trades = filter_trades(trading, TARGET_DATE, TARGET_TAG)

    # 3. Build booking file
    booking_df = build_booking(trades, isin_lookup)

    # 4. Write output
    write_output(booking_df, SOURCE_FILE, OUTPUT_FILE)

    # 5. Summary
    print(f"\nDone — {len(booking_df)} rows written to {OUTPUT_FILE}")
    print(f"  RVP (buys):  {(booking_df['OrderType'] == 'RVP').sum()}")
    print(f"  DVP (sells): {(booking_df['OrderType'] == 'DVP').sum()}")
    print(f"\nFirst 5 rows:")
    print(booking_df.head().to_string(index=False))