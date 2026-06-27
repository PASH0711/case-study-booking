# ETF Creation/Redemption Booking Automation

A Python script that processes ETF creation/redemption (CRRD) trades from a trading file and produces a formatted settlement booking file ready for submission to CHESS.

## Background

ETF market makers submit daily creation/redemption orders. These trades need to be translated from an internal trading file format into a standardised booking instruction for the settlement system. This script automates that transformation.

## What it does

1. Reads the Trading_File and filters for `Tag = "CRRD"` on the target trade date
2. Looks up the ISIN for each security using the ISIN_Mapping tab
3. Determines OrderType: `RVP` (buy/receive) for positive quantity, `DVP` (sell/deliver) for negative quantity
4. Computes SettlementAmount as `PxLCU × Qty`
5. Uses the pre-computed SettlementDate (TD + T days) from the source file
6. Outputs a formatted Excel booking file with colour-coded rows (green = buy, red = sell)

## How to run

```bash
python src/generate_booking.py
```

Output is saved to `output/Booking_File_Completed.xlsx`.

## Sample output (16 Oct 2025)

| Field | Example value |
|---|---|
| TransactionType | TRAD |
| OrderType | RVP / DVP |
| TradeDate | 16/10/2025 |
| SettlementDate | 17/10/2025 |
| SecuritiesIdentifier | AU00000VDHG0 |
| SettlementQuantity | 5,000 |
| SettlementAmount | 373,014.60 |
| CounterParty | 20104 |

35 trades processed: 27 RVP (buys), 8 DVP (sells)

## Reusability

To run for a different date or tag, update the two config lines at the top of `generate_booking.py`:

```python
TARGET_DATE = pd.Timestamp("2025-10-16")
TARGET_TAG  = "CRRD"
```

## Tech stack

Python 3.14 · pandas · openpyxl