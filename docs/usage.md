# Usage

## Quick Start
1. Open `excel/StockRedistribution_Portfolio.xlsm`
2. Enable macros
3. Load sample data from `data/` (or paste into Data sheet)
4. Click `Run Redistribution`
5. Review output in the `Packing Summary` sheet
6. Export CSV output to `output/packing_summary.csv`

## Inputs Expected
- Stock on hand table: store_id, sku, soh
- Sales table: store_id, sku, units
- Store master: store_id, grade, region

## Outputs
- Transfer or packing plan: donor_store (From Store) → receiver_store (To Store) → qty → reason
