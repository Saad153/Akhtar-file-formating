# Invoice Formatter

Place your shipment file and template in the same folder as `formating.py`.

- Shipment filename expected: `copy of shipment.xlsx` (or update `SHIPMENT_FILE` in `formating.py`).
- Template filename expected: `inv.xls` or `inv.xlsx` (or update `INV_TEMPLATE`).

Install dependencies:
```bash
pip install -r requirements.txt
```

Run:
```bash
python formating.py
```

Outputs are written to the `Generated_Invoices` folder.