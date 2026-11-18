# Dexcom Payroll Hub

One Streamlit app that combines the Payroll Summary Generator and the Invoice Generator.

- **Single Department** – same flow as the two old apps: upload Customize Report → summary → invoice.
- **All Departments** – runs the same logic once per department; downloads a zip of every summary Excel, every invoice PDF, and an overview sheet.
- **Invoice from Saved Summary** – the old invoice app: upload a saved `{Dept}_Payroll_Summary.xlsx`.

The calculation code in `payroll_logic.py` and `invoice_logic.py` is copied unchanged from the original repos.

## Login
Set users in Streamlit Cloud → App settings → Secrets:

```toml
[users]
admin = "your-password"
```

If no secrets are set, it falls back to the old `admin` / `admin123`.
