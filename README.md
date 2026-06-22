# SK Bukit Kallam Student Focus Dashboard

Vercel version of the student academic focus dashboard.

## Data Source

This version loads prepared static dashboard data:

`data/dashboard-data.json`

The JSON was generated from the bundled Excel file:

`data/ANALISIS AKADEMIK SKBK 2026.xlsx`

No Google API key and no spreadsheet ID are needed.

If you replace the Excel file later, regenerate `data/dashboard-data.json` before uploading/deploying.

To regenerate from the default Excel file:

```powershell
python scripts\generate_dashboard_data.py
```

To regenerate from a downloaded file with a different name:

```powershell
python scripts\generate_dashboard_data.py --excel "data\your-new-file.xlsx"
```

## Vercel Upload Checklist

Upload all of these to GitHub:

- `index.html`
- `vercel.json`
- `package.json`
- `README.md`
- `data/dashboard-data.json`
- `data/ANALISIS AKADEMIK SKBK 2026.xlsx`
- `api/dashboard.js` and `scripts/generate_dashboard_data.py` are optional backup/tools.

## Data Rule

Students are treated as `Murid Fokus` when any main subject has TP 1, 2, or 3, when the displayed mark is below 50, or when the `BIL` cell is red.
Blank TP cells stay blank. No TP auto-fill.

Subject-specific focus lists show students when that subject has TP 1-3 or mark below 50.
Use `Overall` to show every focus student.

If TOV is blank, the dashboard displays the first available mark/TP from OTI1, OTI2, OTI3, or ETR and labels the source.
