# DJ Hub

Private dashboard for DJ. Shows when Yeon-Sung studied in YSchool (morning / afternoon / evening),
how long, and how well. Data is behind a PIN; this repo holds no data.

- `index.html`: the dashboard (single file, no dependencies)
- `apps-script/Code.gs`: Google Apps Script bound to the "YSchool Log" Google Sheet.
  YSchool apps POST game summaries to it; the dashboard GETs them with the PIN.
