# Excel Exception Checker — Flask backend

```bash
cd backend
pip install -r requirements.txt
python app.py          # http://127.0.0.1:5000
```

- `POST /compare` — multipart `baseline` + `comparison` (.xlsx/.xls) and `date_threshold` (YYYY-MM-DD). Returns `total_filtered`, `missing_count`, `missing_items`.
- `GET /api/health` — JSON ping the React console uses to auto-detect the backend and arm its SERVER engine.
- `GET /` — serves the built React console from `../dist` when present (`npm run build` at the repo root), otherwise falls back to the classic page in `templates/index.html`.

Column config lives at the top of `compare()` in `app.py`: `id_column = 'ID'`, `status_column = 'Status'` (rows kept when `"open"`), `date_column = 'Date'` (rows kept when `< date_threshold`). Edit to match your exports — the React console's SERVER engine uses this config; its LOCAL engine detects columns automatically.
