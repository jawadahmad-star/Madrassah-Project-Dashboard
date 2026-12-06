# Madrassah Project — Classroom Monitoring Dashboard

Live: https://madrassah.project.rs.org.pk (password protected)

## Daily update
1. Put the newest SurveyCTO export (`.dta` or `*_WIDE.csv`) in `..\Data`.
2. The class schedule and the team progress report are read live from Google Sheets (links in `sheets.local.txt`, never committed).
3. Keep link sharing on for both sheets; the build stops if either cannot be downloaded.
4. Double-click `update_dashboard.bat`.

The password is kept in `password.local.txt` (never committed). The data inside `index.html` is AES-256-GCM encrypted with it.
Raw exports, prefill files, GPS coordinates and addresses are never committed.
