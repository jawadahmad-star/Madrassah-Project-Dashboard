# Madrassah Project — Classroom Monitoring Dashboard

Live: https://madrassah.project.rs.org.pk (password protected)

## Daily update
1. Put the newest SurveyCTO export (`.dta` or `*_WIDE.csv`) in `..\Data`.
2. Update the class schedule workbook (`Classes schedule.xlsx` in `..\Data` or `..\Instrument\Attachments`). A green cell means the class was held.
3. Update the team's `Madrassah Daily Progress Report.xlsx` (in `..\Data` or this folder; columns Madrassah ID, Status, Appointment Date).
4. Double-click `update_dashboard.bat`.

The password is kept in `password.local.txt` (never committed). The data inside `index.html` is AES-256-GCM encrypted with it.
Raw exports, prefill files, GPS coordinates and addresses are never committed.
