"""Madrassah Project - Classroom Monitoring dashboard builder.

Reads  : newest SurveyCTO export in ..\\Data (.dta or *_WIDE.csv)
         ..\\Instrument\\Madrassah_Classroom_Monitoring.xlsx   (labels, lesson timetables)
         ..\\Instrument\\Attachments\\prefill_madrassah.xlsx    (150-madrassa frame)
         newest "Classes schedule*.xlsx" (green cell = class held)
Writes : index.html  (data AES-256-GCM encrypted with the dashboard password)

Password: password.local.txt (git-ignored) or env var DASHBOARD_PASSWORD.
Never included in the output: GPS coordinates, device / user ids, addresses.
"""
import base64, json, os, re, sys, datetime as dt
from pathlib import Path

import openpyxl
import pandas as pd

HERE = Path(__file__).resolve().parent
PROJECT = HERE.parent
DATA_DIR = PROJECT / "Data"
INSTR = PROJECT / "Instrument"
FORM = INSTR / "Madrassah_Classroom_Monitoring.xlsx"
PREFILL = INSTR / "Attachments" / "prefill_madrassah.xlsx"
PBKDF2_ITER = 310_000
GREEN = "FFC6EFCE"
LESSONS = 12


def newest(patterns, folders):
    files = [f for d in folders if d.exists() for p in patterns for f in d.glob(p) if not f.name.startswith("~$")]
    return max(files, key=lambda f: f.stat().st_mtime) if files else None


def txt(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    s = str(v).strip()
    return "" if s.lower() in ("nan", "nat", "none") else s


def code(v):
    s = txt(v)
    if not s:
        return None
    try:
        return int(float(s))
    except ValueError:
        return None


def minutes(v):
    """'9:32:00 AM', '14:00', time(), '11:00 AM – 2:00 PM' -> minutes after midnight of the (first) time."""
    if isinstance(v, (dt.time, dt.datetime)):
        return v.hour * 60 + v.minute
    m = re.search(r"(\d{1,2}):(\d{2})(?::\d{2})?\s*([AaPp][Mm])?", txt(v))
    if not m:
        return None
    h, mi, ap = int(m[1]), int(m[2]), (m[3] or "").upper()
    if ap == "PM" and h < 12:
        h += 12
    if ap == "AM" and h == 12:
        h = 0
    return h * 60 + mi


def clock(mins):
    if mins is None:
        return ""
    h, m = divmod(int(mins), 60)
    return f"{(h % 12) or 12}:{m:02d} {'AM' if h < 12 else 'PM'}"


# ------------------------------------------------------------------ instrument
def load_form():
    ch = pd.read_excel(FORM, sheet_name="choices").fillna("")
    val = "value" if "value" in ch.columns else "name"
    lab = next((c for c in ("label: eng", "label:english", "label") if c in ch.columns), None)
    choices = {}
    for _, r in ch.iterrows():
        if txt(r["list_name"]):
            choices.setdefault(txt(r["list_name"]), {})[code(r[val])] = txt(r[lab]).split("\n")[-1]
    sv = pd.read_excel(FORM, sheet_name="survey").fillna("")
    acts = {}
    for _, r in sv.iterrows():
        m = re.fullmatch(r"([te])(\d{2})_a(\d{2})", txt(r["name"]))
        if not m:
            continue
        label = (txt(r.get("label: eng", "")) or txt(r["label"])).split("\n")[-1].strip()
        t = re.match(r"\s*(\d+)\s*[–-]\s*(\d+)\s*min\s*:\s*(.*)", label)
        key = f"{1 if m[1] == 't' else 2}-{int(m[2])}"
        acts.setdefault(key, []).append(
            {"var": txt(r["name"]), "from": int(t[1]) if t else None, "to": int(t[2]) if t else None,
             "label": t[3] if t else label})
    return choices, acts


# ------------------------------------------------------------------ schedule
def load_schedule():
    f = newest(["Classes schedule*.xlsx", "*[Ss]chedule*.xlsx"], [DATA_DIR, INSTR / "Attachments"])
    if f is None:
        sys.exit("Class schedule workbook not found.")
    wb = openpyxl.load_workbook(f, data_only=True)
    ws = wb["Sheet1"] if "Sheet1" in wb.sheetnames else wb.worksheets[0]
    head = {txt(c.value).lower(): c.column for c in ws[1] if c.value}
    id_col, issue_col, enr_col = head["no."], head.get("issues"), head["enrolled students"]
    out = {}
    for r in range(2, ws.max_row + 1):
        mid = txt(ws.cell(r, id_col).value)
        if not re.fullmatch(r"M\d{3}", mid):
            continue
        lessons = []
        for n in range(1, LESSONS + 1):
            c = head[f"lesson {n}"]
            cell = ws.cell(r, c)
            held = bool(cell.fill.fill_type) and str(cell.fill.fgColor.rgb) == GREEN
            d = cell.value.date().isoformat() if isinstance(cell.value, dt.datetime) else None
            tm = minutes(ws.cell(r + 2, c).value)
            lessons.append({"d": d, "h": int(held), "t": tm})
        out[mid] = {"enr": code(ws.cell(r, enr_col).value), "lessons": lessons,
                    "issue": txt(ws.cell(r, issue_col).value) if issue_col else ""}
    return out, f


# ------------------------------------------------------------------ monitoring export
def load_export():
    f = newest(["*Classroom Monitoring*.dta", "*_WIDE.csv"], [DATA_DIR])
    if f is None:
        return pd.DataFrame(), None
    if f.suffix.lower() == ".dta":
        d = pd.read_stata(f, convert_categoricals=False)
    else:
        d = pd.read_csv(f, dtype=str)
    d.columns = [c.lower().replace("-", "") for c in d.columns]
    if "key" in d.columns:
        d = d.drop_duplicates("key", keep="last")
    return d, f


def build_visits(d, choices, acts, frame, sched):
    visits = []
    for _, r in d.iterrows():
        g = lambda c: r[c] if c in d.columns else None
        mid = txt(g("madrassa_id")).upper()
        fr = frame.get(mid)
        arm = fr["arm"] if fr else code(g("treatment_code"))
        lesson = code(g("lesson_no"))
        start = pd.to_datetime(g("starttime"), errors="coerce")
        date = None if pd.isna(start) else start.date().isoformat()
        alist = acts.get(f"{arm}-{lesson}", [])
        marks = [code(g(a["var"])) for a in alist]
        planned = max((a["to"] or 0 for a in alist), default=0) or None
        arrive, cstart, leave = minutes(g("arrival_time")), minutes(g("cls_start_time")), minutes(g("departure_time"))
        students = code(g("cls_students"))
        s = sched.get(mid)
        sl = s["lessons"][lesson - 1] if s and lesson else None
        enr = s["enr"] if s else None
        langs = [choices.get("lang_instr", {}).get(code(x), x) for x in txt(g("cls_lang")).split()]
        if txt(g("cls_lang_other")):
            langs = [l for l in langs if l != "Other"] + [txt(g("cls_lang_other"))]
        status, engaged = code(g("status_survey")), code(g("cls_engaged"))
        misg, theme = code(g("cls_misgivings")), code(g("cls_theme"))
        dur = pd.to_numeric(g("duration"), errors="coerce")
        acc = pd.to_numeric(g("gpsaccuracy"), errors="coerce")
        stay = leave - cstart if leave is not None and cstart is not None and leave >= cstart else None
        late = cstart - sl["t"] if sl and sl["t"] is not None and cstart is not None else None

        flags = []
        if not fr:
            flags.append("Madrassa ID not found in the sample list")
        if sl is not None:
            if sl["d"] and date and sl["d"] != date:
                flags.append(f"Visit date ({date}) differs from the schedule date of lesson {lesson} ({sl['d']})")
            if not sl["d"]:
                flags.append(f"Lesson {lesson} has no date in the class schedule")
        if stay is not None and planned and stay < 0.8 * planned:
            flags.append(f"Class start to monitor departure was {stay} of {planned} planned minutes "
                         f"({round(100 * stay / planned)}%)")
        if arrive is not None and cstart is not None and arrive > cstart:
            flags.append("Monitor arrived after the class had started")
        if late is not None and late > 15:
            flags.append(f"Class started {late} minutes after the scheduled time")
        if students is not None and enr and students > enr:
            flags.append(f"Students present ({students}) exceed enrolled students ({enr})")
        if pd.notna(dur) and dur < 300:
            flags.append("Form was open for less than 5 minutes")
        if pd.isna(acc) or acc > 50:
            flags.append("GPS reading missing or weaker than 50 m accuracy")
        if arm and theme in (1, 2) and theme != {1: 2, 2: 1}[arm]:
            flags.append("Theme observed in class does not match the assigned course")
        if marks and sum(m == 4 for m in marks) > len(marks) / 2:
            flags.append("More than half of the timetable activities marked 'Not observed'")

        enum = txt(g("enum_label")) or choices.get("enum_name", {}).get(code(g("enum_name")), "Not recorded")
        visits.append({
            "id": mid, "lesson": lesson, "date": date, "monitor": enum,
            "status": status, "statusLabel": choices.get("status_survey", {}).get(status, "Not recorded"),
            "marks": marks, "planned": planned,
            "arrive": clock(arrive), "start": clock(cstart), "leave": clock(leave),
            "startObs": int(cstart is not None), "stay": stay, "late": late,
            "arrivedBefore": None if arrive is None or cstart is None else int(arrive <= cstart),
            "students": students, "enrolled": enr, "langs": langs,
            "engaged": engaged, "misgivings": misg,
            "theme": choices.get("theme_main", {}).get(theme) if theme else None,
            "comment": txt(g("cls_comments")),
            "formMin": None if pd.isna(dur) else round(float(dur) / 60, 1),
            "gpsOk": int(pd.notna(acc) and acc <= 50),
            "flags": flags,
        })
    seen = {}
    for v in visits:
        seen.setdefault((v["id"], v["lesson"]), []).append(v)
    for grp in seen.values():
        if len(grp) > 1:
            for v in grp:
                v["flags"].append("Same madrassa and lesson submitted more than once")
    return visits


# ------------------------------------------------------------------ daily progress report
def load_progress():
    """Monitoring team's daily sheet: one row per contacted madrassa with Status and Appointment Date."""
    f = newest(["*Daily Progress Report*.xlsx"], [DATA_DIR, HERE])
    if f is None:
        return [], None
    ws = openpyxl.load_workbook(f, data_only=True).worksheets[0]
    head = {txt(c.value).lower(): c.column for c in ws[1] if c.value}
    id_c, st_c, dt_c = head["madrassah id"], head["status"], head.get("appointment date")
    rows = []
    for r in range(2, ws.max_row + 1):
        mid, status = txt(ws.cell(r, id_c).value).upper(), txt(ws.cell(r, st_c).value).upper()
        if not mid:
            continue
        kind = ("done" if "DONE" in status else "refused" if "REFUS" in status
                else "appt" if ("APPOINT" in status or "SCHEDUL" in status) else "other")
        v = ws.cell(r, dt_c).value if dt_c else None
        if isinstance(v, str) and txt(v).upper() not in ("", "N/A", "NA", "-"):
            v = pd.to_datetime(v, errors="coerce", dayfirst=True)
        day = v.date().isoformat() if isinstance(v, dt.datetime) and not pd.isna(v) else None
        rows.append({"id": mid, "kind": kind, "status": status.title() or "Not stated", "date": day})
    return rows, f


# ------------------------------------------------------------------ encryption
def encrypt(payload, password):
    from cryptography.hazmat.primitives import hashes
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
    salt, iv = os.urandom(16), os.urandom(12)
    key = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=PBKDF2_ITER).derive(password.encode())
    ct = AESGCM(key).encrypt(iv, json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode(), None)
    b = lambda x: base64.b64encode(x).decode()
    return {"salt": b(salt), "iv": b(iv), "ct": b(ct), "it": PBKDF2_ITER}


def get_password():
    f = HERE / "password.local.txt"
    pw = os.environ.get("DASHBOARD_PASSWORD") or (f.read_text(encoding="utf-8").strip() if f.exists() else "")
    if not pw:
        sys.exit("No password found. Put it in Dashboard\\password.local.txt")
    return pw


def main():
    choices, acts = load_form()
    pre = pd.read_excel(PREFILL)
    sched, sched_file = load_schedule()
    frame, madrassas = {}, []
    for _, r in pre.iterrows():
        mid = txt(r["madrassa_id"]).upper()
        s = sched.get(mid, {"enr": None, "issue": "", "lessons": [{"d": None, "h": 0, "t": None}] * LESSONS})
        m = {"id": mid, "name": txt(r["madrassa_name"]), "cluster": txt(r["cluster"]),
             "district": txt(r["district"]).replace("Muzzafargarh", "Muzaffargarh"),
             "trainer": txt(r["trainer_name"]), "arm": code(r["treatment_code"]), "armLabel": txt(r["treatment"]),
             "enr": s["enr"], "issue": "" if s["issue"].lower() == "none" else s["issue"],
             "lessons": [[x["d"], x["h"], clock(x["t"])] for x in s["lessons"]]}
        frame[mid] = m
        madrassas.append(m)

    d, export_file = load_export()
    visits = build_visits(d, choices, acts, frame, sched) if len(d) else []

    progress, progress_file = load_progress()
    unknown = [p['id'] for p in progress if p['id'] not in frame]
    if unknown:
        print('WARNING: progress report IDs not in the sample list:', unknown)
    last_sub = None
    if len(d) and "submissiondate" in d.columns:
        t = pd.to_datetime(d["submissiondate"], errors="coerce").max()
        last_sub = None if pd.isna(t) else t.date().isoformat()
    now = dt.datetime.now()
    held_dates = [l[0] for m in madrassas for l in m["lessons"] if l[1] and l[0]]
    payload = {
        "meta": {"generated": now.strftime("%d %b %Y, %I:%M %p").lstrip("0"), "today": now.date().isoformat(),
                 "lastSubmission": last_sub, "lastHeld": max(held_dates, default=None),
                 "scheduleUpdated": dt.date.fromtimestamp(sched_file.stat().st_mtime).isoformat(),
                 "lessons": LESSONS,
                 "progressUpdated": dt.date.fromtimestamp(progress_file.stat().st_mtime).isoformat() if progress_file else None},
        "progress": progress,
        "madrassas": madrassas,
        "visits": visits,
        "activities": {k: [[a["from"], a["to"], a["label"]] for a in v] for k, v in acts.items()},
    }
    tpl = (HERE / "dashboard_template.html").read_text(encoding="utf-8")
    html = tpl.replace("__PAYLOAD__", json.dumps(encrypt(payload, get_password())))
    (HERE / "index.html").write_text(html, encoding="utf-8")

    held = sum(l[1] for m in madrassas for l in m["lessons"])
    print(f"Export   : {export_file.name if export_file else 'none'}  ({len(d)} submissions)")
    print(f"Schedule : {sched_file.name}")
    print(f"Progress : {progress_file.name if progress_file else 'none'}  ({len(progress)} madrassas)")
    print(f"Madrassas: {len(madrassas)} | classes held {held} of {len(madrassas) * LESSONS} "
          f"({held / (len(madrassas) * LESSONS):.1%}) | monitoring visits {len(visits)} "
          f"| visits with items to verify {sum(bool(v['flags']) for v in visits)}")
    print(f"index.html written ({len(html) // 1024} KB, encrypted)")


if __name__ == "__main__":
    main()
