import argparse
import json
import re
import sys
from datetime import date, datetime
from pathlib import Path

import openpyxl
import win32com.client

BASE = Path(__file__).resolve().parent
DEFAULT_ULAZ = BASE / "ulazni dokumenti"
DEFAULT_TEMPLATE = BASE / "ulazni dokumenti" / "Potvrda o korištenju godišnjeg odmora_TEMPLATE.doc"
DEFAULT_EMPLOYEES = BASE / "employees.json"
DEFAULT_OUT = BASE / "izlaz"

MONTHS = {
    "siječanj": 1, "sijecanj": 1, "veljača": 2, "veljaca": 2, "ožujak": 3, "ozujak": 3,
    "travanj": 4, "svibanj": 5, "lipanj": 6, "srpanj": 7, "kolovoz": 8,
    "rujan": 9, "listopad": 10, "studeni": 11, "prosinac": 12,
}


def norm(s: str) -> str:
    s = s.lower()
    repl = str.maketrans("čćžšđ", "cczsd")
    s = s.translate(repl)
    s = re.sub(r"[^a-z0-9 ]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def load_employees(path: Path):
    return json.loads(path.read_text(encoding="utf-8"))


def parse_month_year(ws) -> tuple[int, int]:
    for row in ws.iter_rows(min_row=1, max_row=10, max_col=40):
        for c in row:
            v = c.value
            if isinstance(v, str):
                m = re.search(r"ZA\s+([A-ZČĆŽŠĐ]+)\s+(\d{4})", v.upper())
                if m:
                    name = norm(m.group(1))
                    year = int(m.group(2))
                    if name in MONTHS:
                        return MONTHS[name], year
    raise ValueError("Ne mogu odrediti mjesec/godinu iz Excel zaglavlja (T2).")


def find_header(ws):
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=15), 1):
        vals = [c.value for c in row]
        if "Datum" in vals and "GO" in vals:
            colmap = {}
            for idx, c in enumerate(row, 1):
                if c.value:
                    colmap[str(c.value).strip()] = idx
            return i, colmap
    raise ValueError("Nema zaglavlja s 'Datum' i 'GO'.")


def parse_shared_go_dates(org: dict) -> set:
    raw = org.get("zajednicki_go_datumi", [])
    if isinstance(raw, str):
        raw = [raw]
    dates = set()
    for value in raw:
        if not isinstance(value, str):
            continue
        try:
            parsed = datetime.strptime(value.strip(), "%d.%m.%Y.").date()
            dates.add(parsed)
        except ValueError:
            print(f"UPOZORENJE: neispravan datum zajedničkog godišnjeg odmora: {value}")
    return dates


def extract_go_days(xlsx: Path, shared_go_dates: set | None = None):
    shared_go_dates = shared_go_dates or set()
    wb = openpyxl.load_workbook(xlsx, data_only=True)
    result = []
    for sname in wb.sheetnames:
        ws = wb[sname]
        hdr_row, colmap = find_header(ws)
        go_col = colmap.get("GO")
        date_col = colmap.get("Datum")
        if not go_col or not date_col:
            continue
        name = None
        for r in range(hdr_row - 1, 0, -1):
            v = ws.cell(row=r, column=2).value
            if isinstance(v, str) and "(" in v:
                name = v.strip()
                break
        if not name:
            continue
        month, year = parse_month_year(ws)
        days = []
        for row in ws.iter_rows(min_row=hdr_row + 1, max_row=ws.max_row):
            d = row[date_col - 1].value
            go = row[go_col - 1].value
            if isinstance(d, str) and d.strip().upper() == "UKUPNO":
                continue
            if go is None or str(go).strip() == "":
                continue
            try:
                go_val = float(go)
            except Exception:
                continue
            # realni GO dan je obično 7/8h (eventualno manje za pola dana); preskoči sumarne/indeksne retke
            if go_val <= 0 or go_val > 10:
                continue
            day_num = None
            if isinstance(d, (int, float)) and 1 <= int(d) <= 31:
                day_num = int(d)
            elif isinstance(d, str) and d.strip().isdigit() and 1 <= int(d.strip()) <= 31:
                day_num = int(d.strip())
            if day_num is None:
                continue
            days.append(day_num)
        all_days = sorted(set(days))
        excluded = sorted(
            d for d in all_days
            if date(year, month, d) in shared_go_dates
        )
        personal_days = [d for d in all_days if d not in excluded]
        result.append({
            "sheet": sname,
            "name_raw": name,
            "month": month,
            "year": year,
            "days": personal_days,
            "zajednicki_go_dani": excluded,
        })
    return result


def _levenshtein(a: str, b: str) -> int:
    if a == b:
        return 0
    if not a or not b:
        return len(a) or len(b)
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1]


def match_employee(name_raw: str, employees: list):
    base = name_raw.split("(")[0].strip()
    nbase = norm(base)
    for e in employees:
        names_to_try = [e["ime"]] + e.get("aliases", [])
        for cand in names_to_try:
            ne = norm(cand)
            if ne == nbase or ne in nbase or nbase in ne:
                return e
            n_parts, b_parts = ne.split(), nbase.split()
            if len(n_parts) == len(b_parts) and len(n_parts) >= 2:
                if n_parts[0] == b_parts[0] and _levenshtein(n_parts[-1], b_parts[-1]) <= 2:
                    return e
    return None


def get_units(data: dict) -> list:
    # podrži novi (jedinice) i stari (employees) format
    if "jedinice" in data:
        return data["jedinice"]
    return [{"id": "default", "naziv": "Proizvodni odjel", "jedinica_tekst": "Proizvodnom odjelu", "employees": data.get("employees", [])}]


def pick_unit_interactive(units: list) -> dict:
    print("\nOdaberi radnu jedinicu / odjel:")
    for i, u in enumerate(units, 1):
        n = len(u.get("employees", []))
        print(f"  {i}) {u['naziv']} ({n} djelatnika)")
    while True:
        raw = input("Broj: ").strip()
        if raw.isdigit() and 1 <= int(raw) <= len(units):
            return units[int(raw) - 1]
        print("Neispravan odabir.")


def fmt_date(d: date) -> str:
    return f"{d.day:02d}.{d.month:02d}.{d.year:04d}."


def fmt_razdoblje(days: list[int], month: int, year: int) -> str:
    if not days:
        return ""
    ranges = []
    start = prev = days[0]
    for d in days[1:]:
        if d == prev + 1:
            prev = d
        else:
            ranges.append((start, prev))
            start = prev = d
    ranges.append((start, prev))
    parts = []
    for a, b in ranges:
        da = f"{a:02d}.{month:02d}.{year:04d}."
        db = f"{b:02d}.{month:02d}.{year:04d}."
        parts.append(da if a == b else f"{da} do {db}")
    if len(parts) == 1:
        return parts[0]
    return ", ".join(parts[:-1]) + " i " + parts[-1]


def gender_word(spol: str, m: str, f: str) -> str:
    return f if (spol or "").upper() == "F" else m


def build_replacements(emp: dict, org: dict, unit: dict, days: list[int], month: int, year: int, issue_date: date):
    spol = emp.get("spol", "M")
    zaposlen = gender_word(spol, "zaposlen", "zaposlena")
    radnik_rijec = gender_word(spol, "radnik", "radnica")
    uvod = gender_word(spol, "Radniku", "Radnici")
    urbroj_potvrde = unit.get(
        "urbroj_potvrde_prefiks",
        org.get("urbroj_potvrde_prefiks", "10-00-01/01-26-"),
    )
    jedinica = unit.get("jedinica_tekst") or org.get("jedinica", "Proizvodnom odjelu")
    broj_dana = len(days)
    dana_txt = "dan" if broj_dana == 1 else "dana"
    rj = emp["rjesenje"]
    return {
        "UR.BROJ: 10-00-01/01-26-": f"UR.BROJ: {urbroj_potvrde}",
        "Ur.broj: 10-00-01/01-26-": f"UR.BROJ: {urbroj_potvrde}",
        "radnik/ca ______________________, OIB: _______________": f"{radnik_rijec} {emp['ime']}, OIB: {emp['oib']}",
        "na radnom mjestu ____________________________________": f"na radnom mjestu {emp['radno_mjesto']}",
        "zaposlena u HRVATSKIM ŠUMAMA d.o.o. Zagreb, na radnom mjestu ____________________________________,": f"{zaposlen} u HRVATSKIM ŠUMAMA d.o.o. Zagreb, u {jedinica}, na radnom mjestu {emp['radno_mjesto']},",
        "za ________. godinu": f"za {year}. godinu",
        "KLASA:_________________, UR.BROJ:____________________ od dana _______________ godine.": f"KLASA:{rj['klasa']}, UR.BROJ:{rj['urbroj']} od dana {rj['datum']} godine.",
        "KLASA:_________________, URBROJ:____________________ od dana _______________ godine.": f"KLASA:{rj['klasa']}, UR.BROJ:{rj['urbroj']} od dana {rj['datum']} godine.",
        "odobrava se korištenje ______ dana godišnjeg odmora u razdoblju ______________________________ godine.": f"odobrava se korištenje {broj_dana} {dana_txt} godišnjeg odmora u razdoblju {fmt_razdoblje(days, month, year)} godine.",
        "U Ogulinu __________________godine.": f"U Ogulinu {fmt_date(issue_date)} godine.",
        "Radnici, sukladno": f"{uvod}, sukladno",
    }


def replace_in_doc(doc, replacements: dict):
    # Word COM Find.Execute zna vratiti True a ne zamijeniti tekst (split runovi/encoding),
    # pa radimo zamjenu direktno na Range.Text po paragrafima.
    def replace_in_paragraphs(paragraphs):
        for para in paragraphs:
            txt = para.Range.Text
            body = txt.rstrip("\r\x07")
            tail = txt[len(body):]
            new_body = body
            for old, new in replacements.items():
                if old in new_body:
                    new_body = new_body.replace(old, new)
            if new_body != body:
                para.Range.Text = new_body + tail

    replace_in_paragraphs(doc.Paragraphs)
    for sec in doc.Sections:
        for idx in (1, 2, 3):
            try:
                replace_in_paragraphs(sec.Headers(idx).Range.Paragraphs)
            except Exception:
                pass
            try:
                replace_in_paragraphs(sec.Footers(idx).Range.Paragraphs)
            except Exception:
                pass


def generate_one(template: Path, out_path: Path, replacements: dict):
    word = None
    doc = None
    try:
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        doc = word.Documents.Open(str(template))
        replace_in_doc(doc, replacements)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        pdf_path = out_path.with_suffix(".pdf")
        # ExportAsFixedFormat: 17 = wdExportFormatPDF (Office 2007+ uz PDF add-in, 2010+ ugrađeno)
        try:
            doc.ExportAsFixedFormat(str(pdf_path), 17)
        except Exception:
            # fallback za starije/različite instalacije
            doc.SaveAs2(str(pdf_path), FileFormat=17)
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
    return out_path.with_suffix(".pdf")


def pick_month_interactive() -> int:
    while True:
        raw = input("Za koji mjesec želiš napraviti potvrde? (1-12): ").strip()
        if raw.isdigit() and 1 <= int(raw) <= 12:
            return int(raw)
        print("Unesi broj mjeseca 1-12.")


def resolve_xlsx_for_month(month: int, ulaz_dir: Path) -> Path:
    month_dir = ulaz_dir / str(month)
    candidates = []
    if month_dir.exists():
        candidates = sorted(month_dir.glob("*.xlsx"))
    if not candidates:
        # fallback: any xlsx in ulaz whose name starts with month prefix like 11_
        candidates = sorted(ulaz_dir.glob(f"{month:02d}*.xlsx")) + sorted(ulaz_dir.glob(f"{month}_*.xlsx"))
    if not candidates:
        print(f"Nema Excel evidencije za mjesec {month}.")
        print('Odi u Šihtaricu i listu "Djelatnik - sa intervalima rada" (.xlsx) spremi u folder:')
        print(f"  ulazni dokumenti\\{month}\\")
        print(f"(puna putanja: {month_dir})")
        sys.exit(1)
    if len(candidates) == 1:
        return candidates[0]
    print("Pronađeno više Excel datoteka, odaberi:")
    for i, c in enumerate(candidates, 1):
        print(f"  {i}) {c.name}")
    while True:
        raw = input("Broj: ").strip()
        if raw.isdigit() and 1 <= int(raw) <= len(candidates):
            return candidates[int(raw) - 1]
        print("Neispravan odabir.")


def main():
    ap = argparse.ArgumentParser(description="Generiraj potvrde o GO iz Excel evidencije.")
    ap.add_argument("--jedinica", default=None, help="Naziv ili redni broj radne jedinice/odjela")
    ap.add_argument("--mjesec", type=int, default=None, help="Mjesec (1-12). Ako nije zadan, pita interaktivno.")
    ap.add_argument("--xlsx", default=None, help="Putanja do Excel evidencije (override)")
    ap.add_argument("--template", default=str(DEFAULT_TEMPLATE), help="DOCX predložak")
    ap.add_argument("--employees", default=str(DEFAULT_EMPLOYEES), help="employees.json")
    ap.add_argument("--out", default=str(DEFAULT_OUT), help="Izlazni folder (bazni)")
    ap.add_argument("--date", default=None, help="Datum izdavanja DD.MM.YYYY. (default: danas)")
    ap.add_argument("--only", default=None, help="Generiraj samo za djelatnika (dio imena)")
    args = ap.parse_args()

    ulaz_dir = DEFAULT_ULAZ
    template = Path(args.template)
    employees_path = Path(args.employees)
    out_base = Path(args.out)

    for p in (template, employees_path):
        if not p.exists():
            print(f"GREŠKA: ne postoji: {p}", file=sys.stderr)
            sys.exit(2)

    data = load_employees(employees_path)
    org = data.get("organizacija", {})
    units = get_units(data)

    unit = None
    if args.jedinica:
        sel = args.jedinica.strip()
        if sel.isdigit() and 1 <= int(sel) <= len(units):
            unit = units[int(sel) - 1]
        else:
            for u in units:
                if norm(sel) in norm(u["naziv"]) or norm(sel) == norm(u["id"]):
                    unit = u
                    break
        if unit is None:
            print(f"GREŠKA: nepoznata jedinica '{args.jedinica}'", file=sys.stderr)
            sys.exit(2)
    else:
        unit = pick_unit_interactive(units)

    employees = unit.get("employees", [])
    if not employees:
        print(f"UPOZORENJE: jedinica '{unit['naziv']}' nema upisanih djelatnika u employees.json.")
        print("Dodaj djelatnike pa pokreni ponovno.")
        sys.exit(1)

    month = args.mjesec
    if args.xlsx:
        xlsx = Path(args.xlsx)
        if month is None:
            m = re.match(r"(\d{1,2})[_\-]", xlsx.name)
            month = int(m.group(1)) if m else None
    else:
        if month is None:
            month = pick_month_interactive()
        xlsx = resolve_xlsx_for_month(month, ulaz_dir)

    if not xlsx.exists():
        print(f"GREŠKA: ne postoji: {xlsx}", file=sys.stderr)
        sys.exit(2)

    issue_date = datetime.strptime(args.date, "%d.%m.%Y.").date() if args.date else date.today()

    shared_go_dates = parse_shared_go_dates(org)
    records = extract_go_days(xlsx, shared_go_dates)
    if not records:
        print("Nema zapisa u Excelu.")
        sys.exit(1)

    out_month = month or records[0]["month"]
    out_dir = out_base / str(out_month) / unit.get("id", "jedinica")
    out_dir.mkdir(parents=True, exist_ok=True)

    # pripremi poslove (da znamo ukupno za prikaz napretka)
    jobs = []
    skipped = []
    for rec in records:
        emp = match_employee(rec["name_raw"], employees)
        if not emp:
            skipped.append((rec["name_raw"], f"nema u employees.json za '{unit['naziv']}'"))
            continue
        if args.only and norm(args.only) not in norm(emp["ime"]):
            continue
        if not rec["days"]:
            if rec.get("zajednicki_go_dani"):
                skipped.append((emp["ime"], "samo zajednički GO dani; isključeni iz potvrde"))
            else:
                skipped.append((emp["ime"], "nema GO dana"))
            continue
        jobs.append((emp, rec))

    total = len(jobs)
    generated = []
    for i, (emp, rec) in enumerate(jobs, 1):
        repl = build_replacements(emp, org, unit, rec["days"], rec["month"], rec["year"], issue_date)
        safe = re.sub(r"[^\wčćžšđČĆŽŠĐ' -]+", "", emp["ime"], flags=re.UNICODE).strip().replace(" ", "_")
        fname = f"Potvrda_GO_{safe}_{rec['year']}-{rec['month']:02d}_{len(rec['days'])}d.pdf"
        out_path = out_dir / fname
        pct = int(i * 100 / total) if total else 100
        print(f"[{i}/{total} {pct:3d}%] Generiram: {emp['ime']} ...", end=" ", flush=True)
        generate_one(template, out_path, repl)
        _d = len(rec["days"]); _dt = "dan" if _d == 1 else "dana"
        print(f"OK ({_d} {_dt}, {fmt_razdoblje(rec['days'],rec['month'],rec['year'])})")
        generated.append(out_path)

    if not generated:
        print("Nije generirana nijedna potvrda.")
    else:
        print(f"\nGenerirano: {len(generated)} potvrda u: {out_dir}")
    if skipped:
        print("Preskočeno:")
        for n, why in skipped:
            print(f" - {n}: {why}")


if __name__ == "__main__":
    main()
