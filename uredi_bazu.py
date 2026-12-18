import json
import os
import re
from datetime import datetime
from pathlib import Path

BASE = Path(__file__).resolve().parent
EMP_FILE = BASE / "employees.json"


def load():
    return json.loads(EMP_FILE.read_text(encoding="utf-8"))


def save(data):
    EMP_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def norm(s):
    s = (s or "").lower()
    t = str.maketrans("čćžšđ", "cczsd")
    s = s.translate(t)
    s = re.sub(r"[^a-z0-9 ]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def pick(options, prompt):
    for i, o in enumerate(options, 1):
        print(f"  {i}) {o}")
    while True:
        r = input(prompt).strip()
        if r.isdigit() and 1 <= int(r) <= len(options):
            return int(r) - 1
        print("Neispravan odabir.")


def ask(label, default=""):
    suf = f" [{default}]" if default else ""
    v = input(f"{label}{suf}: ").strip()
    return v if v else default


def edit_shared_go_dates(org):
    dates = org.setdefault("zajednicki_go_datumi", [])
    while True:
        print("\nZajednički GO datumi:")
        if not dates:
            print("  (popis je prazni)")
        else:
            for i, value in enumerate(dates, 1):
                print(f"  {i}) {value}")
        print("  1) Dodaj datum")
        print("  2) Ukloni datum")
        print("  3) Povratak")
        choice = input("Odabir: ").strip()
        if choice == "1":
            value = ask("Datum DD.MM.GGGG.", "")
            if not value:
                continue
            try:
                datetime.strptime(value, "%d.%m.%Y.")
            except ValueError:
                print("Neispravan datum. Koristi format DD.MM.GGGG.")
                continue
            if value not in dates:
                dates.append(value)
                dates.sort(key=lambda s: datetime.strptime(s, "%d.%m.%Y."))
                print("Dodano.")
            else:
                print("Datum već postoji.")
        elif choice == "2":
            if not dates:
                print("Nema datuma za ukloniti.")
                continue
            idx = ask("Redni broj datuma", "")
            if idx.isdigit() and 1 <= int(idx) <= len(dates):
                print(f"Uklonjeno: {dates.pop(int(idx) - 1)}")
            else:
                print("Neispravan odabir.")
        elif choice == "3":
            return
        else:
            print("Neispravan odabir.")


def edit_unit_urbroj(unit):
    print(f"\nUR.BROJ prefiks za {unit['naziv']}")
    current = unit.get("urbroj_potvrde_prefiks", "")
    value = ask("UR.BROJ prefiks potvrde", current)
    unit["urbroj_potvrde_prefiks"] = value
    print("Ažurirano.")


def edit_employee(emp, default_klasa, default_datum):
    print(f"\n--- Uređivanje: {emp.get('ime','(novi)')} ---")
    emp["ime"] = ask("Ime i prezime", emp.get("ime", ""))
    emp["id"] = emp.get("id") or norm(emp["ime"]).replace(" ", "-")
    emp["oib"] = ask("OIB (11 znamenki, prazno=preskoči)", emp.get("oib", ""))
    spol = ask("Spol (M/F)", emp.get("spol", "M")).upper()
    emp["spol"] = "F" if spol == "F" else "M"
    emp["radno_mjesto"] = ask("Radno mjesto", emp.get("radno_mjesto", ""))
    rj = emp.get("rjesenje") or {}
    rj["klasa"] = ask("Rješenje KLASA", rj.get("klasa", default_klasa))
    rj["urbroj"] = ask("Rješenje URBROJ (npr. 10-00-08/02-26-128)", rj.get("urbroj", ""))
    rj["datum"] = ask("Rješenje datum", rj.get("datum", default_datum))
    emp["rjesenje"] = rj
    emp["aktivan"] = True
    return emp


def main():
    data = load()
    org = data.get("organizacija", {})
    units = data.get("jedinice", [])
    if not units:
        print("Nema jedinica u employees.json.")
        return

    print("=== Uređivanje baze djelatnika (employees.json) ===")
    print("Odaberi radnu jedinicu / odjel:")
    labels = [f"{u['naziv']} ({len(u.get('employees',[]))} djelatnika)" for u in units]
    ui = pick(labels, "Broj: ")
    unit = units[ui]
    emps = unit.setdefault("employees", [])

    default_klasa = org.get("klasa_potvrde_prefiks", "OG/26-01/133")
    default_datum = "25.02.2026."

    while True:
        print(f"\nJedinica: {unit['naziv']} | djelatnika: {len(emps)}")
        print("  1) Dodaj novog djelatnika")
        print("  2) Uredi postojećeg djelatnika")
        print("  3) Ispiši popis")
        print("  4) Uredi UR.BROJ prefiks jedinice")
        print("  5) Uredi zajedničke GO datume")
        print("  6) Spremi i izađi")
        print("  7) Izađi bez spremanja")
        choice = input("Odabir: ").strip()

        if choice == "1":
            emp = edit_employee({"rjesenje": {}}, default_klasa, default_datum)
            emps.append(emp)
            print("Dodano.")
        elif choice == "2":
            if not emps:
                print("Nema djelatnika.")
                continue
            q = input("Traži (dio imena, Enter=pokaži sve): ").strip()
            matches = [(i, e) for i, e in enumerate(emps) if not q or norm(q) in norm(e.get("ime", ""))]
            if not matches:
                print("Nema rezultata.")
                continue
            for k, (i, e) in enumerate(matches, 1):
                oib = e.get("oib") or "(nema OIB)"
                print(f"  {k}) {e.get('ime')} | {e.get('radno_mjesto','')} | {oib}")
            sel = input("Broj (Enter=odustani): ").strip()
            if not sel:
                continue
            if sel.isdigit() and 1 <= int(sel) <= len(matches):
                idx = matches[int(sel) - 1][0]
                emps[idx] = edit_employee(emps[idx], default_klasa, default_datum)
                print("Ažurirano.")
            else:
                print("Neispravan odabir.")
        elif choice == "3":
            for e in emps:
                rj = e.get("rjesenje", {})
                print(f"- {e.get('ime','')} | OIB:{e.get('oib') or '---'} | {e.get('radno_mjesto','')} | {rj.get('urbroj','')} | {rj.get('datum','')}")
        elif choice == "4":
            edit_unit_urbroj(unit)
        elif choice == "5":
            edit_shared_go_dates(org)
        elif choice == "6":
            save(data)
            print(f"Spremljeno: {EMP_FILE}")
            break
        elif choice == "7":
            print("Nije spremljeno.")
            break
        else:
            print("Neispravan odabir.")


if __name__ == "__main__":
    main()
