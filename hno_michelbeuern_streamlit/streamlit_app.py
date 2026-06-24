from __future__ import annotations

from datetime import datetime, date, timedelta, time
from pathlib import Path
import sqlite3
import threading
from typing import Any

import pandas as pd
import streamlit as st
from openpyxl import load_workbook

try:
    from streamlit_autorefresh import st_autorefresh
except Exception:  # App läuft auch ohne Auto-Refresh-Paket.
    st_autorefresh = None

# -----------------------------------------------------------------------------
# Konfiguration
# -----------------------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "hno_michelbeuern.sqlite3"
EXCEL_PATH = BASE_DIR / "data" / "HNO_Michelbeuern_Wien_100_Patienten_Demo.xlsx"
HOSPITAL_NAME = "AKH Wien / Michelbeuern"
HOSPITAL_ADDRESS = "Währinger Gürtel 18–20, 1090 Wien"

# Verhindert Doppelbuchungen, wenn mehrere Browser gleichzeitig klicken.
DB_LOCK = threading.Lock()

STATUS_LABELS = {
    "pending": "wartet auf Bestätigung",
    "confirmed": "bestätigt",
    "free": "frei",
    "pending_offer": "Terminaufforderung offen",
    "cancelled": "storniert",
}

# -----------------------------------------------------------------------------
# Datenbank-Helfer
# -----------------------------------------------------------------------------
def db_connect() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH, detect_types=sqlite3.PARSE_DECLTYPES, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    conn.execute("PRAGMA journal_mode = WAL")
    return conn


def now_iso() -> str:
    return datetime.now().replace(microsecond=0).isoformat(sep=" ")


def excel_serial_to_datetime(value: int | float) -> datetime:
    """Konvertiert Excel-Seriennummern in Python-datetime.

    Manche XLSX-Dateien liefern Datums-/Terminwerte nicht als datetime,
    sondern als Zahl, z. B. 46198.333333 für 25.06.2026 08:00.
    Excel nutzt im Standard-Datumssystem den 30.12.1899 als Basis.
    """
    return datetime(1899, 12, 30) + timedelta(days=float(value))


def parse_datetime_text(value: str) -> datetime:
    cleaned = value.strip().replace("Z", "")
    if not cleaned:
        raise ValueError("Leerer Terminwert")

    # Häufige Formate aus Excel/CSV und deutschsprachiger Eingabe.
    for fmt in (
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%Y-%m-%d",
        "%d.%m.%Y %H:%M:%S",
        "%d.%m.%Y %H:%M",
        "%d.%m.%Y",
    ):
        try:
            parsed = datetime.strptime(cleaned, fmt)
            if fmt in ("%Y-%m-%d", "%d.%m.%Y"):
                return datetime.combine(parsed.date(), time(8, 0))
            return parsed
        except ValueError:
            pass

    # Fallback für ISO-Strings wie 2026-06-25T08:00:00.
    return datetime.fromisoformat(cleaned)


def date_from_excel(value: Any) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)):
        return excel_serial_to_datetime(value).date()
    if isinstance(value, str):
        return parse_datetime_text(value).date()
    raise ValueError(f"Ungültiges Datum: {value!r}")


def datetime_from_excel(value: Any) -> datetime:
    if isinstance(value, datetime):
        return value.replace(tzinfo=None)
    if isinstance(value, date):
        return datetime.combine(value, time(8, 0))
    if isinstance(value, (int, float)):
        return excel_serial_to_datetime(value)
    if isinstance(value, str):
        return parse_datetime_text(value)
    raise ValueError(f"Ungültiger Terminwert: {value!r}")


def create_schema(conn: sqlite3.Connection) -> None:
    conn.executescript(
        """
        CREATE TABLE IF NOT EXISTS patients (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            patient_code TEXT UNIQUE NOT NULL,
            svnr TEXT NOT NULL,
            name TEXT NOT NULL,
            dob TEXT NOT NULL,
            age INTEGER NOT NULL,
            sex TEXT NOT NULL,
            phone TEXT NOT NULL,
            email TEXT NOT NULL,
            insurance_type TEXT NOT NULL,
            insurer TEXT NOT NULL,
            ecard_status TEXT NOT NULL,
            diagnosis TEXT NOT NULL,
            urgency INTEGER NOT NULL,
            severity_text TEXT NOT NULL,
            street_address TEXT NOT NULL,
            zip_code TEXT NOT NULL,
            district_name TEXT NOT NULL,
            district_number INTEGER NOT NULL,
            distance_km REAL NOT NULL,
            preferred_contact TEXT NOT NULL,
            current_slot_id INTEGER,
            appointment_status TEXT NOT NULL DEFAULT 'pending',
            updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY(current_slot_id) REFERENCES slots(id)
        );

        CREATE TABLE IF NOT EXISTS slots (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            start_datetime TEXT UNIQUE NOT NULL,
            duration_min INTEGER NOT NULL,
            status TEXT NOT NULL DEFAULT 'free',
            patient_id INTEGER,
            updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY(patient_id) REFERENCES patients(id)
        );

        CREATE TABLE IF NOT EXISTS offers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            patient_id INTEGER NOT NULL,
            slot_id INTEGER NOT NULL,
            previous_slot_id INTEGER,
            status TEXT NOT NULL DEFAULT 'pending',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
            source_note TEXT,
            FOREIGN KEY(patient_id) REFERENCES patients(id),
            FOREIGN KEY(slot_id) REFERENCES slots(id),
            FOREIGN KEY(previous_slot_id) REFERENCES slots(id)
        );

        CREATE TABLE IF NOT EXISTS audit_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
            patient_id INTEGER,
            action TEXT NOT NULL,
            details TEXT
        );

        CREATE TABLE IF NOT EXISTS meta (
            key TEXT PRIMARY KEY,
            value TEXT NOT NULL
        );
        """
    )


def set_version(conn: sqlite3.Connection) -> None:
    conn.execute(
        "INSERT INTO meta(key, value) VALUES('version', ?) "
        "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
        (now_iso(),),
    )


def get_version(conn: sqlite3.Connection) -> str:
    row = conn.execute("SELECT value FROM meta WHERE key='version'").fetchone()
    return row["value"] if row else ""


def generate_more_free_slots(conn: sqlite3.Connection, minimum_free: int = 25) -> None:
    """Erzeugt bei Bedarf zusätzliche freie Demo-Slots nach dem letzten bekannten Termin."""
    free_count = conn.execute("SELECT COUNT(*) AS c FROM slots WHERE status='free'").fetchone()["c"]
    if free_count >= minimum_free:
        return

    last_row = conn.execute("SELECT MAX(start_datetime) AS last_dt FROM slots").fetchone()
    if last_row and last_row["last_dt"]:
        start_date = datetime.fromisoformat(last_row["last_dt"]).date() + timedelta(days=1)
    else:
        start_date = date.today() + timedelta(days=1)

    new_slots: list[tuple[str, int, str, None]] = []
    d = start_date
    target = minimum_free - free_count + 20
    while len(new_slots) < target:
        if d.weekday() < 5:  # Montag bis Freitag
            current = datetime.combine(d, time(8, 0))
            end = datetime.combine(d, time(15, 40))
            while current <= end and len(new_slots) < target:
                new_slots.append((current.isoformat(sep=" "), 20, "free", None))
                current += timedelta(minutes=20)
        d += timedelta(days=1)

    conn.executemany(
        "INSERT OR IGNORE INTO slots(start_datetime, duration_min, status, patient_id) VALUES(?,?,?,?)",
        new_slots,
    )


def seed_from_excel(conn: sqlite3.Connection) -> None:
    if not EXCEL_PATH.exists():
        raise FileNotFoundError(f"Excel-Datei fehlt: {EXCEL_PATH}")

    wb = load_workbook(EXCEL_PATH, data_only=True)
    sheet = wb["patients"]
    headers = [cell.value for cell in sheet[1]]
    index = {name: i for i, name in enumerate(headers)}

    required = [
        "patient_id", "svnr_fake", "name", "geburtsdatum", "alter", "geschlecht",
        "telefon_demo", "email_demo", "versicherungsart", "versicherungstraeger",
        "ecard_status", "hno_diagnose", "dringlichkeit_1_10", "erkrankungsgrad",
        "adresse", "plz", "bezirk", "bezirk_nummer", "entfernung_zum_akh_km",
        "kontaktpraeferenz", "aktueller_termin", "dauer_min",
    ]
    missing = [col for col in required if col not in index]
    if missing:
        raise ValueError("Im Excel-Sheet fehlen Spalten: " + ", ".join(missing))

    rows = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if row and row[index["patient_id"]]:
            rows.append(row)

    if not rows:
        raise ValueError("Keine Patient:innen im Excel-Sheet gefunden.")

    # Demo-Termine werden automatisch in die Zukunft verschoben, falls die Excel-Daten alt sind.
    first_dt = min(datetime_from_excel(row[index["aktueller_termin"]]) for row in rows)
    shift_days = 0
    if first_dt.date() <= date.today():
        shift_days = (date.today() + timedelta(days=1) - first_dt.date()).days

    for row in rows:
        appointment_dt = datetime_from_excel(row[index["aktueller_termin"]]) + timedelta(days=shift_days)
        duration = int(row[index["dauer_min"]] or 20)

        slot_cur = conn.execute(
            """
            INSERT INTO slots(start_datetime, duration_min, status, patient_id)
            VALUES(?, ?, 'pending', NULL)
            """,
            (appointment_dt.isoformat(sep=" "), duration),
        )
        slot_id = slot_cur.lastrowid

        patient_cur = conn.execute(
            """
            INSERT INTO patients(
                patient_code, svnr, name, dob, age, sex, phone, email,
                insurance_type, insurer, ecard_status, diagnosis, urgency, severity_text,
                street_address, zip_code, district_name, district_number, distance_km,
                preferred_contact, current_slot_id, appointment_status
            )
            VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """,
            (
                row[index["patient_id"]],
                str(row[index["svnr_fake"]]),
                row[index["name"]],
                date_from_excel(row[index["geburtsdatum"]]).isoformat(),
                int(row[index["alter"]]),
                row[index["geschlecht"]],
                row[index["telefon_demo"]],
                row[index["email_demo"]],
                row[index["versicherungsart"]],
                row[index["versicherungstraeger"]],
                row[index["ecard_status"]],
                row[index["hno_diagnose"]],
                int(row[index["dringlichkeit_1_10"]]),
                row[index["erkrankungsgrad"]],
                row[index["adresse"]],
                str(row[index["plz"]]),
                row[index["bezirk"]],
                int(row[index["bezirk_nummer"]]),
                float(row[index["entfernung_zum_akh_km"]]),
                row[index["kontaktpraeferenz"]],
                slot_id,
                "pending",
            ),
        )
        patient_id = patient_cur.lastrowid
        conn.execute(
            "UPDATE slots SET patient_id=?, updated_at=? WHERE id=?",
            (patient_id, now_iso(), slot_id),
        )

    generate_more_free_slots(conn, minimum_free=35)
    conn.execute(
        "INSERT INTO audit_log(action, details) VALUES('seed', 'Synthetische Patient:innen aus Excel geladen')"
    )
    set_version(conn)


def init_db() -> None:
    with DB_LOCK:
        conn = db_connect()
        try:
            create_schema(conn)
            count = conn.execute("SELECT COUNT(*) AS c FROM patients").fetchone()["c"]
            if count == 0:
                seed_from_excel(conn)
            conn.commit()
        finally:
            conn.close()


def reset_db() -> None:
    with DB_LOCK:
        for path in [DB_PATH, Path(str(DB_PATH) + "-wal"), Path(str(DB_PATH) + "-shm")]:
            if path.exists():
                path.unlink()
        init_db()


def days_until(dt_text: str | None) -> int | None:
    if not dt_text:
        return None
    dt = datetime.fromisoformat(dt_text)
    return (dt.date() - date.today()).days


def days_text(dt_text: str | None) -> str:
    days = days_until(dt_text)
    if days is None:
        return "-"
    if days == 0:
        return "heute"
    if days == 1:
        return "morgen"
    if days > 1:
        return f"in {days} Tagen"
    return f"vor {abs(days)} Tagen"


def fmt_dt(dt_text: str | None) -> str:
    if not dt_text:
        return "-"
    dt = datetime.fromisoformat(dt_text)
    return dt.strftime("%d.%m.%Y, %H:%M")


def write_audit(conn: sqlite3.Connection, patient_id: int | None, action: str, details: str = "") -> None:
    conn.execute(
        "INSERT INTO audit_log(patient_id, action, details) VALUES(?,?,?)",
        (patient_id, action, details),
    )


def patient_current_view(conn: sqlite3.Connection, patient_id: int) -> sqlite3.Row | None:
    return conn.execute(
        """
        SELECT
            p.*,
            s.start_datetime AS current_start,
            s.duration_min AS current_duration,
            s.status AS slot_status
        FROM patients p
        LEFT JOIN slots s ON p.current_slot_id = s.id
        WHERE p.id = ?
        """,
        (patient_id,),
    ).fetchone()


def pending_offer_for_patient(conn: sqlite3.Connection, patient_id: int) -> sqlite3.Row | None:
    return conn.execute(
        """
        SELECT
            o.*,
            s.start_datetime AS offer_start,
            s.duration_min AS offer_duration
        FROM offers o
        JOIN slots s ON s.id = o.slot_id
        WHERE o.patient_id=? AND o.status='pending'
        ORDER BY datetime(o.created_at) DESC
        LIMIT 1
        """,
        (patient_id,),
    ).fetchone()


def get_free_slots(conn: sqlite3.Connection, limit: int = 40) -> list[sqlite3.Row]:
    generate_more_free_slots(conn, minimum_free=25)
    conn.commit()
    return conn.execute(
        """
        SELECT id, start_datetime, duration_min
        FROM slots
        WHERE status='free' AND datetime(start_datetime) > datetime('now', '-1 hour')
        ORDER BY datetime(start_datetime)
        LIMIT ?
        """,
        (limit,),
    ).fetchall()


def offer_open_slot(
    conn: sqlite3.Connection,
    slot_id: int,
    exclude_patient_id: int | None = None,
) -> sqlite3.Row | None:
    """
    Sucht die passendste Person für einen frei gewordenen Slot.
    Sortierung:
    1. höhere Dringlichkeit
    2. geringere Entfernung zu Michelbeuern
    3. früherer bestehender Termin
    """
    slot = conn.execute("SELECT * FROM slots WHERE id=?", (slot_id,)).fetchone()
    if not slot or slot["status"] != "free":
        return None

    params: list[Any] = [slot["start_datetime"]]
    exclude_sql = ""
    if exclude_patient_id is not None:
        exclude_sql = "AND p.id <> ?"
        params.append(exclude_patient_id)
    params.append(slot_id)

    candidate = conn.execute(
        f"""
        SELECT
            p.*,
            s.start_datetime AS current_start
        FROM patients p
        JOIN slots s ON s.id = p.current_slot_id
        WHERE datetime(s.start_datetime) > datetime(?)
          {exclude_sql}
          AND NOT EXISTS (
              SELECT 1 FROM offers o
              WHERE o.patient_id = p.id AND o.status='pending'
          )
          AND NOT EXISTS (
              SELECT 1 FROM offers o
              WHERE o.slot_id = ? AND o.patient_id = p.id AND o.status IN ('declined', 'accepted')
          )
        ORDER BY p.urgency DESC, p.distance_km ASC, datetime(s.start_datetime) ASC
        LIMIT 1
        """,
        tuple(params),
    ).fetchone()

    if not candidate:
        return None

    conn.execute(
        "UPDATE slots SET status='pending_offer', patient_id=?, updated_at=? WHERE id=?",
        (candidate["id"], now_iso(), slot_id),
    )
    conn.execute(
        """
        INSERT INTO offers(patient_id, slot_id, previous_slot_id, status, source_note)
        VALUES(?, ?, ?, 'pending', ?)
        """,
        (
            candidate["id"],
            slot_id,
            candidate["current_slot_id"],
            "Automatisches Angebot: Nähe zu Michelbeuern + Dringlichkeit + späterer bestehender Termin",
        ),
    )
    write_audit(
        conn,
        candidate["id"],
        "offer_created",
        f"Freier Slot {slot_id} wurde als Terminaufforderung angeboten.",
    )
    set_version(conn)
    return candidate


# -----------------------------------------------------------------------------
# Aktionen
# -----------------------------------------------------------------------------
def confirm_current(patient_id: int) -> str:
    with DB_LOCK:
        conn = db_connect()
        try:
            conn.execute("BEGIN IMMEDIATE")
            patient = patient_current_view(conn, patient_id)
            if not patient:
                conn.rollback()
                return "Patient:in nicht gefunden."

            conn.execute(
                "UPDATE slots SET status='confirmed', updated_at=? WHERE id=?",
                (now_iso(), patient["current_slot_id"]),
            )
            conn.execute(
                "UPDATE patients SET appointment_status='confirmed', updated_at=? WHERE id=?",
                (now_iso(), patient_id),
            )
            write_audit(conn, patient_id, "confirmed", "Aktueller Termin bestätigt.")
            set_version(conn)
            conn.commit()
            return f"Buchungsbestätigung: {patient['name']} hat den Termin am {fmt_dt(patient['current_start'])} bestätigt."
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()


def decline_and_rebook(patient_id: int, new_slot_id: int) -> str:
    with DB_LOCK:
        conn = db_connect()
        try:
            conn.execute("BEGIN IMMEDIATE")
            patient = patient_current_view(conn, patient_id)
            if not patient or not patient["current_slot_id"]:
                conn.rollback()
                return "Kein aktueller Termin gefunden."

            new_slot = conn.execute(
                "SELECT * FROM slots WHERE id=? AND status='free'",
                (new_slot_id,),
            ).fetchone()
            if not new_slot:
                conn.rollback()
                return "Dieser neue Termin ist nicht mehr frei. Bitte einen anderen Termin auswählen."

            old_slot_id = int(patient["current_slot_id"])

            # Alter Termin wird frei.
            conn.execute(
                "UPDATE slots SET status='free', patient_id=NULL, updated_at=? WHERE id=?",
                (now_iso(), old_slot_id),
            )

            # Patient:in bucht neuen Termin direkt.
            conn.execute(
                "UPDATE slots SET status='confirmed', patient_id=?, updated_at=? WHERE id=?",
                (patient_id, now_iso(), new_slot_id),
            )
            conn.execute(
                """
                UPDATE patients
                SET current_slot_id=?, appointment_status='confirmed', updated_at=?
                WHERE id=?
                """,
                (new_slot_id, now_iso(), patient_id),
            )

            write_audit(
                conn,
                patient_id,
                "declined_and_rebooked",
                f"Alter Slot {old_slot_id} frei; neuer Slot {new_slot_id} bestätigt.",
            )

            candidate = offer_open_slot(conn, old_slot_id, exclude_patient_id=patient_id)
            set_version(conn)
            conn.commit()

            base_msg = (
                f"Neuer Termin gebucht: {patient['name']} hat nun {fmt_dt(new_slot['start_datetime'])}. "
                f"Der alte Termin {fmt_dt(patient['current_start'])} wurde frei."
            )
            if candidate:
                return base_msg + f" Automatische Terminaufforderung ging an {candidate['name']} ({candidate['district_name']}, Dringlichkeit {candidate['urgency']}/10)."
            return base_msg + " Es wurde keine passende Person für den freien Termin gefunden."
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()


def accept_offer(offer_id: int) -> str:
    with DB_LOCK:
        conn = db_connect()
        try:
            conn.execute("BEGIN IMMEDIATE")
            offer = conn.execute(
                """
                SELECT o.*, p.current_slot_id, p.name
                FROM offers o
                JOIN patients p ON p.id = o.patient_id
                WHERE o.id=? AND o.status='pending'
                """,
                (offer_id,),
            ).fetchone()

            if not offer:
                conn.rollback()
                return "Dieses Terminangebot ist nicht mehr offen."

            old_slot_id = offer["current_slot_id"]
            offered_slot_id = offer["slot_id"]
            patient_id = offer["patient_id"]
            offered_slot = conn.execute("SELECT * FROM slots WHERE id=?", (offered_slot_id,)).fetchone()

            conn.execute(
                "UPDATE slots SET status='confirmed', patient_id=?, updated_at=? WHERE id=?",
                (patient_id, now_iso(), offered_slot_id),
            )
            conn.execute(
                """
                UPDATE patients
                SET current_slot_id=?, appointment_status='confirmed', updated_at=?
                WHERE id=?
                """,
                (offered_slot_id, now_iso(), patient_id),
            )
            conn.execute(
                "UPDATE offers SET status='accepted', updated_at=? WHERE id=?",
                (now_iso(), offer_id),
            )

            if old_slot_id and old_slot_id != offered_slot_id:
                conn.execute(
                    "UPDATE slots SET status='free', patient_id=NULL, updated_at=? WHERE id=?",
                    (now_iso(), old_slot_id),
                )
                offer_open_slot(conn, int(old_slot_id), exclude_patient_id=patient_id)

            write_audit(conn, patient_id, "offer_accepted", f"Angebot {offer_id} angenommen.")
            set_version(conn)
            conn.commit()
            return f"Buchungsbestätigung: {offer['name']} hat das angebotene Datum {fmt_dt(offered_slot['start_datetime'])} angenommen."
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()


def decline_offer(offer_id: int) -> str:
    with DB_LOCK:
        conn = db_connect()
        try:
            conn.execute("BEGIN IMMEDIATE")
            offer = conn.execute(
                "SELECT * FROM offers WHERE id=? AND status='pending'",
                (offer_id,),
            ).fetchone()

            if not offer:
                conn.rollback()
                return "Dieses Terminangebot ist nicht mehr offen."

            conn.execute(
                "UPDATE offers SET status='declined', updated_at=? WHERE id=?",
                (now_iso(), offer_id),
            )
            conn.execute(
                "UPDATE slots SET status='free', patient_id=NULL, updated_at=? WHERE id=?",
                (now_iso(), offer["slot_id"]),
            )
            write_audit(conn, offer["patient_id"], "offer_declined", f"Angebot {offer_id} abgelehnt.")

            candidate = offer_open_slot(conn, int(offer["slot_id"]), exclude_patient_id=int(offer["patient_id"]))
            set_version(conn)
            conn.commit()
            if candidate:
                return f"Terminangebot abgelehnt. Der Termin wurde nun {candidate['name']} angeboten."
            return "Terminangebot abgelehnt. Der Termin bleibt frei; keine passende Person gefunden."
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()


# -----------------------------------------------------------------------------
# Leseabfragen für die Oberfläche
# -----------------------------------------------------------------------------
def load_patients(search: str = "", only_offers: bool = False) -> pd.DataFrame:
    conn = db_connect()
    try:
        params: list[Any] = []
        where_parts: list[str] = []
        if search:
            where_parts.append("(p.name LIKE ? OR p.patient_code LIKE ? OR p.zip_code LIKE ? OR p.district_name LIKE ? OR p.diagnosis LIKE ?)")
            like = f"%{search}%"
            params.extend([like, like, like, like, like])
        if only_offers:
            where_parts.append("po.id IS NOT NULL")
        where = "WHERE " + " AND ".join(where_parts) if where_parts else ""

        rows = conn.execute(
            f"""
            SELECT
                p.id,
                p.patient_code,
                p.name,
                p.age,
                p.insurer,
                p.diagnosis,
                p.urgency,
                p.severity_text,
                p.street_address,
                p.zip_code,
                p.district_name,
                p.distance_km,
                p.appointment_status,
                s.start_datetime AS current_start,
                s.status AS slot_status,
                po.id AS pending_offer_id,
                os.start_datetime AS offer_start
            FROM patients p
            LEFT JOIN slots s ON s.id = p.current_slot_id
            LEFT JOIN offers po ON po.patient_id = p.id AND po.status='pending'
            LEFT JOIN slots os ON os.id = po.slot_id
            {where}
            ORDER BY p.urgency DESC, p.distance_km ASC, datetime(s.start_datetime)
            """,
            params,
        ).fetchall()
        records = []
        for r in rows:
            records.append({
                "ID": r["id"],
                "Code": r["patient_code"],
                "Name": r["name"],
                "Alter": r["age"],
                "Bezirk": r["district_name"],
                "Adresse": r["street_address"],
                "Entfernung km": round(float(r["distance_km"]), 1),
                "Dringlichkeit": int(r["urgency"]),
                "Erkrankungsgrad": r["severity_text"],
                "Diagnose": r["diagnosis"],
                "Termin": fmt_dt(r["current_start"]),
                "Termin in": days_text(r["current_start"]),
                "Status": STATUS_LABELS.get(r["slot_status"], r["slot_status"]),
                "Offenes Angebot": fmt_dt(r["offer_start"]) if r["pending_offer_id"] else "-",
            })
        return pd.DataFrame(records)
    finally:
        conn.close()


def load_stats() -> dict[str, int]:
    conn = db_connect()
    try:
        row = conn.execute(
            """
            SELECT
              COUNT(*) AS all_slots,
              SUM(CASE WHEN s.status='confirmed' THEN 1 ELSE 0 END) AS confirmed_count,
              SUM(CASE WHEN s.status='pending' THEN 1 ELSE 0 END) AS pending_count,
              SUM(CASE WHEN s.status='pending_offer' THEN 1 ELSE 0 END) AS offer_count,
              SUM(CASE WHEN s.status='free' THEN 1 ELSE 0 END) AS free_count
            FROM slots s
            """
        ).fetchone()
        return {k: int(row[k] or 0) for k in row.keys()}
    finally:
        conn.close()


def load_patient_options(search: str = "") -> list[sqlite3.Row]:
    conn = db_connect()
    try:
        params: list[Any] = []
        where = ""
        if search:
            where = "WHERE p.name LIKE ? OR p.patient_code LIKE ? OR p.zip_code LIKE ? OR p.district_name LIKE ? OR p.diagnosis LIKE ?"
            like = f"%{search}%"
            params = [like, like, like, like, like]
        return conn.execute(
            f"""
            SELECT p.id, p.patient_code, p.name, p.district_name, p.urgency, s.start_datetime AS current_start
            FROM patients p
            LEFT JOIN slots s ON s.id = p.current_slot_id
            {where}
            ORDER BY p.name
            """,
            params,
        ).fetchall()
    finally:
        conn.close()


def load_patient_detail(patient_id: int) -> tuple[sqlite3.Row | None, sqlite3.Row | None, list[sqlite3.Row]]:
    conn = db_connect()
    try:
        patient = patient_current_view(conn, patient_id)
        offer = pending_offer_for_patient(conn, patient_id)
        free_slots = get_free_slots(conn)
        return patient, offer, free_slots
    finally:
        conn.close()


def load_version() -> str:
    conn = db_connect()
    try:
        return get_version(conn)
    finally:
        conn.close()


def load_audit(limit: int = 12) -> pd.DataFrame:
    conn = db_connect()
    try:
        rows = conn.execute(
            """
            SELECT a.created_at, p.name, a.action, a.details
            FROM audit_log a
            LEFT JOIN patients p ON p.id = a.patient_id
            ORDER BY datetime(a.created_at) DESC, a.id DESC
            LIMIT ?
            """,
            (limit,),
        ).fetchall()
        return pd.DataFrame([
            {
                "Zeit": r["created_at"],
                "Patient:in": r["name"] or "System",
                "Aktion": r["action"],
                "Details": r["details"] or "",
            }
            for r in rows
        ])
    finally:
        conn.close()


# -----------------------------------------------------------------------------
# Streamlit Oberfläche
# -----------------------------------------------------------------------------
def store_message(kind: str, text: str) -> None:
    st.session_state["last_message"] = {"kind": kind, "text": text}


def show_message() -> None:
    msg = st.session_state.pop("last_message", None)
    if not msg:
        return
    if msg["kind"] == "success":
        st.success(msg["text"])
    elif msg["kind"] == "warning":
        st.warning(msg["text"])
    elif msg["kind"] == "error":
        st.error(msg["text"])
    else:
        st.info(msg["text"])


def main() -> None:
    st.set_page_config(
        page_title="HNO Michelbeuern Termin-Demo",
        page_icon="🏥",
        layout="wide",
    )

    init_db()

    if st_autorefresh is not None:
        # Aktualisiert andere geöffnete Browser automatisch, damit Änderungen sichtbar werden.
        st_autorefresh(interval=5000, key="global_data_refresh")

    st.title("HNO Terminvergabe – Michelbeuern Demo")
    st.caption(
        "Gemeinsame Datenbank für alle geöffneten Browser. "
        "Bestätigungen, Umbuchungen und Terminaufforderungen werden zentral gespeichert."
    )

    show_message()

    with st.sidebar:
        st.header("Steuerung")
        search = st.text_input("Patient:in suchen", placeholder="Name, Code, Bezirk, PLZ, Diagnose")
        only_offers = st.checkbox("Nur offene Terminaufforderungen anzeigen")
        st.divider()
        st.write(f"**Krankenhaus:** {HOSPITAL_NAME}")
        st.write(HOSPITAL_ADDRESS)
        st.write(f"**Letzte Datenänderung:** {load_version() or '-'}")
        st.divider()
        if st.button("Demo-Datenbank zurücksetzen", type="secondary"):
            reset_db()
            store_message("info", "Demo-Datenbank wurde aus dem Excel-Sheet neu geladen.")
            st.rerun()

    stats = load_stats()
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Bestätigt", stats.get("confirmed_count", 0))
    c2.metric("Wartet", stats.get("pending_count", 0))
    c3.metric("Offene Angebote", stats.get("offer_count", 0))
    c4.metric("Freie Slots", stats.get("free_count", 0))

    tab_overview, tab_patient, tab_log = st.tabs(["Übersicht", "Patient:in / Termin", "Änderungsprotokoll"])

    with tab_overview:
        st.subheader("Patient:innenübersicht")
        df = load_patients(search=search, only_offers=only_offers)
        if df.empty:
            st.info("Keine Patient:innen für diese Suche gefunden.")
        else:
            st.dataframe(
                df.drop(columns=["ID"]),
                hide_index=True,
                use_container_width=True,
                height=520,
            )
            st.caption("Sortierung: hohe Dringlichkeit, geringe Entfernung zu Michelbeuern, früherer bestehender Termin.")

    with tab_patient:
        st.subheader("Termin bearbeiten")
        options = load_patient_options(search=search)
        if not options:
            st.info("Bitte Suchbegriff ändern oder Reset ausführen.")
        else:
            def option_label(row: sqlite3.Row) -> str:
                return f"{row['name']} · {row['patient_code']} · {row['district_name']} · Termin {fmt_dt(row['current_start'])} · Dringlichkeit {row['urgency']}/10"

            selected = st.selectbox(
                "Patient:in auswählen",
                options=options,
                format_func=option_label,
            )
            patient_id = int(selected["id"])
            patient, offer, free_slots = load_patient_detail(patient_id)

            if patient is None:
                st.error("Patient:in nicht gefunden.")
            else:
                left, right = st.columns([1.2, 1])
                with left:
                    st.markdown(f"### {patient['name']}")
                    st.write(f"**Patient:innen-Code:** {patient['patient_code']}")
                    st.write(f"**Fiktive SVNR:** {patient['svnr']}")
                    st.write(f"**Alter:** {patient['age']} Jahre · **Geschlecht:** {patient['sex']}")
                    st.write(f"**Versicherung:** {patient['insurance_type']} / {patient['insurer']}")
                    st.write(f"**E-Card:** {patient['ecard_status']}")
                    st.write(f"**Diagnose:** {patient['diagnosis']}")
                    st.write(f"**Erkrankungsgrad:** {patient['severity_text']} · **Dringlichkeit:** {patient['urgency']}/10")
                    st.write(f"**Wohnort:** {patient['street_address']}, {patient['zip_code']} {patient['district_name']}")
                    st.write(f"**Entfernung zu Michelbeuern:** {patient['distance_km']:.1f} km")

                with right:
                    st.markdown("### Aktueller Termin")
                    st.info(
                        f"{fmt_dt(patient['current_start'])} · {days_text(patient['current_start'])} · "
                        f"Status: {STATUS_LABELS.get(patient['slot_status'], patient['slot_status'])}"
                    )
                    if st.button("Termin bestätigen", type="primary", use_container_width=True):
                        msg = confirm_current(patient_id)
                        store_message("success", msg)
                        st.rerun()

                    st.divider()
                    st.markdown("### Termin ablehnen und neu buchen")
                    if not free_slots:
                        st.warning("Aktuell keine freien Ersatztermine verfügbar.")
                    else:
                        selected_slot = st.selectbox(
                            "Neuen freien Termin auswählen",
                            options=free_slots,
                            format_func=lambda s: f"{fmt_dt(s['start_datetime'])} · {days_text(s['start_datetime'])}",
                        )
                        if st.button("Ablehnen + diesen neuen Termin buchen", use_container_width=True):
                            msg = decline_and_rebook(patient_id, int(selected_slot["id"]))
                            store_message("success", msg)
                            st.rerun()

                if offer:
                    st.divider()
                    st.warning(
                        "Diese Person hat eine offene Terminaufforderung: "
                        f"{fmt_dt(offer['offer_start'])} ({days_text(offer['offer_start'])})."
                    )
                    o1, o2 = st.columns(2)
                    with o1:
                        if st.button("Terminangebot annehmen", type="primary", use_container_width=True):
                            msg = accept_offer(int(offer["id"]))
                            store_message("success", msg)
                            st.rerun()
                    with o2:
                        if st.button("Terminangebot ablehnen", use_container_width=True):
                            msg = decline_offer(int(offer["id"]))
                            store_message("info", msg)
                            st.rerun()

    with tab_log:
        st.subheader("Letzte Änderungen")
        audit = load_audit(limit=20)
        if audit.empty:
            st.info("Noch keine Änderungen vorhanden.")
        else:
            st.dataframe(audit, hide_index=True, use_container_width=True)
        st.caption("Dieses Protokoll zeigt, dass alle Browser auf denselben Datenstand zugreifen.")


if __name__ == "__main__":
    main()
