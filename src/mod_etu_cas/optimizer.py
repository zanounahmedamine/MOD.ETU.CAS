"""SQLite-backed weekly timetable optimizer for MOD.ETU.CAS.

The separate optimizer_excel.py entry point reads the master workbook.
This script reads SQLite:
  1. Normalized mode: reads SESSIONS_MASTER, SESSION_GROUPS,
     TEACHER_MODULE_ELIGIBILITY, TEACHER_AVAILABILITY, ROOM_AVAILABILITY,
     and ROOM_TYPE_COMPATIBILITY when SESSIONS_MASTER is populated.
  2. Provisional mode (for mod_etu_cas_provisoire.db): when SESSIONS_MASTER
     is empty, falls back to REF_OLD_SESSIONS joined with MODULES_MASTER,
     GROUPS_MASTER, ROOM_MASTER, TEACHER_MASTER, and TIME_SLOTS_MASTER.

Hard constraints:
  1. Each session is scheduled exactly once.
  2. At most one session per room and weekly (day, slot).
  3. At most one session per assigned teacher and weekly (day, slot).
  4. At most one session per student group and weekly (day, slot).

Usage:
    python optimizer.py --inspect
    python optimizer.py --dry-run
    python optimizer.py
    python optimizer.py --specialty 2MIR-M1
    python optimizer.py --export-csv timetable.csv

For Excel input, run optimizer_excel.py instead.
"""

from __future__ import annotations

import argparse
import csv
import re
import sqlite3
import unicodedata
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

DB_EXTENSIONS = (".db", ".sqlite", ".sqlite3")
DEFAULT_DAYS = ("Dimanche", "Lundi", "Mardi", "Mercredi", "Jeudi", "Samedi")


@dataclass(frozen=True)
class TimeSlot:
    id: str
    day: str
    slot_num: int
    period: str
    penalty: float = 0.0


@dataclass(frozen=True)
class Room:
    id: str
    name: str
    room_type: str | None
    capacity: int | None
    compatible_session_types: frozenset[str] | None = None


@dataclass(frozen=True)
class Teacher:
    id: str
    name: str
    unavailable_slots: frozenset[str] = frozenset()


@dataclass(frozen=True)
class Group:
    id: str
    name: str
    specialty_year_id: str
    size: int | None = None


@dataclass(frozen=True)
class Session:
    id: str
    module_id: str
    module_name: str
    specialty_year_id: str
    session_type: str  # "Cours", "TD", "TP"
    groups: tuple[str, ...]
    eligible_teachers: tuple[str, ...]  # Teacher IDs; empty => unassigned (TBD)
    preferred_room: str | None = None
    preferred_slot: str | None = None


@dataclass(frozen=True)
class ProblemData:
    mode: str
    sessions: list[Session]
    rooms: list[Room]
    teachers: list[Teacher]
    groups: list[Group]
    timeslots: list[TimeSlot]
    room_type_compat: dict[str, set[str]]  # room_type_id -> allowed session_types
    unavailable_room_slots: dict[str, set[str]]  # room_id -> unavailable slot_ids
    warnings: list[str]


def find_database_in_docs(docs_dir: str | Path = "docs") -> Path:
    """Locate a SQLite database file inside the project's docs/ folder."""
    candidates = [
        Path(docs_dir),
        Path(__file__).resolve().parent.parent / docs_dir,
        Path(__file__).resolve().parent / docs_dir,
    ]
    checked: list[Path] = []
    for folder in candidates:
        if folder in checked:
            continue
        checked.append(folder)
        if not folder.is_dir():
            continue
        matches = sorted(
            p for p in folder.rglob("*")
            if p.is_file() and p.suffix.lower() in DB_EXTENSIONS
        )
        if len(matches) == 1:
            return matches[0]
        if len(matches) > 1:
            match_list = "\n  - ".join(str(m) for m in matches)
            raise ValueError(
                f"Multiple database files found in '{folder}'. "
                f"Pass one explicitly with --db:\n  - {match_list}"
            )
    searched = ", ".join(str(c) for c in checked)
    raise FileNotFoundError(
        f"No SQLite database ({', '.join(DB_EXTENSIONS)}) found in: {searched}"
    )


def default_excel_path() -> Path:
    """Return the project's initial master workbook path."""
    return (
        Path(__file__).resolve().parents[2]
        / "docs"
        / "database"
        / "MOD_ETU_CAS_data_initiale_master.xlsx"
    )


def _normalize_header(value: object) -> str:
    text = unicodedata.normalize("NFKD", str(value))
    text = "".join(char for char in text if not unicodedata.combining(char))
    return re.sub(r"[^a-z0-9]", "", text.lower())


def _normalize_specialty_year(value: object) -> str:
    text = unicodedata.normalize("NFKD", str(value))
    text = "".join(char for char in text if not unicodedata.combining(char))
    text = re.sub(r"[\s_]+", "-", text.strip().upper())
    return re.sub(r"-+", "-", text)


def _read_excel_records(worksheet, required_headers: Iterable[str]) -> list[dict[str, object]]:
    rows = worksheet.iter_rows(values_only=True)
    header_row = next(rows, None)
    if header_row is None:
        raise ValueError(f"Excel sheet '{worksheet.title}' is empty.")

    headers: dict[int, str] = {}
    seen: set[str] = set()
    for index, value in enumerate(header_row):
        if value is None or not str(value).strip():
            continue
        key = _normalize_header(value)
        if key in seen:
            raise ValueError(
                f"Excel sheet '{worksheet.title}' has duplicate column '{value}'."
            )
        seen.add(key)
        headers[index] = key

    missing = {
        _normalize_header(header) for header in required_headers
    } - seen
    if missing:
        raise ValueError(
            f"Excel sheet '{worksheet.title}' is missing required columns: "
            f"{', '.join(sorted(missing))}."
        )

    records: list[dict[str, object]] = []
    for row in rows:
        record = {
            headers[index]: value
            for index, value in enumerate(row)
            if index in headers and value is not None and str(value).strip()
        }
        if record:
            records.append(record)
    return records


def inspect_excel_workbook(excel_path: Path) -> list[str]:
    """Print workbook sheets, row counts, and column headers."""
    if not excel_path.is_file():
        raise FileNotFoundError(f"Excel workbook not found: {excel_path}")

    from openpyxl import load_workbook

    workbook = load_workbook(excel_path, read_only=True, data_only=True)
    try:
        print(f"Workbook: {excel_path}")
        for worksheet in workbook.worksheets:
            header_row = next(
                worksheet.iter_rows(min_row=1, max_row=1, values_only=True),
                (),
            )
            headers = [str(value) for value in header_row if value is not None]
            row_count = sum(
                1
                for row in worksheet.iter_rows(min_row=2, values_only=True)
                if any(value is not None for value in row)
            )
            print(
                f"- {worksheet.title} ({row_count} data rows): "
                f"{', '.join(headers)}"
            )
        return workbook.sheetnames
    finally:
        workbook.close()


def inspect_sqlite_schema(db_path: Path) -> list[str]:
    """Print tables, row counts, and column names from a SQLite database."""
    if not db_path.is_file():
        raise FileNotFoundError(f"Database file not found: {db_path}")

    with sqlite3.connect(db_path) as conn:
        cur = conn.cursor()
        tables = [
            row[0]
            for row in cur.execute(
                "SELECT name FROM sqlite_master "
                "WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name"
            ).fetchall()
        ]
        print(f"Database: {db_path}")
        for table in tables:
            count = cur.execute(f'SELECT COUNT(*) FROM "{table}"').fetchone()[0]
            cols = [
                f"{row[1]} ({row[2] or 'ANY'})"
                for row in cur.execute(f'PRAGMA table_info("{table}")').fetchall()
            ]
            print(f"- {table} ({count} rows): {', '.join(cols)}")
        return tables


def _make_slot_id(day: str, slot_num: int) -> str:
    return f"{day}_{slot_num}"


def _slot_penalty(day: str, slot_num: int) -> float:
    """Soft preference: avoid Samedi and late afternoon slots (slot 5-6)."""
    penalty = 0.0
    if day == "Samedi":
        penalty += 3.0
    if slot_num == 5:
        penalty += 0.5
    elif slot_num >= 6:
        penalty += 2.0
    return penalty


def load_from_sqlite(
    db_path: Path,
    specialty_filter: str | None = None,
    include_saturday: bool = True,
) -> ProblemData:
    """Load MOD.ETU.CAS timetable data from SQLite.

    Automatically uses SESSIONS_MASTER when populated, otherwise falls back to
    REF_OLD_SESSIONS (provisional mode).
    """
    if not db_path.is_file():
        raise FileNotFoundError(f"Database file not found: {db_path}")

    warnings: list[str] = []

    with sqlite3.connect(db_path) as conn:
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()

        # 1. Time slots (day x TIME_SLOTS_MASTER)
        slot_rows = cur.execute(
            "SELECT slot_id, start_time, end_time FROM TIME_SLOTS_MASTER ORDER BY slot_id"
        ).fetchall()
        period_to_num: dict[str, int] = {}
        days = DEFAULT_DAYS if include_saturday else DEFAULT_DAYS[:-1]
        timeslots: list[TimeSlot] = []
        for row in slot_rows:
            snum = int(row["slot_id"])
            period = f"{row['start_time']}-{row['end_time']}"
            period_to_num[period] = snum
        for day in days:
            for row in slot_rows:
                snum = int(row["slot_id"])
                period = f"{row['start_time']}-{row['end_time']}"
                timeslots.append(
                    TimeSlot(
                        id=_make_slot_id(day, snum),
                        day=day,
                        slot_num=snum,
                        period=period,
                        penalty=_slot_penalty(day, snum),
                    )
                )

        # 2. Rooms + availability + compatibility
        room_rows = cur.execute(
            "SELECT room_id, name, capacity, room_type_id FROM ROOM_MASTER ORDER BY room_id"
        ).fetchall()
        rooms = [
            Room(
                id=r["room_id"],
                name=r["name"],
                room_type=r["room_type_id"],
                capacity=r["capacity"],
            )
            for r in room_rows
        ]
        if any(r.room_type is None for r in rooms):
            warnings.append(
                "ROOM_MASTER.room_type_id is NULL for some rooms; "
                "room-type filtering is relaxed for those rooms."
            )
        if any(r.capacity is None for r in rooms):
            warnings.append(
                "ROOM_MASTER.capacity is NULL for some rooms; "
                "capacity checking is skipped where capacity or group size is NULL."
            )

        room_type_compat: dict[str, set[str]] = defaultdict(set)
        for row in cur.execute(
            "SELECT room_type_id, session_type FROM ROOM_TYPE_COMPATIBILITY"
        ).fetchall():
            room_type_compat[row["room_type_id"]].add(row["session_type"])

        unavailable_room_slots: dict[str, set[str]] = defaultdict(set)
        for row in cur.execute(
            "SELECT room_id, day, slot_id FROM ROOM_AVAILABILITY WHERE available = 0"
        ).fetchall():
            unavailable_room_slots[row["room_id"]].add(
                _make_slot_id(row["day"], int(row["slot_id"]))
            )

        # 3. Teachers + availability
        teacher_unavail: dict[str, set[str]] = defaultdict(set)
        for row in cur.execute(
            "SELECT teacher_id, day, slot_id FROM TEACHER_AVAILABILITY WHERE available = 0"
        ).fetchall():
            teacher_unavail[row["teacher_id"]].add(
                _make_slot_id(row["day"], int(row["slot_id"]))
            )

        teacher_rows = cur.execute(
            "SELECT teacher_id, nom, prenom FROM TEACHER_MASTER ORDER BY teacher_id"
        ).fetchall()
        teachers = [
            Teacher(
                id=t["teacher_id"],
                name=f"{t['nom']} {t['prenom']}".strip() if t["prenom"] else t["nom"],
                unavailable_slots=frozenset(teacher_unavail.get(t["teacher_id"], ())),
            )
            for t in teacher_rows
        ]

        # 4. Groups (mapped to specialty_year_id via SECTIONS_MASTER)
        group_rows = cur.execute(
            """
            SELECT g.group_id, g.name, g.student_count, s.specialty_year_id
            FROM GROUPS_MASTER g
            JOIN SECTIONS_MASTER s ON s.section_id = g.section_id
            ORDER BY g.group_id
            """
        ).fetchall()
        groups = [
            Group(
                id=g["group_id"],
                name=g["group_id"],
                specialty_year_id=g["specialty_year_id"],
                size=g["student_count"],
            )
            for g in group_rows
        ]
        groups_by_sy: dict[str, list[str]] = defaultdict(list)
        for g in groups:
            groups_by_sy[g.specialty_year_id].append(g.id)

        # 5. Sessions (Normalized mode vs Provisional REF_OLD_SESSIONS mode)
        master_count = cur.execute("SELECT COUNT(*) FROM SESSIONS_MASTER").fetchone()[0]
        sessions: list[Session] = []

        if master_count > 0:
            mode = "NORMALIZED (SESSIONS_MASTER)"
            sess_groups: dict[str, list[str]] = defaultdict(list)
            for row in cur.execute(
                "SELECT session_id, group_id FROM SESSION_GROUPS ORDER BY group_id"
            ).fetchall():
                sess_groups[row["session_id"]].append(row["group_id"])

            elig_map: dict[tuple[str, str], list[str]] = defaultdict(list)
            for row in cur.execute(
                "SELECT module_id, session_type, teacher_id "
                "FROM TEACHER_MODULE_ELIGIBILITY ORDER BY teacher_id"
            ).fetchall():
                elig_map[(row["module_id"], row["session_type"])].append(row["teacher_id"])

            query = """
                SELECT sm.session_id, sm.module_id, sm.session_type,
                       mm.name AS module_name, mm.specialty_year_id
                FROM SESSIONS_MASTER sm
                JOIN MODULES_MASTER mm ON mm.module_id = sm.module_id
                ORDER BY sm.session_id
            """
            for row in cur.execute(query).fetchall():
                if specialty_filter and row["specialty_year_id"] != specialty_filter:
                    continue
                g_ids = tuple(sess_groups.get(row["session_id"], ()))
                t_ids = tuple(elig_map.get((row["module_id"], row["session_type"]), ()))
                if not t_ids:
                    warnings.append(
                        f"No eligible teacher in TEACHER_MODULE_ELIGIBILITY for "
                        f"{row['session_id']} ({row['module_id']} {row['session_type']}); "
                        "treating teacher as TBD."
                    )
                sessions.append(
                    Session(
                        id=row["session_id"],
                        module_id=row["module_id"],
                        module_name=row["module_name"],
                        specialty_year_id=row["specialty_year_id"],
                        session_type=row["session_type"],
                        groups=g_ids,
                        eligible_teachers=t_ids,
                    )
                )
        else:
            mode = "PROVISIONAL (REF_OLD_SESSIONS)"
            warnings.append(
                "SESSIONS_MASTER is empty; loading reference sessions from "
                "REF_OLD_SESSIONS as a provisional baseline."
            )
            query = """
                SELECT r.ref_id, r.module_id, r.session_type, r.day, r.time_slot,
                       r.room, r.teacher_id, mm.name AS module_name, mm.specialty_year_id
                FROM REF_OLD_SESSIONS r
                JOIN MODULES_MASTER mm ON mm.module_id = r.module_id
                ORDER BY r.ref_id
            """
            unassigned_count = 0
            multi_group_td_counter: dict[tuple[str, str], int] = defaultdict(int)
            for row in cur.execute(query).fetchall():
                if specialty_filter and row["specialty_year_id"] != specialty_filter:
                    continue
                if row["day"] not in days:
                    continue

                sy_groups = groups_by_sy.get(row["specialty_year_id"], [])
                if row["session_type"] == "Cours" or len(sy_groups) <= 1:
                    assigned_groups = tuple(sy_groups)
                else:
                    # REF_OLD_SESSIONS does not store an explicit group_id column;
                    # round-robin across the specialty's groups for TD/TP sessions.
                    key = (row["module_id"], row["session_type"])
                    idx = multi_group_td_counter[key] % len(sy_groups)
                    multi_group_td_counter[key] += 1
                    assigned_groups = (sy_groups[idx],)

                if row["teacher_id"]:
                    t_ids = (row["teacher_id"],)
                else:
                    t_ids = ()
                    unassigned_count += 1

                snum = period_to_num.get(row["time_slot"])
                pref_slot = (
                    _make_slot_id(row["day"], snum) if snum is not None else None
                )
                sessions.append(
                    Session(
                        id=row["ref_id"],
                        module_id=row["module_id"],
                        module_name=row["module_name"],
                        specialty_year_id=row["specialty_year_id"],
                        session_type=row["session_type"],
                        groups=assigned_groups,
                        eligible_teachers=t_ids,
                        preferred_room=row["room"],
                        preferred_slot=pref_slot,
                    )
                )

            if unassigned_count:
                warnings.append(
                    f"{unassigned_count} session(s) have NULL teacher_id; "
                    "scheduled as TBD without teacher conflict blocking."
                )

    return ProblemData(
        mode=mode,
        sessions=sessions,
        rooms=rooms,
        teachers=teachers,
        groups=groups,
        timeslots=timeslots,
        room_type_compat=dict(room_type_compat),
        unavailable_room_slots=dict(unavailable_room_slots),
        warnings=warnings,
    )


def _excel_text(value: object) -> str | None:
    if value is None:
        return None
    text = str(value).strip()
    return text or None


def _excel_optional_int(value: object, sheet: str, column: str) -> int | None:
    if value is None or not str(value).strip():
        return None
    try:
        return int(float(value))
    except (TypeError, ValueError) as exc:
        raise ValueError(
            f"Excel sheet '{sheet}' has a non-integer value in '{column}': {value!r}."
        ) from exc


def _excel_yes_no(value: object) -> bool | None:
    token = _normalize_header(value) if value is not None else ""
    if token in {"oui", "yes", "y", "1", "true", "disponible", "available", "x"}:
        return True
    if token in {
        "non",
        "no",
        "n",
        "0",
        "false",
        "indisponible",
        "unavailable",
    }:
        return False
    return None


def load_from_excel(
    excel_path: Path,
    specialty_filter: str | None = None,
    include_saturday: bool = True,
) -> ProblemData:
    """Load timetable inputs from the initial master Excel workbook."""
    if not excel_path.is_file():
        raise FileNotFoundError(f"Excel workbook not found: {excel_path}")

    from openpyxl import load_workbook

    workbook = load_workbook(excel_path, read_only=True, data_only=True)
    warnings: list[str] = []
    try:
        required_sheets = {
            "TEACHER_MASTER": ("Teacher_ID", "Nom", "Prénom"),
            "GROUPES": ("Group_ID", "Niveau", "Effectif"),
            "SALLES": ("Salle", "Capacité", "Type", "Séances compatibles (Cours/TD/TP)"),
            "CRENEAUX": ("Créneau", "Heures"),
            "ELIGIBILITE": ("Teacher_ID", "Module_ID", "Cours (oui/non)", "TD (oui/non)", "TP (oui/non)"),
            "DISPONIBILITE_ENS": ("Teacher_ID", "Jour"),
            "REF_SEANCES_ANCIENNES": (
                "Session_ID",
                "Niveau",
                "Module_ID",
                "Module",
                "Type",
                "Jour actuel",
                "Créneau actuel",
                "Salle actuelle",
                "Teacher_ID",
            ),
            "REF_GROUPES_ANCIENS": ("Session_ID", "Group_ID"),
        }
        missing_sheets = sorted(set(required_sheets) - set(workbook.sheetnames))
        if missing_sheets:
            raise ValueError(
                "Excel workbook is missing required sheets: "
                + ", ".join(missing_sheets)
            )

        sheet_data = {
            name: _read_excel_records(workbook[name], headers)
            for name, headers in required_sheets.items()
        }

        slot_records = sheet_data["CRENEAUX"]
        period_to_num: dict[str, int] = {}
        slot_nums: set[int] = set()
        for row in slot_records:
            slot_num = _excel_optional_int(row.get("creneau"), "CRENEAUX", "Créneau")
            period = _excel_text(row.get("heures"))
            if slot_num is None or period is None:
                continue
            if slot_num in slot_nums or period in period_to_num:
                raise ValueError("CRENEAUX contains duplicate slot numbers or periods.")
            slot_nums.add(slot_num)
            period_to_num[period] = slot_num
        if not period_to_num:
            raise ValueError("No usable time slots were found in the CRENEAUX sheet.")

        days = DEFAULT_DAYS if include_saturday else DEFAULT_DAYS[:-1]
        timeslots = [
            TimeSlot(
                id=_make_slot_id(day, slot_num),
                day=day,
                slot_num=slot_num,
                period=period,
                penalty=_slot_penalty(day, slot_num),
            )
            for day in days
            for period, slot_num in period_to_num.items()
        ]

        groups: list[Group] = []
        group_by_id: dict[str, Group] = {}
        for row in sheet_data["GROUPES"]:
            group_id = _excel_text(row.get("groupid"))
            specialty_year = _excel_text(row.get("niveau"))
            if group_id is None:
                continue
            if specialty_year is None:
                raise ValueError(
                    f"GROUPES has no Niveau for group '{group_id}'."
                )
            group = Group(
                id=group_id,
                name=_excel_text(row.get("groupe")) or group_id,
                specialty_year_id=_normalize_specialty_year(specialty_year),
                size=_excel_optional_int(row.get("effectif"), "GROUPES", "Effectif"),
            )
            if group_id in group_by_id:
                raise ValueError(f"Duplicate Group_ID in GROUPES: '{group_id}'.")
            groups.append(group)
            group_by_id[group_id] = group
        if any(group.size is None for group in groups):
            warnings.append(
                "GROUPES.Effectif is blank for some groups; room capacity checks "
                "cannot use those group sizes."
            )

        rooms: list[Room] = []
        for row in sheet_data["SALLES"]:
            room_id = _excel_text(row.get("salle"))
            if room_id is None:
                continue
            capacity = _excel_optional_int(row.get("capacite"), "SALLES", "Capacité")
            room_type = _excel_text(row.get("type"))
            compatibility_text = _excel_text(
                row.get("seancescompatiblescoursdtdtp")
            )
            compatible_types = None
            if compatibility_text is not None:
                normalized = _normalize_header(compatibility_text)
                found = set(re.findall(r"cours|td|tp", normalized))
                compatible_types = frozenset(
                    {"cours": "Cours", "td": "TD", "tp": "TP"}[value]
                    for value in found
                )
                if not compatible_types:
                    warnings.append(
                        f"Unrecognized room compatibility value for '{room_id}': "
                        f"{compatibility_text!r}."
                    )
            rooms.append(
                Room(
                    id=room_id,
                    name=room_id,
                    room_type=room_type,
                    capacity=capacity,
                    compatible_session_types=compatible_types,
                )
            )
        if any(room.capacity is None for room in rooms):
            warnings.append(
                "SALLES.Capacité is blank for some rooms; capacity constraints are "
                "skipped where group sizes are unavailable."
            )
        if any(
            room.room_type is None or room.compatible_session_types is None
            for room in rooms
        ):
            warnings.append(
                "SALLES.Type or session compatibility is blank for some rooms; "
                "strict room compatibility cannot be fully enforced."
            )

        teacher_unavailable: dict[str, set[str]] = defaultdict(set)
        unknown_availability_values: set[str] = set()
        for row in sheet_data["DISPONIBILITE_ENS"]:
            teacher_id = _excel_text(row.get("teacherid"))
            day = _excel_text(row.get("jour"))
            if teacher_id is None or day not in days:
                continue
            for period, slot_num in period_to_num.items():
                available = _excel_yes_no(row.get(_normalize_header(period)))
                if available is False:
                    teacher_unavailable[teacher_id].add(_make_slot_id(day, slot_num))
                elif available is None:
                    marker = _excel_text(row.get(_normalize_header(period)))
                    if marker is not None:
                        unknown_availability_values.add(marker)
        if unknown_availability_values:
            warnings.append(
                "Unrecognized teacher availability values were ignored: "
                + ", ".join(sorted(unknown_availability_values))
            )
        if not sheet_data["DISPONIBILITE_ENS"]:
            warnings.append(
                "DISPONIBILITE_ENS has no entries; no teacher availability "
                "restrictions are applied."
            )

        teachers: list[Teacher] = []
        teacher_ids: set[str] = set()
        for row in sheet_data["TEACHER_MASTER"]:
            teacher_id = _excel_text(row.get("teacherid"))
            if teacher_id is None:
                continue
            first_name = _excel_text(row.get("prenom"))
            last_name = _excel_text(row.get("nom"))
            name = " ".join(part for part in (last_name, first_name) if part)
            teachers.append(
                Teacher(
                    id=teacher_id,
                    name=name or teacher_id,
                    unavailable_slots=frozenset(
                        teacher_unavailable.get(teacher_id, ())
                    ),
                )
            )
            teacher_ids.add(teacher_id)

        eligible_by_module_type: dict[tuple[str, str], set[str]] = defaultdict(set)
        for row in sheet_data["ELIGIBILITE"]:
            teacher_id = _excel_text(row.get("teacherid"))
            module_id = _excel_text(row.get("moduleid"))
            if teacher_id is None or module_id is None:
                continue
            for session_type, column in (
                ("Cours", "coursouinon"),
                ("TD", "tdouinon"),
                ("TP", "tpouinon"),
            ):
                if _excel_yes_no(row.get(column)) is True:
                    eligible_by_module_type[(module_id, session_type)].add(teacher_id)
        if not sheet_data["ELIGIBILITE"]:
            warnings.append(
                "ELIGIBILITE has no entries; current REF_SEANCES_ANCIENNES "
                "Teacher_ID values are retained as provisional fixed assignments."
            )

        groups_by_session: dict[str, set[str]] = defaultdict(set)
        for row in sheet_data["REF_GROUPES_ANCIENS"]:
            session_id = _excel_text(row.get("sessionid"))
            group_id = _excel_text(row.get("groupid"))
            if session_id is None or group_id is None:
                continue
            if group_id not in group_by_id:
                raise ValueError(
                    f"REF_GROUPES_ANCIENS references unknown Group_ID '{group_id}'."
                )
            groups_by_session[session_id].add(group_id)

        filter_key = (
            _normalize_specialty_year(specialty_filter)
            if specialty_filter is not None
            else None
        )
        sessions: list[Session] = []
        missing_group_links: list[str] = []
        missing_teacher_count = 0
        skipped_saturday_count = 0
        for row in sheet_data["REF_SEANCES_ANCIENNES"]:
            session_id = _excel_text(row.get("sessionid"))
            module_id = _excel_text(row.get("moduleid"))
            module_name = _excel_text(row.get("module"))
            specialty_value = _excel_text(row.get("niveau"))
            session_type = _excel_text(row.get("type"))
            day = _excel_text(row.get("jouractuel"))
            period = _excel_text(row.get("creneauactuel"))
            preferred_room = _excel_text(row.get("salleactuelle"))
            reference_teacher_id = _excel_text(row.get("teacherid"))

            if not all(
                (session_id, module_id, module_name, specialty_value, session_type)
            ):
                raise ValueError(
                    "REF_SEANCES_ANCIENNES contains a row missing session, module, "
                    "specialty, or session type data."
                )
            specialty_year = _normalize_specialty_year(specialty_value)
            if filter_key is not None and specialty_year != filter_key:
                continue
            if day not in days:
                if day == "Samedi" and not include_saturday:
                    skipped_saturday_count += 1
                    continue
                raise ValueError(
                    f"Unknown day '{day}' in reference session '{session_id}'."
                )
            if session_type not in {"Cours", "TD", "TP"}:
                raise ValueError(
                    f"Unknown session type '{session_type}' in '{session_id}'."
                )

            group_ids = tuple(sorted(groups_by_session.get(session_id, ())))
            if not group_ids:
                missing_group_links.append(session_id)

            eligible_teachers = tuple(
                sorted(eligible_by_module_type.get((module_id, session_type), ()))
            )
            if not eligible_teachers and reference_teacher_id:
                eligible_teachers = (reference_teacher_id,)
            if not eligible_teachers:
                missing_teacher_count += 1

            slot_num = period_to_num.get(period) if period is not None else None
            if period is not None and slot_num is None:
                warnings.append(
                    f"Unknown reference period '{period}' in '{session_id}'; "
                    "no preferred time slot is used."
                )
            sessions.append(
                Session(
                    id=session_id,
                    module_id=module_id,
                    module_name=module_name,
                    specialty_year_id=specialty_year,
                    session_type=session_type,
                    groups=group_ids,
                    eligible_teachers=eligible_teachers,
                    preferred_room=preferred_room,
                    preferred_slot=(
                        _make_slot_id(day, slot_num) if slot_num is not None else None
                    ),
                )
            )

        if missing_group_links:
            warnings.append(
                f"{len(missing_group_links)} reference session(s) have no "
                "REF_GROUPES_ANCIENS links; group conflict checks cannot cover them."
            )
        if missing_teacher_count:
            warnings.append(
                f"{missing_teacher_count} session(s) have no assigned or eligible "
                "teacher and will be scheduled as UNASSIGNED."
            )
        if skipped_saturday_count:
            warnings.append(
                f"{skipped_saturday_count} Saturday reference session(s) were "
                "excluded by --no-saturday."
            )
        if not rooms:
            raise ValueError("No rooms were found in the SALLES sheet.")
        if not sessions:
            raise ValueError("No reference sessions matched the requested specialty.")

        unknown_session_teachers = sorted(
            {
                teacher_id
                for session in sessions
                for teacher_id in session.eligible_teachers
                if teacher_id not in teacher_ids
            }
        )
        if unknown_session_teachers:
            warnings.append(
                f"{len(unknown_session_teachers)} teacher ID(s) used by sessions "
                "are missing from TEACHER_MASTER."
            )

        return ProblemData(
            mode="EXCEL (REF_SEANCES_ANCIENNES)",
            sessions=sessions,
            rooms=rooms,
            teachers=teachers,
            groups=groups,
            timeslots=timeslots,
            room_type_compat={},
            unavailable_room_slots={},
            warnings=warnings,
        )
    finally:
        workbook.close()


def _is_room_compatible(
    room: Room,
    session: Session,
    group_by_id: dict[str, Group],
    room_type_compat: dict[str, set[str]],
) -> bool:
    if (
        room.compatible_session_types is not None
        and session.session_type not in room.compatible_session_types
    ):
        return False

    if room.room_type is not None and room_type_compat:
        allowed = room_type_compat.get(room.room_type, set())
        if session.session_type not in allowed:
            return False

    if room.capacity is not None:
        sizes = [group_by_id[gid].size for gid in session.groups if gid in group_by_id]
        if sizes and all(sz is not None for sz in sizes):
            if room.capacity < sum(sz for sz in sizes if sz is not None):
                return False
    return True


def build_and_solve_timetable(
    data: ProblemData,
    time_limit_sec: int = 60,
    keep_reference_bonus: float = 0.25,
    solver: str = "cbc",
) -> list[dict[str, str]]:
    """Build and solve the weekly timetable MILP."""
    group_by_id = {g.id: g for g in data.groups}
    room_by_id = {r.id: r for r in data.rooms}
    teacher_by_id = {t.id: t for t in data.teachers}
    slot_by_id = {ts.id: ts for ts in data.timeslots}

    # Index feasible (session_id, room_id, teacher_id_or_TBD, slot_id) keys
    feasible_keys: list[tuple[str, str, str, str]] = []
    obj_cost: dict[tuple[str, str, str, str], float] = {}

    for s in data.sessions:
        compat_rooms = [
            r for r in data.rooms
            if _is_room_compatible(r, s, group_by_id, data.room_type_compat)
        ]
        if not compat_rooms:
            raise ValueError(
                f"No compatible room for session '{s.id}' "
                f"({s.module_id}, {s.session_type})."
            )

        t_candidates = list(s.eligible_teachers) if s.eligible_teachers else ["TBD"]

        added_for_session = 0
        for r in compat_rooms:
            r_unavail = data.unavailable_room_slots.get(r.id, set())
            for tid in t_candidates:
                t_unavail = (
                    teacher_by_id[tid].unavailable_slots
                    if tid != "TBD" and tid in teacher_by_id
                    else frozenset()
                )
                for ts in data.timeslots:
                    if ts.id in r_unavail or ts.id in t_unavail:
                        continue
                    key = (s.id, r.id, tid, ts.id)
                    feasible_keys.append(key)
                    cost = ts.penalty
                    if s.preferred_slot and ts.id == s.preferred_slot:
                        cost -= keep_reference_bonus
                    if s.preferred_room and r.id == s.preferred_room:
                        cost -= keep_reference_bonus
                    obj_cost[key] = cost
                    added_for_session += 1

        if added_for_session == 0:
            raise ValueError(f"No feasible (room, teacher, slot) for session '{s.id}'.")

    if solver.lower() == "cbc":
        return _solve_with_pulp(
            data,
            feasible_keys,
            obj_cost,
            time_limit_sec,
            group_by_id,
            room_by_id,
            teacher_by_id,
            slot_by_id,
        )
    if solver.lower() == "gurobi":
        try:
            return _solve_with_gurobi(
                data,
                feasible_keys,
                obj_cost,
                time_limit_sec,
                group_by_id,
                room_by_id,
                teacher_by_id,
                slot_by_id,
            )
        except Exception as exc:
            if exc.__class__.__name__ not in {"GurobiError", "LicenseError"}:
                raise
            print(
                "[warning] Gurobi license cannot solve this model; "
                "retrying with the license-free PuLP/CBC solver."
            )
            return _solve_with_pulp(
                data,
                feasible_keys,
                obj_cost,
                time_limit_sec,
                group_by_id,
                room_by_id,
                teacher_by_id,
                slot_by_id,
            )
    raise ValueError(f"Unknown solver '{solver}'. Use 'cbc' or 'gurobi'.")


def _solve_with_gurobi(
    data: ProblemData,
    feasible_keys: list[tuple[str, str, str, str]],
    obj_cost: dict[tuple[str, str, str, str], float],
    time_limit_sec: int,
    group_by_id: dict[str, Group],
    room_by_id: dict[str, Room],
    teacher_by_id: dict[str, Teacher],
    slot_by_id: dict[str, TimeSlot],
) -> list[dict[str, str]]:
    import gurobipy as gp
    from gurobipy import GRB

    model = gp.Model("MOD_ETU_CAS_Timetable")
    model.setParam("TimeLimit", time_limit_sec)

    x = model.addVars(feasible_keys, vtype=GRB.BINARY, name="x")

    # Objective: minimize soft slot penalties while mildly preferring reference assignments
    model.setObjective(
        gp.quicksum(obj_cost[k] * x[k] for k in feasible_keys),
        GRB.MINIMIZE,
    )

    # Constraint 1: Every session scheduled exactly once.
    for s in data.sessions:
        model.addConstr(
            gp.quicksum(x.select(s.id, "*", "*", "*")) == 1,
            name=f"assign_once_{s.id}",
        )

    # Constraint 2: Room conflict — at most one session per room and slot.
    for r in data.rooms:
        for ts in data.timeslots:
            vars_in_room = x.select("*", r.id, "*", ts.id)
            if vars_in_room:
                model.addConstr(
                    gp.quicksum(vars_in_room) <= 1,
                    name=f"room_{r.id}_{ts.id}",
                )

    # Constraint 3: Teacher conflict — at most one session per real teacher and slot.
    assigned_teacher_ids = {tid for (_, _, tid, _) in feasible_keys if tid != "TBD"}
    for tid in assigned_teacher_ids:
        for ts in data.timeslots:
            vars_for_teacher = x.select("*", "*", tid, ts.id)
            if vars_for_teacher:
                model.addConstr(
                    gp.quicksum(vars_for_teacher) <= 1,
                    name=f"teacher_{tid}_{ts.id}",
                )

    # Constraint 4: Group conflict — at most one session per group and slot.
    sessions_by_group: dict[str, set[str]] = defaultdict(set)
    for s in data.sessions:
        for gid in s.groups:
            sessions_by_group[gid].add(s.id)

    active_group_ids = sorted(sessions_by_group.keys())
    keys_by_slot: dict[str, list[tuple[str, str, str, str]]] = defaultdict(list)
    for k in feasible_keys:
        keys_by_slot[k[3]].append(k)

    for gid in active_group_ids:
        g_sessions = sessions_by_group[gid]
        for ts in data.timeslots:
            vars_for_group = [
                x[k] for k in keys_by_slot[ts.id] if k[0] in g_sessions
            ]
            if vars_for_group:
                model.addConstr(
                    gp.quicksum(vars_for_group) <= 1,
                    name=f"group_{gid}_{ts.id}",
                )

    model.optimize()

    if model.SolCount == 0:
        raise RuntimeError(
            f"No feasible timetable found (Gurobi status={model.Status})."
        )

    session_by_id = {s.id: s for s in data.sessions}
    slot_order = {ts.id: i for i, ts in enumerate(data.timeslots)}

    schedule: list[dict[str, str]] = []
    for k in feasible_keys:
        if x[k].X > 0.5:
            s_id, r_id, tid, ts_id = k
            s = session_by_id[s_id]
            ts = slot_by_id[ts_id]
            teacher_label = (
                teacher_by_id[tid].name
                if tid != "TBD" and tid in teacher_by_id
                else "UNASSIGNED"
            )
            schedule.append({
                "slot_id": ts.id,
                "day": ts.day,
                "period": ts.period,
                "session": s.id,
                "specialty": s.specialty_year_id,
                "module": s.module_id,
                "module_name": s.module_name,
                "type": s.session_type,
                "groups": ", ".join(s.groups),
                "teacher": teacher_label,
                "room": room_by_id[r_id].name,
            })

    schedule.sort(key=lambda row: (slot_order[row["slot_id"]], row["room"]))
    return schedule


def _solve_with_pulp(
    data: ProblemData,
    feasible_keys: list[tuple[str, str, str, str]],
    obj_cost: dict[tuple[str, str, str, str], float],
    time_limit_sec: int,
    group_by_id: dict[str, Group],
    room_by_id: dict[str, Room],
    teacher_by_id: dict[str, Teacher],
    slot_by_id: dict[str, TimeSlot],
) -> list[dict[str, str]]:
    import pulp

    model = pulp.LpProblem("MOD_ETU_CAS_Timetable", pulp.LpMinimize)
    x = pulp.LpVariable.dicts(
        "x",
        feasible_keys,
        lowBound=0,
        upBound=1,
        cat=pulp.LpBinary,
    )

    model += pulp.lpSum(obj_cost[key] * x[key] for key in feasible_keys)

    for session in data.sessions:
        model += (
            pulp.lpSum(
                x[key]
                for key in feasible_keys
                if key[0] == session.id
            ) == 1,
            f"assign_once_{session.id}",
        )

    for room in data.rooms:
        for slot in data.timeslots:
            model += (
                pulp.lpSum(
                    x[key]
                    for key in feasible_keys
                    if key[1] == room.id and key[3] == slot.id
                ) <= 1,
                f"room_{room.id}_{slot.id}",
            )

    assigned_teacher_ids = {
        teacher_id
        for _, _, teacher_id, _ in feasible_keys
        if teacher_id != "TBD"
    }
    for teacher_id in assigned_teacher_ids:
        for slot in data.timeslots:
            model += (
                pulp.lpSum(
                    x[key]
                    for key in feasible_keys
                    if key[2] == teacher_id and key[3] == slot.id
                ) <= 1,
                f"teacher_{teacher_id}_{slot.id}",
            )

    sessions_by_group: dict[str, set[str]] = defaultdict(set)
    for session in data.sessions:
        for group_id in session.groups:
            sessions_by_group[group_id].add(session.id)

    for group_id, group_sessions in sessions_by_group.items():
        for slot in data.timeslots:
            model += (
                pulp.lpSum(
                    x[key]
                    for key in feasible_keys
                    if key[3] == slot.id and key[0] in group_sessions
                ) <= 1,
                f"group_{group_id}_{slot.id}",
            )

    solver = pulp.PULP_CBC_CMD(
        msg=False,
        timeLimit=time_limit_sec,
        threads=4,
    )
    status = model.solve(solver)
    if pulp.LpStatus[status] not in {"Optimal", "Infeasible"}:
        raise RuntimeError(
            f"No feasible timetable found (PuLP/CBC status={pulp.LpStatus[status]})."
        )
    if pulp.LpStatus[status] == "Infeasible":
        raise RuntimeError("No feasible timetable found (PuLP/CBC status=Infeasible).")

    session_by_id = {session.id: session for session in data.sessions}
    slot_order = {slot.id: index for index, slot in enumerate(data.timeslots)}
    schedule: list[dict[str, str]] = []

    for key in feasible_keys:
        if pulp.value(x[key]) is not None and pulp.value(x[key]) > 0.5:
            session_id, room_id, teacher_id, slot_id = key
            session = session_by_id[session_id]
            slot = slot_by_id[slot_id]
            teacher_label = (
                teacher_by_id[teacher_id].name
                if teacher_id != "TBD" and teacher_id in teacher_by_id
                else "UNASSIGNED"
            )
            schedule.append({
                "slot_id": slot.id,
                "day": slot.day,
                "period": slot.period,
                "session": session.id,
                "specialty": session.specialty_year_id,
                "module": session.module_id,
                "module_name": session.module_name,
                "type": session.session_type,
                "groups": ", ".join(session.groups),
                "teacher": teacher_label,
                "room": room_by_id[room_id].name,
            })

    schedule.sort(key=lambda row: (slot_order[row["slot_id"]], row["room"]))
    print(
        f"Solver: PuLP/CBC ({pulp.LpStatus[status]}), "
        f"{len(schedule)} sessions scheduled."
    )
    return schedule


def print_schedule(schedule: Iterable[dict[str, str]], limit: int = 40) -> None:
    """Pretty-print the generated weekly timetable."""
    rows = list(schedule)
    header = (
        f"{'Day':<9} {'Period':<12} {'Session':<8} {'Spec':<10} {'Type':<6} "
        f"{'Groups':<18} {'Teacher':<20} {'Room':<6}"
    )
    print("\n" + header)
    print("-" * len(header))
    for row in rows[:limit]:
        print(
            f"{row['day']:<9} {row['period']:<12} {row['session']:<8} "
            f"{row['specialty']:<10} {row['type']:<6} {row['groups']:<18} "
            f"{row['teacher'][:19]:<20} {row['room']:<6}"
        )
    if len(rows) > limit:
        print(f"... ({len(rows) - limit} more rows; use --export-csv to save all)")


def export_csv(schedule: list[dict[str, str]], path: Path) -> None:
    """Save the solved timetable to a UTF-8 CSV file."""
    fieldnames = [
        "day", "period", "session", "specialty", "module", "module_name",
        "type", "groups", "teacher", "room",
    ]
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(schedule)
    print(f"Saved {len(schedule)} scheduled sessions to {path}")


def main() -> None:
    parser = argparse.ArgumentParser(
        description="MOD.ETU.CAS weekly timetable optimizer (SQLite input)."
    )
    parser.add_argument(
        "--db",
        type=Path,
        default=None,
        help="Path to SQLite database (defaults to searching docs/).",
    )
    parser.add_argument(
        "--inspect",
        action="store_true",
        help="Print tables, row counts, and columns from the database.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Load and validate database inputs without invoking the optimizer.",
    )
    parser.add_argument(
        "--specialty",
        type=str,
        default=None,
        help="Filter to a single specialty_year_id (e.g., 2MIR-M1).",
    )
    parser.add_argument(
        "--no-saturday",
        action="store_true",
        help="Exclude Saturday from available weekly time slots.",
    )
    parser.add_argument(
        "--time-limit",
        type=int,
        default=60,
        help="Solver time limit in seconds (default: 60).",
    )
    parser.add_argument(
        "--solver",
        choices=("cbc", "gurobi"),
        default="cbc",
        help="Optimization solver (default: cbc).",
    )
    parser.add_argument(
        "--export-csv",
        type=Path,
        default=None,
        help="Write the solved timetable to a CSV file.",
    )
    args = parser.parse_args()

    db_path = args.db if args.db is not None else find_database_in_docs()

    if args.inspect:
        inspect_sqlite_schema(db_path)
        return

    data = load_from_sqlite(
        db_path,
        specialty_filter=args.specialty,
        include_saturday=not args.no_saturday,
    )
    print(f"Mode: {data.mode}")
    print(
        f"Loaded: {len(data.sessions)} sessions, {len(data.rooms)} rooms, "
        f"{len(data.teachers)} teachers, {len(data.groups)} groups, "
        f"{len(data.timeslots)} weekly slots"
    )
    for w in data.warnings:
        print(f"[warning] {w}")

    if args.dry_run:
        return

    schedule = build_and_solve_timetable(
        data,
        time_limit_sec=args.time_limit,
        solver=args.solver,
    )
    print_schedule(schedule)
    if args.export_csv is not None:
        export_csv(schedule, args.export_csv)


if __name__ == "__main__":
    main()