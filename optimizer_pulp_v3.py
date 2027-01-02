"""MOD.ETU.CAS weekly timetable optimizer (Excel + PuLP).

Input: an .xlsx workbook with the sheets used by MOD_ETU_CAS_data_initiale_master.xlsx.

Two modes are supported:
1) OFFICIAL mode: generated from the official weekly counts in MODULES
   (Cours / semaine (officiel), TD / semaine (officiel), TP / semaine (officiel)).
2) PROVISIONAL mode: if all official weekly counts are blank/zero, use
   REF_SEANCES_ANCIENNES and REF_GROUPES_ANCIENS as a reference baseline.

Hard constraints:
1. Every session is assigned exactly once.
2. At most one session per room and weekly time slot.
3. At most one session per real teacher and weekly time slot.
4. At most one session per student group and weekly time slot.

Examples:
  python optimizer_pulp.py --excel docs/MOD_ETU_CAS_data_initiale_master.xlsx --inspect
  python optimizer_pulp.py --excel docs/MOD_ETU_CAS_data_initiale_master.xlsx --dry-run
  python optimizer_pulp.py --excel docs/MOD_ETU_CAS_data_initiale_master.xlsx
  python optimizer_pulp.py --excel docs/MOD_ETU_CAS_data_initiale_master.xlsx --specialty "2MIR M1"
  python optimizer_pulp.py --excel docs/MOD_ETU_CAS_data_initiale_master.xlsx --export-csv timetable.csv

Dependencies:
  pip install openpyxl "pulp>=3,<4"      (PuLP 3.x ships with the free CBC solver)
  With PuLP 4.x, also install a solver: pip install highspy
"""
from __future__ import annotations

import argparse
import csv
import re
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable

import pulp
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

DEFAULT_DAYS = ("Dimanche", "Lundi", "Mardi", "Mercredi", "Jeudi", "Samedi")
DB_EXTENSIONS = (".xlsx", ".xlsm")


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
    compatible_types: frozenset[str] = frozenset()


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
    session_type: str
    groups: tuple[str, ...]
    eligible_teachers: tuple[str, ...]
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
    unavailable_room_slots: dict[str, set[str]]
    warnings: list[str]


def _clean(value: Any) -> str:
    return str(value).strip() if value is not None else ""


def _norm(value: Any) -> str:
    """Normalize specialty/type labels for tolerant matching."""
    s = _clean(value).casefold()
    return re.sub(r"[\s_\-]+", "", s)


def _as_int(value: Any) -> int | None:
    if value is None or _clean(value) == "":
        return None
    try:
        number = float(value)
        return int(number) if number.is_integer() else None
    except (TypeError, ValueError):
        return None


def _is_yes(value: Any) -> bool:
    return _norm(value) in {"oui", "yes", "y", "true", "1", "disponible", "available"}


def _is_no(value: Any) -> bool:
    return _norm(value) in {"non", "no", "n", "false", "0", "indisponible", "unavailable"}


def _make_slot_id(day: str, slot_num: int) -> str:
    return f"{day}_{slot_num}"


def _slot_penalty(day: str, slot_num: int) -> float:
    """Soft preference: avoid late afternoon slots (Saturday is a normal day)."""
    penalty = 0.0
    if slot_num == 5:
        penalty += 0.5
    elif slot_num >= 6:
        penalty += 2.0
    return penalty


def _read_sheet(ws) -> list[dict[str, Any]]:
    values = ws.iter_rows(values_only=True)
    headers_raw = next(values, None)
    if not headers_raw:
        return []
    headers = [_clean(h) for h in headers_raw]
    result: list[dict[str, Any]] = []
    for row in values:
        if not any(v is not None and _clean(v) != "" for v in row):
            continue
        item = {}
        for index, header in enumerate(headers):
            if header:
                item[header] = row[index] if index < len(row) else None
        result.append(item)
    return result


def _load_workbook(path: Path) -> tuple[dict[str, list[dict[str, Any]]], list[str]]:
    if not path.is_file():
        raise FileNotFoundError(f"Excel file not found: {path}")
    if path.suffix.lower() not in DB_EXTENSIONS:
        raise ValueError(f"Expected an Excel file ({', '.join(DB_EXTENSIONS)}): {path}")
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        sheets = {ws.title: _read_sheet(ws) for ws in wb.worksheets}
        names = list(wb.sheetnames)
    finally:
        wb.close()
    return sheets, names


def inspect_excel_schema(path: Path) -> list[str]:
    sheets, names = _load_workbook(path)
    print(f"Excel file: {path}")
    for name in names:
        rows = sheets[name]
        columns = list(rows[0].keys()) if rows else []
        print(f"- {name}: {len(rows)} data rows | Columns: {', '.join(columns)}")
    return names


def _get_required(sheets: dict[str, list[dict[str, Any]]], names: Iterable[str]) -> None:
    missing = [name for name in names if name not in sheets]
    if missing:
        raise ValueError(f"Missing required worksheet(s): {', '.join(missing)}")


def _make_timeslots(sheets: dict[str, list[dict[str, Any]]], include_saturday: bool) -> tuple[list[TimeSlot], dict[str, int]]:
    rows = sheets.get("CRENEAUX", [])
    if not rows:
        raise ValueError("CRENEAUX is empty: no weekly time slots are available.")
    period_to_num: dict[str, int] = {}
    for row in rows:
        number = _as_int(row.get("Créneau"))
        period = _clean(row.get("Heures"))
        if number is not None and period:
            period_to_num[period] = number
    if not period_to_num:
        raise ValueError("Could not read Créneau and Heures from CRENEAUX.")
    days = DEFAULT_DAYS if include_saturday else DEFAULT_DAYS[:-1]
    slots = [
        TimeSlot(_make_slot_id(day, number), day, number, period, _slot_penalty(day, number))
        for day in days
        for period, number in sorted(period_to_num.items(), key=lambda item: item[1])
    ]
    return slots, period_to_num


def _parse_compatible_types(value: Any) -> frozenset[str]:
    text = _clean(value).casefold()
    if not text:
        return frozenset()
    found = set()
    for session_type in ("Cours", "TD", "TP"):
        if re.search(rf"(?<![a-z]){session_type.casefold()}(?![a-z])", text):
            found.add(session_type)
    return frozenset(found)


def _build_groups(sheets: dict[str, list[dict[str, Any]]]) -> list[Group]:
    groups = []
    for row in sheets.get("GROUPES", []):
        gid = _clean(row.get("Group_ID"))
        specialty = _clean(row.get("Niveau"))
        if not gid or not specialty:
            continue
        groups.append(Group(gid, gid, specialty, _as_int(row.get("Effectif"))))
    return groups


def _build_rooms(sheets: dict[str, list[dict[str, Any]]]) -> list[Room]:
    rooms = []
    for row in sheets.get("SALLES", []):
        room_id = _clean(row.get("Salle"))
        if not room_id:
            continue
        compatible = _parse_compatible_types(row.get("Séances compatibles (Cours/TD/TP)"))
        rooms.append(Room(
            id=room_id,
            name=room_id,
            room_type=_clean(row.get("Type")) or None,
            capacity=_as_int(row.get("Capacité")),
            compatible_types=compatible,
        ))
    if not rooms:
        raise ValueError("No room was found in SALLES.")
    return rooms


def _build_teachers(sheets: dict[str, list[dict[str, Any]]]) -> dict[str, Teacher]:
    teachers: dict[str, Teacher] = {}
    for row in sheets.get("TEACHER_MASTER", []):
        tid = _clean(row.get("Teacher_ID"))
        if not tid:
            continue
        name = " ".join(part for part in (_clean(row.get("Nom")), _clean(row.get("Prénom"))) if part)
        teachers[tid] = Teacher(tid, name or tid)
    return teachers


def _apply_teacher_availability(
    teachers: dict[str, Teacher], rows: list[dict[str, Any]], period_to_num: dict[str, int], days: tuple[str, ...]
) -> dict[str, Teacher]:
    unavailable: dict[str, set[str]] = defaultdict(set)
    for row in rows:
        tid = _clean(row.get("Teacher_ID"))
        day = _clean(row.get("Jour"))
        if not tid or day not in days:
            continue
        for period, number in period_to_num.items():
            value = row.get(period)
            if _is_no(value):
                unavailable[tid].add(_make_slot_id(day, number))
    result = dict(teachers)
    for tid, slots in unavailable.items():
        old = result.get(tid, Teacher(tid, tid))
        result[tid] = Teacher(old.id, old.name, frozenset(slots))
    return result


def _room_unavailability(rows: list[dict[str, Any]], period_to_num: dict[str, int], days: tuple[str, ...]) -> dict[str, set[str]]:
    """Optional future-compatible room availability parser.

    The supplied workbook has no separate room/day/slot availability matrix.
    If SALLES.Disponibilité contains a general 'Non', the room is blocked for
    the whole week; per-slot room availability should be added as a dedicated
    worksheet if needed.
    """
    unavailable: dict[str, set[str]] = defaultdict(set)
    for row in rows:
        room = _clean(row.get("Salle"))
        availability = row.get("Disponibilité")
        if room and _is_no(availability):
            for day in days:
                for number in period_to_num.values():
                    unavailable[room].add(_make_slot_id(day, number))
    return unavailable


def _build_old_sessions(
    sheets: dict[str, list[dict[str, Any]]], groups: list[Group], teachers: dict[str, Teacher],
    period_to_num: dict[str, int], days: tuple[str, ...], specialty_filter: str | None,
) -> tuple[list[Session], dict[str, Teacher], list[str]]:
    warnings: list[str] = []
    group_ids_by_specialty: dict[str, list[str]] = defaultdict(list)
    for group in groups:
        group_ids_by_specialty[_norm(group.specialty_year_id)].append(group.id)

    session_groups: dict[str, list[str]] = defaultdict(list)
    for row in sheets.get("REF_GROUPES_ANCIENS", []):
        sid, gid = _clean(row.get("Session_ID")), _clean(row.get("Group_ID"))
        if sid and gid:
            session_groups[sid].append(gid)

    sessions = []
    for row in sheets.get("REF_SEANCES_ANCIENNES", []):
        sid = _clean(row.get("Session_ID"))
        specialty = _clean(row.get("Niveau"))
        if not sid or not specialty:
            continue
        if specialty_filter and _norm(specialty) != _norm(specialty_filter):
            continue
        day = _clean(row.get("Jour actuel"))
        if day not in days:
            continue
        period = _clean(row.get("Créneau actuel"))
        slot_num = period_to_num.get(period)
        preferred_slot = _make_slot_id(day, slot_num) if slot_num is not None else None
        tid = _clean(row.get("Teacher_ID"))
        if tid:
            if tid not in teachers:
                label = _clean(row.get("Enseignant actuel")) or tid
                teachers[tid] = Teacher(tid, label)
            teacher_candidates = (tid,)
        elif label := _clean(row.get("Enseignant actuel")):
            # No Teacher_ID: identify the teacher by name, so that their
            # sessions still cannot overlap. No guessing between homonyms.
            tid = f"NOM:{_norm(label)}"
            teachers.setdefault(tid, Teacher(tid, label))
            teacher_candidates = (tid,)
            warnings.append(f"{sid}: no Teacher_ID for '{label}'; identified by name.")
        else:
            teacher_candidates = ()
            warnings.append(f"{sid}: no teacher; teacher conflicts cannot be checked.")
        assigned_groups = tuple(dict.fromkeys(session_groups.get(sid, [])))
        if not assigned_groups:
            # Missing historical group mapping: conservatively associate the
            # session with every group in its specialty, rather than inventing
            # a round-robin assignment.
            assigned_groups = tuple(group_ids_by_specialty.get(_norm(specialty), []))
            if assigned_groups:
                warnings.append(f"{sid}: no REF_GROUPES_ANCIENS mapping; associated with all groups of {specialty}.")
        sessions.append(Session(
            id=sid,
            module_id=_clean(row.get("Module_ID")),
            module_name=_clean(row.get("Module")),
            specialty_year_id=specialty,
            session_type=_clean(row.get("Type")),
            groups=assigned_groups,
            eligible_teachers=teacher_candidates,
            preferred_room=_clean(row.get("Salle actuelle")) or None,
            preferred_slot=preferred_slot,
        ))
    return sessions, teachers, warnings


def _build_official_sessions(
    sheets: dict[str, list[dict[str, Any]]], groups: list[Group], teachers: dict[str, Teacher],
    specialty_filter: str | None,
) -> tuple[list[Session], list[str]]:
    warnings: list[str] = []
    groups_by_specialty: dict[str, list[str]] = defaultdict(list)
    for group in groups:
        groups_by_specialty[_norm(group.specialty_year_id)].append(group.id)

    # Eligibility sheet: one row per teacher/module; Oui/Non in each activity column.
    eligible: dict[tuple[str, str], list[str]] = defaultdict(list)
    for row in sheets.get("ELIGIBILITE", []):
        tid, mid = _clean(row.get("Teacher_ID")), _clean(row.get("Module_ID"))
        if not tid or not mid:
            continue
        for session_type, column in (("Cours", "Cours (oui/non)"), ("TD", "TD (oui/non)"), ("TP", "TP (oui/non)")):
            if _is_yes(row.get(column)):
                eligible[(mid, session_type)].append(tid)

    # Explicit participant groups for TD/TP: one row per module/type/session number.
    participants: dict[tuple[str, str, int], list[str]] = defaultdict(list)
    for row in sheets.get("REGROUPEMENTS", []):
        mid = _clean(row.get("Module_ID"))
        session_type = _clean(row.get("Type (TD/TP)"))
        number = _as_int(row.get("Séance n°"))
        raw_groups = _clean(row.get("Group_ID participants"))
        if not mid or session_type not in {"TD", "TP"} or number is None or not raw_groups:
            continue
        for gid in re.split(r"[,;\n]+", raw_groups):
            gid = gid.strip()
            if gid:
                participants[(mid, session_type, number)].append(gid)

    sessions: list[Session] = []
    for row in sheets.get("MODULES", []):
        mid = _clean(row.get("Module_ID"))
        specialty = _clean(row.get("Niveau"))
        module_name = _clean(row.get("Module"))
        if not mid or not specialty:
            continue
        if specialty_filter and _norm(specialty) != _norm(specialty_filter):
            continue
        counts = {
            "Cours": _as_int(row.get("Cours / semaine (officiel)")) or 0,
            "TD": _as_int(row.get("TD / semaine (officiel)")) or 0,
            "TP": _as_int(row.get("TP / semaine (officiel)")) or 0,
        }
        for session_type, count in counts.items():
            if count < 0:
                raise ValueError(f"Negative official weekly count for {mid} ({session_type}).")
            for index in range(1, count + 1):
                sid = f"{mid}_{session_type.upper()}_{index}"
                if session_type == "Cours":
                    assigned_groups = tuple(groups_by_specialty.get(_norm(specialty), []))
                else:
                    assigned_groups = tuple(dict.fromkeys(participants.get((mid, session_type, index), [])))
                    if not assigned_groups:
                        # No official group distribution entered: do not silently
                        # guess which groups attend. A session without groups can
                        # still be placed, but group collision constraints cannot
                        # protect those students.
                        warnings.append(f"{sid}: no participant groups in REGROUPEMENTS; group conflict checking will not apply.")
                if not assigned_groups and session_type == "Cours":
                    warnings.append(f"{sid}: no groups found for specialty {specialty}.")
                teacher_ids = tuple(dict.fromkeys(eligible.get((mid, session_type), [])))
                if not teacher_ids:
                    warnings.append(f"{sid}: no eligible teacher marked Oui in ELIGIBILITE; teacher will be TBD.")
                sessions.append(Session(sid, mid, module_name, specialty, session_type, assigned_groups, teacher_ids))
    return sessions, warnings


def load_from_excel(path: Path, specialty_filter: str | None = None, include_saturday: bool = True) -> ProblemData:
    sheets, _ = _load_workbook(path)
    _get_required(sheets, ("TEACHER_MASTER", "MODULES", "GROUPES", "SALLES", "CRENEAUX"))

    timeslots, period_to_num = _make_timeslots(sheets, include_saturday)
    days = DEFAULT_DAYS if include_saturday else DEFAULT_DAYS[:-1]
    groups = _build_groups(sheets)
    rooms = _build_rooms(sheets)
    teachers = _build_teachers(sheets)
    warnings: list[str] = []

    official_columns = (
        "Cours / semaine (officiel)",
        "TD / semaine (officiel)",
        "TP / semaine (officiel)",
    )
    official_values_present = any(
        _as_int(row.get(column)) not in (None, 0)
        for row in sheets.get("MODULES", [])
        for column in official_columns
    )

    if official_values_present:
        sessions, official_warnings = _build_official_sessions(sheets, groups, teachers, specialty_filter)
        warnings.extend(official_warnings)
        mode = "OFFICIAL (MODULES + ELIGIBILITE + REGROUPEMENTS)"
    else:
        if "REF_SEANCES_ANCIENNES" not in sheets:
            raise ValueError("Official weekly counts are empty and REF_SEANCES_ANCIENNES is missing.")
        sessions, teachers, provisional_warnings = _build_old_sessions(
            sheets, groups, teachers, period_to_num, days, specialty_filter
        )
        warnings.extend(provisional_warnings)
        warnings.append("Official weekly counts in MODULES are blank/zero; old sessions are used as a provisional reference only.")
        mode = "PROVISIONAL (REF_SEANCES_ANCIENNES)"

    # Apply teacher availability. Blank cells are treated as unspecified/available;
    # only an explicit Non/No/0 blocks a time slot.
    teachers = _apply_teacher_availability(teachers, sheets.get("DISPONIBILITE_ENS", []), period_to_num, days)
    if not sheets.get("DISPONIBILITE_ENS") or not any(
        _clean(row.get("Teacher_ID")) for row in sheets.get("DISPONIBILITE_ENS", [])
    ):
        warnings.append("DISPONIBILITE_ENS has no teacher entries; all teachers are treated as available.")

    unavailable_room_slots = _room_unavailability(sheets.get("SALLES", []), period_to_num, days)
    if any(room.capacity is None for room in rooms):
        warnings.append("Some room capacities are blank; capacity checks are skipped for those rooms.")
    if any(not room.compatible_types for room in rooms):
        warnings.append("Some room compatibility cells are blank; no type restriction is applied to those rooms.")
    if not sessions:
        raise ValueError("No sessions loaded. Check official counts, reference sessions, or --specialty.")

    return ProblemData(mode, sessions, rooms, list(teachers.values()), groups, timeslots, unavailable_room_slots, warnings)


def _is_room_compatible(room: Room, session: Session, group_by_id: dict[str, Group]) -> bool:
    if room.compatible_types and session.session_type not in room.compatible_types:
        return False
    if room.capacity is not None:
        sizes = [group_by_id[gid].size for gid in session.groups if gid in group_by_id]
        # Only enforce capacity when every participating group's size is known.
        if sizes and all(size is not None for size in sizes):
            if room.capacity < sum(size for size in sizes if size is not None):
                return False
    return True


def _binary(model: pulp.LpProblem, name: str) -> pulp.LpVariable:
    """Create a 0/1 variable with either the PuLP 3.x or 4.x interface."""
    if hasattr(model, "add_variable"):
        return model.add_variable(name, cat="Binary")
    return pulp.LpVariable(name, cat="Binary")


def _make_solver(time_limit_sec: int, verbose: bool):
    """Return the first installed free solver (CBC, otherwise HiGHS)."""
    for class_name in ("PULP_CBC_CMD", "COIN_CMD", "HiGHS", "HiGHS_CMD"):
        solver_class = getattr(pulp, class_name, None)
        if solver_class is None:
            continue
        solver = solver_class(timeLimit=time_limit_sec, msg=verbose)
        if solver.available():
            return solver
    raise RuntimeError('No solver found. Run: pip install "pulp>=3,<4"  (or: pip install highspy)')


def _check_solution(data: ProblemData, chosen: list[tuple[str, str, str, str]]) -> None:
    """Independently verify the hard constraints on the returned timetable."""
    groups_of = {session.id: session.groups for session in data.sessions}
    used: set[tuple[str, str, str]] = set()
    for sid, rid, tid, slot_id in chosen:
        resources = [("room", rid)] + [("group", gid) for gid in groups_of[sid]]
        if tid != "TBD":
            resources.append(("teacher", tid))
        for kind, resource in resources:
            if (kind, resource, slot_id) in used:
                chosen = []
            used.add((kind, resource, slot_id))
    specialty_of = {session.id: session.specialty_year_id for session in data.sessions}
    day_of = {slot.id: slot.day for slot in data.timeslots}
    attended: dict[str, set[str]] = defaultdict(set)
    for sid, _, _, slot_id in chosen:
        attended[specialty_of[sid]].add(day_of[slot_id])
    if any(len(found) >= len(set(day_of.values())) for found in attended.values()):
        chosen = []
    if sorted(key[0] for key in chosen) != sorted(groups_of):
        raise RuntimeError(
            "No valid timetable found: the problem is infeasible, or the time limit "
            "is too short (try --time-limit 900 --verbose)."
        )


def build_and_solve_timetable(
    data: ProblemData, time_limit_sec: int = 240, keep_reference_bonus: float = 0.25, verbose: bool = False
) -> list[dict[str, str]]:
    group_by_id = {group.id: group for group in data.groups}
    room_by_id = {room.id: room for room in data.rooms}
    teacher_by_id = {teacher.id: teacher for teacher in data.teachers}
    slot_by_id = {slot.id: slot for slot in data.timeslots}

    # Interchangeable rooms are merged into classes: the model chooses a class,
    # and the exact room is picked afterwards. This keeps the model small.
    compatible = {
        session.id: [room.id for room in data.rooms if _is_room_compatible(room, session, group_by_id)]
        for session in data.sessions
    }
    signature: dict[tuple, list[str]] = defaultdict(list)
    for room in data.rooms:
        usable_by = frozenset(sid for sid, rooms in compatible.items() if room.id in rooms)
        closed = frozenset(data.unavailable_room_slots.get(room.id, set()))
        signature[usable_by, closed].append(room.id)
    classes = list(signature.items())

    model = pulp.LpProblem("MOD_ETU_CAS_Timetable", pulp.LpMinimize)
    counter = iter(range(10**7))

    def new_binary() -> pulp.LpVariable:
        return _binary(model, f"v{next(counter)}")

    x: dict[tuple[str, str, str], pulp.LpVariable] = {}  # session, teacher, slot
    w: dict[tuple[str, int, str], pulp.LpVariable] = {}  # session, room class, slot
    cost: list = []
    by_session: dict[str, list] = defaultdict(list)
    by_teacher: dict[tuple[str, str], list] = defaultdict(list)
    by_group: dict[tuple[str, str], list] = defaultdict(list)
    by_specialty: dict[tuple[str, str], list] = defaultdict(list)
    by_class: dict[tuple[int, str], list] = defaultdict(list)

    for session in data.sessions:
        if not compatible[session.id]:
            raise ValueError(f"No compatible room for {session.id} ({session.module_id}, {session.session_type}). Check SALLES.")
        for slot in data.timeslots:
            teachers = [
                tid for tid in (session.eligible_teachers or ("TBD",))
                if tid not in teacher_by_id or slot.id not in teacher_by_id[tid].unavailable_slots
            ]
            rooms = [i for i, ((usable_by, closed), _) in enumerate(classes) if session.id in usable_by and slot.id not in closed]
            if not teachers or not rooms:
                continue
            here = []
            for tid in teachers:
                var = x[session.id, tid, slot.id] = new_binary()
                here.append(var)
                if tid != "TBD":
                    by_teacher[tid, slot.id].append(var)
            placed = []
            for i in rooms:
                var = w[session.id, i, slot.id] = new_binary()
                placed.append(var)
                by_class[i, slot.id].append(var)
            model += pulp.lpSum(here) == pulp.lpSum(placed)
            by_session[session.id] += here
            for gid in session.groups:
                by_group[gid, slot.id] += here
            by_specialty[session.specialty_year_id, slot.id] += here
            bonus = keep_reference_bonus if slot.id == session.preferred_slot else 0.0
            cost.append((slot.penalty - bonus) * pulp.lpSum(here))
        if not by_session[session.id]:
            raise ValueError(f"No feasible teacher/slot/room for session {session.id}.")
        model += pulp.lpSum(by_session[session.id]) == 1

    for variables in list(by_teacher.values()) + list(by_group.values()):
        model += pulp.lpSum(variables) <= 1
    for (i, _), variables in by_class.items():
        model += pulp.lpSum(variables) <= len(classes[i][1])

    days = list(dict.fromkeys(slot.day for slot in data.timeslots))
    day_slots = {day: [slot.id for slot in data.timeslots if slot.day == day] for day in days}

    # HARD: every specialty keeps at least one day without any session.
    for specialty in {session.specialty_year_id for session in data.sessions}:
        attends = {day: new_binary() for day in days}
        for day in days:
            for slot_id in day_slots[day]:
                here = by_specialty.get((specialty, slot_id))
                if here:
                    # A teacher/group can hold one session per slot, but two groups
                    # of one specialty may study in parallel: link each group.
                    for gid in {g.id for g in data.groups if _norm(g.specialty_year_id) == _norm(specialty)}:
                        if by_group.get((gid, slot_id)):
                            model += pulp.lpSum(by_group[gid, slot_id]) <= attends[day]
                    for var in here:
                        model += var <= attends[day]
        model += pulp.lpSum(attends.values()) <= len(days) - 1

    # SOFT: student comfort, per group and per day.
    for gid in {key[0] for key in by_group}:
        for day in days:
            busy = [pulp.lpSum(by_group.get((gid, slot_id), [])) for slot_id in day_slots[day]]
            present, single = new_binary(), new_binary()
            for occupied in busy:
                model += occupied <= present
            # A day with only one session.
            model += pulp.lpSum(busy) >= 2 * present - single
            cost.append(10 * single)
            # Four sessions in a row without a break.
            for start in range(len(busy) - 3):
                long_run = new_binary()
                model += pulp.lpSum(busy[start:start + 4]) <= 3 + long_run
                cost.append(4 * long_run)
            # Empty slots between two sessions.
            before = [new_binary() for _ in busy]
            after = [new_binary() for _ in busy]
            for k in range(len(busy)):
                model += before[k] >= busy[k]
                model += after[k] >= busy[k]
                if k:
                    model += before[k] >= before[k - 1]
                    model += after[k - 1] >= after[k]
                gap = new_binary()
                model += gap >= before[k] + after[k] - busy[k] - 1
                cost.append(3 * gap)

    model += pulp.lpSum(cost)
    model.solve(_make_solver(time_limit_sec, verbose))

    # Pick the actual room inside each chosen class.
    sessions_by_id = {session.id: session for session in data.sessions}
    free = {(i, slot.id): list(rooms) for i, (_, rooms) in enumerate(classes) for slot in data.timeslots}
    room_class = {(sid, slot_id): i for (sid, i, slot_id), var in w.items() if (var.value() or 0) > 0.99}
    chosen = []
    for (sid, tid, slot_id), var in x.items():
        if (var.value() or 0) > 0.99 and (sid, slot_id) in room_class:
            rooms = free[room_class[sid, slot_id], slot_id]
            if not rooms:
                break
            wanted = sessions_by_id[sid].preferred_room
            room = wanted if wanted in rooms else rooms[0]
            rooms.remove(room)
            chosen.append((sid, room, tid, slot_id))
    _check_solution(data, chosen)

    session_by_id = {session.id: session for session in data.sessions}
    slot_order = {slot.id: index for index, slot in enumerate(data.timeslots)}
    schedule = []
    for key in chosen:
        sid, rid, tid, slot_id = key
        session = session_by_id[sid]
        slot = slot_by_id[slot_id]
        teacher_label = teacher_by_id[tid].name if tid in teacher_by_id else "UNASSIGNED"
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
            "room": room_by_id[rid].name,
        })
    schedule.sort(key=lambda row: (slot_order[row["slot_id"]], row["room"]))
    return schedule


def print_schedule(schedule: Iterable[dict[str, str]], limit: int = 40) -> None:
    rows = list(schedule)
    header = f"{'Day':<10} {'Period':<13} {'Session':<18} {'Specialty':<12} {'Type':<6} {'Groups':<25} {'Teacher':<22} {'Room':<10}"
    print("\n" + header)
    print("-" * len(header))
    for row in rows[:limit]:
        print(f"{row['day']:<10} {row['period']:<13} {row['session']:<18} {row['specialty']:<12} {row['type']:<6} {row['groups'][:24]:<25} {row['teacher'][:21]:<22} {row['room']:<10}")
    if len(rows) > limit:
        print(f"... ({len(rows) - limit} more rows; use --export-csv to save all)")


def export_csv(schedule: list[dict[str, str]], path: Path) -> None:
    fieldnames = ["day", "period", "session", "specialty", "module", "module_name", "type", "groups", "teacher", "room"]
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8-sig") as file:
        writer = csv.DictWriter(file, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(schedule)
    print(f"Saved {len(schedule)} scheduled sessions to {path}")


def export_xlsx(schedule: list[dict[str, str]], timeslots: list[TimeSlot], path: Path) -> None:
    """One weekly grid per specialty (days x periods) plus a filterable list."""
    periods = list(dict.fromkeys(slot.period for slot in timeslots))
    # The Algerian study week starts on Saturday.
    days = sorted(dict.fromkeys(slot.day for slot in timeslots), key=lambda day: day != "Samedi")
    thin = Side(style="thin", color="808080")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    fills = {"Cours": "DDEBF7", "TD": "E2EFDA", "TP": "FCE4D6"}
    wrap = Alignment(horizontal="center", vertical="center", wrap_text=True)

    def style(cell, header: bool = False) -> None:
        cell.border, cell.alignment = border, wrap
        cell.font = Font(name="Arial", size=9, bold=header, color="FFFFFF" if header else "000000")
        if header:
            cell.fill = header_fill

    wb = Workbook()
    wb.remove(wb.active)
    for specialty in sorted({row["specialty"] for row in schedule}):
        ws = wb.create_sheet(re.sub(r"[\\/*?:\[\]]", "-", specialty)[:31])
        rows = [row for row in schedule if row["specialty"] == specialty]
        ws.append([f"Emploi du temps - {specialty}"])
        ws["A1"].font = Font(name="Arial", size=14, bold=True)
        ws.append(["Jour", *periods])
        for cell in ws[2]:
            style(cell, header=True)
        for day in days:
            texts, types = [], []
            for period in periods:
                here = [row for row in rows if row["day"] == day and row["period"] == period]
                texts.append("\n\n".join(
                    f"{row['module_name']}\n{row['type']} ({', '.join(g.rsplit('-', 1)[-1] for g in row['groups'].split(', '))})"
                    f"\n{row['teacher']}\nSalle {row['room']}"
                    for row in here
                ))
                types.append({row["type"] for row in here})
            ws.append([day, *texts])
            line = ws.max_row
            for cell in ws[line]:
                style(cell)
            ws.cell(line, 1).font = Font(name="Arial", bold=True)
            for column, kinds in enumerate(types, start=2):
                if len(kinds) == 1:
                    ws.cell(line, column).fill = PatternFill("solid", fgColor=fills.get(next(iter(kinds)), "FFFFFF"))
            entries = max(text.count("Salle ") for text in texts)
            ws.row_dimensions[line].height = max(40, 68 * entries)
        ws.column_dimensions["A"].width = 12
        for column in range(2, len(periods) + 2):
            ws.column_dimensions[get_column_letter(column)].width = 22
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    schedule = sorted(schedule, key=lambda row: days.index(row["day"]))
    ws = wb.create_sheet("Toutes les seances")
    columns = ["day", "period", "specialty", "module_name", "type", "groups", "teacher", "room"]
    ws.append(["Jour", "Horaire", "Niveau", "Module", "Type", "Groupes", "Enseignant", "Salle"])
    for row in schedule:
        ws.append([row[name] for name in columns])
    for line in ws.iter_rows():
        for cell in line:
            style(cell, header=cell.row == 1)
    for letter, width in zip("ABCDEFGH", (12, 14, 14, 40, 8, 30, 28, 10)):
        ws.column_dimensions[letter].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    print(f"Saved the weekly timetable to {path.resolve()}")


def print_quality(schedule: list[dict[str, str]], timeslots: list[TimeSlot]) -> None:
    periods = list(dict.fromkeys(slot.period for slot in timeslots))
    load: dict[tuple[str, str], set[int]] = defaultdict(set)
    for row in schedule:
        for gid in filter(None, row["groups"].split(", ")):
            load[gid, row["day"]].add(periods.index(row["period"]))
    single = sum(len(v) == 1 for v in load.values())
    long_run = sum(any({k, k + 1, k + 2, k + 3} <= v for k in v) for v in load.values())
    gaps = sum(max(v) - min(v) + 1 - len(v) for v in load.values())
    print(f"Samedi sessions: {sum(row['day'] == 'Samedi' for row in schedule)}")
    print(f"Group-days with one session: {single} | with 4+ sessions in a row: {long_run} | empty slots: {gaps}")


def main() -> None:
    parser = argparse.ArgumentParser(description="MOD.ETU.CAS weekly timetable optimizer (Excel + PuLP).")
    parser.add_argument("--excel", "--db", dest="excel", type=Path,
                        default=Path(__file__).with_name("MOD_ETU_CAS_data_initiale_master.xlsx"),
                        help="Path to the Excel database (.xlsx). --db is an alias.")
    parser.add_argument("--inspect", action="store_true", help="Print worksheet names, row counts, and columns.")
    parser.add_argument("--dry-run", action="store_true", help="Load and validate workbook inputs without invoking the solver.")
    parser.add_argument("--specialty", type=str, default=None, help='Filter one specialty/year, e.g. "2MIR M1" or "2MIR-M1".')
    parser.add_argument("--no-saturday", action="store_true", help="Exclude Saturday from weekly time slots.")
    parser.add_argument("--time-limit", type=int, default=240, help="Solver time limit in seconds (default: 240).")
    parser.add_argument("--verbose", action="store_true", help="Show the solver log.")
    parser.add_argument("--export-csv", type=Path, default=None, help="Export the solved timetable to CSV.")
    parser.add_argument("--export-xlsx", type=Path, default=Path(__file__).with_name("emploi_du_temps.xlsx"),
                        help="Weekly timetable Excel file (created by default).")
    parser.add_argument("--show", action="store_true", help="Also print the sessions in the terminal.")
    args = parser.parse_args()

    if args.time_limit <= 0:
        parser.error("--time-limit must be a positive integer.")

    if args.inspect:
        inspect_excel_schema(args.excel)
        return

    data = load_from_excel(args.excel, specialty_filter=args.specialty, include_saturday=not args.no_saturday)
    print(f"Mode: {data.mode}")
    print(f"Loaded: {len(data.sessions)} sessions, {len(data.rooms)} rooms, {len(data.teachers)} teachers, {len(data.groups)} groups, {len(data.timeslots)} weekly slots")
    for warning in data.warnings:
        print(f"[warning] {warning}")

    if args.dry_run:
        print("Dry run completed: workbook loaded successfully; the solver was not started.")
        return

    schedule = build_and_solve_timetable(data, time_limit_sec=args.time_limit, verbose=args.verbose)
    print_quality(schedule, data.timeslots)
    if args.show:
        print_schedule(schedule)
    if args.export_csv:
        export_csv(schedule, args.export_csv)
    try:
        export_xlsx(schedule, data.timeslots, args.export_xlsx)
    except PermissionError:
        raise SystemExit(f"Close {args.export_xlsx.name} in Excel, then run again.")


if __name__ == "__main__":
    main()
