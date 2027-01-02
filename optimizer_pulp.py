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
from openpyxl import load_workbook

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
    """Soft preference: avoid Saturday and late afternoon slots."""
    penalty = 3.0 if day == "Samedi" else 0.0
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
    if sorted(key[0] for key in chosen) != sorted(groups_of):
        raise RuntimeError(
            "No valid timetable found: the problem is infeasible, or the time limit "
            "is too short (try --time-limit 900 --verbose)."
        )


def build_and_solve_timetable(
    data: ProblemData, time_limit_sec: int = 300, keep_reference_bonus: float = 0.25, verbose: bool = False
) -> list[dict[str, str]]:
    group_by_id = {group.id: group for group in data.groups}
    room_by_id = {room.id: room for room in data.rooms}
    teacher_by_id = {teacher.id: teacher for teacher in data.teachers}
    slot_by_id = {slot.id: slot for slot in data.timeslots}

    feasible_keys: list[tuple[str, str, str, str]] = []
    objective_cost: dict[tuple[str, str, str, str], float] = {}

    for session in data.sessions:
        compatible_rooms = [room for room in data.rooms if _is_room_compatible(room, session, group_by_id)]
        if not compatible_rooms:
            raise ValueError(f"No compatible room for {session.id} ({session.module_id}, {session.session_type}). Check SALLES capacity/compatibility.")
        teacher_candidates = list(session.eligible_teachers) if session.eligible_teachers else ["TBD"]
        added = 0
        for room in compatible_rooms:
            room_unavailable = data.unavailable_room_slots.get(room.id, set())
            for tid in teacher_candidates:
                teacher_unavailable = teacher_by_id[tid].unavailable_slots if tid in teacher_by_id else frozenset()
                for slot in data.timeslots:
                    if slot.id in room_unavailable or slot.id in teacher_unavailable:
                        continue
                    key = (session.id, room.id, tid, slot.id)
                    feasible_keys.append(key)
                    cost = slot.penalty
                    if session.preferred_slot and slot.id == session.preferred_slot:
                        cost -= keep_reference_bonus
                    if session.preferred_room and room.id == session.preferred_room:
                        cost -= keep_reference_bonus
                    objective_cost[key] = cost
                    added += 1
        if added == 0:
            raise ValueError(f"No feasible room/teacher/slot combination for session {session.id}.")

    model = pulp.LpProblem("MOD_ETU_CAS_Timetable", pulp.LpMinimize)
    x = {key: _binary(model, f"x{index}") for index, key in enumerate(feasible_keys)}
    model += pulp.lpSum(objective_cost[key] * x[key] for key in feasible_keys)

    # Index the variables once; each constraint then reads its own list.
    by_session: dict[str, list] = defaultdict(list)
    by_room: dict[tuple[str, str], list] = defaultdict(list)
    by_teacher: dict[tuple[str, str], list] = defaultdict(list)
    by_group: dict[tuple[str, str], list] = defaultdict(list)
    groups_of = {session.id: session.groups for session in data.sessions}
    for key in feasible_keys:
        sid, rid, tid, slot_id = key
        by_session[sid].append(x[key])
        by_room[rid, slot_id].append(x[key])
        if tid != "TBD":  # TBD does not block a real teacher
            by_teacher[tid, slot_id].append(x[key])
        for gid in groups_of[sid]:
            by_group[gid, slot_id].append(x[key])

    # 1) Every session exactly once.
    for variables in by_session.values():
        model += pulp.lpSum(variables) == 1

    # 2) Room, 3) teacher and 4) group collisions.
    for index in (by_room, by_teacher, by_group):
        for variables in index.values():
            model += pulp.lpSum(variables) <= 1

    model.solve(_make_solver(time_limit_sec, verbose))

    # Accept a solution only if it is complete and integral (the time limit may
    # stop the solver before it proves optimality).
    chosen = [key for key in feasible_keys if (x[key].value() or 0) > 0.99]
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


def main() -> None:
    parser = argparse.ArgumentParser(description="MOD.ETU.CAS weekly timetable optimizer (Excel + PuLP).")
    parser.add_argument("--excel", "--db", dest="excel", type=Path,
                        default=Path(__file__).with_name("MOD_ETU_CAS_data_initiale_master.xlsx"),
                        help="Path to the Excel database (.xlsx). --db is an alias.")
    parser.add_argument("--inspect", action="store_true", help="Print worksheet names, row counts, and columns.")
    parser.add_argument("--dry-run", action="store_true", help="Load and validate workbook inputs without invoking the solver.")
    parser.add_argument("--specialty", type=str, default=None, help='Filter one specialty/year, e.g. "2MIR M1" or "2MIR-M1".')
    parser.add_argument("--no-saturday", action="store_true", help="Exclude Saturday from weekly time slots.")
    parser.add_argument("--time-limit", type=int, default=300, help="Solver time limit in seconds (default: 300).")
    parser.add_argument("--verbose", action="store_true", help="Show the solver log.")
    parser.add_argument("--export-csv", type=Path, default=None, help="Export the solved timetable to CSV.")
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
    print_schedule(schedule)
    if args.export_csv:
        export_csv(schedule, args.export_csv)


if __name__ == "__main__":
    main()
