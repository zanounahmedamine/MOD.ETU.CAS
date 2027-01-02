# MOD.ETU.CAS

MOD.ETU.CAS is a Python project for managing and optimizing faculty teaching
resources and weekly timetables. The current runnable feature is a timetable
optimizer with two input versions: an SQLite database version and an Excel
workbook version.

The wider project also specifies student distribution, teacher and room
management, administrative validation, and historical data preservation.
Those are project goals; this repository is not yet a complete administrative
application or user interface.

## Current Features

- Read timetable inputs from SQLite or an Excel workbook.
- Schedule each loaded session once.
- Prevent room, assigned-teacher, and participating-group conflicts within a
  time slot.
- Respect teacher availability, room capacity, and room/session compatibility
  when the source provides those values.
- Minimize the currently implemented slot-preference objective.
- Print a schedule and optionally export all scheduled sessions to CSV.
- Use PuLP/CBC by default, without requiring a Gurobi license.

The optimizer currently minimizes late/Saturday slot penalties and mildly
prefers reference room and time assignments. These are implementation
preferences, not a substitute for confirming the administration's final
optimization priorities.

## Requirements and Setup

- Python 3.10 or newer
- Packages listed in [requirements.txt](requirements.txt)

From the repository root in PowerShell, install dependencies using the same
Python interpreter that you will use to run the optimizer:

```powershell
python -m pip install -r requirements.txt
```

If multiple Python versions are installed, use the full interpreter path for
both commands. For example:

```powershell
& 'C:\Users\pc\AppData\Local\Programs\Python\Python313\python.exe' -m pip install -r requirements.txt
```

PuLP/CBC is the default solver. Gurobi is optional; using `--solver gurobi`
requires `gurobipy` and an appropriate Gurobi license.

## Choose an Input Version

Run commands from the repository root.

### Excel workbook

The Excel entry point is [optimizer_excel.py](src/mod_etu_cas/optimizer_excel.py).
Without `--excel`, it uses
`docs\database\MOD_ETU_CAS_data_initiale_master.xlsx`.

Validate the default workbook without solving:

```powershell
python src\mod_etu_cas\optimizer_excel.py --dry-run
```

Use another workbook by passing its path. New workbooks may contain different
records and row counts; they do not require code changes if they keep the
recognized sheet names and required headers:

```powershell
python src\mod_etu_cas\optimizer_excel.py --excel "C:\path\to\new_data.xlsx" --dry-run
```

Solve using a new workbook and write the full timetable to CSV:

```powershell
python src\mod_etu_cas\optimizer_excel.py --excel "C:\path\to\new_data.xlsx" --export-csv "C:\path\to\timetable.csv"
```

For example, to try the mock workbook from Downloads:

```powershell
python src\mod_etu_cas\optimizer_excel.py --excel "C:\Users\pc\Downloads\MOD_ETU_CAS_mock_data_master.xlsx" --dry-run
python src\mod_etu_cas\optimizer_excel.py --excel "C:\Users\pc\Downloads\MOD_ETU_CAS_mock_data_master.xlsx" --export-csv "C:\Users\pc\Desktop\Pon\MOD.ETU.CAS\timetable.csv"
```

The Excel loader expects these sheets:

| Sheet | Data used |
|---|---|
| `TEACHER_MASTER` | Teacher IDs and names |
| `GROUPES` | Group IDs, academic level, and student counts |
| `SALLES` | Room names, capacity, type, and compatible session types |
| `CRENEAUX` | Slot numbers and periods |
| `ELIGIBILITE` | Teacher/module/session-type eligibility |
| `DISPONIBILITE_ENS` | Teacher availability by day and period |
| `REF_SEANCES_ANCIENNES` | Sessions and their reference assignments |
| `REF_GROUPES_ANCIENS` | Groups participating in each session |

Use the existing master workbook as the template. Keep these sheet names and
their required header rows; extra columns are ignored. `--inspect` prints a
workbook's sheets, headers, and populated row counts. If a workbook has a
different layout, map it to this template before running the optimizer.

### SQLite database

The database entry point is [optimizer.py](src/mod_etu_cas/optimizer.py). By
default it searches `docs\` for one SQLite database; specify `--db` to choose a
file explicitly.

```powershell
python src\mod_etu_cas\optimizer.py --dry-run
python src\mod_etu_cas\optimizer.py --db "C:\path\to\database.db" --dry-run
python src\mod_etu_cas\optimizer.py --db "C:\path\to\database.db" --export-csv "C:\path\to\timetable.csv"
```

The SQLite loader uses the normalized session tables when `SESSIONS_MASTER`
contains data. Otherwise, it uses the provisional `REF_OLD_SESSIONS` source.
Use `--inspect` to print the database's tables, columns, and row counts.

## Common Options

Both entry points support:

| Option | Purpose |
|---|---|
| `--dry-run` | Load and validate inputs without running the solver |
| `--inspect` | Display workbook or database structure |
| `--specialty 2MIR-M1` | Restrict the run to one specialty/year |
| `--no-saturday` | Exclude Saturday |
| `--time-limit 120` | Set the solver time limit in seconds |
| `--solver cbc` | Use CBC (default); `gurobi` is optional |
| `--export-csv timetable.csv` | Export all scheduled sessions |

The console displays up to 40 rows. The CSV export, when requested, contains
the complete schedule. A CSV path without a drive/root is relative to the
current working directory.

## Input Data and Limitations

- Blank or unknown source values are not invented. The optimizer prints
  warnings when missing data relaxes a constraint.
- The reference teacher on an old session is retained as a provisional fixed
  assignment when no eligibility rows are present. Sessions without a teacher
  are marked `UNASSIGNED`.
- Teacher availability and eligibility are separate inputs.
- Excel room availability and the workbook's `PRIORITES` sheet are not
  currently used by the optimizer.
- The current objective is a technical preference model, not an administrative
  approval. Review the resulting timetable before adopting it.
- Student distribution is not optimized by this timetable command.
- The project does not yet include a complete administration UI, user/role
  management, or a full test suite.

See [PROJECT_CONTEXT.md](PROJECT_CONTEXT.md) for agreed project rules, and the
design documents in [docs](docs) for the architecture, database, requirements,
and mathematical model.

## Data Privacy

Workbooks and databases may contain student or staff data. Do not commit
confidential or personal data to a public repository. Validate source data
with the administration and retain historical records as required by the
project rules.