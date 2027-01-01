# PROJECT MOD.ETU.CAS — Master Project Context

## 1. Project Overview

We are developing MOD.ETU.CAS, a university faculty-wide system for managing and optimizing:

- Student distribution into Sections and Groups.
- Teacher management and teaching eligibility.
- Classroom and room management.
- Academic modules and teaching sessions.
- Weekly timetable generation.
- Administrative validation and modifications.

The system must combine administrative management, database design, mathematical optimization and a user interface.

The development environment is:

- Python
- Git and GitHub
- VS Code
- Gurobi for mathematical optimization
- A relational database

GitHub repository:
https://github.com/zanounahmedamine/MOD.ETU.CAS

---

## 2. Academic Structure

The academic hierarchy is:

Specialty → Academic Year → Section → Groups

Rules:

- A specialty and academic year can contain several Sections.
- Each Section contains two or more Groups.
- Group numbering can repeat across different Sections.
- Every Group must have a unique Group_ID.
- Do not assume that every Section contains exactly two Groups.
- The file `math l1` contains more than two Groups. All its Groups must be extracted and preserved.

### Teaching Sessions

There are three types:

- Cours
- TD
- TP

Rules:

- A Cours is shared by all Groups belonging to its Section.
- TD and TP can involve one Group or several Groups.
- Group combinations are defined administratively.
- A module can have TD without TP, or TP without TD.
- A module can have multiple sessions of the same type.
- The administration defines the number of sessions.
- Each individual session lasts 90 minutes.
- A module and its sessions must be represented separately in the database.

Use a SESSION_GROUPS relationship to identify all Groups participating in each session.

---

## 3. Student Distribution

Student distribution is an administrative responsibility.

However, the program must generate suggestions to balance:

- Student numbers between Sections.
- Student numbers between Groups.
- Teacher availability.
- Number of qualified teachers.
- Teaching feasibility.

The administration can:

- Accept suggestions.
- Modify student assignments.
- Add or remove students.
- Move students between Groups or Sections.

Critical rule:

Once the administration manually modifies the distribution, its version becomes authoritative.

The system must not automatically regenerate suggestions or overwrite administrative modifications.

It may display warnings about imbalance or capacity, but it must preserve the approved distribution.

Student distribution optimization and timetable optimization are two separate processes.

---

## 4. Teacher Management

All teacher data must be stored in one central table:

`TEACHER_MASTER`

Available fields include:

- Teacher_ID
- Nom
- Prenom
- Grade
- Sector
- Status
- Source
- Notes

The initial teacher roster was organized into four sectors:

- Alg
- ANA
- PS
- RO

The previously transcribed roster contained 248 records:

- Alg: 45
- ANA: 84
- PS: 46
- RO: 73

Preserve original grade values exactly as supplied. Do not merge or normalize grades without administrative confirmation.

### Administrative Management

Only the administration can:

- Add newly recruited teachers.
- Modify teacher information.
- Change teacher status.
- Record retirement or departure.
- Reactivate a teacher if necessary.

Possible statuses:

- Active
- Retired
- Inactive
- On Leave

Important:

Never delete retired or former teachers from the database.

Preserve their historical timetable records and relationships.

### Eligibility

Teacher eligibility to teach a module is explicitly determined by the administration.

Do not infer eligibility automatically from:

- Grade
- Sector
- Name
- Previous teaching assignments

Keep eligibility separate from availability.

Use:

`TEACHER_MODULE_ELIGIBILITY`

### Change History

Create:

`TEACHER_CHANGE_LOG`

It should record:

- Change_ID
- Teacher_ID
- Change_Type
- Old_Value
- New_Value
- Change_Date
- Modified_By

---

## 5. Room Management

The administration defines:

- Room_ID
- Room name
- Room capacity
- Room type
- Room availability

Room compatibility is STRICT.

The session must be assigned to a compatible room.

Do not assume which room types are suitable for Cours, TD or TP. These compatibility rules must be provided by the administration.

---

## 6. Global Optimization Settings

The agreed settings are:

| Parameter | Value |
|---|---|
| Teacher selection | Choice |
| Time selection | Flexible |
| Room type | Strict |
| Groups | Mixed |
| Timetable | Weekly |
| Session duration | 90 minutes |

Meaning:

- The solver selects an eligible teacher.
- The solver selects a feasible time.
- Room type compatibility is mandatory.
- Sessions may involve multiple Groups.
- The timetable repeats weekly.

---

## 7. Mathematical Optimization Model

Sets:

- S: Teaching sessions
- P: Teachers
- R: Rooms
- G: Groups
- D: Days
- T: Candidate time slots

Parameters:

- m(s): Module associated with session s
- G_s: Groups participating in session s
- E(p,m): Teacher eligibility
- N_g: Number of students in Group g
- C_r: Room capacity
- A(p,t): Teacher availability
- B(r,t): Room availability
- K(s,r): Room/session compatibility
- Duration = 90 minutes

Decision variable:

`x(s,p,r,d,t) = 1` if session s is assigned to teacher p, room r, day d and start time t; otherwise 0.

Main constraints:

1. Every session must be scheduled exactly once.
2. The teacher must be eligible for the module.
3. The teacher must be available.
4. The room must be available.
5. Room capacity must be sufficient.
6. Room/session compatibility must be respected.
7. No teacher can teach two overlapping sessions.
8. No room can host two overlapping sessions.
9. No participating Group can attend two overlapping sessions.
10. All sessions have a duration of 90 minutes.

Use weekly scheduling, without a specific calendar date.

The objective function must be defined after the administration's priorities are established. Do not invent optimization priorities.

---

## 8. Database Design

The database must distinguish clearly between:

- Teachers
- Modules
- Sessions
- Rooms
- Room types
- Students
- Specialties
- Academic years
- Sections
- Groups
- Teacher eligibility
- Teacher availability
- Room availability
- Session participation

Suggested central tables:

- PROJECT_SETTINGS
- SPECIALTIES
- ACADEMIC_YEARS
- SPECIALTY_YEARS
- SECTIONS_MASTER
- GROUPS_MASTER
- STUDENTS
- MODULES_MASTER
- MODULE_SESSION_CONFIG
- SESSIONS_MASTER
- SESSION_GROUPS
- TEACHER_MASTER
- TEACHER_MODULE_ELIGIBILITY
- TEACHER_AVAILABILITY
- TEACHER_CHANGE_LOG
- ROOM_MASTER
- ROOM_TYPES
- ROOM_AVAILABILITY
- TIME_SLOTS_MASTER
- GROUPING_PROPOSALS
- GROUPING_PROPOSAL_DETAILS
- ADMIN_CHANGE_LOG
- VALIDATION_QUEUE

Avoid duplicating data between tables.

Use unique IDs and foreign keys to preserve relationships.

---

## 9. Excel Data Management

Several Excel workbooks and timetable PDFs were used as sources.

The original consolidated workbook contained:

- 303 timetable records.
- 91 extracted teacher records.
- 67 room records.
- 83 subject rows.

A separate teacher roster was later transcribed with 248 records.

Important instructions:

1. Preserve all existing information from previous workbooks.
2. Do not delete historical data.
3. Integrate new information into the appropriate central tables.
4. Avoid creating duplicate records.
5. Do not invent missing information.
6. Preserve original source information.
7. `math l1` must support more than two Groups.
8. Put uncertain, incomplete or potentially incorrect data in RED in the exact cells requiring administrative review.
9. Red means "requires verification or correction", not necessarily "incorrect".
10. Keep only the essential agreed sheets in the final workbook.
11. Before removing any unnecessary sheet, transfer its useful data into the appropriate central sheet.

The teacher information must be consolidated into one central sheet containing all available teacher data.

---

## 10. Data Quality and Administrative Validation

The administration is responsible for validating:

- Teacher identities.
- Teacher eligibility.
- Teacher status.
- Room capacities.
- Room types.
- Module information.
- Student assignments.
- Group sizes.
- Session configurations.

Do not automatically correct uncertain data.

Highlight uncertain or erroneous information in red in the relevant cells.

Maintain a clear distinction between:

- Validated information.
- Missing information.
- Uncertain information.
- Incorrect information.

---

## 11. GitHub Project Structure

Repository:

`MOD.ETU.CAS`

Suggested architecture:

```text
MOD.ETU.CAS/
│
├── README.md
├── requirements.txt
├── .gitignore
│
├── docs/
│   ├── project_history/
│   │   └── chatgpt_conversation.md
│   ├── requirements/
│   │   ├── functional_requirements.md
│   │   └── administrative_rules.md
│   ├── database/
│   │   └── database_design.md
│   └── optimization/
│       └── mathematical_model.md
│
├── data/
│   ├── raw/
│   ├── processed/
│   └── templates/
│
├── database/
│   ├── schema.sql
│   └── migrations/
│
├── src/
│   ├── models/
│   ├── services/
│   ├── optimization/
│   ├── validation/
│   └── interface/
│
├── tests/
│
└── main.py
```

Use Git for version control and GitHub for collaboration.

The repository should remain private while it contains confidential university or personal data.

Use branches and Pull Requests to review changes before merging them into main.

---

## 12. Development Instructions

Work progressively.

Do not start generating the entire application at once.

Recommended development phases:

1. Finalize functional specifications.
2. Finalize the relational database schema.
3. Validate and clean source data.
4. Implement administrative management.
5. Implement student distribution.
6. Implement teacher, room and module management.
7. Implement the mathematical optimization model.
8. Integrate Gurobi.
9. Implement timetable validation.
10. Develop the user interface.
11. Test the entire system.

For every development step:

- Explain the design.
- Provide complete and understandable code.
- Use clear variable names.
- Add useful comments.
- Explain the database relationships.
- Include tests.
- Preserve all previously validated project decisions.

## 13. Most Important Working Rules

You must act as a technical project assistant and software architect.

- Never contradict previously validated decisions without explicitly identifying the conflict.
- Never invent administrative information.
- Ask for clarification when a necessary rule is missing.
- Preserve historical data.
- Keep teacher eligibility separate from availability.
- Keep modules separate from sessions.
- Keep Sections separate from Groups.
- Never assume a Section contains exactly two Groups.
- Never overwrite manually approved student distributions.
- Keep uncertain information visible for administrative correction.
- Design the system for the entire faculty, not just one specialty.

**Current objective:** Establish the official technical documentation and database architecture of MOD.ETU.CAS before implementing the Python application.
