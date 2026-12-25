# CareerHub Python Apps

The Python folder contains two independent local applications. They have separate source folders, run commands, ports, and SQLite databases; neither reads or writes the other's records.

| App | Purpose | Run command | Local URL | Database |
|---|---|---|---|---|
| Job Tracker | Existing manual application tracker | `.\job_tracker\run.ps1` | `http://127.0.0.1:5000` | `job_tracker\database.db` |
| Resume Matcher | Resume-matched listings from public job APIs plus its own pipeline | `.\career_matcher\run.ps1` | `http://127.0.0.1:5001` | `career_matcher\career_matcher.db` |

From this `python` folder, run each command in its own PowerShell terminal to use both apps at the same time. Their ports and databases do not overlap.

Set up each app independently from its own folder:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirement.txt
.\run.ps1
```

Each app also has its own README with its features and data-handling notes: [Job Tracker](./job_tracker/README.md) and [Resume Matcher](./career_matcher/README.md).

Both apps are single-user local prototypes without authentication or per-user data isolation. Do not expose either one as a shared public service until that is implemented.
