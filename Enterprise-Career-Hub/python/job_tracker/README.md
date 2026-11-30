# CareerHub Job Tracker

This is the existing application tracker, kept separate from the Resume Matcher. It listens on `http://127.0.0.1:5000` and uses `database.db` in this folder.

## Run

From this folder in PowerShell:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirement.txt
.\run.ps1
```

Portal passwords are not stored. Use the optional password-manager item name field to identify a login in your password manager. On startup, the app clears legacy plain-text portal usernames and passwords from the old database. Legacy spreadsheet password columns are ignored and exports omit passwords.

