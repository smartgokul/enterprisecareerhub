# CareerHub Resume Matcher

This is the separate resume-based job discovery app. It listens on `http://127.0.0.1:5001` and stores its application records, profile, and cached public listings in `career_matcher.db` in this folder.

## Run

From this folder in PowerShell:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirement.txt
.\run.ps1
```

Upload a PDF, DOCX, or TXT resume, or enter skills and target roles manually. The resume is parsed locally; the original file and full text are not saved or sent to job providers. Only detected skills, target roles, and preferred location are stored. Recommendations use transparent keyword matching and link to Remotive or Arbeitnow.

This is a single-user local prototype. Do not expose it as a shared service without authentication and per-user data isolation.
