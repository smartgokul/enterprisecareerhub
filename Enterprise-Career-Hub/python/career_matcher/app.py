import html
import json
import logging
import os
import re
from datetime import date, datetime, timedelta, timezone
from html.parser import HTMLParser
from io import BytesIO
from urllib.error import URLError
from urllib.parse import urlparse
from urllib.request import Request, urlopen

import pandas as pd
from docx import Document
from flask import Flask, flash, redirect, render_template, request, send_file, url_for
from pypdf import PdfReader
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import inspect, text

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "development-only-change-me")
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024

db_path = os.environ.get(
    "CAREER_MATCHER_DATABASE_PATH",
    os.path.join(os.path.dirname(__file__), "career_matcher.db"),
)
app.config["SQLALCHEMY_DATABASE_URI"] = f"sqlite:///{db_path}"
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
db = SQLAlchemy(app)
logger = logging.getLogger(__name__)

APPLICATION_STATUSES = [
    "Saved",
    "Applied",
    "Screening",
    "Interview",
    "Offer",
    "Rejected",
    "On hold",
]
JOB_CACHE_TTL = timedelta(hours=8)
JOBS_PER_PAGE = 12
MAX_RESUME_SIZE = 5 * 1024 * 1024
MAX_RESUME_PAGES = 50
JOB_FEEDS = {
    "remotive": {
        "name": "Remotive",
        "url": "https://remotive.com/api/remote-jobs?category=software-dev&limit=100",
    },
    "arbeitnow": {
        "name": "Arbeitnow",
        "url": "https://www.arbeitnow.com/api/job-board-api",
    },
}
SKILL_ALIASES = {
    "Python": ("python",),
    "Java": ("java",),
    "JavaScript": ("javascript", "js"),
    "TypeScript": ("typescript",),
    "C#": ("c#", "c sharp", "csharp"),
    "C++": ("c++", "cpp"),
    "Go": ("golang", "go"),
    "Rust": ("rust",),
    "Ruby": ("ruby",),
    "PHP": ("php",),
    "Kotlin": ("kotlin",),
    "Swift": ("swift",),
    "Scala": ("scala",),
    ".NET": (".net", "dotnet", "asp.net"),
    "React": ("react", "react.js", "reactjs"),
    "Angular": ("angular",),
    "Vue": ("vue", "vue.js", "vuejs"),
    "Node.js": ("node.js", "nodejs",),
    "Django": ("django",),
    "Flask": ("flask",),
    "FastAPI": ("fastapi",),
    "Spring Boot": ("spring boot",),
    "SQL": ("sql", "structured query language"),
    "PostgreSQL": ("postgresql", "postgres"),
    "MySQL": ("mysql",),
    "MongoDB": ("mongodb", "mongo"),
    "Redis": ("redis",),
    "Kafka": ("kafka",),
    "AWS": ("aws", "amazon web services"),
    "Azure": ("azure", "microsoft azure"),
    "Google Cloud": ("google cloud", "gcp"),
    "Docker": ("docker",),
    "Kubernetes": ("kubernetes", "k8s"),
    "Terraform": ("terraform",),
    "Linux": ("linux",),
    "Git": ("git", "github", "gitlab"),
    "CI/CD": ("ci/cd", "continuous integration", "continuous delivery"),
    "REST APIs": ("rest api", "restful api"),
    "GraphQL": ("graphql",),
    "HTML": ("html",),
    "CSS": ("css",),
    "PowerShell": ("powershell",),
    "Bash": ("bash",),
    "Apache Spark": ("apache spark", "pyspark",),
    "Airflow": ("airflow", "apache airflow"),
    "Databricks": ("databricks",),
    "Snowflake": ("snowflake",),
    "Pandas": ("pandas",),
    "TensorFlow": ("tensorflow",),
    "PyTorch": ("pytorch",),
    "Machine Learning": ("machine learning", "ml"),
    "Artificial Intelligence": ("artificial intelligence", "ai"),
    "NLP": ("natural language processing", "nlp"),
    "Selenium": ("selenium",),
    "Playwright": ("playwright",),
    "Cypress": ("cypress",),
    "Jenkins": ("jenkins",),
    "GitHub Actions": ("github actions",),
    "Android": ("android",),
    "iOS": ("ios",),
    "Flutter": ("flutter",),
    "React Native": ("react native",),
    "Embedded Systems": ("embedded systems", "embedded software"),
    "Networking": ("networking", "computer networks"),
    "Cybersecurity": ("cybersecurity", "information security"),
    "Data Analysis": ("data analysis", "data analytics"),
    "Data Engineering": ("data engineering",),
}
ROLE_ALIASES = {
    "Software Engineer": ("software engineer", "software developer", "sde"),
    "Backend Engineer": ("backend engineer", "back-end engineer", "backend developer", "back-end developer"),
    "Frontend Engineer": ("frontend engineer", "front-end engineer", "frontend developer", "front-end developer"),
    "Full Stack Engineer": ("full stack engineer", "full-stack engineer", "fullstack developer"),
    "Data Engineer": ("data engineer",),
    "Data Scientist": ("data scientist",),
    "Machine Learning Engineer": ("machine learning engineer", "ml engineer"),
    "AI Engineer": ("ai engineer", "artificial intelligence engineer"),
    "DevOps Engineer": ("devops engineer", "dev ops engineer"),
    "Platform Engineer": ("platform engineer",),
    "Site Reliability Engineer": ("site reliability engineer", "sre"),
    "QA Engineer": ("qa engineer", "quality assurance engineer", "test engineer"),
    "Automation Engineer": ("automation engineer",),
    "Security Engineer": ("security engineer", "cybersecurity engineer"),
    "Cloud Engineer": ("cloud engineer",),
    "Mobile Engineer": ("mobile engineer", "android developer", "ios developer", "mobile developer"),
    "Embedded Engineer": ("embedded engineer", "embedded software engineer"),
    "Hardware Engineer": ("hardware engineer",),
    "Electrical Engineer": ("electrical engineer",),
    "Mechanical Engineer": ("mechanical engineer",),
    "Civil Engineer": ("civil engineer",),
    "Network Engineer": ("network engineer",),
    "Systems Engineer": ("systems engineer",),
}


class Application(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    company = db.Column(db.String(100), nullable=False)
    role = db.Column(db.String(100), nullable=False)
    location = db.Column(db.String(100), default="Remote")
    status = db.Column(db.String(50), default="Saved")
    applied_date = db.Column(db.Date, nullable=True)
    follow_up_date = db.Column(db.Date, nullable=True)
    account_reference = db.Column(db.String(150))
    link = db.Column(db.String(255))
    notes = db.Column(db.Text)


class JobFeedCache(db.Model):
    source = db.Column(db.String(30), primary_key=True)
    payload = db.Column(db.Text, nullable=False)
    fetched_at = db.Column(db.DateTime)
    checked_at = db.Column(db.DateTime, nullable=False)
    last_error = db.Column(db.String(255))


class CandidateProfile(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    skills = db.Column(db.Text, nullable=False, default="[]")
    roles = db.Column(db.Text, nullable=False, default="[]")
    preferred_location = db.Column(db.String(120))
    updated_at = db.Column(db.DateTime, nullable=False)


class PlainTextHTMLParser(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.parts = []
        self.ignored_depth = 0

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "style"):
            self.ignored_depth += 1

    def handle_endtag(self, tag):
        if tag in ("script", "style") and self.ignored_depth:
            self.ignored_depth -= 1

    def handle_data(self, data):
        if not self.ignored_depth:
            self.parts.append(data)


def migrate_application_table():
    columns = {column["name"] for column in inspect(db.engine).get_columns("application")}
    with db.engine.begin() as connection:
        if "follow_up_date" not in columns:
            connection.execute(text("ALTER TABLE application ADD COLUMN follow_up_date DATE"))
        if "account_reference" not in columns:
            connection.execute(text("ALTER TABLE application ADD COLUMN account_reference VARCHAR(150)"))

        # Older versions stored portal credentials in plain text. Remove them during upgrade.
        credential_columns = [name for name in ("portal_username", "portal_password") if name in columns]
        if credential_columns:
            assignments = ", ".join(f"{name} = NULL" for name in credential_columns)
            connection.execute(text(f"UPDATE application SET {assignments}"))
        connection.execute(
            text("UPDATE application SET status = 'Interview' WHERE status = 'Interview Scheduled'")
        )


with app.app_context():
    db.create_all()
    migrate_application_table()


def parse_date(value):
    if not value:
        return None
    try:
        return datetime.strptime(value, "%Y-%m-%d").date()
    except ValueError as error:
        raise ValueError("Enter a valid date.") from error


def validate_form():
    company = request.form.get("company", "").strip()
    role = request.form.get("role", "").strip()
    if not company or not role:
        raise ValueError("Company and role are required.")

    status = request.form.get("status", "Saved")
    if status not in APPLICATION_STATUSES:
        raise ValueError("Choose a valid application status.")

    link = request.form.get("link", "").strip()
    if link:
        parsed_link = urlparse(link)
        if parsed_link.scheme not in ("http", "https") or not parsed_link.netloc:
            raise ValueError("Job links must start with http:// or https://.")

    return {
        "company": company,
        "role": role,
        "location": request.form.get("location", "").strip() or "Remote",
        "status": status,
        "applied_date": parse_date(request.form.get("applied_date")),
        "follow_up_date": parse_date(request.form.get("follow_up_date")),
        "account_reference": request.form.get("account_reference", "").strip() or None,
        "link": link or None,
        "notes": request.form.get("notes", "").strip() or None,
    }


def spreadsheet_value(row, column, default=""):
    value = row.get(column, default)
    return default if pd.isna(value) else str(value).strip()


def plain_text_description(description):
    parser = PlainTextHTMLParser()
    parser.feed(html.unescape(str(description or "")))
    parser.close()
    return re.sub(r"\s+", " ", " ".join(parser.parts)).strip()


def term_is_present(term, text):
    pattern = r"(?<![a-z0-9])" + re.escape(term.casefold().strip()) + r"(?![a-z0-9])"
    return re.search(pattern, text.casefold()) is not None


def detect_profile_terms(text, aliases):
    return [
        canonical
        for canonical, terms in aliases.items()
        if any(term_is_present(term, text) for term in terms)
    ]


def parse_profile_terms(value, aliases):
    canonical_names = {
        term.casefold(): canonical
        for canonical, terms in aliases.items()
        for term in (canonical, *terms)
    }
    terms = []
    for raw_term in re.split(r"[,;\n]", value):
        term = raw_term.strip()[:80]
        if term:
            canonical = canonical_names.get(term.casefold(), term)
            if canonical.casefold() not in {existing.casefold() for existing in terms}:
                terms.append(canonical)
        if len(terms) >= 50:
            break
    return terms


def extract_resume_text(uploaded_file):
    filename = (uploaded_file.filename or "").strip()
    extension = os.path.splitext(filename)[1].casefold()
    if extension not in (".pdf", ".docx", ".txt"):
        raise ValueError("Upload a PDF, DOCX, or TXT resume.")

    content = uploaded_file.read(MAX_RESUME_SIZE + 1)
    if len(content) > MAX_RESUME_SIZE:
        raise ValueError("Resume files must be 5 MB or smaller.")

    try:
        if extension == ".pdf":
            reader = PdfReader(BytesIO(content), strict=False)
            if reader.is_encrypted:
                raise ValueError("This PDF is password-protected. Export an unlocked copy first.")
            if len(reader.pages) > MAX_RESUME_PAGES:
                raise ValueError("Resume PDFs are limited to 50 pages.")
            text = "\n".join(page.extract_text() or "" for page in reader.pages)
        elif extension == ".docx":
            document = Document(BytesIO(content))
            paragraphs = [paragraph.text for paragraph in document.paragraphs]
            paragraphs.extend(
                cell.text
                for table in document.tables
                for row in table.rows
                for cell in row.cells
            )
            text = "\n".join(paragraphs)
        else:
            text = content.decode("utf-8-sig")
    except ValueError:
        raise
    except Exception as error:
        logger.warning("Could not parse uploaded %s resume", extension, exc_info=True)
        raise ValueError("Could not read that resume. Try exporting it as a text-based PDF or DOCX.") from error

    text = text[:200000]
    if len(text.strip()) < 40:
        raise ValueError("No readable resume text was found. Scanned PDFs need OCR; you can enter skills manually.")
    return text


def get_candidate_profile():
    profile = db.session.get(CandidateProfile, 1)
    if profile is None:
        return None, [], []
    return profile, json.loads(profile.skills), json.loads(profile.roles)


def match_job_to_profile(job, skills, roles, preferred_location):
    search_text = " ".join(
        [job["title"], job["company"], job["location"], job["category"], *job["tags"], job["description"]]
    )
    matched_skills = [
        skill
        for skill in skills
        if any(term_is_present(alias, search_text) for alias in SKILL_ALIASES.get(skill, (skill,)))
    ]
    title_words = set(re.findall(r"[a-z0-9+#.]+", job["title"].casefold()))
    matched_roles = []
    for role in roles:
        role_aliases = ROLE_ALIASES.get(role, (role,))
        if any(
            set(re.findall(r"[a-z0-9+#.]+", alias.casefold())).issubset(title_words)
            for alias in role_aliases
        ):
            matched_roles.append(role)

    score = len(matched_skills) * 3 + len(matched_roles) * 8
    if preferred_location and preferred_location.casefold() in job["location"].casefold():
        score += 1
    if score == 0:
        return None

    reasons = []
    if matched_roles:
        reasons.append("Role: " + ", ".join(matched_roles))
    if matched_skills:
        reasons.append("Skills: " + ", ".join(matched_skills))
    if preferred_location and preferred_location.casefold() in job["location"].casefold():
        reasons.append("Location preference")
    job["match_score"] = score
    job["matched_skills"] = matched_skills
    job["match_reasons"] = reasons
    return job


def normalize_remotive_job(item):
    if not item.get("title") or not item.get("company_name") or not item.get("url"):
        return None
    return {
        "id": f"remotive:{item.get('id', item['url'])}",
        "source": "Remotive",
        "title": str(item["title"]).strip(),
        "company": str(item["company_name"]).strip(),
        "location": str(item.get("candidate_required_location") or "Remote").strip(),
        "remote": True,
        "job_type": str(item.get("job_type") or "").replace("_", " ").title(),
        "salary": str(item.get("salary") or "").strip(),
        "category": str(item.get("category") or "Software Development").strip(),
        "tags": [str(tag).strip() for tag in item.get("tags", []) if str(tag).strip()],
        "published": str(item.get("publication_date") or ""),
        "description": plain_text_description(item.get("description")),
        "url": str(item["url"]).strip(),
    }


def normalize_arbeitnow_job(item):
    if not item.get("title") or not item.get("company_name") or not item.get("url"):
        return None
    engineering_terms = (
        "engineer", "engineering", "developer", "software", "data", "devops",
        "frontend", "front-end", "backend", "back-end", "qa", "cloud",
        "embedded", "hardware", "electrical", "mechanical", "civil",
        "chemical", "industrial", "network", "security", "it ",
    )
    job_keywords = " ".join(
        [str(item.get("title") or ""), *(str(tag) for tag in item.get("tags", []))]
    ).casefold()
    if not any(term in job_keywords for term in engineering_terms):
        return None
    created_at = item.get("created_at")
    if isinstance(created_at, (int, float)):
        published = datetime.fromtimestamp(created_at, timezone.utc).isoformat()
    else:
        published = str(created_at or "")
    return {
        "id": f"arbeitnow:{item.get('slug', item['url'])}",
        "source": "Arbeitnow",
        "title": str(item["title"]).strip(),
        "company": str(item["company_name"]).strip(),
        "location": str(item.get("location") or "Not specified").strip(),
        "remote": bool(item.get("remote")),
        "job_type": ", ".join(str(job_type).strip() for job_type in item.get("job_types", [])),
        "salary": str(item.get("salary") or "").strip(),
        "category": "",
        "tags": [str(tag).strip() for tag in item.get("tags", []) if str(tag).strip()],
        "published": published,
        "description": plain_text_description(item.get("description")),
        "url": str(item["url"]).strip(),
    }


def is_source_job_url(source, url):
    parsed_url = urlparse(url)
    if parsed_url.scheme != "https" or not parsed_url.hostname:
        return False
    allowed_domain = {
        "Remotive": "remotive.com",
        "Arbeitnow": "arbeitnow.com",
    }.get(source)
    return bool(
        allowed_domain
        and (parsed_url.hostname == allowed_domain or parsed_url.hostname.endswith("." + allowed_domain))
    )


def fetch_job_feed(source):
    cached = db.session.get(JobFeedCache, source)
    now = datetime.now(timezone.utc).replace(tzinfo=None)
    if cached and now - cached.checked_at < JOB_CACHE_TTL:
        jobs = json.loads(cached.payload)
        error = None
        if cached.last_error:
            error = (
                f"{JOB_FEEDS[source]['name']} is temporarily unavailable; showing its last cached results."
                if jobs
                else cached.last_error
            )
        return jobs, cached.fetched_at, error

    feed = JOB_FEEDS[source]
    request_object = Request(
        feed["url"],
        headers={"User-Agent": "CareerHub/1.0 (public job discovery)"},
    )
    try:
        with urlopen(request_object, timeout=15) as response:
            payload = json.loads(response.read().decode("utf-8"))
        raw_jobs = payload.get("jobs") if source == "remotive" else payload.get("data")
        if not isinstance(raw_jobs, list):
            raise ValueError(f"{feed['name']} returned an unexpected response.")

        normalizer = normalize_remotive_job if source == "remotive" else normalize_arbeitnow_job
        jobs = [
            job
            for item in raw_jobs
            if isinstance(item, dict)
            and (job := normalizer(item)) is not None
            and is_source_job_url(job["source"], job["url"])
        ]
        if cached is None:
            cached = JobFeedCache(source=source, payload="[]", checked_at=now)
            db.session.add(cached)
        cached.payload = json.dumps(jobs, ensure_ascii=False)
        cached.fetched_at = now
        cached.checked_at = now
        cached.last_error = None
        db.session.commit()
        return jobs, now, None
    except (URLError, TimeoutError, OSError, UnicodeDecodeError, ValueError) as error:
        db.session.rollback()
        logger.warning("Could not refresh %s job feed: %s", source, error)
        message = (
            f"{feed['name']} is temporarily unavailable; showing its last cached results."
            if cached and json.loads(cached.payload)
            else f"Could not load {feed['name']} listings right now."
        )
        if cached is None:
            cached = JobFeedCache(source=source, payload="[]", checked_at=now)
            db.session.add(cached)
        cached.checked_at = now
        cached.last_error = message
        db.session.commit()
        if cached.fetched_at:
            return json.loads(cached.payload), cached.fetched_at, message
        return [], None, message


def discover_jobs(query, location, work_mode, skills, roles, preferred_location):
    jobs_by_source = {feed["name"]: [] for feed in JOB_FEEDS.values()}
    errors = []
    fetched_times = []
    for source in JOB_FEEDS:
        source_jobs, fetched_at, error = fetch_job_feed(source)
        jobs_by_source[JOB_FEEDS[source]["name"]].extend(source_jobs)
        if fetched_at:
            fetched_times.append(fetched_at)
        if error:
            errors.append(error)

    query_terms = query.casefold().split()
    location_term = location.casefold()
    for jobs in jobs_by_source.values():
        jobs.sort(key=lambda job: job["published"], reverse=True)

    filtered_by_source = {source: [] for source in jobs_by_source}
    for source, source_jobs in jobs_by_source.items():
        for job in source_jobs:
            job = match_job_to_profile(job, skills, roles, preferred_location)
            if job is None:
                continue
            searchable = " ".join(
                [job["title"], job["company"], job["location"], job["category"], *job["tags"], job["description"]]
            ).casefold()
            if query_terms and not all(term in searchable for term in query_terms):
                continue
            if location_term and location_term not in job["location"].casefold():
                continue
            if work_mode == "remote" and not job["remote"]:
                continue
            filtered_by_source[source].append(job)

    filtered = [job for source_jobs in filtered_by_source.values() for job in source_jobs]
    filtered.sort(key=lambda job: (job["match_score"], job["published"]), reverse=True)
    return filtered, errors, max(fetched_times) if fetched_times else None


@app.route("/")
def index():
    applications = Application.query.order_by(
        Application.follow_up_date.asc(), Application.applied_date.desc(), Application.id.desc()
    ).all()
    today = date.today()
    stats = {
        "total": len(applications),
        "active": sum(item.status not in ("Rejected", "Offer") for item in applications),
        "interviews": sum(item.status == "Interview" for item in applications),
        "follow_ups": sum(
            item.follow_up_date is not None
            and item.follow_up_date <= today
            and item.status not in ("Rejected", "Offer")
            for item in applications
        ),
    }
    profile, profile_skills, profile_roles = get_candidate_profile()
    search_query = request.args.get("q", "").strip()[:100]
    search_location = request.args.get("location", "").strip()[:100]
    work_mode = request.args.get("work_mode", "any")
    if work_mode not in ("any", "remote"):
        work_mode = "any"
    if profile and (profile_skills or profile_roles):
        jobs, job_feed_errors, job_feed_updated = discover_jobs(
            search_query,
            search_location,
            work_mode,
            profile_skills,
            profile_roles,
            profile.preferred_location or "",
        )
    else:
        jobs, job_feed_errors, job_feed_updated = [], [], None
    page_count = max(1, (len(jobs) + JOBS_PER_PAGE - 1) // JOBS_PER_PAGE)
    page = min(max(request.args.get("page", 1, type=int), 1), page_count)
    page_jobs = jobs[(page - 1) * JOBS_PER_PAGE : page * JOBS_PER_PAGE]
    return render_template(
        "index.html",
        applications=applications,
        statuses=APPLICATION_STATUSES,
        stats=stats,
        today=today,
        jobs=page_jobs,
        job_count=len(jobs),
        job_page=page,
        job_pages=page_count,
        job_feed_errors=job_feed_errors,
        job_feed_updated=job_feed_updated,
        search_query=search_query,
        search_location=search_location,
        work_mode=work_mode,
        profile=profile,
        profile_skills=profile_skills,
        profile_roles=profile_roles,
    )


@app.route("/profile/resume", methods=["POST"])
def upload_resume():
    uploaded_file = request.files.get("resume")
    if uploaded_file is None or not uploaded_file.filename:
        flash("Choose a PDF, DOCX, or TXT resume to upload.", "danger")
        return redirect(url_for("index"))
    try:
        resume_text = extract_resume_text(uploaded_file)
        skills = detect_profile_terms(resume_text, SKILL_ALIASES)
        roles = detect_profile_terms(resume_text, ROLE_ALIASES)
        if not skills and not roles:
            raise ValueError("No supported skills or roles were detected. Add them manually below.")
        profile = db.session.get(CandidateProfile, 1)
        if profile is None:
            profile = CandidateProfile(id=1, updated_at=datetime.now(timezone.utc).replace(tzinfo=None))
            db.session.add(profile)
        profile.skills = json.dumps(skills, ensure_ascii=False)
        profile.roles = json.dumps(roles, ensure_ascii=False)
        profile.updated_at = datetime.now(timezone.utc).replace(tzinfo=None)
        db.session.commit()
        flash(
            f"Resume analyzed locally: found {len(skills)} skills and {len(roles)} role types. "
            "The original file and full text were not saved.",
            "success",
        )
    except ValueError as error:
        db.session.rollback()
        flash(str(error), "danger")
    except Exception:
        db.session.rollback()
        logger.exception("Could not analyze uploaded resume")
        flash("Could not analyze this resume. Try another PDF, DOCX, or TXT file.", "danger")
    return redirect(url_for("index"))


@app.route("/profile", methods=["POST"])
def update_profile():
    skills = parse_profile_terms(request.form.get("skills", ""), SKILL_ALIASES)
    roles = parse_profile_terms(request.form.get("roles", ""), ROLE_ALIASES)
    location = request.form.get("preferred_location", "").strip()[:120]
    if not skills and not roles:
        flash("Add at least one technology skill or target role to personalize recommendations.", "danger")
        return redirect(url_for("index"))
    profile = db.session.get(CandidateProfile, 1)
    if profile is None:
        profile = CandidateProfile(id=1, updated_at=datetime.now(timezone.utc).replace(tzinfo=None))
        db.session.add(profile)
    profile.skills = json.dumps(skills, ensure_ascii=False)
    profile.roles = json.dumps(roles, ensure_ascii=False)
    profile.preferred_location = location or None
    profile.updated_at = datetime.now(timezone.utc).replace(tzinfo=None)
    try:
        db.session.commit()
        flash("Your job-matching profile has been updated.", "success")
    except Exception:
        db.session.rollback()
        logger.exception("Could not update candidate profile")
        flash("Could not save your job-matching profile. Please try again.", "danger")
    return redirect(url_for("index"))


@app.route("/profile/clear", methods=["POST"])
def clear_profile():
    profile = db.session.get(CandidateProfile, 1)
    if profile:
        db.session.delete(profile)
        db.session.commit()
    flash("Your job-matching profile has been cleared.", "success")
    return redirect(url_for("index"))


@app.route("/add", methods=["POST"])
def add_application():
    try:
        db.session.add(Application(**validate_form()))
        db.session.commit()
        flash("Job added to your pipeline.", "success")
    except ValueError as error:
        db.session.rollback()
        flash(str(error), "danger")
    except Exception:
        db.session.rollback()
        logger.exception("Could not add job application")
        flash("Could not save this job. Please try again.", "danger")
    return redirect(url_for("index"))


@app.errorhandler(413)
def handle_upload_too_large(_error):
    flash("Upload too large. Resume files are limited to 5 MB.", "danger")
    return redirect(url_for("index"))


@app.route("/save-discovered-job", methods=["POST"])
def save_discovered_job():
    company = request.form.get("company", "").strip()
    role = request.form.get("role", "").strip()
    link = request.form.get("link", "").strip()
    location = request.form.get("location", "").strip() or "Remote"
    source = request.form.get("source", "").strip()
    salary = request.form.get("salary", "").strip()
    if not company or not role or source not in {feed["name"] for feed in JOB_FEEDS.values()}:
        flash("This job listing is missing required information.", "danger")
        return redirect(url_for("index"))
    if not is_source_job_url(source, link):
        flash("This job listing has an invalid source link.", "danger")
        return redirect(url_for("index"))

    if Application.query.filter_by(link=link).first():
        flash(f"{company} is already in your application pipeline.", "info")
    else:
        notes = f"Found on {source}."
        if salary:
            notes += f" Listed salary: {salary}."
        db.session.add(
            Application(
                company=company,
                role=role,
                location=location,
                status="Saved",
                link=link,
                notes=notes,
            )
        )
        db.session.commit()
        flash(f"{role} at {company} saved to your pipeline.", "success")
    return redirect(url_for("index"))


@app.route("/edit/<int:id>", methods=["POST"])
def edit_application(id):
    application = db.get_or_404(Application, id)
    try:
        for field, value in validate_form().items():
            setattr(application, field, value)
        db.session.commit()
        flash("Application updated.", "success")
    except ValueError as error:
        db.session.rollback()
        flash(str(error), "danger")
    except Exception:
        db.session.rollback()
        logger.exception("Could not update job application %s", id)
        flash("Could not update this job. Please try again.", "danger")
    return redirect(url_for("index"))


@app.route("/delete/<int:id>", methods=["POST"])
def delete_application(id):
    application = db.get_or_404(Application, id)
    try:
        db.session.delete(application)
        db.session.commit()
        flash("Job removed from your pipeline.", "success")
    except Exception:
        db.session.rollback()
        logger.exception("Could not delete job application %s", id)
        flash("Could not remove this job. Please try again.", "danger")
    return redirect(url_for("index"))


@app.route("/export")
def export_data():
    applications = Application.query.order_by(Application.id).all()
    columns = [
        "Company",
        "Role",
        "Location",
        "Status",
        "Applied Date",
        "Follow-up Date",
        "Account Reference",
        "Job URL",
        "Notes",
    ]
    data = [
        {
            "Company": item.company,
            "Role": item.role,
            "Location": item.location,
            "Status": item.status,
            "Applied Date": item.applied_date.isoformat() if item.applied_date else "",
            "Follow-up Date": item.follow_up_date.isoformat() if item.follow_up_date else "",
            "Account Reference": item.account_reference or "",
            "Job URL": item.link or "",
            "Notes": item.notes or "",
        }
        for item in applications
    ]
    output = BytesIO()
    pd.DataFrame(data, columns=columns).to_excel(output, index=False)
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name="Job_Applications.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/import", methods=["POST"])
def import_data():
    uploaded_file = request.files.get("file")
    if uploaded_file is None or uploaded_file.filename == "":
        flash("Choose an Excel file to import.", "danger")
        return redirect(url_for("index"))

    try:
        dataframe = pd.read_excel(uploaded_file)
        imported = []
        for _, row in dataframe.iterrows():
            company = spreadsheet_value(row, "Company")
            role = spreadsheet_value(row, "Role")
            if not company or not role:
                continue
            status = spreadsheet_value(row, "Status", "Saved") or "Saved"
            if status == "Interview Scheduled":
                status = "Interview"
            if status not in APPLICATION_STATUSES:
                raise ValueError(f"Unsupported application status: {status}")
            job_url = spreadsheet_value(row, "Job URL", spreadsheet_value(row, "URL"))
            if job_url:
                parsed_link = urlparse(job_url)
                if parsed_link.scheme not in ("http", "https") or not parsed_link.netloc:
                    raise ValueError(f"Invalid job URL for {company}.")
            imported.append(
                Application(
                    company=company,
                    role=role,
                    location=spreadsheet_value(row, "Location", "Remote") or "Remote",
                    status=status,
                    applied_date=parse_date(spreadsheet_value(row, "Applied Date")[:10]),
                    follow_up_date=parse_date(spreadsheet_value(row, "Follow-up Date")[:10]),
                    account_reference=spreadsheet_value(row, "Account Reference") or None,
                    link=job_url or None,
                    notes=spreadsheet_value(row, "Notes") or None,
                )
            )
        db.session.add_all(imported)
        db.session.commit()
        flash(f"Imported {len(imported)} job{'' if len(imported) == 1 else 's'}. Password columns are ignored.", "success")
    except ValueError as error:
        db.session.rollback()
        flash(str(error), "danger")
    except Exception:
        db.session.rollback()
        logger.exception("Could not import job applications")
        flash("Import failed. Check the spreadsheet columns and date formats.", "danger")
    return redirect(url_for("index"))


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5001, debug=os.environ.get("FLASK_DEBUG") == "1")
