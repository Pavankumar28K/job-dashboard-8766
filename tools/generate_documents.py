import json
import os
import re
import shutil
import sys
from datetime import date
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor


APP_DIR = Path(__file__).resolve().parents[1]


def configured_path(env_name, fallback):
    return Path(os.environ.get(env_name, fallback)).expanduser().resolve()


DATA_PATH = configured_path("DASHBOARD_JOBS", APP_DIR / "data" / "jobs.json")
JOB_ROOT = configured_path("JOB_APP_ROOT", Path.home() / "Desktop" / "job application")
TAILORED_DIR = JOB_ROOT / "resume" / "tailored resume"
COVER_DIR = JOB_ROOT / "cover letters"
JD_DIR = JOB_ROOT / "job descriptions"
CONFIG_PATH = APP_DIR / "config.json"


def safe_name(value, limit=70):
    cleaned = re.sub(r"[^A-Za-z0-9]+", "_", value or "").strip("_")
    return cleaned[:limit] or "Job"


def load_config():
    try:
        return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}


def base_resume_path():
    configured = os.environ.get("BASE_RESUME_PATH") or load_config().get("baseResumePath") or ""
    if not configured:
        raise SystemExit("Base resume is not configured. Add a .docx full path in Settings first.")
    path = Path(configured).expanduser().resolve()
    if not path.is_file() or path.suffix.lower() != ".docx":
        raise SystemExit(f"Base resume must be an existing .docx file: {path}")
    return path


def load_job(job_id):
    jobs = json.loads(DATA_PATH.read_text(encoding="utf-8"))
    for job in jobs:
        if job["id"] == job_id:
            return job
    raise SystemExit(f"Job not found: {job_id}")


def document_lines(path):
    doc = Document(path)
    lines = []
    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if text:
            lines.append(text)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                text = cell.text.strip()
                if text:
                    lines.extend(line.strip() for line in text.splitlines() if line.strip())
    return lines


def candidate_name(path):
    lines = document_lines(path)
    return lines[0] if lines else "Candidate"


def contact_line(path):
    lines = document_lines(path)
    if len(lines) > 1:
        return lines[1]
    return ""


def candidate_safe_name(path):
    return safe_name(candidate_name(path), 40)


def text_blob(job):
    return " ".join(
        str(job.get(key, ""))
        for key in ["company", "role", "source", "location", "employmentType", "notes", "jd", "workAuthRisk"]
    ).lower()


def configured_skill_hits(job):
    config = load_config()
    skills = [*(config.get("mustHaveSkills") or []), *(config.get("niceToHaveSkills") or [])]
    blob = text_blob(job)
    hits = []
    for skill in skills:
        skill_text = str(skill).strip()
        if skill_text and skill_text.lower() in blob and skill_text not in hits:
            hits.append(skill_text)
    return hits


def keyword_hits(job):
    configured = configured_skill_hits(job)
    generic_terms = [
        "Python", "Java", "JavaScript", "TypeScript", "React", "Angular", "Node.js", "SQL",
        "PostgreSQL", "MySQL", "MongoDB", "AWS", "Azure", "GCP", "Docker", "Kubernetes",
        "Terraform", "CI/CD", "REST", "API", "Machine Learning", "Deep Learning", "NLP",
        "LLM", "OpenAI", "LangChain", "Spark", "ETL", "Power BI", "Tableau", "Agile",
        "Scrum", "Git", "FastAPI", "Django", "Flask", ".NET", "C#", "Spring Boot",
    ]
    blob = text_blob(job)
    hits = configured[:]
    for term in generic_terms:
        if term not in hits and term.lower() in blob:
            hits.append(term)
    return hits[:12]


def paragraph(doc, text, size=10.5, bold=False, color=None, align=None, after=7):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_after = Pt(after)
    run = p.add_run(text)
    run.bold = bold
    run.font.name = "Calibri"
    run.font.size = Pt(size)
    if color is not None:
        run.font.color.rgb = color
    return p


def append_tailoring_section(doc, job):
    company = job.get("company") or "Company"
    role = job.get("role") or "Role"
    keywords = keyword_hits(job)
    doc.add_paragraph()
    paragraph(doc, "TARGET ROLE ALIGNMENT", size=12, bold=True, color=RGBColor(31, 78, 121), after=3)
    paragraph(doc, f"Target role: {role} at {company}", bold=True, after=4)
    if keywords:
        paragraph(doc, f"Relevant keywords from this posting: {', '.join(keywords)}.", after=4)
    paragraph(
        doc,
        "This tailored version keeps the original base resume content and adds this role-specific alignment "
        "section so the resume can be matched to the selected posting without changing the source resume.",
        after=4,
    )


def make_resume(job):
    source = base_resume_path()
    TAILORED_DIR.mkdir(parents=True, exist_ok=True)
    for temp_file in TAILORED_DIR.glob("~$*.docx"):
        try:
            temp_file.unlink()
        except OSError:
            pass

    doc = Document(source)
    append_tailoring_section(doc, job)
    candidate = candidate_safe_name(source)
    company = job.get("company", "Company")
    role = job.get("role", "Role")
    out = TAILORED_DIR / f"{job['id']}_{safe_name(company, 32)}_{safe_name(role, 40)}_{candidate}.docx"
    upload_copy = TAILORED_DIR / f"UPLOAD_{safe_name(job['id'], 28)}_{candidate}.docx"
    latest_copy = TAILORED_DIR / f"UPLOAD_LATEST_TAILORED_RESUME_{candidate}.docx"
    doc.save(out)
    shutil.copy2(out, upload_copy)
    shutil.copy2(out, latest_copy)
    return upload_copy


def make_cover(job):
    source = base_resume_path()
    COVER_DIR.mkdir(parents=True, exist_ok=True)
    company = job.get("company", "Hiring Team")
    role = job.get("role", "the role")
    keywords = keyword_hits(job)
    name = candidate_name(source)
    contact = contact_line(source)

    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.7)
    section.bottom_margin = Inches(0.7)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(10.5)

    paragraph(doc, name, size=16, bold=True, color=RGBColor(31, 78, 121), align=WD_ALIGN_PARAGRAPH.CENTER, after=1)
    if contact:
        paragraph(doc, contact, size=9.5, align=WD_ALIGN_PARAGRAPH.CENTER, after=12)

    alignment = ", ".join(keywords[:7]) if keywords else "the requirements described in the posting"
    lines = [
        date.today().strftime("%B %d, %Y"),
        f"Hiring Team\n{company}",
        f"Re: {role}",
        (
            f"Dear Hiring Team, I am interested in the {role} opportunity with {company}. "
            f"My resume has been tailored around {alignment} for this specific posting."
        ),
        (
            "I would welcome the chance to discuss how my background can support your team. "
            "The attached resume provides the detailed experience, skills, and project history most relevant to this role."
        ),
        f"Sincerely\n{name}",
    ]
    for line in lines:
        paragraph(doc, line)

    out = COVER_DIR / f"{job['id']}_{safe_name(company, 32)}_{safe_name(role, 40)}_Cover_Letter_{candidate_safe_name(source)}.docx"
    doc.save(out)
    return out


def save_jd(job):
    JD_DIR.mkdir(parents=True, exist_ok=True)
    out = JD_DIR / f"{job['id']}_{safe_name(job.get('company'), 32)}_{safe_name(job.get('role'), 40)}_JD.txt"
    content = "\n".join(
        [
            f"Job ID: {job.get('id', '')}",
            f"Company: {job.get('company', '')}",
            f"Role: {job.get('role', '')}",
            f"Source: {job.get('source', '')}",
            f"URL: {job.get('url', '')}",
            f"Location: {job.get('location', '')}",
            f"Pay: {job.get('pay', '')}",
            f"Work auth risk: {job.get('workAuthRisk', '')}",
            "",
            "Notes:",
            job.get("notes", ""),
            "",
            "Job description:",
            job.get("jd", ""),
        ]
    )
    out.write_text(content, encoding="utf-8")
    return out


def main():
    if len(sys.argv) < 3:
        raise SystemExit("Usage: generate_documents.py <resume|cover|all> <job_id>")
    kind = sys.argv[1]
    job = load_job(sys.argv[2])
    result = {"jobId": job["id"]}
    if kind in ("resume", "all"):
        result["resumePath"] = str(make_resume(job))
    if kind in ("cover", "all"):
        result["coverPath"] = str(make_cover(job))
    result["jdPath"] = str(save_jd(job))
    print(json.dumps(result))


if __name__ == "__main__":
    main()
