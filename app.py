"""
Resume Tailoring Pro - Streamlit Application
=============================================
A professional tool to match resumes with job descriptions,
check eligibility, suggest improvements, and export polished resumes.

No AI/LLM dependencies — all logic is rule-based using NLP libraries.
"""

import streamlit as st
import streamlit.components.v1 as components   # needed for reliable HTML preview rendering
import re
import io
import json
from collections import Counter

# ── PDF parsing ──────────────────────────────────────────────────────────────
import pdfplumber                      # extract text from PDF files

# ── DOCX parsing ─────────────────────────────────────────────────────────────
from docx import Document as DocxDocument   # read .docx files
from docx2txt import process as docx2txt    # fallback DOCX text extractor

# ── PDF generation for download ───────────────────────────────────────────────
from reportlab.lib.pagesizes import A4, letter
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer,
                                 HRFlowable, Table, TableStyle, KeepTogether)
from reportlab.lib.units import cm, mm
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT

# ── Streamlit page config ─────────────────────────────────────────────────────
st.set_page_config(
    page_title="Resume Tailor Pro",
    page_icon="🎯",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ══════════════════════════════════════════════════════════════════════════════
# CUSTOM CSS  –  Industrial / editorial dark theme
# ══════════════════════════════════════════════════════════════════════════════
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Syne:wght@400;600;700;800&family=JetBrains+Mono:wght@300;400;500&display=swap');

/* ── Root variables ── */
:root {
    --bg:        #0d0f12;
    --surface:   #161920;
    --border:    #2a2f3a;
    --accent:    #e8ff47;
    --accent2:   #47c8ff;
    --danger:    #ff4757;
    --success:   #2ecc71;
    --text:      #e4e8f0;
    --muted:     #6b7280;
    --radius:    8px;
}

/* ── Global resets ── */
html, body, [class*="css"] {
    font-family: 'JetBrains Mono', monospace;
    background-color: var(--bg) !important;
    color: var(--text) !important;
}

/* ── Header bar ── */
.header-bar {
    background: var(--surface);
    border-bottom: 2px solid var(--accent);
    padding: 1.4rem 2rem;
    margin: -1rem -1rem 2rem -1rem;
    display: flex;
    align-items: center;
    gap: 1rem;
}
.header-bar h1 {
    font-family: 'Syne', sans-serif;
    font-weight: 800;
    font-size: 1.6rem;
    margin: 0;
    color: var(--accent);
    letter-spacing: -0.02em;
}
.header-bar span {
    color: var(--muted);
    font-size: 0.85rem;
}

/* ── Step indicator ── */
.step-pill {
    display: inline-block;
    background: var(--border);
    border: 1px solid var(--accent);
    color: var(--accent);
    font-family: 'Syne', sans-serif;
    font-weight: 700;
    font-size: 0.7rem;
    letter-spacing: 0.12em;
    padding: 0.25rem 0.75rem;
    border-radius: 100px;
    margin-bottom: 0.6rem;
    text-transform: uppercase;
}

/* ── Section cards ── */
.card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 1.5rem;
    margin-bottom: 1.5rem;
}

/* ── Score gauge ── */
.score-wrap {
    text-align: center;
    padding: 2rem 1rem;
}
.score-num {
    font-family: 'Syne', sans-serif;
    font-size: 5rem;
    font-weight: 800;
    line-height: 1;
}
.score-label {
    font-size: 0.8rem;
    letter-spacing: 0.15em;
    text-transform: uppercase;
    color: var(--muted);
    margin-top: 0.5rem;
}
.eligible-banner {
    background: rgba(46,204,113,0.12);
    border: 2px solid var(--success);
    border-radius: var(--radius);
    padding: 1rem 1.5rem;
    color: var(--success);
    font-family: 'Syne', sans-serif;
    font-weight: 700;
    font-size: 1.1rem;
    text-align: center;
    margin-top: 1rem;
}
.not-eligible-banner {
    background: rgba(255,71,87,0.1);
    border: 2px solid var(--danger);
    border-radius: var(--radius);
    padding: 1rem 1.5rem;
    color: var(--danger);
    font-family: 'Syne', sans-serif;
    font-weight: 700;
    font-size: 1.1rem;
    text-align: center;
    margin-top: 1rem;
}

/* ── Skill chips ── */
.chip-row { display: flex; flex-wrap: wrap; gap: 0.5rem; margin: 0.5rem 0; }
.chip {
    display: inline-block;
    padding: 0.3rem 0.75rem;
    border-radius: 100px;
    font-size: 0.78rem;
    font-weight: 500;
    letter-spacing: 0.04em;
}
.chip-match  { background: rgba(46,204,113,0.15); border: 1px solid var(--success);  color: var(--success); }
.chip-miss   { background: rgba(255,71,87,0.12);  border: 1px solid var(--danger);   color: var(--danger); }
.chip-add    { background: rgba(232,255,71,0.1);  border: 1px solid var(--accent);   color: var(--accent); }

/* ── Streamlit widget overrides ── */
.stTextArea textarea, .stTextInput input {
    background: #1e222b !important;
    border: 1px solid var(--border) !important;
    color: var(--text) !important;
    font-family: 'JetBrains Mono', monospace !important;
    border-radius: var(--radius) !important;
}
.stTextArea textarea:focus, .stTextInput input:focus {
    border-color: var(--accent) !important;
    box-shadow: 0 0 0 2px rgba(232,255,71,0.15) !important;
}
.stButton > button {
    background: var(--accent) !important;
    color: #0d0f12 !important;
    font-family: 'Syne', sans-serif !important;
    font-weight: 700 !important;
    border: none !important;
    border-radius: var(--radius) !important;
    padding: 0.6rem 1.5rem !important;
    font-size: 0.9rem !important;
    letter-spacing: 0.05em !important;
    transition: opacity 0.2s !important;
}
.stButton > button:hover { opacity: 0.85 !important; }

/* secondary buttons */
.stDownloadButton > button {
    background: transparent !important;
    color: var(--accent2) !important;
    border: 1px solid var(--accent2) !important;
    font-family: 'Syne', sans-serif !important;
    font-weight: 600 !important;
    border-radius: var(--radius) !important;
}

.stFileUploader {
    background: var(--surface) !important;
    border: 1px dashed var(--border) !important;
    border-radius: var(--radius) !important;
}
.stProgress > div > div { background: var(--accent) !important; }
div[data-testid="stExpander"] {
    background: var(--surface) !important;
    border: 1px solid var(--border) !important;
    border-radius: var(--radius) !important;
}

/* ── Code/HTML editor ── */
.html-editor {
    background: #12151c;
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 1rem;
    font-family: 'JetBrains Mono', monospace;
    font-size: 0.82rem;
    color: #abb2bf;
    white-space: pre-wrap;
    overflow-x: auto;
    max-height: 450px;
    overflow-y: auto;
}

/* ── Divider ── */
.hdivider {
    border: none;
    border-top: 1px solid var(--border);
    margin: 1.5rem 0;
}

/* hide streamlit branding */
#MainMenu, footer, header { visibility: hidden; }
</style>
""", unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════════
# UTILITY FUNCTIONS
# ══════════════════════════════════════════════════════════════════════════════

def extract_text_from_pdf(file_bytes: bytes) -> str:
    """
    Extract all plain text from a PDF file using pdfplumber.
    Returns concatenated text from every page.
    """
    text = ""
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"
    return text


def extract_text_from_docx(file_bytes: bytes) -> str:
    """
    Extract plain text from a .docx file using python-docx.
    Falls back to docx2txt if paragraphs are empty.
    """
    doc = DocxDocument(io.BytesIO(file_bytes))
    paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
    if paragraphs:
        return "\n".join(paragraphs)
    # fallback
    return docx2txt(io.BytesIO(file_bytes))


def tokenize(text: str) -> list[str]:
    """
    Lowercase, remove punctuation, split into word tokens.
    Also preserves common multi-word tech tokens (e.g. 'machine learning').
    """
    text = text.lower()
    # keep alphanumeric and spaces
    text = re.sub(r"[^a-z0-9\s\+\#\.]", " ", text)
    tokens = text.split()
    return tokens


# ── Curated technical skill vocabulary ────────────────────────────────────────
# Used to filter out non-technical words from suggestions.
TECH_VOCAB = {
    # languages
    "python","java","javascript","typescript","c","c++","c#","go","rust","ruby",
    "php","swift","kotlin","scala","r","matlab","perl","bash","powershell","sql",
    "html","css","css3","html5","xml","json","yaml","graphql","solidity","dart",
    # frameworks / libraries
    "react","angular","vue","nextjs","nuxt","svelte","django","flask","fastapi",
    "spring","springboot","express","nodejs","rails","laravel","tensorflow",
    "pytorch","keras","sklearn","scikit-learn","pandas","numpy","scipy","opencv",
    "nltk","spacy","huggingface","transformers","langchain","celery","redis",
    "kafka","rabbitmq","pyspark","hadoop","spark","airflow","dbt","streamlit",
    # cloud / infra
    "aws","azure","gcp","docker","kubernetes","terraform","ansible","jenkins",
    "github","gitlab","bitbucket","ci/cd","devops","linux","unix","nginx","apache",
    # databases
    "mysql","postgresql","postgres","mongodb","sqlite","oracle","dynamodb",
    "cassandra","elasticsearch","neo4j","bigquery","snowflake","redshift",
    # concepts / skills
    "machine learning","deep learning","nlp","computer vision","data science",
    "data engineering","mlops","llm","api","rest","restful","microservices",
    "oop","tdd","agile","scrum","git","jwt","oauth","websocket","grpc",
    "etl","elt","pipeline","devops","sre","cybersecurity","blockchain",
    # tools
    "jira","confluence","tableau","powerbi","excel","figma","postman","swagger",
    "gradle","maven","npm","pip","poetry","vite","webpack","pandas","spark",
}


def extract_skills_from_text(text: str) -> set[str]:
    """
    Extract technical skills mentioned in the text.
    Checks both single-word tokens and 2-gram phrases against TECH_VOCAB.
    Returns a set of matched skill strings.
    """
    lower = text.lower()
    found = set()

    # check exact multi-word skills first
    for skill in TECH_VOCAB:
        if " " in skill:
            if skill in lower:
                found.add(skill)

    # then single-word tokens
    tokens = tokenize(text)
    for tok in tokens:
        if tok in TECH_VOCAB:
            found.add(tok)

    return found


def compute_match_score(resume_skills: set, jd_skills: set) -> float:
    """
    Calculate what percentage of JD skills appear in the resume.
    Returns a float 0–100.
    If JD has no extractable skills, returns 0.
    """
    if not jd_skills:
        return 0.0
    matched = resume_skills & jd_skills
    return (len(matched) / len(jd_skills)) * 100


def get_missing_skills(resume_skills: set, jd_skills: set) -> set:
    """Return skills present in JD but missing from resume."""
    return jd_skills - resume_skills


def get_matched_skills(resume_skills: set, jd_skills: set) -> set:
    """Return skills present in both JD and resume."""
    return resume_skills & jd_skills


# ══════════════════════════════════════════════════════════════════════════════
# SMART SECTION DETECTION & SKILL INJECTION
# Finds the best section in the resume to insert missing skills into,
# then injects them — no AI needed, pure heuristic matching.
# ══════════════════════════════════════════════════════════════════════════════

# Section header keywords ranked by priority for skill injection.
# We try to insert skills into a dedicated skills/tech section first,
# then fall back to summary/profile, then experience.
SKILL_SECTION_KEYWORDS = [
    # Tier 1 — dedicated skills sections (best target)
    ["technical skills", "tech skills", "core skills", "key skills",
     "skills", "technologies", "tools", "competencies", "expertise",
     "technical expertise", "programming languages", "tech stack",
     "languages & frameworks", "languages and frameworks",
     "skills & technologies", "skills and technologies"],
    # Tier 2 — summary / profile (acceptable fallback)
    ["professional summary", "summary", "profile", "about me",
     "objective", "career objective"],
    # Tier 3 — experience (last resort, inject as note at top)
    ["experience", "work experience", "employment", "professional experience"],
]

def detect_sections(resume_text: str) -> list[dict]:
    """
    Parse the resume text into a list of section dicts:
      { 'heading': str, 'start': int, 'end': int, 'lines': [str] }

    Uses heuristics to identify section headers:
    - Short line (≤6 words)
    - All-caps OR Title Case
    - Does NOT end with punctuation like '.' or ','
    """
    lines = resume_text.split("\n")
    sections = []
    current_heading = "HEADER"
    current_start   = 0
    current_lines   = []

    def is_heading(line: str) -> bool:
        stripped = line.strip()
        if not stripped:
            return False
        words = stripped.split()
        return (
            1 <= len(words) <= 7
            and (stripped.isupper() or stripped.istitle())
            and not stripped[-1] in ".,"
        )

    for i, raw_line in enumerate(lines):
        line = raw_line.strip()
        if is_heading(line) and i > 0:
            # Save the previous section
            sections.append({
                "heading": current_heading,
                "start":   current_start,
                "end":     i - 1,
                "lines":   current_lines[:],
            })
            current_heading = line
            current_start   = i
            current_lines   = []
        else:
            current_lines.append(raw_line)

    # Append the last section
    sections.append({
        "heading": current_heading,
        "start":   current_start,
        "end":     len(lines) - 1,
        "lines":   current_lines[:],
    })

    return sections


def find_best_injection_section(sections: list[dict]) -> int:
    """
    Walk through SKILL_SECTION_KEYWORDS tiers (best → fallback) and return
    the index of the first matching section.
    Returns -1 if no section matches at all (caller should append a new one).
    """
    section_headings_lower = [s["heading"].lower() for s in sections]

    for tier in SKILL_SECTION_KEYWORDS:
        for keyword in tier:
            for idx, heading in enumerate(section_headings_lower):
                if keyword in heading or heading in keyword:
                    return idx
    return -1  # no match found


def inject_skills_into_resume(
    resume_text: str,
    skills_to_add: list[str],
    target_section_idx: int,
    sections: list[dict],
) -> str:
    """
    Inject the given skills into the detected section at target_section_idx.

    Strategy:
    - If the section has an existing comma/bullet skill list → append to it
    - Otherwise → add a new "Skills:" line right after the section heading
    - If target_section_idx == -1 → append a brand-new TECHNICAL SKILLS section

    Returns the modified resume text.
    """
    lines = resume_text.split("\n")

    if target_section_idx == -1:
        # No skills section found — append a new one at the end
        skills_line = ", ".join(sorted(skills_to_add))
        lines.append("")
        lines.append("TECHNICAL SKILLS")
        lines.append(skills_line)
        return "\n".join(lines)

    section = sections[target_section_idx]
    insert_at = section["start"] + 1  # line right after the section heading

    # Look at the section body for an existing skill list
    body_text = "\n".join(section["lines"]).lower()
    skills_formatted = ", ".join(sorted(skills_to_add))

    # If the section body already has comma-separated items or bullet points,
    # append the new skills at the end of the section's last content line.
    last_content_line = section["end"]
    while last_content_line > section["start"] and not lines[last_content_line].strip():
        last_content_line -= 1  # skip trailing blank lines

    if last_content_line > section["start"]:
        # Append to the last line of the section
        existing = lines[last_content_line].rstrip()
        # Add separator: comma if line ends with a word/skill, newline otherwise
        if existing and existing[-1] not in (".", "\n", "|", "•", "-"):
            lines[last_content_line] = existing + ", " + skills_formatted
        else:
            lines[last_content_line] = existing + " " + skills_formatted
    else:
        # Section heading with no body — insert a new line
        lines.insert(insert_at, skills_formatted)

    return "\n".join(lines)


# ══════════════════════════════════════════════════════════════════════════════
# RESUME TEMPLATES
# Five templates: ATS Clean, Modern Two-Column, Executive Classic, Dark Tech,
# and "Same as Original" (mirrors the original plain layout).
# Each template is a pure Python function that receives parsed resume data
# and returns a complete HTML string.
# ══════════════════════════════════════════════════════════════════════════════

TEMPLATE_OPTIONS = {
    "ats_clean":      "📄 ATS Clean (Plain & Recruiter-Friendly)",
    "modern":         "🎨 Modern Two-Column",
    "executive":      "🏛️ Executive Classic",
    "dark_tech":      "💻 Dark Tech",
    "original":       "📋 Same as Original (Updated)",
}


def _parse_resume_lines(resume_text: str, suggested_skills: list) -> tuple:
    """
    Shared helper: split resume into tagged lines and highlight skills.
    Line types: 'name' (first non-empty line), 'heading', 'para'.
    Returns (body_html_lines, skill_chips_html).
    """
    raw_lines = [l.strip() for l in resume_text.split("\n")]
    # Find the very first non-empty line — this is the candidate name
    first_content = next((l for l in raw_lines if l.strip()), "")

    def is_heading(line: str) -> bool:
        words = line.split()
        return (
            len(words) <= 7
            and (line.isupper() or line.istitle())
            and not line.endswith(".")
        )

    def highlight(line: str) -> str:
        for skill in suggested_skills:
            pattern = re.compile(re.escape(skill), re.IGNORECASE)
            line = pattern.sub(f'<mark class="hl">{skill}</mark>', line)
        return line

    body_lines = []
    for line in raw_lines:
        if not line:
            continue
        if line == first_content:
            # First line = candidate name — special type so templates style it large
            body_lines.append(("name", line))
        elif is_heading(line):
            body_lines.append(("heading", line))
        else:
            body_lines.append(("para", highlight(line)))

    skill_chips = "".join(
        f'<span class="sc">{s}</span>' for s in sorted(suggested_skills)
    )
    return body_lines, skill_chips


def _body_html(body_lines: list, heading_tag: str = "h2",
               heading_class: str = "sec", para_class: str = "",
               name_tag: str = "h1", name_class: str = "resume-name") -> str:
    """Render parsed body lines to HTML string.
    'name' lines use name_tag/name_class (large header).
    'heading' lines use heading_tag/heading_class (section titles).
    'para' lines use <p> with optional para_class.
    """
    out = []
    pc = f' class="{para_class}"' if para_class else ""
    for kind, text in body_lines:
        if kind == "name":
            out.append(f'<{name_tag} class="{name_class}">{text}</{name_tag}>')
        elif kind == "heading":
            out.append(f'<{heading_tag} class="{heading_class}">{text}</{heading_tag}>')
        else:
            out.append(f"<p{pc}>{text}</p>")
    return "\n".join(out)


# ── Template 1: ATS Clean ─────────────────────────────────────────────────────
def _tpl_ats_clean(body_lines, skill_chips, name):
    content = _body_html(body_lines, "h2", "sec", "")
    return f"""<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8"/>
<style>
@import url('https://fonts.googleapis.com/css2?family=Roboto:wght@400;500;700&display=swap');
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:'Roboto',Arial,sans-serif;background:#fff;color:#111;font-size:11pt;line-height:1.5;padding:2cm}}
h1.resume-name{{font-size:18pt;font-weight:700;margin-bottom:8px;color:#111}}
.sec{{font-size:9pt;font-weight:700;text-transform:uppercase;letter-spacing:.12em;color:#222;
      border-bottom:1.5px solid #111;padding-bottom:3px;margin:18px 0 6px}}
p{{margin-bottom:3px;font-size:10.5pt}}
.hl{{background:#fffde7;font-weight:600;padding:0 2px}}
.sc{{display:inline-block;border:1px solid #333;border-radius:3px;font-size:9pt;
     padding:1px 7px;margin:2px 3px 2px 0;color:#222}}
.skills-box{{margin-top:14px;border:1px solid #ddd;padding:10px 14px;border-radius:4px}}
.skills-box h3{{font-size:8.5pt;font-weight:700;text-transform:uppercase;letter-spacing:.1em;
                color:#555;margin-bottom:7px}}
@media print{{body{{padding:1.5cm}} .skills-box{{break-inside:avoid}}}}
</style></head><body>
{content}
</body></html>"""


# ── Template 2: Modern Two-Column ─────────────────────────────────────────────
def _tpl_modern(body_lines, skill_chips, name):
    # Separate first section (contact/summary) from the rest for sidebar
    left_items = []
    right_items = []
    in_left = True
    for kind, text in body_lines:
        if kind == "heading" and not in_left:
            right_items.append((kind, text))
        elif kind == "heading" and in_left and right_items:
            right_items.append((kind, text))
            in_left = False
        elif in_left and len(left_items) < 12:
            left_items.append((kind, text))
        else:
            in_left = False
            right_items.append((kind, text))

    left_html  = _body_html(left_items,  "h3", "sec-sm", "sm")
    right_html = _body_html(right_items, "h2", "sec",    "")

    return f"""<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8"/>
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;600;700&family=Playfair+Display:wght@700&display=swap');
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:'Inter',sans-serif;background:#f5f5f5;color:#1a1a1a;min-height:100vh}}
.wrap{{display:flex;max-width:900px;margin:0 auto;min-height:100vh;box-shadow:0 0 40px rgba(0,0,0,.12)}}
.sidebar{{width:280px;background:#1e2a3a;color:#e8edf2;padding:2.5rem 1.8rem;flex-shrink:0}}
.sidebar h1.resume-name{{font-family:'Playfair Display',serif;font-size:1.5rem;font-weight:700;
             color:#fff;margin-bottom:16px;line-height:1.2}}
.sec-sm{{font-size:.62rem;font-weight:700;text-transform:uppercase;letter-spacing:.18em;
         color:#47c8ff;border-bottom:1px solid #2d4060;padding-bottom:4px;margin:18px 0 8px}}
.sm{{font-size:.85rem;color:#cdd5df;margin-bottom:4px;line-height:1.55}}
.sc{{display:inline-block;background:rgba(71,200,255,.12);border:1px solid #47c8ff;
     color:#47c8ff;font-size:.72rem;padding:2px 8px;border-radius:100px;margin:2px 2px 2px 0}}
.main{{flex:1;background:#fff;padding:2.5rem 2.8rem;overflow-y:auto}}
h2.sec{{font-size:.72rem;font-weight:700;text-transform:uppercase;letter-spacing:.15em;
         color:#1e2a3a;border-bottom:2px solid #e8ff47;padding-bottom:4px;margin:22px 0 8px}}
p{{font-size:.92rem;color:#2a2a2a;margin-bottom:4px;line-height:1.6}}
.hl{{background:#fffde7;font-weight:600;padding:0 2px;border-radius:2px}}
.skills-suggest{{background:#f0fdf4;border:1px solid #86efac;border-radius:6px;
                  padding:.9rem 1.2rem;margin-top:1.5rem}}
.skills-suggest h3{{font-size:.68rem;letter-spacing:.14em;text-transform:uppercase;
                     color:#16a34a;margin-bottom:7px}}
.skills-suggest .sc{{background:#dcfce7;border-color:#4ade80;color:#15803d}}
</style></head><body>
<div class="wrap">
  <div class="sidebar">
    {left_html}
  </div>
  <div class="main">
    {right_html}
  </div>
</div></body></html>"""


# ── Template 3: Executive Classic ────────────────────────────────────────────
def _tpl_executive(body_lines, skill_chips, name):
    content = _body_html(body_lines, "h2", "sec", "")
    return f"""<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8"/>
<style>
@import url('https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,600;1,400&family=Cinzel:wght@600&display=swap');
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:'EB Garamond',Georgia,serif;background:#faf8f5;color:#1a1714;
      padding:3.5rem 4rem;font-size:11.5pt;line-height:1.75}}
.wrap{{max-width:820px;margin:0 auto;background:#fff;padding:4rem 4.5rem;
       box-shadow:0 4px 32px rgba(0,0,0,.07);
       border-top:4px solid #8b0000;border-bottom:1px solid #d4c8b8}}
.resume-name+*{{margin-top:1rem}} .wrap{{padding-top:3rem}}
h1.resume-name{{font-family:'Cinzel',serif;font-size:2rem;font-weight:600;letter-spacing:.06em;
    color:#1a1714;margin-bottom:4px;text-align:center}}
h2.sec{{font-family:'Cinzel',serif;font-size:.72rem;letter-spacing:.22em;
         text-transform:uppercase;color:#8b0000;border-bottom:1px solid #d4c8b8;
         padding-bottom:5px;margin:2rem 0 .8rem}}
p{{font-size:10.5pt;margin-bottom:.35rem;color:#2a2520}}
.hl{{background:#fff9e6;font-style:italic;font-weight:600;padding:0 2px}}
.sc{{display:inline-block;border:1px solid #c8b89a;color:#5a4a3a;font-size:.78rem;
     padding:2px 9px;border-radius:2px;margin:2px 3px 2px 0;font-family:serif}}
.skills-box{{background:#fdf8f2;border:1px solid #d4c8b8;border-radius:4px;
              padding:1rem 1.4rem;margin-top:2rem}}
.skills-box h3{{font-family:'Cinzel',serif;font-size:.65rem;letter-spacing:.2em;
                text-transform:uppercase;color:#8b0000;margin-bottom:.6rem}}
@media print{{body{{padding:2cm}} .wrap{{box-shadow:none}}}}
</style></head><body>
<div class="wrap">
  {content}
</div></body></html>"""


# ── Template 4: Dark Tech ─────────────────────────────────────────────────────
def _tpl_dark_tech(body_lines, skill_chips, name):
    content = _body_html(body_lines, "h2", "sec", "")
    return f"""<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8"/>
<style>
@import url('https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@300;400;500;700&family=Syne:wght@600;800&display=swap');
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:'JetBrains Mono',monospace;background:#0d0f12;color:#c9d1d9;
      padding:2.5rem 2rem;font-size:10.5pt;line-height:1.7}}
.wrap{{max-width:860px;margin:0 auto;background:#161920;padding:3rem 3.5rem;
       border:1px solid #2a2f3a;border-top:3px solid #e8ff47}}
h1.resume-name{{border-bottom:1px solid #2a2f3a;padding-bottom:1.2rem;margin-bottom:1.5rem}}
h1.resume-name{{font-family:'Syne',sans-serif;font-size:2rem;font-weight:800;color:#e8ff47;
    letter-spacing:-.02em;margin-bottom:8px}}
h2.sec{{font-family:'Syne',sans-serif;font-size:.65rem;font-weight:600;
         text-transform:uppercase;letter-spacing:.2em;color:#47c8ff;
         border-bottom:1px solid #2a2f3a;padding-bottom:4px;margin:2rem 0 .7rem}}
p{{font-size:.9rem;color:#aab4be;margin-bottom:.3rem}}
.hl{{background:rgba(232,255,71,.15);color:#e8ff47;font-weight:500;
     padding:0 3px;border-radius:2px}}
.sc{{display:inline-block;background:rgba(71,200,255,.1);border:1px solid #47c8ff40;
     color:#47c8ff;font-size:.72rem;padding:2px 9px;border-radius:4px;margin:2px 3px 2px 0}}
.skills-box{{background:#1e232e;border:1px solid #e8ff4730;border-radius:6px;
              padding:1rem 1.4rem;margin-top:2rem}}
.skills-box h3{{font-size:.62rem;text-transform:uppercase;letter-spacing:.18em;
                color:#e8ff47;margin-bottom:.6rem}}
@media print{{body{{background:#fff;color:#000}} .wrap{{background:#fff;border:none}}}}
</style></head><body>
<div class="wrap">
  {content}
</div></body></html>"""


# ── Template 5: Same as Original (updated) ────────────────────────────────────
def _tpl_original(body_lines, skill_chips, name):
    content = _body_html(body_lines, "h2", "section-title", "")
    return f"""<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1.0"/>
<title>Resume – {name}</title>
<style>
@import url('https://fonts.googleapis.com/css2?family=Source+Serif+4:wght@300;400;600;700&family=JetBrains+Mono:wght@400;500&display=swap');
*,*::before,*::after{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:'Source Serif 4',Georgia,serif;background:#f9f7f4;color:#1a1a1a;
      line-height:1.7;padding:3rem 2rem}}
.resume-wrap{{max-width:860px;margin:0 auto;background:#fff;padding:3.5rem 4rem;
              box-shadow:0 8px 40px rgba(0,0,0,.08);border-top:5px solid #1a1a1a}}
h1.resume-name{{font-size:2.4rem;font-weight:700;letter-spacing:-.03em;
                border-bottom:2px solid #1a1a1a;padding-bottom:1.5rem;margin-bottom:2rem}}
.section-title{{font-size:.75rem;font-family:'JetBrains Mono',monospace;font-weight:500;
                letter-spacing:.18em;text-transform:uppercase;color:#888;
                border-bottom:1px solid #e0ddd8;padding-bottom:.4rem;margin:2rem 0 .8rem}}
p{{font-size:.97rem;margin-bottom:.4rem;color:#2a2a2a}}
mark.hl{{background:#fff176;color:#1a1a1a;padding:.05em .25em;border-radius:3px;font-weight:600}}
.suggested-panel{{background:#f0fdf4;border:1px solid #86efac;border-radius:6px;
                  padding:1.2rem 1.5rem;margin-top:2.5rem}}
.suggested-panel h3{{font-family:'JetBrains Mono',monospace;font-size:.78rem;
                      letter-spacing:.14em;text-transform:uppercase;color:#16a34a;margin-bottom:.8rem}}
.sc{{display:inline-block;background:#dcfce7;border:1px solid #4ade80;color:#15803d;
     font-family:'JetBrains Mono',monospace;font-size:.78rem;padding:.25rem .7rem;
     border-radius:100px;margin:.25rem .25rem .25rem 0}}
@media print{{body{{background:white;padding:0}} .resume-wrap{{box-shadow:none;padding:2rem}}}}
</style></head><body>
<div class="resume-wrap">
  {content}
</div></body></html>"""


# ── Dispatcher ────────────────────────────────────────────────────────────────
def build_html_resume(
    resume_text: str,
    suggested_skills: list,
    name: str = "Your Name",
    template: str = "original",
) -> str:
    """
    Build a complete HTML resume using the chosen template.

    Args:
        resume_text:      Plain-text resume content.
        suggested_skills: List of missing skills to highlight/append.
        name:             Candidate name (shown in header).
        template:         One of the TEMPLATE_OPTIONS keys.

    Returns:
        Complete HTML string ready for rendering or download.
    """
    body_lines, skill_chips = _parse_resume_lines(resume_text, suggested_skills)

    dispatch = {
        "ats_clean":  _tpl_ats_clean,
        "modern":     _tpl_modern,
        "executive":  _tpl_executive,
        "dark_tech":  _tpl_dark_tech,
        "original":   _tpl_original,
    }
    renderer = dispatch.get(template, _tpl_original)
    return renderer(body_lines, skill_chips, name)

# ══════════════════════════════════════════════════════════════════════════════
# PDF DOWNLOAD GENERATOR — template-aware via ReportLab
# Each template has its own style config so the PDF matches the HTML preview.
# ══════════════════════════════════════════════════════════════════════════════

# ── Per-template style definitions ────────────────────────────────────────────
# Each entry defines: bg, name_color, accent_color, body_font, heading_font,
# section_border, heading_align, dark_mode flag.
TEMPLATE_PDF_STYLES = {
    "ats_clean": {
        "bg":             colors.white,
        "name_color":     colors.HexColor("#111111"),
        "accent":         colors.HexColor("#111111"),
        "rule_color":     colors.HexColor("#111111"),
        "sec_color":      colors.HexColor("#222222"),
        "body_color":     colors.HexColor("#111111"),
        "tag_bg":         colors.HexColor("#eeeeee"),
        "tag_fg":         colors.HexColor("#222222"),
        "name_size":      22,
        "sec_size":       8,
        "body_size":      9.5,
        "name_font":      "Helvetica-Bold",
        "sec_font":       "Helvetica-Bold",
        "body_font":      "Helvetica",
        "rule_width":     1.5,
        "sec_align":      TA_LEFT,
    },
    "modern": {
        "bg":             colors.white,
        "name_color":     colors.HexColor("#1e2a3a"),
        "accent":         colors.HexColor("#47c8ff"),
        "rule_color":     colors.HexColor("#47c8ff"),
        "sec_color":      colors.HexColor("#1e2a3a"),
        "body_color":     colors.HexColor("#2a2a2a"),
        "tag_bg":         colors.HexColor("#e8f8ff"),
        "tag_fg":         colors.HexColor("#1e2a3a"),
        "name_size":      24,
        "sec_size":       8,
        "body_size":      9.5,
        "name_font":      "Helvetica-Bold",
        "sec_font":       "Helvetica-Bold",
        "body_font":      "Helvetica",
        "rule_width":     2,
        "sec_align":      TA_LEFT,
    },
    "executive": {
        "bg":             colors.HexColor("#faf8f5"),
        "name_color":     colors.HexColor("#1a1714"),
        "accent":         colors.HexColor("#8b0000"),
        "rule_color":     colors.HexColor("#c8b89a"),
        "sec_color":      colors.HexColor("#8b0000"),
        "body_color":     colors.HexColor("#2a2520"),
        "tag_bg":         colors.HexColor("#fdf8f2"),
        "tag_fg":         colors.HexColor("#5a4a3a"),
        "name_size":      26,
        "sec_size":       8,
        "body_size":      10,
        "name_font":      "Times-Bold",
        "sec_font":       "Times-Bold",
        "body_font":      "Times-Roman",
        "rule_width":     1,
        "sec_align":      TA_CENTER,
    },
    "dark_tech": {
        "bg":             colors.HexColor("#161920"),
        "name_color":     colors.HexColor("#e8ff47"),
        "accent":         colors.HexColor("#47c8ff"),
        "rule_color":     colors.HexColor("#2a2f3a"),
        "sec_color":      colors.HexColor("#47c8ff"),
        "body_color":     colors.HexColor("#c9d1d9"),
        "tag_bg":         colors.HexColor("#1e232e"),
        "tag_fg":         colors.HexColor("#47c8ff"),
        "name_size":      24,
        "sec_size":       7.5,
        "body_size":      9,
        "name_font":      "Courier-Bold",
        "sec_font":       "Courier-Bold",
        "body_font":      "Courier",
        "rule_width":     1,
        "sec_align":      TA_LEFT,
    },
    "original": {
        "bg":             colors.white,
        "name_color":     colors.HexColor("#1a1a1a"),
        "accent":         colors.HexColor("#1a1a1a"),
        "rule_color":     colors.HexColor("#e0ddd8"),
        "sec_color":      colors.HexColor("#888888"),
        "body_color":     colors.HexColor("#2a2a2a"),
        "tag_bg":         colors.HexColor("#dcfce7"),
        "tag_fg":         colors.HexColor("#15803d"),
        "name_size":      24,
        "sec_size":       7.5,
        "body_size":      9.5,
        "name_font":      "Times-Bold",
        "sec_font":       "Helvetica-Bold",
        "body_font":      "Times-Roman",
        "rule_width":     1,
        "sec_align":      TA_LEFT,
    },
}


def generate_pdf(
    resume_text: str,
    suggested_skills: list,
    name: str = "Your Name",
    template: str = "original",
) -> bytes:
    """
    Generate a downloadable PDF that visually matches the chosen HTML template.
    Uses ReportLab with per-template typography, colors, and layout rules.

    Args:
        resume_text:      Plain-text resume content.
        suggested_skills: List of skills to append at the end.
        name:             Candidate name for the header.
        template:         One of the TEMPLATE_OPTIONS keys.

    Returns:
        Raw PDF bytes.
    """
    ts = TEMPLATE_PDF_STYLES.get(template, TEMPLATE_PDF_STYLES["original"])

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=2*cm,
        leftMargin=2*cm,
        topMargin=2*cm,
        bottomMargin=2*cm,
    )

    # ── Paragraph styles ──────────────────────────────────────────────────────
    name_style = ParagraphStyle(
        "ResumeName",
        fontName=ts["name_font"],
        fontSize=ts["name_size"],
        textColor=ts["name_color"],
        spaceAfter=2,
        alignment=ts["sec_align"],
        leading=ts["name_size"] * 1.2,
    )
    tagline_style = ParagraphStyle(
        "ResumeTagline",
        fontName=ts["body_font"],
        fontSize=8,
        textColor=ts["sec_color"],
        spaceAfter=12,
        alignment=ts["sec_align"],
        leading=11,
    )
    sec_style = ParagraphStyle(
        "SectionHead",
        fontName=ts["sec_font"],
        fontSize=ts["sec_size"],
        textColor=ts["sec_color"],
        spaceBefore=14,
        spaceAfter=4,
        alignment=TA_LEFT,
        leading=ts["sec_size"] * 1.4,
        # letter-spacing simulation via word spacing
    )
    body_style = ParagraphStyle(
        "Body",
        fontName=ts["body_font"],
        fontSize=ts["body_size"],
        textColor=ts["body_color"],
        spaceAfter=3,
        leading=ts["body_size"] * 1.55,
        alignment=TA_LEFT,
    )
    skills_label_style = ParagraphStyle(
        "SkillsLabel",
        fontName=ts["sec_font"],
        fontSize=ts["sec_size"],
        textColor=ts["sec_color"],
        spaceBefore=14,
        spaceAfter=5,
        alignment=TA_LEFT,
    )
    skills_body_style = ParagraphStyle(
        "SkillsBody",
        fontName=ts["body_font"],
        fontSize=ts["body_size"],
        textColor=ts["tag_fg"],
        spaceAfter=3,
        leading=ts["body_size"] * 1.55,
    )

    # ── Helper: is this line a section heading? ───────────────────────────────
    def is_heading(line: str) -> bool:
        words = line.split()
        return (
            1 <= len(words) <= 7
            and (line.isupper() or line.istitle())
            and not line.endswith(".")
        )

    # ── Background fill (for dark_tech & executive templates) ─────────────────
    def add_background(canvas, doc):
        """Called by ReportLab on each page — fills background color."""
        if ts["bg"] != colors.white:
            canvas.saveState()
            canvas.setFillColor(ts["bg"])
            canvas.rect(0, 0, A4[0], A4[1], fill=1, stroke=0)
            canvas.restoreState()

    # ── Build story ───────────────────────────────────────────────────────────
    # Render resume text verbatim from line 1 — no injected name header.
    # The resume's own first lines (name, contact info) become the natural
    # header, exactly matching the HTML preview structure.
    story = []
    lines = resume_text.split("\n")
    # Pre-compute the first non-empty line so we can style it as the name
    first_content = next((l.strip() for l in lines if l.strip()), "")

    for raw_line in lines:
        line = raw_line.strip()
        if not line:
            story.append(Spacer(1, 0.18*cm))
            continue

        if is_heading(line):
            safe = line.replace("&", "&amp;").replace("<", "&lt;")
            if line == first_content:
                # Very first heading = candidate name — use large name_style
                # then draw the template accent rule once beneath it
                story.append(Paragraph(safe, name_style))
                story.append(HRFlowable(
                    width="100%",
                    thickness=ts["rule_width"] * 1.5,
                    color=ts["accent"],
                    spaceAfter=6,
                ))
            else:
                # Regular section heading + thin section rule
                story.append(Paragraph(safe, sec_style))
                story.append(HRFlowable(
                    width="100%",
                    thickness=ts["rule_width"],
                    color=ts["rule_color"],
                    spaceAfter=5,
                ))
        else:
            # Body line — strip any HTML mark tags that may be present
            clean = re.sub(r"<[^>]+>", "", line)
            safe  = clean.replace("&", "&amp;").replace("<", "&lt;")
            story.append(Paragraph(safe, body_style))

    # Build with background handler
    doc.build(story, onFirstPage=add_background, onLaterPages=add_background)
    return buffer.getvalue()


def generate_docx(
    resume_text: str,
    suggested_skills: list,
    name: str = "Your Name",
    template: str = "original",
) -> bytes:
    """
    Generate a .docx file styled to match the chosen template as closely
    as python-docx allows (Word doesn't support arbitrary CSS, but we apply
    matching fonts, heading colors, and accent rules).

    Returns raw .docx bytes.
    """
    from docx.shared import Pt, RGBColor, Inches, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    import copy

    ts = TEMPLATE_PDF_STYLES.get(template, TEMPLATE_PDF_STYLES["original"])

    # Convert ReportLab color → (r, g, b) tuple for python-docx
    def rl_to_rgb(rl_color) -> RGBColor:
        r, g, b = [int(x * 255) for x in (rl_color.red, rl_color.green, rl_color.blue)]
        return RGBColor(r, g, b)

    # Map ReportLab font names → Word font names
    FONT_MAP = {
        "Helvetica-Bold": "Arial",
        "Helvetica":      "Arial",
        "Times-Bold":     "Times New Roman",
        "Times-Roman":    "Times New Roman",
        "Courier-Bold":   "Courier New",
        "Courier":        "Courier New",
    }

    doc = DocxDocument()

    # ── Page margins ──────────────────────────────────────────────────────────
    for section in doc.sections:
        section.top_margin    = Cm(2)
        section.bottom_margin = Cm(2)
        section.left_margin   = Cm(2.5)
        section.right_margin  = Cm(2.5)

    # ── Helper: add a horizontal rule paragraph ───────────────────────────────
    def add_rule(paragraph):
        """Add a bottom border to the paragraph to simulate a horizontal rule."""
        pPr = paragraph._p.get_or_add_pPr()
        pBdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"),   "single")
        bottom.set(qn("w:sz"),    "6")
        bottom.set(qn("w:space"), "1")
        # Convert accent color to hex string
        r, g, b = [int(x * 255) for x in (ts["accent"].red, ts["accent"].green, ts["accent"].blue)]
        bottom.set(qn("w:color"), f"{r:02X}{g:02X}{b:02X}")
        pBdr.append(bottom)
        pPr.append(pBdr)

    # ── Helper: is heading? ───────────────────────────────────────────────────
    def is_heading(line: str) -> bool:
        words = line.split()
        return (
            1 <= len(words) <= 7
            and (line.isupper() or line.istitle())
            and not line.endswith(".")
        )

    # ── Resume body — render from line 1, no injected name header ───────────
    # The resume's own first lines (name, contact) become the natural header,
    # matching the HTML preview exactly.
    lines = resume_text.split("\n")
    first_content = next((l.strip() for l in lines if l.strip()), "")

    for raw_line in lines:
        line = raw_line.strip()
        if not line:
            doc.add_paragraph("")
            continue

        if is_heading(line):
            p   = doc.add_paragraph()
            run = p.add_run(line)
            run.bold = True

            if line == first_content:
                # First heading = candidate name — large name size + accent rule
                run.font.size      = Pt(ts["name_size"])
                run.font.color.rgb = rl_to_rgb(ts["name_color"])
                run.font.name      = FONT_MAP.get(ts["name_font"], "Arial")
                if ts["sec_align"] == TA_CENTER:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                add_rule(p)
            else:
                # Regular section heading
                run.font.size      = Pt(ts["sec_size"] + 1)
                run.font.color.rgb = rl_to_rgb(ts["sec_color"])
                run.font.name      = FONT_MAP.get(ts["sec_font"], "Arial")
                p.paragraph_format.space_before = Pt(10)
                add_rule(p)
        else:
            clean = re.sub(r"<[^>]+>", "", line)
            p     = doc.add_paragraph()
            run   = p.add_run(clean)
            run.font.size      = Pt(ts["body_size"])
            run.font.color.rgb = rl_to_rgb(ts["body_color"])
            run.font.name      = FONT_MAP.get(ts["body_font"], "Arial")

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

# ══════════════════════════════════════════════════════════════════════════════
# SESSION STATE INITIALISATION
# Streamlit re-runs the script on every interaction, so we persist data
# across steps using st.session_state.
# ══════════════════════════════════════════════════════════════════════════════
defaults = {
    "resume_text":          "",     # raw text from uploaded resume
    "resume_text_updated":  "",     # resume text after skill injection
    "jd_text":              "",     # job description entered by user
    "resume_skills":        set(),  # skills extracted from resume
    "jd_skills":            set(),  # skills extracted from job description
    "match_score":          0.0,    # percentage match (0-100)
    "missing_skills":       set(),  # skills in JD but not in resume
    "matched_skills":       set(),  # skills in both
    "html_resume":          "",     # generated HTML resume
    "analysis_done":        False,  # flag: has user run analysis?
    "sections":             [],     # detected resume sections list
    "injection_done":       False,  # flag: auto-inject has been applied
    "injected_skills":      [],     # which skills were injected
    "injection_section":    "",     # which section they were injected into
    "selected_template":    "original",  # active resume template key
    "candidate_name":       "Your Name", # extracted or entered candidate name
}
for key, val in defaults.items():
    if key not in st.session_state:
        st.session_state[key] = val


# ══════════════════════════════════════════════════════════════════════════════
# APP HEADER
# ══════════════════════════════════════════════════════════════════════════════
st.markdown("""
<div class="header-bar">
  <div>
    <h1>🎯 Resume Tailor Pro</h1>
    <span>Upload · Analyse · Tailor · Export — zero AI, pure logic</span>
  </div>
</div>
""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════════════════
# STEP 1 & 2  —  Upload Resume  +  Paste JD
# Two-column layout for a compact UX.
# ══════════════════════════════════════════════════════════════════════════════
col_left, col_right = st.columns([1, 1], gap="large")

with col_left:
    st.markdown('<div class="step-pill">Step 1 — Resume</div>', unsafe_allow_html=True)
    st.markdown("#### Upload Your Resume")

    uploaded_file = st.file_uploader(
        "PDF or Word document",
        type=["pdf", "docx", "doc"],
        help="Drag & drop your resume here",
        label_visibility="collapsed",
    )

    if uploaded_file:
        file_bytes = uploaded_file.read()
        ext = uploaded_file.name.split(".")[-1].lower()

        # ── Parse file based on extension ────────────────────────────────────
        with st.spinner("Extracting resume text…"):
            try:
                if ext == "pdf":
                    st.session_state.resume_text = extract_text_from_pdf(file_bytes)
                elif ext in ("docx", "doc"):
                    st.session_state.resume_text = extract_text_from_docx(file_bytes)
                else:
                    st.error("Unsupported format. Please upload PDF or DOCX.")

                st.success(f"✓ Loaded: **{uploaded_file.name}** "
                           f"({len(st.session_state.resume_text):,} chars)")

            except Exception as exc:
                st.error(f"Error reading file: {exc}")

    # Preview extracted text (collapsible)
    if st.session_state.resume_text:
        with st.expander("Preview extracted resume text", expanded=False):
            st.text_area(
                "resume_preview",
                value=st.session_state.resume_text[:3000]
                      + ("…" if len(st.session_state.resume_text) > 3000 else ""),
                height=250,
                label_visibility="collapsed",
                disabled=True,
            )


with col_right:
    st.markdown('<div class="step-pill">Step 2 — Job Description</div>', unsafe_allow_html=True)
    st.markdown("#### Paste the Job Description")

    jd_input = st.text_area(
        "Job description",
        value=st.session_state.jd_text,
        height=320,
        placeholder="Paste the full job description here, including required skills, responsibilities, and qualifications…",
        label_visibility="collapsed",
    )
    # Persist JD text in session state
    st.session_state.jd_text = jd_input


# ── Analyse button ─────────────────────────────────────────────────────────
st.markdown('<hr class="hdivider">', unsafe_allow_html=True)

run_col, _ = st.columns([2, 5])
with run_col:
    analyse_clicked = st.button("🔍 Analyse Match", use_container_width=True)

if analyse_clicked:
    if not st.session_state.resume_text:
        st.warning("Please upload your resume first.")
    elif not st.session_state.jd_text.strip():
        st.warning("Please paste a job description.")
    else:
        # ── Extract skills from both texts ────────────────────────────────
        st.session_state.resume_skills = extract_skills_from_text(st.session_state.resume_text)
        st.session_state.jd_skills     = extract_skills_from_text(st.session_state.jd_text)

        # ── Compute match score ───────────────────────────────────────────
        st.session_state.match_score   = compute_match_score(
            st.session_state.resume_skills,
            st.session_state.jd_skills,
        )
        st.session_state.missing_skills = get_missing_skills(
            st.session_state.resume_skills,
            st.session_state.jd_skills,
        )
        st.session_state.matched_skills = get_matched_skills(
            st.session_state.resume_skills,
            st.session_state.jd_skills,
        )
        st.session_state.analysis_done = True

        # Detect sections immediately so Step 4.5 can use them
        st.session_state.sections = detect_sections(st.session_state.resume_text)

        # Reset injection state when re-analysing
        st.session_state.injection_done     = False
        st.session_state.injected_skills    = []
        st.session_state.injection_section  = ""
        st.session_state.resume_text_updated = ""

        # Pre-generate HTML resume with selected template
        st.session_state.html_resume = build_html_resume(
            resume_text      = st.session_state.resume_text,
            suggested_skills = list(st.session_state.missing_skills),
            name             = st.session_state.get("candidate_name", "Your Name"),
            template         = st.session_state.get("selected_template", "original"),
        )


# ══════════════════════════════════════════════════════════════════════════════
# STEPS 3, 4, 5, 6  —  shown only after analysis
# ══════════════════════════════════════════════════════════════════════════════
if st.session_state.analysis_done:
    score = st.session_state.match_score
    eligible = score >= 80  # threshold: 80 %

    st.markdown('<hr class="hdivider">', unsafe_allow_html=True)

    # ── STEP 3 — Eligibility result ───────────────────────────────────────────
    st.markdown('<div class="step-pill">Step 3 — Eligibility Check</div>', unsafe_allow_html=True)

    s_col1, s_col2, s_col3 = st.columns([1, 1, 1], gap="medium")

    with s_col1:
        # Score gauge
        color = "#2ecc71" if eligible else "#ff4757"
        st.markdown(f"""
        <div class="score-wrap">
          <div class="score-num" style="color:{color};">{score:.0f}<span style="font-size:2rem;">%</span></div>
          <div class="score-label">Match Score</div>
        </div>
        """, unsafe_allow_html=True)

    with s_col2:
        # Matched skills
        st.markdown("**✅ Matched Skills**")
        if st.session_state.matched_skills:
            chips = "".join(
                f'<span class="chip chip-match">{s}</span>'
                for s in sorted(st.session_state.matched_skills)
            )
            st.markdown(f'<div class="chip-row">{chips}</div>', unsafe_allow_html=True)
        else:
            st.caption("None matched")

    with s_col3:
        # Missing skills
        st.markdown("**❌ Missing Skills**")
        if st.session_state.missing_skills:
            chips = "".join(
                f'<span class="chip chip-miss">{s}</span>'
                for s in sorted(st.session_state.missing_skills)
            )
            st.markdown(f'<div class="chip-row">{chips}</div>', unsafe_allow_html=True)
        else:
            st.caption("None missing — great job!")

    # Eligibility banner
    if eligible:
        st.markdown(
            '<div class="eligible-banner">🟢 You are Eligible — Score ≥ 80%</div>',
            unsafe_allow_html=True,
        )
    else:
        gap = 80 - score
        st.markdown(
            f'<div class="not-eligible-banner">🔴 Not Eligible Yet — '
            f'Add {len(st.session_state.missing_skills)} more skills to close the {gap:.0f}% gap</div>',
            unsafe_allow_html=True,
        )

    st.markdown('<hr class="hdivider">', unsafe_allow_html=True)

    # ── STEP 4 — Skill suggestions ────────────────────────────────────────────
    st.markdown('<div class="step-pill">Step 4 — Technical Skill Suggestions</div>', unsafe_allow_html=True)
    st.markdown("#### Skills to Add to Your Resume")

    if st.session_state.missing_skills:
        # Group missing skills for better readability
        missing_sorted = sorted(st.session_state.missing_skills)
        chips_html = "".join(
            f'<span class="chip chip-add">＋ {s}</span>'
            for s in missing_sorted
        )
        st.markdown(
            f'<div class="chip-row" style="margin-bottom:1rem;">{chips_html}</div>',
            unsafe_allow_html=True,
        )

        st.info(
            f"💡 **{len(missing_sorted)} technical skills** were found in the JD but not in your resume. "
            "Add them to relevant experience bullets to improve your match score."
        )
    else:
        st.success("🎉 Your resume already contains all detected technical skills from the JD!")

    st.markdown('<hr class="hdivider">', unsafe_allow_html=True)

    # ══════════════════════════════════════════════════════════════════════════
    # STEP 4.5 — AUTO-INJECT SKILLS INTO RESUME SECTION
    # Detects resume sections, lets user pick which skills to inject,
    # then writes them into the most relevant section automatically.
    # ══════════════════════════════════════════════════════════════════════════
    st.markdown('<div class="step-pill">Step 4.5 — Auto-Update Skills Section</div>', unsafe_allow_html=True)
    st.markdown("#### ⚡ Auto-Inject Missing Skills into Resume")
    st.caption(
        "Automatically detects your Skills / Technologies section and inserts "
        "the missing JD skills into it. Deselect any skills you don't want added."
    )

    # Detect sections once per analysis run (cached in session_state)
    if not st.session_state.sections and st.session_state.resume_text:
        st.session_state.sections = detect_sections(st.session_state.resume_text)

    sections      = st.session_state.sections
    missing_list  = sorted(st.session_state.missing_skills)

    if not missing_list:
        st.success("✅ No missing skills to inject — your resume is already complete!")
    else:
        # ── Detect best target section ──────────────────────────────────────
        best_idx = find_best_injection_section(sections)
        target_name = sections[best_idx]["heading"] if best_idx >= 0 else "NEW TECHNICAL SKILLS SECTION"

        # Show which section was detected
        inject_col1, inject_col2 = st.columns([3, 2], gap="medium")

        with inject_col1:
            st.markdown(f"""
            <div style="background:#161920;border:1px solid #2a2f3a;border-radius:8px;padding:1rem 1.2rem;margin-bottom:1rem;">
              <div style="font-size:0.72rem;letter-spacing:0.12em;text-transform:uppercase;color:#6b7280;margin-bottom:0.4rem;">Target Section Detected</div>
              <div style="font-size:1.1rem;font-weight:700;color:#e8ff47;">📌 {target_name}</div>
              <div style="font-size:0.8rem;color:#6b7280;margin-top:0.3rem;">Skills will be appended to this section</div>
            </div>
            """, unsafe_allow_html=True)

            # Show all detected sections so user can override
            section_names   = [s["heading"] for s in sections]
            override_choice = st.selectbox(
                "Override target section (optional)",
                options=["Auto-detected: " + target_name] + section_names,
                index=0,
                key="section_override",
            )
            # Resolve override: if user picked a specific section, use that index
            if override_choice.startswith("Auto-detected:"):
                final_idx = best_idx
            else:
                final_idx = section_names.index(override_choice)

        with inject_col2:
            # Show section content preview
            if final_idx >= 0:
                preview_lines = sections[final_idx]["lines"][:8]
                preview_text  = "\n".join(l for l in preview_lines if l.strip()) or "(empty section)"
                st.markdown("**Section preview:**")
                st.code(preview_text[:300], language=None)

        # ── Skill checkbox selector ──────────────────────────────────────────
        st.markdown("**Select skills to inject:**")

        # Display skills as a responsive checkbox grid (3 per row)
        skill_cols = st.columns(3)
        selected_skills = []
        for i, skill in enumerate(missing_list):
            col = skill_cols[i % 3]
            # Default: check all skills
            checked = col.checkbox(skill, value=True, key=f"inject_skill_{skill}")
            if checked:
                selected_skills.append(skill)

        st.markdown("")  # spacer

        # ── Inject button ────────────────────────────────────────────────────
        inject_btn_col, status_col = st.columns([2, 3])
        with inject_btn_col:
            do_inject = st.button(
                f"⚡ Auto-Inject {len(selected_skills)} Selected Skills",
                use_container_width=True,
                disabled=(len(selected_skills) == 0),
            )

        if do_inject and selected_skills:
            # ── Run injection ──────────────────────────────────────────────
            updated_text = inject_skills_into_resume(
                resume_text       = st.session_state.resume_text,
                skills_to_add     = selected_skills,
                target_section_idx= final_idx,
                sections          = sections,
            )
            # Persist updated resume text
            st.session_state.resume_text_updated = updated_text
            st.session_state.injection_done      = True
            st.session_state.injected_skills     = selected_skills
            st.session_state.injection_section   = target_name if final_idx < 0 else sections[final_idx]["heading"]

            # Rebuild HTML resume from updated text using current template
            st.session_state.html_resume = build_html_resume(
                resume_text      = updated_text,
                suggested_skills = list(st.session_state.missing_skills - set(selected_skills)),
                name             = st.session_state.get("candidate_name", "Your Name"),
                template         = st.session_state.get("selected_template", "original"),
            )

            st.rerun()  # re-run so editor picks up new html_resume

        # ── Show injection result banner ─────────────────────────────────────
        if st.session_state.injection_done:
            injected = st.session_state.injected_skills
            section  = st.session_state.injection_section
            chips    = " ".join(f'<span class="chip chip-match">{s}</span>' for s in injected)
            st.markdown(f"""
            <div class="eligible-banner" style="text-align:left;padding:1rem 1.5rem;">
              ✅ <strong>{len(injected)} skills</strong> injected into <em>{section}</em><br>
              <div class="chip-row" style="margin-top:0.6rem;">{chips}</div>
            </div>
            """, unsafe_allow_html=True)

            # Show before/after diff snippet
            with st.expander("📄 View updated resume text (diff)", expanded=False):
                active_text = st.session_state.resume_text_updated or st.session_state.resume_text
                st.text_area(
                    "updated_text_preview",
                    value=active_text,
                    height=300,
                    label_visibility="collapsed",
                    disabled=True,
                )

    st.markdown('<hr class="hdivider">', unsafe_allow_html=True)

    # ══════════════════════════════════════════════════════════════════════════
    # STEP 4.8 — TEMPLATE SELECTOR
    # User picks one of 5 resume templates + enters their name.
    # Selecting a new template immediately rebuilds html_resume in session_state
    # so the visual editor below always shows the chosen design.
    # ══════════════════════════════════════════════════════════════════════════
    st.markdown('<div class="step-pill">Step 4.8 — Choose Resume Template</div>', unsafe_allow_html=True)
    st.markdown("#### 🎨 Select a Resume Template")

    # ── Candidate name input ─────────────────────────────────────────────────
    name_col, tpl_col = st.columns([1, 2], gap="large")
    with name_col:
        candidate_name = st.text_input(
            "Your name (appears in resume header)",
            value=st.session_state.get("candidate_name", "Your Name"),
            placeholder="e.g. Jane Doe",
            key="candidate_name_input",
        )
        st.session_state.candidate_name = candidate_name

    with tpl_col:
        # ── Template cards rendered as a visual selector ─────────────────────
        # We use a horizontal radio with custom CSS to look like card tiles.
        st.markdown("""
        <style>
        div[data-testid="stRadio"] > label { display: none; }
        div[data-testid="stRadio"] > div {
            display: flex !important;
            flex-direction: row !important;
            flex-wrap: wrap !important;
            gap: 10px !important;
        }
        div[data-testid="stRadio"] > div > label {
            display: flex !important;
            flex-direction: column !important;
            align-items: center !important;
            justify-content: center !important;
            background: #161920 !important;
            border: 1px solid #2a2f3a !important;
            border-radius: 8px !important;
            padding: 10px 14px !important;
            cursor: pointer !important;
            min-width: 120px !important;
            text-align: center !important;
            transition: border-color .2s, background .2s !important;
            font-size: 0.82rem !important;
        }
        div[data-testid="stRadio"] > div > label:has(input:checked) {
            border-color: #e8ff47 !important;
            background: rgba(232,255,71,.08) !important;
        }
        div[data-testid="stRadio"] > div > label:hover {
            border-color: #47c8ff !important;
        }
        </style>
        """, unsafe_allow_html=True)

        tpl_labels = list(TEMPLATE_OPTIONS.values())
        tpl_keys   = list(TEMPLATE_OPTIONS.keys())
        current_tpl = st.session_state.get("selected_template", "original")
        current_idx = tpl_keys.index(current_tpl) if current_tpl in tpl_keys else 0

        chosen_label = st.radio(
            "Template",
            options=tpl_labels,
            index=current_idx,
            horizontal=True,
            label_visibility="collapsed",
            key="template_radio",
        )
        chosen_key = tpl_keys[tpl_labels.index(chosen_label)]

    # ── Rebuild when template or name changes ─────────────────────────────────
    if (chosen_key != st.session_state.get("selected_template")
            or candidate_name != st.session_state.get("candidate_name", "Your Name")):
        st.session_state.selected_template = chosen_key
        # Use updated text if injection was done, else original
        active_text = (
            st.session_state.resume_text_updated
            if st.session_state.injection_done and st.session_state.resume_text_updated
            else st.session_state.resume_text
        )
        st.session_state.html_resume = build_html_resume(
            resume_text      = active_text,
            suggested_skills = list(st.session_state.missing_skills),
            name             = candidate_name,
            template         = chosen_key,
        )
        st.rerun()

    # ── Template preview thumbnails ───────────────────────────────────────────
    # Show a mini-preview row of all 5 templates side by side
    st.markdown("**Template Previews:**")
    prev_cols = st.columns(5, gap="small")
    preview_texts = {
        "ats_clean":  ("📄", "ATS Clean",    "#ffffff", "#111111", "#000"),
        "modern":     ("🎨", "Modern",        "#1e2a3a", "#e8edf2", "#47c8ff"),
        "executive":  ("🏛️", "Executive",    "#faf8f5", "#1a1714", "#8b0000"),
        "dark_tech":  ("💻", "Dark Tech",    "#0d0f12", "#c9d1d9", "#e8ff47"),
        "original":   ("📋", "Original",      "#f9f7f4", "#1a1a1a", "#888888"),
    }
    for col, (key, (icon, label, bg, fg, accent)) in zip(prev_cols, preview_texts.items()):
        is_active = (key == st.session_state.get("selected_template", "original"))
        border_c  = "#e8ff47" if is_active else "#2a2f3a"
        col.markdown(f"""
        <div style="border:2px solid {border_c};border-radius:6px;overflow:hidden;
                    cursor:pointer;transition:border-color .2s;">
          <div style="background:{bg};padding:10px 8px;min-height:80px;">
            <div style="font-size:1.4rem;text-align:center;">{icon}</div>
            <div style="width:70%;height:5px;background:{accent};margin:6px auto 4px;border-radius:2px;opacity:.7;"></div>
            <div style="width:90%;height:3px;background:{fg};margin:3px auto;border-radius:1px;opacity:.2;"></div>
            <div style="width:80%;height:3px;background:{fg};margin:3px auto;border-radius:1px;opacity:.2;"></div>
            <div style="width:85%;height:3px;background:{fg};margin:3px auto;border-radius:1px;opacity:.2;"></div>
          </div>
          <div style="background:#161920;padding:4px 6px;text-align:center;
                      font-size:0.68rem;color:{'#e8ff47' if is_active else '#6b7280'};
                      font-weight:{'700' if is_active else '400'};letter-spacing:.04em;">
            {label}{"  ✓" if is_active else ""}
          </div>
        </div>
        """, unsafe_allow_html=True)

    st.markdown('<hr class="hdivider">', unsafe_allow_html=True)

    # ── STEP 5 — Visual (WYSIWYG) Editor + Live Preview ─────────────────────────
    st.markdown('<div class="step-pill">Step 5 — Visual Editor & Live Preview</div>', unsafe_allow_html=True)
    st.markdown("#### Visual Resume Editor")
    # Show which template is active
    active_tpl_label = TEMPLATE_OPTIONS.get(
        st.session_state.get("selected_template", "original"), "Original"
    )
    st.caption(
        f"Active template: **{active_tpl_label}** · "
        "Click any text to edit directly. Use the toolbar to format. "
        "Switch between Visual and HTML Source tabs. Preview updates as you type."
    )

    # ── Build the visual editor HTML ─────────────────────────────────────────
    # We embed the full resume HTML into a contenteditable region inside a
    # rich editor shell. The editor has:
    #   • A formatting toolbar (font, size, bold, italic, underline, colour, alignment)
    #   • Two tabs: Visual (contenteditable) and HTML Source (textarea)
    #   • A live preview pane (right column, updates on every keystroke via postMessage)
    #   • A "Copy HTML" button that copies the edited source back to clipboard
    #
    # Since Streamlit components are sandboxed iframes, we cannot directly push
    # the edited HTML back into Python session_state on every keystroke.
    # Instead we use a two-panel layout INSIDE a single components.html() call:
    # left = editor, right = live preview rendered in a srcdoc iframe.
    # All interactivity is pure JS — no server round-trips needed for the editor.

    # Escape backticks and backslashes in resume HTML so it embeds safely in JS
    resume_html_escaped = (
        st.session_state.html_resume
        .replace("\\", "\\\\")
        .replace("`", "\\`")
        .replace("$", "\\$")
    )

    visual_editor_html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<style>
  /* ── Editor shell ── */
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{
    font-family: 'Segoe UI', system-ui, sans-serif;
    background: #0d0f12;
    color: #e4e8f0;
    height: 100vh;
    overflow: hidden;
    display: flex;
    flex-direction: column;
  }}

  /* ── Toolbar ── */
  #toolbar {{
    background: #161920;
    border-bottom: 2px solid #e8ff47;
    padding: 8px 12px;
    display: flex;
    flex-wrap: wrap;
    gap: 6px;
    align-items: center;
    flex-shrink: 0;
  }}
  #toolbar select, #toolbar input[type=color] {{
    background: #1e222b;
    color: #e4e8f0;
    border: 1px solid #2a2f3a;
    border-radius: 5px;
    padding: 3px 6px;
    font-size: 12px;
    cursor: pointer;
    height: 28px;
  }}
  #toolbar input[type=color] {{
    width: 32px; padding: 2px; cursor: pointer;
  }}
  .tb-btn {{
    background: #1e222b;
    border: 1px solid #2a2f3a;
    color: #e4e8f0;
    border-radius: 5px;
    padding: 4px 9px;
    font-size: 12px;
    cursor: pointer;
    height: 28px;
    transition: background 0.15s, border-color 0.15s;
    white-space: nowrap;
  }}
  .tb-btn:hover {{ background: #2a2f3a; border-color: #e8ff47; }}
  .tb-btn.active {{ background: #e8ff47; color: #0d0f12; border-color: #e8ff47; }}
  .tb-sep {{ width: 1px; height: 20px; background: #2a2f3a; margin: 0 2px; }}
  .tb-label {{ font-size: 11px; color: #6b7280; }}

  /* ── Tab bar ── */
  #tab-bar {{
    display: flex;
    background: #161920;
    border-bottom: 1px solid #2a2f3a;
    flex-shrink: 0;
  }}
  .tab {{
    padding: 8px 20px;
    font-size: 12px;
    font-weight: 600;
    letter-spacing: 0.05em;
    cursor: pointer;
    border-bottom: 2px solid transparent;
    color: #6b7280;
    transition: color 0.15s, border-color 0.15s;
    user-select: none;
  }}
  .tab.active {{ color: #e8ff47; border-bottom-color: #e8ff47; }}

  /* ── Main content area ── */
  #main {{
    display: flex;
    flex: 1;
    overflow: hidden;
    gap: 0;
  }}

  /* ── Editor pane ── */
  #editor-pane {{
    width: 50%;
    display: flex;
    flex-direction: column;
    border-right: 1px solid #2a2f3a;
    overflow: hidden;
  }}

  /* Visual editor (contenteditable) */
  #visual-editor {{
    flex: 1;
    overflow-y: auto;
    background: #ffffff;
    padding: 24px;
    outline: none;
    color: #1a1a1a;
    font-family: 'Georgia', serif;
    font-size: 14px;
    line-height: 1.7;
  }}
  #visual-editor:focus {{ outline: 2px solid #e8ff47; outline-offset: -2px; }}
  #visual-editor mark {{ background: #fff176; padding: 0 2px; border-radius: 2px; }}

  /* Source editor (textarea) */
  #source-editor {{
    flex: 1;
    background: #12151c;
    color: #abb2bf;
    border: none;
    padding: 16px;
    font-family: 'JetBrains Mono', 'Fira Code', monospace;
    font-size: 12px;
    line-height: 1.6;
    resize: none;
    outline: none;
    overflow-y: auto;
    display: none; /* hidden until Source tab clicked */
  }}

  /* ── Preview pane ── */
  #preview-pane {{
    width: 50%;
    display: flex;
    flex-direction: column;
    overflow: hidden;
  }}
  #preview-label {{
    background: #161920;
    padding: 8px 16px;
    font-size: 11px;
    letter-spacing: 0.1em;
    text-transform: uppercase;
    color: #6b7280;
    border-bottom: 1px solid #2a2f3a;
    flex-shrink: 0;
    display: flex;
    align-items: center;
    gap: 8px;
  }}
  #live-dot {{
    width: 7px; height: 7px;
    background: #2ecc71;
    border-radius: 50%;
    animation: pulse 1.5s infinite;
  }}
  @keyframes pulse {{
    0%,100% {{ opacity: 1; }} 50% {{ opacity: 0.3; }}
  }}
  #preview-frame {{
    flex: 1;
    border: none;
    background: white;
  }}

  /* ── Status bar ── */
  #statusbar {{
    background: #161920;
    border-top: 1px solid #2a2f3a;
    padding: 5px 14px;
    font-size: 11px;
    color: #6b7280;
    display: flex;
    gap: 20px;
    flex-shrink: 0;
  }}
  #statusbar span {{ color: #e8ff47; }}

  /* ── Copy toast ── */
  #toast {{
    position: fixed;
    bottom: 40px;
    left: 50%;
    transform: translateX(-50%) translateY(20px);
    background: #2ecc71;
    color: #0d0f12;
    padding: 8px 20px;
    border-radius: 100px;
    font-size: 13px;
    font-weight: 700;
    opacity: 0;
    transition: opacity 0.3s, transform 0.3s;
    pointer-events: none;
    z-index: 999;
  }}
  #toast.show {{ opacity: 1; transform: translateX(-50%) translateY(0); }}
</style>
</head>
<body>

<!-- ── TOOLBAR ─────────────────────────────────────────────────── -->
<div id="toolbar">
  <span class="tb-label">Font</span>
  <select id="sel-font" onchange="applyFont(this.value)" title="Font family">
    <option value="Georgia, serif">Georgia</option>
    <option value="'Times New Roman', serif">Times New Roman</option>
    <option value="Arial, sans-serif">Arial</option>
    <option value="'Segoe UI', sans-serif">Segoe UI</option>
    <option value="'Courier New', monospace">Courier New</option>
    <option value="Verdana, sans-serif">Verdana</option>
  </select>

  <select id="sel-size" onchange="applySize(this.value)" title="Font size">
    <option value="11px">11</option>
    <option value="12px">12</option>
    <option value="13px" selected>13</option>
    <option value="14px">14</option>
    <option value="16px">16</option>
    <option value="18px">18</option>
    <option value="20px">20</option>
    <option value="24px">24</option>
    <option value="28px">28</option>
    <option value="32px">32</option>
  </select>

  <div class="tb-sep"></div>

  <button class="tb-btn" id="btn-bold"      onclick="fmt('bold')"          title="Bold (Ctrl+B)"><b>B</b></button>
  <button class="tb-btn" id="btn-italic"    onclick="fmt('italic')"        title="Italic (Ctrl+I)"><i>I</i></button>
  <button class="tb-btn" id="btn-underline" onclick="fmt('underline')"     title="Underline (Ctrl+U)"><u>U</u></button>
  <button class="tb-btn" id="btn-strike"    onclick="fmt('strikeThrough')" title="Strikethrough"><s>S</s></button>

  <div class="tb-sep"></div>

  <button class="tb-btn" onclick="fmt('justifyLeft')"   title="Align left">⬅</button>
  <button class="tb-btn" onclick="fmt('justifyCenter')" title="Centre">⬛</button>
  <button class="tb-btn" onclick="fmt('justifyRight')"  title="Align right">➡</button>

  <div class="tb-sep"></div>

  <button class="tb-btn" onclick="fmt('insertUnorderedList')" title="Bullet list">• List</button>
  <button class="tb-btn" onclick="fmt('insertOrderedList')"   title="Numbered list">1. List</button>

  <div class="tb-sep"></div>

  <span class="tb-label">Colour</span>
  <input type="color" id="txt-color" value="#1a1a1a" onchange="applyColor(this.value)" title="Text colour"/>
  <input type="color" id="bg-color"  value="#ffffff" onchange="applyBgColor(this.value)" title="Highlight colour"/>

  <div class="tb-sep"></div>

  <button class="tb-btn" onclick="fmt('undo')" title="Undo (Ctrl+Z)">↩ Undo</button>
  <button class="tb-btn" onclick="fmt('redo')" title="Redo (Ctrl+Y)">↪ Redo</button>

  <div class="tb-sep"></div>

  <button class="tb-btn" onclick="copyHTML()" title="Copy HTML to clipboard">📋 Copy HTML</button>
  <button class="tb-btn" onclick="resetEditor()" title="Reset to original">⟳ Reset</button>
</div>

<!-- ── TABS ────────────────────────────────────────────────────── -->
<div id="tab-bar">
  <div class="tab active" id="tab-visual" onclick="switchTab('visual')">✏️ Visual</div>
  <div class="tab"        id="tab-source" onclick="switchTab('source')">🔤 HTML Source</div>
</div>

<!-- ── MAIN ────────────────────────────────────────────────────── -->
<div id="main">
  <!-- Left: editor pane -->
  <div id="editor-pane">
    <div id="visual-editor" contenteditable="true" spellcheck="true"></div>
    <textarea id="source-editor" spellcheck="false"></textarea>
  </div>

  <!-- Right: live preview -->
  <div id="preview-pane">
    <div id="preview-label">
      <div id="live-dot"></div>
      Live Preview
    </div>
    <iframe id="preview-frame" sandbox="allow-same-origin allow-scripts"></iframe>
  </div>
</div>

<!-- ── STATUS BAR ──────────────────────────────────────────────── -->
<div id="statusbar">
  <div>Words: <span id="word-count">0</span></div>
  <div>Chars: <span id="char-count">0</span></div>
  <div id="edit-status">Ready</div>
</div>

<div id="toast">✓ Copied to clipboard!</div>

<script>
// ═══════════════════════════════════════════════════════════════
// INITIAL RESUME HTML  (injected from Python)
// ═══════════════════════════════════════════════════════════════
const ORIGINAL_HTML = `{resume_html_escaped}`;

// ── State ──
let currentTab = 'visual';  // 'visual' | 'source'
let updateTimer = null;      // debounce timer for preview refresh

// ── Element refs ──
const visualEditor  = document.getElementById('visual-editor');
const sourceEditor  = document.getElementById('source-editor');
const previewFrame  = document.getElementById('preview-frame');
const wordCount     = document.getElementById('word-count');
const charCount     = document.getElementById('char-count');
const editStatus    = document.getElementById('edit-status');

// ═══════════════════════════════════════════════════════════════
// INITIALISE
// ═══════════════════════════════════════════════════════════════
function init() {{
  // Extract the <body> content of the resume HTML to display inside
  // the contenteditable div (stripping outer html/head/body tags).
  const parser = new DOMParser();
  const doc    = parser.parseFromString(ORIGINAL_HTML, 'text/html');

  // Copy styles from the resume's <head> into our visual editor via a
  // <style> tag injected into the document, so formatting looks correct.
  const resumeStyles = doc.head.innerHTML;
  const styleInjector = document.createElement('div');
  styleInjector.innerHTML = resumeStyles;
  // Only inject <style> tags (not meta, link, title etc.)
  styleInjector.querySelectorAll('style').forEach(s => {{
    // Scope styles so they only apply inside #visual-editor
    const scoped = document.createElement('style');
    scoped.textContent = s.textContent;
    document.head.appendChild(scoped);
  }});

  // Put the resume body content into the editor
  visualEditor.innerHTML = doc.body.innerHTML;
  sourceEditor.value     = ORIGINAL_HTML;

  updatePreview(ORIGINAL_HTML);
  updateStats();
}}

// ═══════════════════════════════════════════════════════════════
// TAB SWITCHING  — Visual ↔ HTML Source
// ═══════════════════════════════════════════════════════════════
function switchTab(tab) {{
  currentTab = tab;
  document.getElementById('tab-visual').classList.toggle('active', tab === 'visual');
  document.getElementById('tab-source').classList.toggle('active', tab === 'source');

  if (tab === 'visual') {{
    // Sync source → visual before showing
    try {{
      const parser = new DOMParser();
      const doc    = parser.parseFromString(sourceEditor.value, 'text/html');
      visualEditor.innerHTML = doc.body.innerHTML;
    }} catch(e) {{}}
    visualEditor.style.display = 'block';
    sourceEditor.style.display = 'none';
  }} else {{
    // Sync visual → source before showing
    syncVisualToSource();
    visualEditor.style.display = 'none';
    sourceEditor.style.display = 'block';
  }}
}}

// ═══════════════════════════════════════════════════════════════
// SYNC HELPERS
// ═══════════════════════════════════════════════════════════════

// Build a full HTML document from the current visual editor content
function buildFullHTML() {{
  // Re-use the original <head> (has all CSS), replace <body> with edited content
  const parser    = new DOMParser();
  const origDoc   = parser.parseFromString(ORIGINAL_HTML, 'text/html');
  origDoc.body.innerHTML = visualEditor.innerHTML;
  return '<!DOCTYPE html>\\n' + origDoc.documentElement.outerHTML;
}}

function syncVisualToSource() {{
  sourceEditor.value = buildFullHTML();
}}

// ═══════════════════════════════════════════════════════════════
// LIVE PREVIEW  — updates the right-hand iframe
// ═══════════════════════════════════════════════════════════════
function updatePreview(html) {{
  // Use srcdoc on the iframe for reliable isolated rendering
  const blob = new Blob([html], {{type: 'text/html'}});
  const url  = URL.createObjectURL(blob);
  previewFrame.src = url;
  // Revoke previous blob URL to free memory (after a short delay)
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}}

function schedulePreviewUpdate() {{
  // Debounce: wait 400ms after last keystroke before refreshing preview
  clearTimeout(updateTimer);
  editStatus.textContent = 'Editing…';
  updateTimer = setTimeout(() => {{
    const html = currentTab === 'visual'
      ? buildFullHTML()
      : sourceEditor.value;
    updatePreview(html);
    updateStats();
    editStatus.textContent = 'Saved ✓';
    setTimeout(() => {{ editStatus.textContent = 'Ready'; }}, 1500);
  }}, 400);
}}

// ═══════════════════════════════════════════════════════════════
// FORMATTING COMMANDS  (execCommand — works in all major browsers)
// ═══════════════════════════════════════════════════════════════
function fmt(cmd) {{
  if (currentTab !== 'visual') return;
  visualEditor.focus();
  document.execCommand(cmd, false, null);
  schedulePreviewUpdate();
  updateToolbarState();
}}

function applyFont(fontFamily) {{
  if (currentTab !== 'visual') return;
  visualEditor.focus();
  document.execCommand('fontName', false, fontFamily);
  schedulePreviewUpdate();
}}

function applySize(size) {{
  if (currentTab !== 'visual') return;
  // execCommand fontSize only accepts 1-7, so we use a workaround:
  // wrap selection in a <span> with inline style
  visualEditor.focus();
  const sel = window.getSelection();
  if (!sel.rangeCount) return;
  const range = sel.getRangeAt(0);
  const span  = document.createElement('span');
  span.style.fontSize = size;
  try {{
    range.surroundContents(span);
    sel.removeAllRanges();
    const newRange = document.createRange();
    newRange.selectNode(span);
    sel.addRange(newRange);
  }} catch(e) {{
    document.execCommand('fontSize', false, '3');
  }}
  schedulePreviewUpdate();
}}

function applyColor(color) {{
  if (currentTab !== 'visual') return;
  visualEditor.focus();
  document.execCommand('foreColor', false, color);
  schedulePreviewUpdate();
}}

function applyBgColor(color) {{
  if (currentTab !== 'visual') return;
  visualEditor.focus();
  document.execCommand('hiliteColor', false, color);
  schedulePreviewUpdate();
}}

// ── Update bold/italic/underline active states in toolbar ──
function updateToolbarState() {{
  document.getElementById('btn-bold').classList.toggle('active',
    document.queryCommandState('bold'));
  document.getElementById('btn-italic').classList.toggle('active',
    document.queryCommandState('italic'));
  document.getElementById('btn-underline').classList.toggle('active',
    document.queryCommandState('underline'));
}}

// ═══════════════════════════════════════════════════════════════
// STATS  (word / char count)
// ═══════════════════════════════════════════════════════════════
function updateStats() {{
  const text = visualEditor.innerText || '';
  wordCount.textContent = text.trim().split(/\\s+/).filter(Boolean).length;
  charCount.textContent = text.length;
}}

// ═══════════════════════════════════════════════════════════════
// COPY HTML TO CLIPBOARD
// ═══════════════════════════════════════════════════════════════
function copyHTML() {{
  const html = currentTab === 'visual' ? buildFullHTML() : sourceEditor.value;
  navigator.clipboard.writeText(html).then(() => {{
    const toast = document.getElementById('toast');
    toast.classList.add('show');
    setTimeout(() => toast.classList.remove('show'), 2200);
  }});
}}

// ═══════════════════════════════════════════════════════════════
// RESET to original generated HTML
// ═══════════════════════════════════════════════════════════════
function resetEditor() {{
  if (!confirm('Reset all changes and restore the original resume?')) return;
  const parser = new DOMParser();
  const doc    = parser.parseFromString(ORIGINAL_HTML, 'text/html');
  visualEditor.innerHTML = doc.body.innerHTML;
  sourceEditor.value     = ORIGINAL_HTML;
  updatePreview(ORIGINAL_HTML);
  updateStats();
}}

// ═══════════════════════════════════════════════════════════════
// EVENT LISTENERS
// ═══════════════════════════════════════════════════════════════

// Visual editor — listen for any input to trigger preview update
visualEditor.addEventListener('input',    schedulePreviewUpdate);
visualEditor.addEventListener('keyup',    updateToolbarState);
visualEditor.addEventListener('mouseup',  updateToolbarState);

// Source editor — sync to preview on input
sourceEditor.addEventListener('input', schedulePreviewUpdate);

// Keyboard shortcuts (Ctrl+B/I/U handled natively by contenteditable,
// but we still update toolbar state)
visualEditor.addEventListener('keydown', (e) => {{
  if (e.ctrlKey || e.metaKey) {{
    if (['b','i','u'].includes(e.key.toLowerCase())) {{
      setTimeout(updateToolbarState, 10);
    }}
  }}
}});

// ── Boot ──
init();
</script>
</body>
</html>"""

    # Render the full visual editor inside a Streamlit component iframe.
    # height=750 gives enough room for toolbar + editor + status bar.
    components.html(visual_editor_html, height=750, scrolling=False)

    # ── Sync back: let user also copy/download from a hidden textarea ─────────
    # Since the editor lives in a sandboxed iframe, we can't push edits back
    # to Python state on every keystroke. For download we regenerate from the
    # original + missing skills (already in session_state.html_resume).
    # Users can also use "Copy HTML" inside the editor and paste into a file.
    st.caption(
        "💡 Use **Copy HTML** inside the editor toolbar to copy the final HTML. "
        "Then paste into any text editor and save as `.html`, or use the download buttons below."
    )

    st.markdown('<hr class="hdivider">', unsafe_allow_html=True)

    # ── STEP 6 — Download options ─────────────────────────────────────────────
    st.markdown('<div class="step-pill">Step 6 — Download</div>', unsafe_allow_html=True)
    st.markdown("#### Export Your Tailored Resume")

    # Resolve active resume text (use injected version if available)
    active_resume_text = (
        st.session_state.resume_text_updated
        if st.session_state.injection_done and st.session_state.resume_text_updated
        else st.session_state.resume_text
    )
    active_template  = st.session_state.get("selected_template", "original")
    active_name      = st.session_state.get("candidate_name", "Your Name")
    active_skills    = list(st.session_state.missing_skills)
    active_tpl_label = TEMPLATE_OPTIONS.get(active_template, "Original")

    # Info bar: shows what will be downloaded
    inj_status = ("✅ Yes — " + str(len(st.session_state.injected_skills)) + " skills"
                  if st.session_state.injection_done else "⬜ Not yet")
    st.markdown(f"""
    <div style="background:#161920;border:1px solid #2a2f3a;border-radius:8px;
                padding:.9rem 1.2rem;margin-bottom:1rem;display:flex;gap:2rem;flex-wrap:wrap;">
      <div>
        <div style="font-size:.68rem;text-transform:uppercase;letter-spacing:.12em;color:#6b7280;">Template</div>
        <div style="font-size:.95rem;font-weight:700;color:#e8ff47;margin-top:2px;">{active_tpl_label}</div>
      </div>
      <div>
        <div style="font-size:.68rem;text-transform:uppercase;letter-spacing:.12em;color:#6b7280;">Name</div>
        <div style="font-size:.95rem;font-weight:700;color:#e4e8f0;margin-top:2px;">{active_name}</div>
      </div>
      <div>
        <div style="font-size:.68rem;text-transform:uppercase;letter-spacing:.12em;color:#6b7280;">Skills Injected</div>
        <div style="font-size:.95rem;font-weight:700;color:#2ecc71;margin-top:2px;">{inj_status}</div>
      </div>
    </div>
    """, unsafe_allow_html=True)

    dl_col1, dl_col2, dl_col3 = st.columns([1, 1, 1], gap="medium")

    with dl_col1:
        # PDF — ReportLab styled per template: matching colors, fonts, rules
        st.markdown("**📄 PDF**")
        st.caption("Typography & colors match the selected template")
        pdf_bytes = generate_pdf(
            resume_text      = active_resume_text,
            suggested_skills = active_skills,
            name             = active_name,
            template         = active_template,
        )
        st.download_button(
            label="⬇ Download PDF",
            data=pdf_bytes,
            file_name=f"resume_{active_template}.pdf",
            mime="application/pdf",
            use_container_width=True,
        )

    with dl_col2:
        # DOCX — python-docx styled per template
        st.markdown("**📝 Word (.docx)**")
        st.caption("Editable Word doc styled to match the template")
        docx_bytes = generate_docx(
            resume_text      = active_resume_text,
            suggested_skills = active_skills,
            name             = active_name,
            template         = active_template,
        )
        st.download_button(
            label="⬇ Download DOCX",
            data=docx_bytes,
            file_name=f"resume_{active_template}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )

    with dl_col3:
        # HTML — exact source of the visual preview, pixel-perfect match
        st.markdown("**🌐 HTML**")
        st.caption("Exact visual match to the preview — open in any browser")
        st.download_button(
            label="⬇ Download HTML",
            data=st.session_state.html_resume.encode("utf-8"),
            file_name=f"resume_{active_template}.html",
            mime="text/html",
            use_container_width=True,
        )

    st.markdown(
        '<p style="color:#6b7280;font-size:0.78rem;text-align:center;margin-top:1.5rem;">' +
        'Resume Tailor Pro · Built with Streamlit · No AI used — rule-based skill extraction' +
        '</p>',
        unsafe_allow_html=True,
    )