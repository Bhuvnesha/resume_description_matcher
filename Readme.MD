# 🎯 Resume Tailor Pro

A professional Streamlit app to tailor resumes to job descriptions — **zero AI/LLM dependencies**, pure rule-based NLP.

---

## Features

| Step | Feature |
|------|---------|
| 1 | Upload resume as **PDF** or **Word (.docx)** |
| 2 | Paste **job description** text |
| 3 | **Eligibility check** — green banner if ≥ 80% skill match |
| 4 | **Technical skill suggestions** — only missing tech skills |
| 5 | **HTML/CSS3 editor** with live preview pane |
| 6 | **Download** as PDF, .txt, or .html |

---

## Setup

```bash
# 1. Clone / copy files
# 2. Install dependencies
pip install -r requirements.txt

# 3. Run
streamlit run app.py
```

---

## How It Works

- **Skill extraction** — a curated vocabulary of ~150 tech skills is matched against both the resume and JD using token + phrase matching (no ML model required).
- **Match score** — `(matched skills / JD skills) × 100`
- **Eligibility** — score ≥ 80% → eligible (green banner)
- **HTML generation** — resume text is parsed into sections and rendered as a styled HTML/CSS3 page; missing skills are highlighted in yellow.
- **PDF export** — ReportLab generates a print-ready PDF.

---

## File Structure

```
resume_tailor/
├── app.py            # Main Streamlit application
├── requirements.txt  # Python dependencies
└── README.md
```