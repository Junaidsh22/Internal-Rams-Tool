# rams_engine.py
from __future__ import annotations
import io, os, re, uuid, tempfile, json
from datetime import datetime

# --- Word/PDF exports
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from pypdf import PdfReader

# --- Voice (Google SR)
import speech_recognition as sr

# --- Visuals
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

# --- NLP (stopwords)
import nltk
from nltk.corpus import stopwords

# Try to have stopwords available in cloud environments
try:
    nltk.data.find('corpora/stopwords')
except LookupError:
    try:
        nltk.download('stopwords', quiet=True)
    except Exception:
        pass

try:
    STOP_WORDS = set(stopwords.words('english'))
except Exception:
    STOP_WORDS = {
        "the","a","an","and","or","to","of","in","on","at","for","with",
        "is","are","was","were","it","that","this","by","as","from"
    }

# ---------------- CONFIG ----------------
APP_TITLE = "SE Internal Rams Tool"
ACCENT_GREEN_HEX = "0BA14B"  # Schneider-style green

# Risk matrix & category thresholds
SEVERITY_RANGE = range(1, 6)
LIKELIHOOD_RANGE = range(1, 6)
RISK_BANDS = [
    (4,  "Low",      (0.85, 1.00, 0.85)),
    (9,  "Medium",   (1.00, 1.00, 0.70)),
    (15, "High",     (1.00, 0.85, 0.65)),
    (25, "Critical", (1.00, 0.70, 0.70)),
]

# Default sections content
PPE_DEFAULT = [
    "Safety boots (EN ISO 20345)",
    "High-visibility vest/jacket",
    "Safety glasses / face shield as required",
    "Cut-resistant gloves (task dependent)",
    "Hard hat (site dependent)",
    "Hearing protection (as required by noise assessment)",
    "Arc-rated PPE for live electrical testing (if applicable)",
]

RESPONSIBILITIES_DEFAULT = [
    ("Responsible Manager", "Overall responsibility for safe execution and resources."),
    ("Site Supervisor", "Ensures RAMS is briefed; manages day-to-day safety and permits."),
    ("Commissioning Engineer", "Executes testing per method; verifies isolations; records results."),
    ("Permit Holder", "Obtains and adheres to Permit-to-Work requirements and isolations."),
    ("First Aider", "Provides first aid support per site arrangements."),
    ("All Personnel", "Follow RAMS, use PPE, stop work if unsafe."),
]

EMERGENCY_DEFAULT = [
    "Follow site emergency procedures and muster points.",
    "Report incidents/near-misses immediately to Site Supervisor.",
    "First aid: contact site first aider; use emergency numbers displayed.",
    "Fire: raise alarm, evacuate to assembly point, do not re-enter until cleared.",
]

TOOLS_EQUIPMENT_DEFAULT = [
    "Insulated tools rated for the task.",
    "Calibrated multimeter/voltmeter (verify on a known live source before/after testing).",
    "Lockout/Tagout (LOTO) devices and padlocks.",
    "Portable test lamps/proving units.",
    "Appropriate lifting aids if handling heavy components.",
]

PERMITS_ISOLATION_DEFAULT = [
    "Obtain Permit-to-Work (PTW) where required.",
    "Apply LOTO to all energy sources; verify zero energy (electrical, pneumatic, hydraulic).",
    "Test dead using prove-test-prove method for electrical isolation.",
    "Record isolations and retain keys as per site procedure.",
]

REFERENCES_DEFAULT = [
    "EAWR (Electricity at Work Regulations) 1989 (UK)",
    "BS EN 60204-1 Safety of machinery – Electrical equipment of machines",
    "PUWER 1998 (Provision and Use of Work Equipment Regulations)",
    "HSG85 Electricity at work: Safe working practices (HSE)",
    "Company/Client site safety rules and permits",
]

# ---------------- HAZARD LIBRARY ----------------
# (ported from your RAMS.py, adapted for web) 
HAZARD_LIBRARY = [
    {
        "pattern": r"(motor|starter|vfd|drive)",
        "title": "Rotating Equipment / Motor",
        "hazards": [
            {
                "hazard": "Unintended start / unexpected rotation",
                "severity": 4, "likelihood": 3,
                "mitigation": "Apply LOTO; verify E-stops and interlocks; place warning signage; test dead before work.",
            },
            {
                "hazard": "Entanglement / pinch points during testing",
                "severity": 4, "likelihood": 2,
                "mitigation": "Use guards; keep clear of rotating parts; test at low speed; ensure supervision.",
            },
        ]
    },
    {
        "pattern": r"(emergency.?stop|e-?stop|estop)",
        "title": "Emergency Stop Circuits",
        "hazards": [
            {
                "hazard": "Failure to stop on demand",
                "severity": 5, "likelihood": 2,
                "mitigation": "Verify E-stop wiring; function test prior to live work; keep test record.",
            }
        ]
    },
    {
        "pattern": r"(indicator|pilot|lamp|light|hmi)",
        "title": "Indicators / HMI",
        "hazards": [
            {
                "hazard": "Misleading status or feedback",
                "severity": 2, "likelihood": 3,
                "mitigation": "Verify wiring & tags; test lamp/HMI states; cross-check with PLC diagnostics.",
            }
        ]
    },
    {
        "pattern": r"(plc|control panel|mcc|panel)",
        "title": "Control Panel / PLC",
        "hazards": [
            {
                "hazard": "Electric shock from live terminals",
                "severity": 5, "likelihood": 2,
                "mitigation": "Isolate supply; prove dead; use lockout devices; insulated tools; PPE.",
            },
            {
                "hazard": "Incorrect I/O causing unsafe operation",
                "severity": 4, "likelihood": 2,
                "mitigation": "Verify I/O wiring; simulate signals; validate logic and interlocks.",
            }
        ]
    },
    {
        "pattern": r"(robot|conveyor|mechanical|actuator|valve)",
        "title": "Mechanical Equipment",
        "hazards": [
            {
                "hazard": "Stored energy (pneumatic/hydraulic)",
                "severity": 4, "likelihood": 2,
                "mitigation": "Depressurize; lock valves; verify zero energy state; tag-out.",
            }
        ]
    }
]

# ---------------- UTILITIES ----------------
def clamp_int(value, lo=1, hi=5, default=1):
    try:
        v = int(value)
        return max(lo, min(hi, v))
    except Exception:
        return default

def risk_category(severity: int, likelihood: int):
    r = severity * likelihood
    for max_val, label, _ in RISK_BANDS:
        if r <= max_val:
            return label, r
    return "Critical", r

def safe_filename_part(text: str, max_len=40):
    s = re.sub(r"[^\w\-]+", "_", (text or "").strip())
    s = re.sub(r"_+", "_", s).strip("_")
    return s[:max_len] or "Untitled"

def normalize_summary_list(obj):
    """Ensure RAMS summary is a list[dict] with required keys."""
    if not isinstance(obj, list):
        raise ValueError("RAMS Summary must be a JSON array (list).")
    normalized = []
    for i, item in enumerate(obj):
        if not isinstance(item, dict):
            raise ValueError(f"Entry {i+1} must be an object/dict.")
        comp = str(item.get("component", "")).strip()
        haz = str(item.get("hazard", "")).strip()
        sev = clamp_int(item.get("severity", 1))
        lik = clamp_int(item.get("likelihood", 1))
        mit = str(item.get("mitigation", "") or "")
        com = str(item.get("comments", "") or "")

        rsev = item.get("residual_severity", None)
        rlik = item.get("residual_likelihood", None)
        rsev = clamp_int(rsev, 1, 5, sev) if rsev is not None else sev
        rlik = clamp_int(rlik, 1, 5, lik) if rlik is not None else lik

        if not comp or not haz:
            continue

        entry = {
            "component": comp,
            "hazard": haz,
            "severity": str(sev),
            "likelihood": str(lik),
            "mitigation": mit,
            "comments": com,
            "residual_severity": str(rsev),
            "residual_likelihood": str(rlik)
        }
        normalized.append(entry)
    return normalized

def parse_headed_text_to_sections(text: str):
    """Heuristically split imported text into key sections."""
    t = (text or "").replace("\r", "")
    lines = [ln.strip() for ln in t.split("\n") if ln.strip()]
    project_name = lines[0] if lines else ""
    full = "\n".join(lines)

    def block(heading):
        pattern = rf"(?i){heading}\s*[:\-]?\s*(.*?)(?=\n[A-Z][^\n]{{2,}}\s*[:\-]|\Z)"
        m = re.search(pattern, full, flags=re.S)
        return m.group(1).strip() if m else ""

    scope = block("Scope(?: of Works)?")
    sysd  = block("System Description|System Overview|Project Summary")
    meth  = block("Methodology|Method Statement|Work Method")
    haz   = block("Hazards|Hazard Identification|Risks|Notes")

    return {
        "project_name": project_name,
        "scope_of_works": scope,
        "system_description": sysd,
        "methodology": meth,
        "hazards_text": haz
    }

def build_risk_matrix_image(entries) -> bytes:
    """Return PNG bytes of the 5x5 risk matrix with plotted entries."""
    fig, ax = plt.subplots(figsize=(6, 6), dpi=200)

    for s in SEVERITY_RANGE:
        for l in LIKELIHOOD_RANGE:
            val = s * l
            band_color = (0.85, 1, 0.85)
            for maxv, lbl, col in RISK_BANDS:
                if val <= maxv:
                    band_color = col
                    break
            ax.add_patch(plt.Rectangle((l-1, s-1), 1, 1, color=band_color, ec='k', lw=0.6))
            ax.text(l-0.5, s-0.5, str(val), ha='center', va='center', fontsize=8)

    ax.set_xlim(0, 5)
    ax.set_ylim(0, 5)
    ax.set_xticks(range(0, 6), labels=["0","1","2","3","4","5"])
    ax.set_yticks(range(0, 6), labels=["0","1","2","3","4","5"])
    ax.set_xlabel("Likelihood →")
    ax.set_ylabel("Severity ↑")
    ax.set_title("Risk Matrix (5×5)")

    for e in entries or []:
        try:
            s = clamp_int(e.get("severity", 1))
            l = clamp_int(e.get("likelihood", 1))
            cat, score = risk_category(s, l)
            color = {
                "Low": "#2E7D32",
                "Medium": "#9E7A00",
                "High": "#A65500",
                "Critical": "#A00000"
            }.get(cat, "#222222")
            ax.plot(l-0.5, s-0.5, 'o', color=color, markersize=8)
        except Exception:
            continue

    ax.grid(False)
    buf = io.BytesIO()
    fig.tight_layout()
    fig.savefig(buf, dpi=300, format="png")
    plt.close(fig)
    buf.seek(0)
    return buf.getvalue()

def add_header_footer(doc: Document, footer_text="Generated by RAMS Web Tool – Confidential"):
    try:
        section = doc.sections[0]
        header = section.header
        header_p = header.paragraphs[0]
        header_p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        run = header_p.add_run(APP_TITLE)
        run.font.size = Pt(10)
        run.font.bold = True

        footer = section.footer
        fp = footer.paragraphs[0]
        fp.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        frun = fp.add_run(footer_text + " | Page ")
        frun.font.size = Pt(9)
        fld_simple = OxmlElement('w:fldSimple')
        fld_simple.set(qn('w:instr'), 'PAGE')
        fp._p.append(fld_simple)
    except Exception:
        pass

def hex_for_category(cat: str):
    return {
        "Low": "CCFFCC",
        "Medium": "FFFFB3",
        "High": "FFDBB3",
        "Critical": "FFB3B3"
    }.get(cat, "FFFFFF")

def add_bulleted_list(doc: Document, items):
    for item in items or []:
        p = doc.add_paragraph(item)
        p.style = doc.styles['List Bullet']

def add_table_of_contents_placeholder(doc: Document):
    p = doc.add_paragraph()
    r = p.add_run("Table of Contents (Update in Word: References → Update Table)")
    r.font.italic = True
    p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

def export_rams_to_word(project) -> bytes:
    """Return a DOCX file (bytes) with full RAMS content, table, and risk matrix."""
    doc = Document()
    add_header_footer(doc)

    h = doc.add_heading("", 0)
    run = h.add_run("RISK ASSESSMENT & METHOD STATEMENT (RAMS)")
    run.font.size = Pt(20)
    run.font.bold = True
    try:
        run.font.color.rgb = bytes.fromhex(ACCENT_GREEN_HEX)
    except Exception:
        pass
    h.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

    add_table_of_contents_placeholder(doc)
    doc.add_paragraph()

    # Project meta
    meta = doc.add_table(rows=4, cols=2)
    meta.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta.style = 'Table Grid'
    rows = meta.rows
    rows[0].cells[0].text = "Project Name"; rows[0].cells[1].text = project.project_name or "______________________"
    rows[1].cells[0].text = "Author";       rows[1].cells[1].text = project.author or "______________________"
    rows[2].cells[0].text = "Date";         rows[2].cells[1].text = project.date or "______________________"
    rows[3].cells[0].text = "System Type";  rows[3].cells[1].text = project.system_type or "______________________"
    doc.add_paragraph()

    def add_section(title, content):
        doc.add_heading(title, level=1)
        para = doc.add_paragraph(content or "Not provided.")
        para.paragraph_format.space_after = Pt(6)
        doc.add_paragraph()

    add_section("1. Scope of Works", project.scope_of_works)
    add_section("2. System Description", project.system_description)
    add_section("3. Methodology", project.methodology)
    add_section("4. Hazard Identification (Narrative)", project.hazards_text)

    # PPE
    doc.add_heading("5. PPE Requirements", level=1)
    add_bulleted_list(doc, PPE_DEFAULT)
    doc.add_paragraph()

    # Roles & Responsibilities
    doc.add_heading("6. Roles & Responsibilities", level=1)
    resp_table = doc.add_table(rows=1, cols=2)
    resp_table.style = 'Table Grid'
    resp_table.rows[0].cells[0].text = "Role"
    resp_table.rows[0].cells[1].text = "Responsibility"
    for c in resp_table.rows[0].cells:
        for p in c.paragraphs:
            p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    for role, desc in RESPONSIBILITIES_DEFAULT:
        row = resp_table.add_row().cells
        row[0].text = role; row[1].text = desc
    doc.add_paragraph()

    # Permits & Isolation
    doc.add_heading("7. Permits & Isolation Requirements", level=1)
    add_bulleted_list(doc, PERMITS_ISOLATION_DEFAULT)
    doc.add_paragraph()

    # Tools
    doc.add_heading("8. Tools & Test Equipment", level=1)
    add_bulleted_list(doc, TOOLS_EQUIPMENT_DEFAULT)
    doc.add_paragraph()

    # Risk Table
    doc.add_heading("9. Risk Assessment Table", level=1)
    headers = ["Component", "Hazard", "Severity", "Likelihood", "Risk", "Category", "Mitigation", "Comments", "Residual Risk"]
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = 'Table Grid'
    for i, hname in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = hname
        for p in cell.paragraphs:
            if p.runs:
                p.runs[0].bold = True

    for r in project.rams_summary:
        sev = clamp_int(r.get("severity", 1))
        lik = clamp_int(r.get("likelihood", 1))
        cat, score = risk_category(sev, lik)
        rsev = clamp_int(r.get("residual_severity", sev))
        rlik = clamp_int(r.get("residual_likelihood", lik))
        rcat, rscore = risk_category(rsev, rlik)
        row = table.add_row().cells
        row[0].text = r.get("component", "")
        row[1].text = r.get("hazard", "")
        row[2].text = str(sev)
        row[3].text = str(lik)
        row[4].text = str(score)
        row[5].text = cat
        row[6].text = r.get("mitigation", "")
        row[7].text = r.get("comments", "")
        row[8].text = f"{rscore} ({rcat})"

    doc.add_paragraph()
    try:
        png = build_risk_matrix_image(project.rams_summary)
        doc.add_heading("10. Risk Matrix", level=1)
        img_stream = io.BytesIO(png)
        doc.add_picture(img_stream, width=Inches(4.8))
    except Exception as e:
        doc.add_paragraph("Risk matrix could not be generated: " + str(e))
    doc.add_paragraph()

    # Emergency, References, Measures, Authorisation
    doc.add_heading("11. Emergency Arrangements & First Aid", level=1)
    add_bulleted_list(doc, EMERGENCY_DEFAULT)
    doc.add_paragraph()

    doc.add_heading("12. References & Standards", level=1)
    add_bulleted_list(doc, REFERENCES_DEFAULT)
    doc.add_paragraph()

    doc.add_heading("13. Control Measures (Collated)", level=1)
    cms = [f"- {r.get('component','')}: {r.get('mitigation','')}" for r in project.rams_summary if r.get("mitigation")]
    doc.add_paragraph("\n".join(cms) if cms else "No control measures provided.")
    doc.add_paragraph()

    doc.add_heading("14. Authorisation", level=1)
    doc.add_paragraph("Authorised By: ______________________________")
    doc.add_paragraph("Date: ______________________________")
    doc.add_paragraph("Signature: ______________________________")
    doc.add_paragraph()

    doc.add_heading("15. Document Control & Revision History", level=1)
    dc_table = doc.add_table(rows=2, cols=4)
    dc_table.style = 'Table Grid'
    for i, hname in enumerate(["Revision", "Date", "Prepared By", "Description of Change"]):
        dc_table.rows[0].cells[i].text = hname
    row = dc_table.rows[1].cells
    row[0].text = "R0"
    row[1].text = project.date or "______________________"
    row[2].text = project.author or "______________________"
    row[3].text = "Initial Issue"

    # Return DOCX bytes
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()

def export_pdf_summary(project) -> bytes:
    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.pdfgen import canvas
        from reportlab.lib.units import cm
        from reportlab.lib import colors
    except Exception:
        return b""

    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    W, H = A4

    c.setFillColor(colors.HexColor("#" + ACCENT_GREEN_HEX))
    c.rect(0, H-1.5*cm, W, 1.5*cm, fill=1, stroke=0)
    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 16)
    c.drawCentredString(W/2, H-1.0*cm, "RAMS SUMMARY")

    y = H - 2.2*cm
    c.setFillColor(colors.black)
    c.setFont("Helvetica", 10)
    lines = [
        f"Project: {project.project_name or ''}",
        f"Author: {project.author or '______________________'}    Date: {project.date or ''}",
        f"System: {project.system_type or ''}"
    ]
    for ln in lines:
        c.drawString(2*cm, y, ln); y -= 0.6*cm

    # PPE
    y -= 0.2*cm
    c.setFont("Helvetica-Bold", 11); c.drawString(2*cm, y, "PPE:"); y -= 0.45*cm
    c.setFont("Helvetica", 9)
    for item in PPE_DEFAULT[:6]:
        c.drawString(2.5*cm, y, f"• {item}"); y -= 0.38*cm
        if y < 3*cm: break

    # Risks (top 10)
    y -= 0.2*cm
    c.setFont("Helvetica-Bold", 11); c.drawString(2*cm, y, "Risks:"); y -= 0.45*cm
    c.setFont("Helvetica", 9)
    for r in project.rams_summary[:10]:
        sev = clamp_int(r.get("severity", 1)); lik = clamp_int(r.get("likelihood", 1))
        cat, score = risk_category(sev, lik)
        c.drawString(2.5*cm, y, f"• {r.get('component','')}: {r.get('hazard','')} [S{sev}×L{lik}={score} {cat}]")
        y -= 0.38*cm
        if y < 3*cm: break

    c.setFont("Helvetica-Oblique", 8)
    c.drawRightString(W-1.5*cm, 1.2*cm, "Generated by RAMS Web Tool – Confidential")
    c.showPage(); c.save()

    buf.seek(0)
    return buf.getvalue()

# ---------------- DATA MODEL ----------------
class RAMSProject:
    """RAMS project data."""
    def __init__(self, project_name="", author="", date=None, system_type="PLC Panel"):
        self.project_id = str(uuid.uuid4())[:8]
        self.project_name = (project_name or "").strip()
        self.author = (author or "").strip()
        self.date = date or datetime.now().strftime("%d/%m/%Y")
        self.system_type = (system_type or "PLC Panel").strip()
        self.scope_of_works = ""
        self.system_description = ""
        self.methodology = ""
        self.hazards_text = ""
        self.rams_summary = []

    def auto_suggest_hazards(self):
        existing_pairs = {(e.get("component","").lower(), e.get("hazard","").lower()) for e in self.rams_summary}
        corpus = " ".join([
            " ".join([e.get("component", "") for e in self.rams_summary]),
            self.system_description or "",
            self.methodology or "",
            self.scope_of_works or "",
        ]).lower()

        suggestions = []
        for lib in HAZARD_LIBRARY:
            if re.search(lib["pattern"], corpus):
                for hz in lib["hazards"]:
                    comp_title = lib["title"]
                    pair = (comp_title.lower(), hz["hazard"].lower())
                    if pair not in existing_pairs:
                        s = clamp_int(hz.get("severity", 3))
                        l = clamp_int(hz.get("likelihood", 2))
                        suggestions.append({
                            "component": comp_title,
                            "hazard": hz["hazard"],
                            "severity": str(s),
                            "likelihood": str(l),
                            "risk_rating": str(s * l),
                            "mitigation": hz.get("mitigation", ""),
                            "comments": "Auto-suggested",
                            "residual_severity": str(s),
                            "residual_likelihood": str(max(1, l-1))
                        })
                        existing_pairs.add(pair)

        self.rams_summary.extend(suggestions)

    def calculate_risks(self):
        normalized = normalize_summary_list(self.rams_summary)
        for entry in normalized:
            s = clamp_int(entry.get("severity", 1))
            l = clamp_int(entry.get("likelihood", 1))
            cat, score = risk_category(s, l)
            entry["severity"] = str(s)
            entry["likelihood"] = str(l)
            entry["risk_rating"] = str(score)
            entry["risk_category"] = cat

            rs = clamp_int(entry.get("residual_severity", s))
            rl = clamp_int(entry.get("residual_likelihood", l))
            rcat, rscore = risk_category(rs, rl)
            entry["residual_severity"] = str(rs)
            entry["residual_likelihood"] = str(rl)
            entry["residual_risk"] = str(rscore)
            entry["residual_category"] = rcat
        self.rams_summary = normalized

    def parse_voice_notes(self, text):
        tokens = [w.lower() for w in re.findall(r'\b\w+\b', text or "") if w.lower() not in STOP_WORDS]
        tok_str = " ".join(tokens)

        for lib in HAZARD_LIBRARY:
            if re.search(lib["pattern"], tok_str):
                hz = lib["hazards"][0]
                s = clamp_int(hz.get("severity", 3))
                l = clamp_int(hz.get("likelihood", 2))
                self.rams_summary.append({
                    "component": lib["title"],
                    "hazard": hz["hazard"],
                    "severity": str(s),
                    "likelihood": str(l),
                    "risk_rating": str(s * l),
                    "mitigation": hz.get("mitigation", ""),
                    "comments": "From voice notes"
                })

        if "motor" in tokens or "starter" in tokens:
            self.rams_summary.append({
                "component":"Motor/Starter",
                "hazard":"Unintended motor start",
                "severity":"4",
                "likelihood":"3",
                "risk_rating":"12",
                "mitigation":"LOTO and check E-stop",
                "comments":"From voice notes"
            })
        if any(t in tokens for t in ["emergency","stop","estop"]):
            self.rams_summary.append({
                "component":"Emergency Stop",
                "hazard":"Failure to stop motor",
                "severity":"5",
                "likelihood":"2",
                "risk_rating":"10",
                "mitigation":"Test E-stop",
                "comments":"From voice notes"
            })
        if any(t in tokens for t in ["indicator","light","lamp"]):
            self.rams_summary.append({
                "component":"Indicator Lights",
                "hazard":"Incorrect status feedback",
                "severity":"2",
                "likelihood":"3",
                "risk_rating":"6",
                "mitigation":"Check wiring",
                "comments":"From voice notes"
            })

    def generate_report_text(self):
        report = []
        report.append("RAMS REPORT\n")
        report.append("1. Project Details")
        report.append(f"Project Name: {self.project_name or '______________________'}")
        report.append(f"Author: {self.author or '______________________'}")
        report.append(f"Date: {self.date or '______________________'}")
        report.append(f"System Type: {self.system_type}\n")

        report.append("2. Scope of Works")
        report.append(self.scope_of_works or "Not provided.")
        report.append("\n---\n")

        report.append("3. System Description")
        report.append(self.system_description or "Not provided.")
        report.append("\n---\n")

        report.append("4. Methodology")
        report.append(self.methodology or "Not provided.")
        report.append("\n---\n")

        report.append("5. Hazard Identification (Narrative)")
        report.append(self.hazards_text or "No additional hazards identified.")
        report.append("\n---\n")

        report.append("6. PPE Requirements")
        report.append("\n".join(f"- {i}" for i in PPE_DEFAULT))
        report.append("\n---\n")

        report.append("7. Roles & Responsibilities")
        for role, desc in RESPONSIBILITIES_DEFAULT:
            report.append(f"- {role}: {desc}")
        report.append("\n---\n")

        report.append("8. Permits & Isolation Requirements")
        report.append("\n".join(f"- {i}" for i in PERMITS_ISOLATION_DEFAULT))
        report.append("\n---\n")

        report.append("9. Risk Assessment Table")
        if self.rams_summary:
            for r in self.rams_summary:
                sev = clamp_int(r.get("severity", 1))
                lik = clamp_int(r.get("likelihood", 1))
                cat, score = risk_category(sev, lik)
                rs = clamp_int(r.get("residual_severity", sev))
                rl = clamp_int(r.get("residual_likelihood", lik))
                rcat, rscore = risk_category(rs, rl)
                report.append(
                    f"{r['component']}: {r['hazard']} | "
                    f"S={sev}, L={lik}, Risk={score} ({cat}) | "
                    f"Mitigation: {r.get('mitigation','')} | "
                    f"Residual: {rscore} ({rcat})"
                )
        else:
            report.append("No risk entries.")
        report.append("\n---\n")

        report.append("10. Emergency Arrangements & First Aid")
        report.append("\n".join(f"- {i}" for i in EMERGENCY_DEFAULT))
        report.append("\n---\n")

        report.append("11. References & Standards")
        report.append("\n".join(f"- {i}" for i in REFERENCES_DEFAULT))
        report.append("\n---\n")

        report.append("12. Control Measures (Collated)")
        cms = []
        for r in self.rams_summary:
            if r.get("mitigation"):
                cms.append(f"- {r.get('component','')}: {r.get('mitigation','')}")
        report.append("\n".join(cms) if cms else "No control measures provided.")
        report.append("\n---\n")

        report.append("13. Authorisation")
        report.append("Authorised By: ______________________")
        report.append("Date: ______________________")
        report.append("Signature: ______________________\n")
        report.append("14. Document Control & Revision History: R0 – Initial Issue")
        return "\n".join(report)

# ---------------- FILE HELPERS ----------------
def read_pdf_bytes(file_bytes: bytes) -> str:
    reader = PdfReader(io.BytesIO(file_bytes))
    text = ""
    for page in reader.pages:
        t = page.extract_text() or ""
        text += t + "\n"
    return text.strip()

def transcribe_voice_bytes(wav_bytes: bytes) -> str:
    recognizer = sr.Recognizer()
    try:
        with sr.AudioFile(io.BytesIO(wav_bytes)) as source:
            recognizer.adjust_for_ambient_noise(source, duration=0.4)
            audio = recognizer.record(source)
        return recognizer.recognize_google(audio)
    except Exception as e:
        return f"[Transcription error] {e}"