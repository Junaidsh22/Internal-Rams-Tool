import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter.scrolledtext import ScrolledText
from datetime import datetime
import json, os, re, uuid, tempfile, math
from io import BytesIO

import tkinter as tk
from tkinter.scrolledtext import ScrolledText
from PIL import Image, ImageTk


MAIN_IMAGE = r"C:\Users\SESA813386\Documents\Rams\A.png"
HELP_IMAGE = r"C:\Users\SESA813386\Documents\Rams\AA.png"

# --- Document exports
from docx import Document
from docx.shared import Pt, Inches, Cm
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# --- PDF reading
from pypdf import PdfReader

# --- Voice (uses Google API; requires internet)
import speech_recognition as sr

# --- Visuals
import matplotlib
matplotlib.use("Agg")  # Headless backend for reliability
import matplotlib.pyplot as plt

# --- NLP (stopwords)
import nltk
from nltk.corpus import stopwords

# Attempt to ensure stopwords are available without crashing offline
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
    # Fallback minimal set if NLTK unavailable offline
    STOP_WORDS = {
        "the", "a", "an", "and", "or", "to", "of", "in", "on", "at", "for", "with",
        "is", "are", "was", "were", "it", "that", "this", "by", "as", "from"
    }

# ---------------- CONFIG ----------------
RAMS_FILE = "rams_data.json"
APP_TITLE = "SE Technical Team (Rams Tool)"
FONT_TITLE = ("Arial", 18, "bold")
BG_COLOR_MAIN = "white"
BG_COLOR_TAB = "#f2f2f2"

# Risk matrix & category thresholds
SEVERITY_RANGE = range(1, 6)
LIKELIHOOD_RANGE = range(1, 6)
RISK_BANDS = [
    # (max_value, label, (r,g,b))
    (4,  "Low",      (0.85, 1.00, 0.85)),  # pale green
    (9,  "Medium",   (1.00, 1.00, 0.70)),  # pale yellow
    (15, "High",     (1.00, 0.85, 0.65)),  # pale orange
    (25, "Critical", (1.00, 0.70, 0.70)),  # pale red
]

RISK_TEXT_COLOR = {
    "Low": "008000",
    "Medium": "9E7A00",
    "High": "A65500",
    "Critical": "A00000"
}

ACCENT_GREEN_HEX = "0BA14B"  # Schneider-style green

# Default sections content (editable later in Word)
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

# ---------------- HAZARD LIBRARY (Data-driven) ----------------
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
    """Ensure integer in range; fallback to default."""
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

def color_cell(cell, hex_bg="FFFFFF"):
    """Set cell background color (hex without '#')."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    # Remove existing shd if present
    for c in tcPr.findall(qn('w:shd')):
        tcPr.remove(c)
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), hex_bg)
    tcPr.append(shd)

def align_cell_center(cell):
    for p in cell.paragraphs:
        p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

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
        # Optional comments/mitigation
        mit = str(item.get("mitigation", "") or "")
        com = str(item.get("comments", "") or "")
        # Optional residuals
        rsev = item.get("residual_severity", None)
        rlik = item.get("residual_likelihood", None)
        rsev = clamp_int(rsev, 1, 5, sev) if rsev is not None else sev
        rlik = clamp_int(rlik, 1, 5, lik) if rlik is not None else lik

        if not comp or not haz:
            # Skip incomplete lines but do not crash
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
    """
    From imported document text, heuristically extract:
    - project_name (first title-like line)
    - scope_of_works
    - system_description
    - methodology
    - hazards_text
    """
    # Normalize line endings
    t = (text or "").replace("\r", "")
    lines = [ln.strip() for ln in t.split("\n") if ln.strip()]
    project_name = lines[0] if lines else ""

    # Join for regex parsing:
    full = "\n".join(lines)

    # Very simple heading-based splits
    def block(heading):
        # Capture text after heading until next known heading or end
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

def build_risk_matrix_image(entries):
    """
    Build a 5x5 risk matrix PNG in a temp file. Returns the path.
    Entries: list of dicts with severity, likelihood, component,hazard
    """
    fig, ax = plt.subplots(figsize=(6, 6), dpi=200)
    # Draw coloured cells
    for s in SEVERITY_RANGE:
        for l in LIKELIHOOD_RANGE:
            val = s * l
            band_color = (0.85, 1, 0.85)  # default greenish
            for maxv, lbl, col in RISK_BANDS:
                if val <= maxv:
                    band_color = col
                    break
            ax.add_patch(plt.Rectangle((l-1, s-1), 1, 1, color=band_color, ec='k', lw=0.6))
            ax.text(l-0.5, s-0.5, str(val), ha='center', va='center', fontsize=8)

    # Axes labels
    ax.set_xlim(0, 5)
    ax.set_ylim(0, 5)
    ax.set_xticks(range(0, 6), labels=["0","1","2","3","4","5"])
    ax.set_yticks(range(0, 6), labels=["0","1","2","3","4","5"])
    ax.set_xlabel("Likelihood →")
    ax.set_ylabel("Severity ↑")
    ax.set_title("Risk Matrix (5×5)")

    # Plot entries as dots
    for e in entries:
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
    # Save to temp file
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".png")
    fig.tight_layout()
    fig.savefig(tmp.name, dpi=300)
    plt.close(fig)
    return tmp.name

def add_header_footer(doc: Document, footer_text="Generated by BASE44 RAMS Creator – Confidential"):
    """Add simple header/footer with page numbering."""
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
        # Page number field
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
    # Insert a TOC field instruction (user updates in Word: References → Update Table)
    p = doc.add_paragraph()
    r = p.add_run("Table of Contents (Update in Word: References → Update Table)")
    r.font.italic = True
    p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

def export_rams_to_word(project, include_pdf_prompt=True):
    """Enhanced professional Word export with risk matrix + styling and extra sections."""
    doc = Document()
    add_header_footer(doc)

    # Title – Schneider-style green
    h = doc.add_heading("", 0)
    run = h.add_run("RISK ASSESSMENT & METHOD STATEMENT (RAMS)")
    run.font.size = Pt(20)
    run.font.bold = True
    try:
        # set color if supported by python-docx version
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
    rows[0].cells[0].text = "Project Name"
    rows[0].cells[1].text = project.project_name or "______________________"
    rows[1].cells[0].text = "Author"
    rows[1].cells[1].text = (project.author or "______________________")
    rows[2].cells[0].text = "Date"
    rows[2].cells[1].text = project.date or "______________________"
    rows[3].cells[0].text = "System Type"
    rows[3].cells[1].text = project.system_type or "______________________"
    doc.add_paragraph()

    # Helper to add sections with spacing
    def add_section(title, content):
        doc.add_heading(title, level=1)
        para = doc.add_paragraph(content or "Not provided.")
        para.paragraph_format.space_after = Pt(6)
        doc.add_paragraph()

    add_section("1. Scope of Works", project.scope_of_works)
    add_section("2. System Description", project.system_description)
    add_section("3. Methodology", project.methodology)
    add_section("4. Hazard Identification (Narrative)", project.hazards_text)

    # 5. PPE Requirements
    doc.add_heading("5. PPE Requirements", level=1)
    if PPE_DEFAULT:
        add_bulleted_list(doc, PPE_DEFAULT)
    else:
        doc.add_paragraph("As per site rules and task assessment.")
    doc.add_paragraph()

    # 6. Roles & Responsibilities
    doc.add_heading("6. Roles & Responsibilities", level=1)
    resp_table = doc.add_table(rows=1, cols=2)
    resp_table.style = 'Table Grid'
    resp_table.rows[0].cells[0].text = "Role"
    resp_table.rows[0].cells[1].text = "Responsibility"
    align_cell_center(resp_table.rows[0].cells[0]); align_cell_center(resp_table.rows[0].cells[1])
    color_cell(resp_table.rows[0].cells[0], "D9D9D9"); color_cell(resp_table.rows[0].cells[1], "D9D9D9")
    for role, desc in RESPONSIBILITIES_DEFAULT:
        row = resp_table.add_row().cells
        row[0].text = role
        row[1].text = desc
    doc.add_paragraph()

    # 7. Permits & Isolation Requirements
    doc.add_heading("7. Permits & Isolation Requirements", level=1)
    add_bulleted_list(doc, PERMITS_ISOLATION_DEFAULT)
    doc.add_paragraph()

    # 8. Tools & Test Equipment
    doc.add_heading("8. Tools & Test Equipment", level=1)
    add_bulleted_list(doc, TOOLS_EQUIPMENT_DEFAULT)
    doc.add_paragraph()

    # 9. Risk Assessment Table
    doc.add_heading("9. Risk Assessment Table", level=1)
    headers = ["Component", "Hazard", "Severity", "Likelihood", "Risk", "Category", "Mitigation", "Comments", "Residual Risk"]
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = 'Table Grid'
    for i, hname in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = hname
        align_cell_center(cell)
        color_cell(cell, "D9D9D9")
        for p in cell.paragraphs:
            if p.runs:
                p.runs[0].font.bold = True
            p.paragraph_format.space_after = Pt(1)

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

        for idx in [2,3,4,5,8]:
            align_cell_center(row[idx])
        color_cell(row[5], hex_for_category(cat))
        color_cell(row[8], hex_for_category(rcat))

    doc.add_paragraph()

    # 10. Risk Matrix
    try:
        matrix_path = build_risk_matrix_image(project.rams_summary)
        doc.add_heading("10. Risk Matrix", level=1)
        doc.add_picture(matrix_path, width=Inches(4.8))
        os.unlink(matrix_path)
    except Exception as e:
        doc.add_paragraph("Risk matrix could not be generated: " + str(e))
    doc.add_paragraph()

    # 11. Emergency Arrangements & First Aid
    doc.add_heading("11. Emergency Arrangements & First Aid", level=1)
    add_bulleted_list(doc, EMERGENCY_DEFAULT)
    doc.add_paragraph()

    # 12. References & Standards
    doc.add_heading("12. References & Standards", level=1)
    add_bulleted_list(doc, REFERENCES_DEFAULT)
    doc.add_paragraph()

    # 13. Control Measures (Collated)
    doc.add_heading("13. Control Measures (Collated)", level=1)
    cms = []
    for r in project.rams_summary:
        if r.get("mitigation"):
            cms.append(f"- {r.get('component','')}: {r.get('mitigation','')}")
    doc.add_paragraph("\n".join(cms) if cms else "No control measures provided.")
    doc.add_paragraph()

    # 14. Authorisation (editable placeholders)
    doc.add_heading("14. Authorisation", level=1)
    doc.add_paragraph("Authorised By: ______________________________")
    doc.add_paragraph("Date: ______________________________")
    doc.add_paragraph("Signature: ______________________________")
    doc.add_paragraph()

    # 15. Document Control & Revision History
    doc.add_heading("15. Document Control & Revision History", level=1)
    dc_table = doc.add_table(rows=2, cols=4)
    dc_table.style = 'Table Grid'
    headers_dc = ["Revision", "Date", "Prepared By", "Description of Change"]
    for i, hname in enumerate(headers_dc):
        cell = dc_table.rows[0].cells[i]
        cell.text = hname
        align_cell_center(cell)
        color_cell(cell, "E0E0E0")
    row = dc_table.rows[1].cells
    row[0].text = "R0"
    row[1].text = project.date or "______________________"
    row[2].text = (project.author or "______________________")
    row[3].text = "Initial Issue"

    # Save docx (suggest a smart default filename)
    default_name = f"RAMS_{safe_filename_part(project.project_name)}_{datetime.now().strftime('%Y-%m-%d')}.docx"
    path = filedialog.asksaveasfilename(
        defaultextension=".docx",
        filetypes=[("Word Document","*.docx")],
        initialfile=default_name
    )
    if not path:
        return
    doc.save(path)
    messagebox.showinfo("Export Complete", f"RAMS report saved:\n{path}")

    # Optional PDF export (ReportLab) — ask user
    if include_pdf_prompt:
        try:
            from reportlab.lib.pagesizes import A4
            from reportlab.pdfgen import canvas
            from reportlab.lib.units import cm
            from reportlab.lib import colors

            want_pdf = messagebox.askyesno("Export PDF", "Also export a PDF summary page?")
            if want_pdf:
                pdf_path = os.path.splitext(path)[0] + "_summary.pdf"
                c = canvas.Canvas(pdf_path, pagesize=A4)
                W, H = A4
                # Green header bar
                c.setFillColor(colors.HexColor("#" + ACCENT_GREEN_HEX))
                c.rect(0, H-1.5*cm, W, 1.5*cm, fill=1, stroke=0)
                c.setFillColor(colors.white)
                c.setFont("Helvetica-Bold", 16)
                c.drawCentredString(W/2, H-1.0*cm, "RAMS SUMMARY")

                y = H-2.2*cm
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

                # Top risk items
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
                c.drawRightString(W-1.5*cm, 1.2*cm, "Generated by BASE44 RAMS Creator – Confidential")
                c.showPage(); c.save()
                messagebox.showinfo("PDF Exported", f"PDF summary saved:\n{pdf_path}")
        except Exception:
            # Do not fail export if ReportLab isn't installed
            pass

# ---------------- DATA MODEL ----------------
class RAMSProject:
    """Data class for a RAMS project"""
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
        # List of dicts: keys include component, hazard, severity, likelihood, mitigation, comments,
        # residual_severity (optional), residual_likelihood (optional)
        self.rams_summary = []

    def auto_suggest_hazards(self):
        """Suggest hazards automatically based on components/work using the hazard library."""
        existing_pairs = {(e.get("component","").lower(), e.get("hazard","").lower()) for e in self.rams_summary}
        # Consider components mentioned in current summary + system description + methodology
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
        """Calculate risk rating & category; clamp values; compute residuals if present."""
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
        """Parse engineer notes from voice into structured RAMS fields"""
        tokens = [w.lower() for w in re.findall(r'\b\w+\b', text or "") if w.lower() not in STOP_WORDS]
        tok_str = " ".join(tokens)

        # Match against hazard library patterns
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

        # Heuristic extras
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
        if "emergency" in tokens or "stop" in tokens or "estop" in tokens:
            self.rams_summary.append({
                "component":"Emergency Stop",
                "hazard":"Failure to stop motor",
                "severity":"5",
                "likelihood":"2",
                "risk_rating":"10",
                "mitigation":"Test E-stop",
                "comments":"From voice notes"
            })
        if "indicator" in tokens or "light" in tokens or "lamp" in tokens:
            self.rams_summary.append({
                "component":"Indicator Lights",
                "hazard":"Incorrect status feedback",
                "severity":"2",
                "likelihood":"3",
                "risk_rating":"6",
                "mitigation":"Check wiring",
                "comments":"From voice notes"
            })

    def generate_report(self):
        """Return formatted RAMS report as text (for Preview tab)."""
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

# ---------------- FILE HANDLING ----------------
def save_rams_data(project: RAMSProject):
    """Save project data to JSON (append-only)."""
    all_rams = []
    if os.path.exists(RAMS_FILE):
        try:
            with open(RAMS_FILE,"r",encoding="utf-8") as f:
                all_rams = json.load(f)
        except Exception:
            all_rams = []
    # Convert objects to vanilla dict (ensure latest calc fields present)
    all_rams.append({
        "project_id": project.project_id,
        "project_name": project.project_name,
        "author": project.author,
        "date": project.date,
        "system_type": project.system_type,
        "scope_of_works": project.scope_of_works,
        "system_description": project.system_description,
        "methodology": project.methodology,
        "hazards_text": project.hazards_text,
        "rams_summary": project.rams_summary
    })
    with open(RAMS_FILE,"w",encoding="utf-8") as f:
        json.dump(all_rams,f,indent=2)

def read_pdf_text(path):
    """Extract text from PDF"""
    reader = PdfReader(path)
    text = ""
    for page in reader.pages:
        t = page.extract_text() or ""
        text += t + "\n"
    return text.strip()

def transcribe_voice_file(path):
    """Convert voice file to text (Google API used by speech_recognition)."""
    recognizer = sr.Recognizer()
    try:
        with sr.AudioFile(path) as source:
            recognizer.adjust_for_ambient_noise(source, duration=0.5)
            audio = recognizer.record(source)
        text = recognizer.recognize_google(audio)
        return text
    except Exception as e:
        messagebox.showerror("Voice Recognition Error", str(e))
        return ""

# ---------------- GUI LAUNCHER + APP ----------------

def open_main_app():
    """Creates and runs the full RAMS GUI (original layout and logic)."""
    root = tk.Tk()
    root.title(APP_TITLE)
    root.geometry("1200x750")
    root.configure(bg=BG_COLOR_MAIN)

    tk.Label(root, text=APP_TITLE, font=FONT_TITLE, bg=BG_COLOR_MAIN, fg="#0BA14B").pack(pady=10)

    notebook = ttk.Notebook(root)
    notebook.pack(expand=True, fill="both", padx=10, pady=10)

    # Tabs
    tab_manual = tk.Frame(notebook, bg=BG_COLOR_TAB)
    tab_import = tk.Frame(notebook, bg="#e6f7ff")
    tab_voice = tk.Frame(notebook, bg="#fff3e6")
    tab_preview = tk.Frame(notebook, bg="#f9f9f9")

    notebook.add(tab_manual, text="Manual Input")
    notebook.add(tab_import, text="Import Document")
    notebook.add(tab_voice, text="Voice Input")
    notebook.add(tab_preview, text="Preview & Export")

    # Manual Input
    fields = ["project_name","scope_of_works","system_description","methodology","author","date"]
    vars_dict = {}
    for i,f in enumerate(fields):
        tk.Label(tab_manual, text=f.replace("_"," ").title(), bg=BG_COLOR_TAB).grid(row=i, column=0, sticky="w", padx=10, pady=5)
        var = tk.StringVar()
        if f=="date":
            var.set(datetime.now().strftime("%d/%m/%Y"))
        tk.Entry(tab_manual, textvariable=var, width=80).grid(row=i, column=1, padx=10, pady=5)
        vars_dict[f] = var

    tk.Label(tab_manual, text="RAMS Summary Table (JSON)", bg=BG_COLOR_TAB).grid(row=6, column=0, columnspan=2, sticky="w", padx=10, pady=5)
    rams_summary_box = ScrolledText(tab_manual, width=120, height=8)
    rams_summary_box.grid(row=7, column=0, columnspan=4, padx=10, pady=5)

    tk.Label(tab_manual, text="Hazards / Notes", bg=BG_COLOR_TAB).grid(row=8, column=0, columnspan=2, sticky="w", padx=10, pady=5)
    hazards_box = ScrolledText(tab_manual, width=120, height=5)
    hazards_box.grid(row=9, column=0, columnspan=4, padx=10, pady=5)

    # ---------- Button Functions ----------
    def save_manual_rams():
        # Project Name required; Author optional (placeholder if empty)
        if not vars_dict["project_name"].get().strip():
            messagebox.showerror("Missing Data", "Project Name is required.")
            return
        if not vars_dict["author"].get().strip():
            vars_dict["author"].set("______________________")

        project = RAMSProject(
            project_name = vars_dict["project_name"].get(),
            author = vars_dict["author"].get(),
            date = vars_dict["date"].get()
        )
        project.scope_of_works = vars_dict["scope_of_works"].get()
        project.system_description = vars_dict["system_description"].get()
        project.methodology = vars_dict["methodology"].get()
        project.hazards_text = hazards_box.get("1.0","end").strip()
        try:
            summary_text = rams_summary_box.get("1.0","end").strip() or "[]"
            parsed = json.loads(summary_text)
            project.rams_summary = normalize_summary_list(parsed)
        except Exception as e:
            messagebox.showerror("Invalid JSON", f"RAMS Summary must be a JSON array of entries.\n\n{e}")
            return
        # Suggestions + risk calc
        project.auto_suggest_hazards()
        project.calculate_risks()
        save_rams_data(project)
        messagebox.showinfo("Saved", "RAMS project saved successfully!")

    tk.Button(tab_manual, text="Save RAMS", command=save_manual_rams, bg="#4CAF50", fg="white", width=25).grid(row=10, column=0, columnspan=4, pady=10)

    # Import Tab
    import_box = ScrolledText(tab_import, wrap="word")
    import_box.pack(expand=True, fill="both", padx=10, pady=10)

    def import_document(textbox):
        path = filedialog.askopenfilename(filetypes=[("Word","*.docx"),("Text","*.txt"),("PDF","*.pdf")])
        if not path:
            return
        try:
            if path.endswith(".txt"):
                with open(path,"r",encoding="utf-8") as f:
                    content = f.read()
            elif path.endswith(".docx"):
                doc = Document(path)
                content = "\n".join(p.text for p in doc.paragraphs)
            else:
                content = read_pdf_text(path)
            textbox.delete("1.0","end")
            textbox.insert("1.0", content)

            # Heuristic parse into sections & prefill (does not change GUI)
            sections = parse_headed_text_to_sections(content)
            if sections.get("project_name"): vars_dict["project_name"].set(sections["project_name"])
            if sections.get("scope_of_works"): vars_dict["scope_of_works"].set(sections["scope_of_works"])
            if sections.get("system_description"): vars_dict["system_description"].set(sections["system_description"])
            if sections.get("methodology"): vars_dict["methodology"].set(sections["methodology"])
            if sections.get("hazards_text"):
                hazards_box.delete("1.0","end")
                hazards_box.insert("1.0", sections["hazards_text"])
        except Exception as e:
            messagebox.showerror("Import Error", str(e))

    tk.Button(tab_import, text="Import File", command=lambda: import_document(import_box), bg="#2196F3", fg="white").pack(pady=5)
    tk.Button(
        tab_import, text="Copy To Manual",
        command=lambda: [vars_dict[s].set(import_box.get("1.0","end")) if s in vars_dict else None for s in ["project_name","scope_of_works","system_description","methodology"]],
        bg="#FF9800", fg="white"
    ).pack(pady=5)

    # Voice Tab
    voice_text_box = ScrolledText(tab_voice, wrap="word")
    voice_text_box.pack(expand=True, fill="both", padx=10, pady=10)

    def record_voice_rams():
        recognizer = sr.Recognizer()
        try:
            mic = sr.Microphone()
        except Exception:
            messagebox.showerror("Voice Error", "No microphone detected or access denied.")
            return
        try:
            messagebox.showinfo("Recording", "Recording will start. Ensure quiet environment.\nSpeak now for up to 10 seconds...")
            with mic as source:
                recognizer.adjust_for_ambient_noise(source, duration=0.6)
                audio = recognizer.listen(source, timeout=10, phrase_time_limit=10)
            text = recognizer.recognize_google(audio)
            voice_text_box.delete("1.0","end")
            voice_text_box.insert("1.0", text)

            # Parse into RAMS
            project = RAMSProject(
                project_name = vars_dict["project_name"].get(),
                author = vars_dict["author"].get(),
                date = vars_dict["date"].get()
            )
            project.parse_voice_notes(text)
            project.calculate_risks()

            # Merge with existing JSON entries (append)
            try:
                current = rams_summary_box.get("1.0","end").strip() or "[]"
                current_list = json.loads(current)
            except Exception:
                current_list = []
            merged = current_list + project.rams_summary
            rams_summary_box.delete("1.0","end")
            rams_summary_box.insert("1.0", json.dumps(merged, indent=2))
        except sr.WaitTimeoutError:
            messagebox.showerror("Voice Error", "Listening timed out. Please try again.")
        except sr.UnknownValueError:
            messagebox.showerror("Voice Error", "Could not understand audio. Please try again.")
        except Exception as e:
            messagebox.showerror("Voice Error", str(e))

    tk.Button(tab_voice, text="Record Voice Notes", command=record_voice_rams, bg="#9C27B0", fg="white").pack(pady=5)

    # Preview & Export Tab
    preview_box = ScrolledText(tab_preview, wrap="word")
    preview_box.pack(expand=True, fill="both", padx=10, pady=10)

    def preview_rams():
        project = RAMSProject(
            project_name = vars_dict["project_name"].get(),
            author = vars_dict["author"].get(),
            date = vars_dict["date"].get()
        )
        project.scope_of_works = vars_dict["scope_of_works"].get()
        project.system_description = vars_dict["system_description"].get()
        project.methodology = vars_dict["methodology"].get()
        project.hazards_text = hazards_box.get("1.0","end").strip()
        try:
            summary_text = rams_summary_box.get("1.0","end").strip() or "[]"
            project.rams_summary = normalize_summary_list(json.loads(summary_text))
        except Exception:
            project.rams_summary = []
        project.auto_suggest_hazards()
        project.calculate_risks()
        preview_box.delete("1.0","end")
        preview_box.insert("1.0", project.generate_report())

    tk.Button(tab_preview, text="Preview RAMS", command=preview_rams, bg="#03A9F4", fg="white", width=25).pack(pady=5)

    def export_to_word():
        # Project Name required; Author optional (placeholder if empty)
        if not vars_dict["project_name"].get().strip():
            messagebox.showerror("Missing Data", "Project Name is required.")
            return
        if not vars_dict["author"].get().strip():
            vars_dict["author"].set("______________________")

        project = RAMSProject(
            project_name = vars_dict["project_name"].get(),
            author = vars_dict["author"].get(),
            date = vars_dict["date"].get()
        )
        project.scope_of_works = vars_dict["scope_of_works"].get()
        project.system_description = vars_dict["system_description"].get()
        project.methodology = vars_dict["methodology"].get()
        project.hazards_text = hazards_box.get("1.0","end").strip()
        try:
            summary_text = rams_summary_box.get("1.0","end").strip() or "[]"
            project.rams_summary = normalize_summary_list(json.loads(summary_text))
        except Exception as e:
            messagebox.showerror("Invalid JSON", f"RAMS Summary must be a JSON array of entries.\n\n{e}")
            return
        # Enrich + calculate
        project.auto_suggest_hazards()
        project.calculate_risks()
        # Export
        export_rams_to_word(project, include_pdf_prompt=True)

    tk.Button(tab_preview, text="Export to Word", command=export_to_word, bg="#4CAF50", fg="white", width=25).pack(pady=5)

    root.mainloop()


def launch_page():
    """Shows the startup launcher (Main Window) with image background."""

    def open_help(parent):
        help_win = tk.Toplevel(parent)
        help_win.title("Help")
        help_win.geometry("950x600")

        # Load HELP background image
        img = Image.open(HELP_IMAGE)
        img = img.resize((950, 600))
        bg = ImageTk.PhotoImage(img)

        bg_label = tk.Label(help_win, image=bg)
        bg_label.image = bg
        bg_label.place(x=0, y=0, relwidth=1, relheight=1)

        # Close button
        tk.Button(
            help_win,
            text="Close",
            command=help_win.destroy
        ).place(relx=0.98, rely=0.98, anchor="se")

    main = tk.Tk()
    main.title("Main Window")
    main.geometry("950x600")

    # Load MAIN background image
    img = Image.open(MAIN_IMAGE)
    img = img.resize((950, 600))
    bg = ImageTk.PhotoImage(img)

    bg_label = tk.Label(main, image=bg)
    bg_label.image = bg
    bg_label.place(x=0, y=0, relwidth=1, relheight=1)

    # Buttons
    btn_frame = tk.Frame(main, bg="")
    btn_frame.place(relx=0.5, rely=0.85, anchor="center")

    tk.Button(
        btn_frame,
        text="Open Application",
        width=20,
        command=lambda: (main.destroy(), open_main_app())
    ).grid(row=0, column=0, padx=10)

    tk.Button(
        btn_frame,
        text="Help",
        width=10,
        command=lambda: open_help(main)
    ).grid(row=0, column=1, padx=10)

    main.mainloop()


if __name__ == "__main__":
    launch_page()