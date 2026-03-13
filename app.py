# app.py
import json
import streamlit as st
from datetime import datetime
from audio_recorder_streamlit import audio_recorder

from rams_engine import (
    RAMSProject, normalize_summary_list, parse_headed_text_to_sections,
    export_rams_to_word, export_pdf_summary, build_risk_matrix_image,
    clamp_int, risk_category
)

st.set_page_config(page_title="SE Internal Rams Tool", layout="wide")

# -------------- STYLES --------------
PRIMARY = "#0BA14B"
st.markdown(
    f"""
    <style>
      .stApp {{ background-color: #ffffff; }}
      h1, h2, h3 {{ color: #111; }}
      .se-badge {{
         background:{PRIMARY}; color:white; padding:4px 10px; border-radius:6px;
         font-weight:600; display:inline-block; margin-left:8px;
      }}
      .muted {{ color:#666; font-size:0.9rem; }}
      .jsonbox .stTextArea textarea {{ font-family: ui-monospace, SFMono-Regular, Menlo, monospace; }}
    </style>
    """,
    unsafe_allow_html=True
)

st.title("SE Internal Rams Tool")
st.write('<span class="muted">Modern web edition · Voice, Import, Auto‑hazards, Word/PDF export</span>', unsafe_allow_html=True)

# -------------- SESSION MODEL --------------
if "project" not in st.session_state:
    st.session_state.project = RAMSProject(system_type="PLC Panel")
if "rams_summary_json" not in st.session_state:
    st.session_state.rams_summary_json = "[]"

proj: RAMSProject = st.session_state.project

# -------------- TABS --------------
tab1, tab2, tab3, tab4 = st.tabs(["Manual Input", "Import Document", "Voice Input", "Preview & Export"])

# ---------- TAB 1: MANUAL INPUT ----------
with tab1:
    with st.form("manual_form", clear_on_submit=False):
        col1, col2, col3 = st.columns([2,2,1])
        proj.project_name = col1.text_input("Project Name", value=proj.project_name)
        proj.author       = col2.text_input("Author", value=proj.author)
        proj.date         = col3.text_input("Date (DD/MM/YYYY)", value=proj.date or datetime.now().strftime("%d/%m/%Y"))

        proj.system_type = st.text_input("System Type", value=proj.system_type)

        colA, colB = st.columns(2)
        proj.scope_of_works      = colA.text_area("Scope of Works", value=proj.scope_of_works, height=150)
        proj.system_description  = colB.text_area("System Description", value=proj.system_description, height=150)

        proj.methodology = st.text_area("Methodology", value=proj.methodology, height=140)
        proj.hazards_text = st.text_area("Hazards / Notes", value=proj.hazards_text, height=120)

        st.markdown("**RAMS Summary Table (JSON)**")
        st.caption("Provide a JSON array with entries: component, hazard, severity, likelihood, mitigation, comments, residual_severity, residual_likelihood")
        st.session_state.rams_summary_json = st.text_area(
            "RAMS JSON", value=st.session_state.rams_summary_json, height=180, label_visibility="collapsed", key="json_editor"
        )

        colx, coly, colz = st.columns([1,1,2])
        do_save = colx.form_submit_button("Save to Session", use_container_width=True)
        do_suggest = coly.form_submit_button("Auto‑Suggest Hazards", use_container_width=True)
        do_calc = colz.form_submit_button("Calculate Risks", use_container_width=True)

    # Actions
    if do_save or do_suggest or do_calc:
        try:
            parsed = json.loads(st.session_state.rams_summary_json or "[]")
            proj.rams_summary = normalize_summary_list(parsed)
        except Exception as e:
            st.error(f"Invalid RAMS JSON: {e}")
        if do_suggest:
            proj.auto_suggest_hazards()
            st.session_state.rams_summary_json = json.dumps(proj.rams_summary, indent=2)
        if do_calc:
            proj.calculate_risks()
            st.session_state.rams_summary_json = json.dumps(proj.rams_summary, indent=2)
        st.success("Project updated in session.")

# ---------- TAB 2: IMPORT DOCUMENT ----------
with tab2:
    st.subheader("Import Document")
    up = st.file_uploader("Upload .docx, .pdf, or .txt", type=["docx", "pdf", "txt"])
    if up is not None:
        try:
            if up.type == "text/plain" or up.name.endswith(".txt"):
                content = up.read().decode("utf-8", errors="ignore")
            elif up.name.endswith(".docx"):
                from docx import Document
                doc = Document(io.BytesIO(up.read()))
                content = "\n".join(p.text for p in doc.paragraphs)
            else:
                from rams_engine import read_pdf_bytes
                content = read_pdf_bytes(up.read())

            st.text_area("Extracted Text", value=content, height=250)

            sections = parse_headed_text_to_sections(content)
            # Prefill
            if sections.get("project_name"):        proj.project_name = sections["project_name"]
            if sections.get("scope_of_works"):      proj.scope_of_works = sections["scope_of_works"]
            if sections.get("system_description"):  proj.system_description = sections["system_description"]
            if sections.get("methodology"):         proj.methodology = sections["methodology"]
            if sections.get("hazards_text"):        proj.hazards_text = sections["hazards_text"]

            st.success("Imported and pre-filled fields. Switch to 'Manual Input' to review.")
        except Exception as e:
            st.error(f"Import error: {e}")

# ---------- TAB 3: VOICE INPUT ----------
with tab3:
    st.subheader("Record Voice Notes (Browser Microphone)")
    st.caption("Click to start, speak (up to ~60s), click again to stop. Audio is processed on the server using Google Speech Recognition API.")

    audio_bytes = audio_recorder(
        text="Click to Record / Stop",
        recording_color="#ee6352",
        neutral_color="#888",
        icon_name="microphone",
        sample_rate=16000
    )

    if audio_bytes:
        st.audio(audio_bytes, format="audio/wav")
        if st.button("Transcribe & Add Hazards", use_container_width=True):
            from rams_engine import transcribe_voice_bytes
            text = transcribe_voice_bytes(audio_bytes)
            st.text_area("Transcribed Text", value=text, height=140)
            if not text.startswith("[Transcription error]"):
                proj.parse_voice_notes(text)
                proj.calculate_risks()
                st.session_state.rams_summary_json = json.dumps(proj.rams_summary, indent=2)
                st.success("Hazards appended from voice notes.")

# ---------- TAB 4: PREVIEW & EXPORT ----------
with tab4:
    st.subheader("Preview")
    # Sync rams_summary from editor before preview
    try:
        proj.rams_summary = normalize_summary_list(json.loads(st.session_state.rams_summary_json or "[]"))
    except Exception:
        pass
    proj.calculate_risks()
    st.text_area("RAMS Preview (Text)", value=proj.generate_report_text(), height=260)

    st.subheader("Risk Matrix")
    try:
        png = build_risk_matrix_image(proj.rams_summary)
        st.image(png, caption="5×5 Risk Matrix", use_column_width=False)
    except Exception as e:
        st.warning(f"Risk matrix error: {e}")

    st.subheader("Export")
    col_docx, col_pdf = st.columns(2)
    if col_docx.button("Generate Word (.docx)", use_container_width=True):
        st.session_state.docx_bytes = export_rams_to_word(proj)
        st.success("DOCX generated. Use the download button below.")
    if col_pdf.button("Generate PDF Summary", use_container_width=True):
        st.session_state.pdf_bytes = export_pdf_summary(proj)
        if st.session_state.pdf_bytes:
            st.success("PDF generated. Use the download button below.")
        else:
            st.error("PDF generation requires reportlab. Ensure it's installed on the server.")

    docx_bytes = st.session_state.get("docx_bytes")
    pdf_bytes = st.session_state.get("pdf_bytes")
    if docx_bytes:
        st.download_button(
            label="Download RAMS.docx",
            data=docx_bytes,
            file_name=f"RAMS_{proj.project_name or 'Project'}_{datetime.now().strftime('%Y-%m-%d')}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True
        )
    if pdf_bytes:
        st.download_button(
            label="Download Summary.pdf",
            data=pdf_bytes,
            file_name=f"RAMS_{proj.project_name or 'Project'}_{datetime.now().strftime('%Y-%m-%d')}_summary.pdf",
            mime="application/pdf",
            use_container_width=True
        )