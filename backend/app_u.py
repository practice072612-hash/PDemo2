from flask import Flask, jsonify, render_template, request, send_file
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.shared import RGBColor, Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from pathlib import Path
import os
import re
import json
import traceback

# ==========================================================
# CONFIGURATION
# ==========================================================

app = Flask(__name__)

# Deloitte green color
GREEN = RGBColor(0x00, 0x66, 0x33)

UPLOAD_FOLDER = "uploads"
OUTPUT_FOLDER = "outputs"
DOWNLOADS_FOLDER = Path.home() / "Downloads"
OUTPUT_FILE_NAME = "Deloitte_JD.docx"

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)
os.makedirs(DOWNLOADS_FOLDER, exist_ok=True)  # Ensure Downloads folder exists

ALLOWED_EXTENSIONS = {"pdf", "docx"}

# OpenAI client setup (configure your API key via environment variable)
from groq import Groq

client = Groq(api_key=os.environ.get("GROQ_API_KEY", ""))
MODEL_NAME = "llama-3.3-70b-versatile"


# ==========================================================
# FILE UTILITIES
# ==========================================================

def allowed_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


def extract_pdf(file_path):
    """Extract text from a PDF file."""
    try:
        import PyPDF2
        text = ""
        with open(file_path, "rb") as f:
            reader = PyPDF2.PdfReader(f)
            for page in reader.pages:
                text += page.extract_text() or ""
        return text
    except Exception as e:
        return ""


def extract_docx(file_path):
    """Extract text from a DOCX file."""
    try:
        doc = Document(file_path)
        return "\n".join(p.text for p in doc.paragraphs)
    except Exception as e:
        return ""


# ==========================================================
# JSON PARSING
# ==========================================================

def parse_json_response(content):
    cleaned = content.strip()

    if cleaned.startswith("```"):
        cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned)
        cleaned = re.sub(r"\s*```$", "", cleaned)

    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        match = re.search(r"\{.*\}", cleaned, re.DOTALL)
        if match:
            return json.loads(match.group(0))
        raise


# ==========================================================
# JD CONVERSION (LLM)
# ==========================================================

def convert_jd(client_jd):
    prompt = f"""
You are a Deloitte Talent Acquisition Specialist.

Convert the CLIENT JD into the exact Deloitte-style JD format described below.

STRICT INSTRUCTIONS:

1. Do NOT summarize.
2. Preserve all responsibilities, skills, tools, and technologies.
3. Keep the meaning of the client JD intact while rewriting it in Deloitte-style language.
4. Infer missing details where the client JD clearly implies them.
5. Return valid JSON only. No markdown, no code fences, no commentary.
6. Use this exact schema and keep the competency labels in the same order.

{{
    "header_function": "Consulting",
    "header_service_area": "Engineering",
    "header_sub_service_area": "Application Development",
    "skill": "<skill/domain>",
    "designation": "<grade/designation>",
    "team_description": "<deloitte-style team description>",
    "work_profile": "<exact Deloitte-style work profile intro sentence>",
    "work_profile_secondary": "<optional second work profile sentence>",
    "role_description": ["<bullet 1>", "<bullet 2>", "<bullet 3>", "<bullet 4>", "<bullet 5>", "<bullet 6>", "<bullet 7>"],
    "skills": ["<skill 1>", "<skill 2>", "<skill 3>", "<skill 4>", "<skill 5>"],
    "total_experience": "<total experience>",
    "relevant_experience": "<relevant experience>",
    "education": "<education>",
    "certifications": "<certifications>",
    "base_location": "<location>",
    "travel_requirements": "<travel requirements>",
    "work_mode": "<hybrid/remote/office>",
    "consultant_intro": "<intro sentence for consultant competencies>",
    "competencies": [
        {{"label": "Inspiring", "description": "<description>"}},
        {{"label": "Committed to creating purpose", "description": "<description>"}},
        {{"label": "Agile", "description": "<description>"}},
        {{"label": "Skilled at building diverse capability", "description": "<description>"}},
        {{"label": "Persuasive / Influencing", "description": "<description>"}},
        {{"label": "Collaborating", "description": "<description>"}},
        {{"label": "Delivering value", "description": "<description>"}},
        {{"label": "Committed to expanding business", "description": "<description>"}},
        {{"label": "Analytical Acumen", "description": "<description>"}},
        {{"label": "Effective communication", "description": "<description>"}},
        {{"label": "Engagement Management / Delivery Excellence", "description": "<description>"}},
        {{"label": "Managing change", "description": "<description>"}},
        {{"label": "Managing Quality & Risk", "description": "<description>"}},
        {{"label": "Strategic Thinking & Problem Solving", "description": "<description>"}},
        {{"label": "Tech Savvy", "description": "<description>"}},
        {{"label": "Empathetic leadership and inclusivity", "description": "<description>"}}
    ]
}}

Output requirements:

- Function | Service Area | Sub-Service Area | Skill – Grade/Designation
- Introduction with the exact Deloitte opening paragraphs.
- The Team
- Your Work Profile
- As a Prospective Candidate, You Should Possess
- Desired Qualifications
- Location and Way of Working
- Your Role as a [Designation]

Keep the output recruiter-ready and aligned to Deloitte consulting style.

CLIENT JD:

{client_jd}
"""

    try:
        response = client.chat.completions.create(
            model=MODEL_NAME,
            messages=[{"role": "user", "content": prompt}],
            temperature=0.1,
            max_tokens=4000
        )
        raw_content = response.choices[0].message.content
        return parse_json_response(raw_content)
    except Exception as e:
        raise RuntimeError(f"Groq API error: {str(e)}") from e


# ==========================================================
# DOCX FORMATTING HELPERS
# ==========================================================

def _add_run(paragraph, text, color=None, bold=None, highlight=None, underline=None):
    run = paragraph.add_run(text)
    if color is not None:
        run.font.color.rgb = color
    if bold is not None:
        run.bold = bold
    if highlight is not None:
        run.font.highlight_color = highlight
    if underline is not None:
        run.underline = underline
    return run


def add_formatted_paragraph(doc, text, *, style=None, color=None, bold=None,
                            highlight=None, alignment=None, underline=None):
    paragraph = doc.add_paragraph(style=style)
    if alignment is not None:
        paragraph.alignment = alignment
    _add_run(paragraph, text, color=color, bold=bold, highlight=highlight, underline=underline)
    return paragraph


def add_bullet(doc, text, *, highlight=None, color=None):
    paragraph = doc.add_paragraph(style="List Paragraph")
    _add_run(paragraph, text, color=color, highlight=highlight)
    return paragraph


def _clear_paragraph(paragraph):
    paragraph_element = paragraph._element
    for child in list(paragraph_element):
        if child.tag != "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pPr":
            paragraph_element.remove(child)


def _write_paragraph(paragraph, text, *, color=None, bold=None, highlight=None):
    _clear_paragraph(paragraph)
    run = paragraph.add_run(text)
    if color is not None:
        run.font.color.rgb = color
    if bold is not None:
        run.bold = bold
    if highlight is not None:
        run.font.highlight_color = highlight
    return run


# ==========================================================
# BUILD PREVIEW TEXT (for UI display)
# ==========================================================

def build_preview_text(data):
    certifications = data.get("certifications", "")
    if isinstance(certifications, list):
        certifications = ", ".join(item for item in certifications if item)

    competencies = data.get("competencies", [])
    if isinstance(competencies, str):
        competencies = [{"label": competencies, "description": ""}]

    lines = [
        "Deloitte",
        f"{data.get('header_function', 'Consulting')} | {data.get('header_service_area', 'Engineering')} | {data.get('header_sub_service_area', 'Application Development')} | {data.get('skill', '')} – {data.get('designation', 'Consultant')}",
        "",
        "Your potential, unleashed.",
        "",
        "India's impact on the global economy has increased at an exponential rate and Deloitte presents an opportunity to unleash and realize your potential amongst cutting edge leaders, and organizations shaping the future of the region, and indeed, the world beyond.",
        "",
        "At Deloitte, bring your whole self to work, every day. Combine that with our drive to propel with purpose and you have the perfect playground to collaborate, innovate, grow, and make an impact that matters.",
        "",
        "The Team",
        data.get("team_description", ""),
        "",
        "Your Work Profile",
        f"As a {data.get('designation', 'Consultant')} in our {data.get('header_sub_service_area', 'Application Development')} team, you'll build and nurture positive working relationships with teams and clients with the intention to exceed client expectations.",
        data.get("work_profile", ""),
        data.get("work_profile_secondary", ""),
        "",
        "As a Prospective Candidate, You Should Possess",
    ]

    for item in data.get("skills", []):
        lines.append(f"- {item}")

    lines.extend([
        "",
        "Desired Qualifications",
        f"- Total experience: {data.get('total_experience', '')}",
        f"- Relevant experience: {data.get('relevant_experience', '')}",
        f"- Education requirements: {data.get('education', '')}",
        f"- Preferred qualifications: {data.get('preferred_qualifications', '')}",
        f"- Relevant certifications: {certifications}",
        "",
        "Location and Way of Working",
        f"- Base location: {data.get('base_location', '')}",
        f"- Travel requirements: {data.get('travel_requirements', '')}",
        f"- Work model: {data.get('work_mode', '')}",
        "",
        f"Your Role as a {data.get('designation', 'Consultant')}",
        data.get("consultant_intro", ""),
    ])

    for competency in competencies:
        lines.append(f"- {competency.get('label', '')}: {competency.get('description', '')}")

    return "\n".join(line for line in lines if line is not None)


# ==========================================================
# SAVE OUTPUT DOCX
# ==========================================================

def save_output_docx(data):
    function_name = data.get("header_function", "Consulting")
    service_area = data.get("header_service_area", "Engineering")
    sub_service_area = data.get("header_sub_service_area", "Application Development")
    skill = data.get("skill", "")
    designation = data.get("designation", "Consultant")
    team_description = data.get("team_description", "")
    work_profile = data.get("work_profile", "")
    work_profile_secondary = data.get("work_profile_secondary", "")
    role_description = data.get("role_description", [])
    skills = data.get("skills", [])
    competencies = data.get("competencies", [])
    certifications = data.get("certifications", "")

    if isinstance(certifications, list):
        certifications = ", ".join(item for item in certifications if item)

    if isinstance(skills, str):
        skills = [skills]

    if isinstance(role_description, str):
        role_description = [role_description]

    if isinstance(competencies, str):
        competencies = [{"label": competencies, "description": ""}]

    doc = Document()

    # ==========================================================
    # DELOITTE TITLE (styled: 30pt, Calibri, bold, green, left-aligned)
    # ==========================================================

    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.LEFT

    title_run = title_para.add_run("Deloitte")
    title_run.bold = True
    title_run.font.size = Pt(30)
    title_run.font.color.rgb = GREEN
    title_run.font.name = "Calibri"

    doc.add_paragraph()

    header = doc.add_paragraph()
    header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_run(
        header,
        f"{function_name} | {service_area} | {sub_service_area} | {skill} – {designation}",
        bold=True,
        color=GREEN,
    )

    add_formatted_paragraph(doc, "Your potential, unleashed.", bold=True, color=GREEN)
    add_formatted_paragraph(
        doc,
        "India's impact on the global economy has increased at an exponential rate and Deloitte presents an opportunity to unleash and realize your potential amongst cutting edge leaders, and organizations shaping the future of the region, and indeed, the world beyond."
    )
    add_formatted_paragraph(
        doc,
        "At Deloitte, bring your whole self to work, every day. Combine that with our drive to propel with purpose and you have the perfect playground to collaborate, innovate, grow, and make an impact that matters."
    )

    doc.add_paragraph("")
    add_formatted_paragraph(doc, "The Team", bold=True, color=GREEN)
    add_formatted_paragraph(doc, team_description)

    doc.add_paragraph("")
    add_formatted_paragraph(doc, "Your Work Profile", bold=True, color=GREEN)
    add_formatted_paragraph(
        doc,
        f"As a {designation} in our {sub_service_area} team, you'll build and nurture positive working relationships with teams and clients with the intention to exceed client expectations."
    )
    if work_profile:
        add_formatted_paragraph(doc, work_profile)
    if work_profile_secondary:
        add_formatted_paragraph(doc, work_profile_secondary)

    doc.add_paragraph("")
    add_formatted_paragraph(doc, "Role Description", bold=True, color=GREEN)
    for item in role_description:
        add_bullet(doc, item)

    doc.add_paragraph("")
    add_formatted_paragraph(doc, "As a Prospective Candidate, You Should Possess", bold=True, color=GREEN)
    for item in skills:
        add_bullet(doc, item)

    doc.add_paragraph("")
    add_formatted_paragraph(doc, "Desired Qualifications", bold=True, color=GREEN)
    add_bullet(doc, f"Total experience: {data.get('total_experience', '')}")
    add_bullet(doc, f"Relevant experience: {data.get('relevant_experience', '')}")
    add_bullet(doc, f"Education requirements: {data.get('education', '')}")
    preferred_qualifications = data.get("preferred_qualifications", "")
    if preferred_qualifications:
        add_bullet(doc, f"Preferred qualifications: {preferred_qualifications}")
    add_bullet(doc, f"Relevant certifications: {certifications}")

    doc.add_paragraph("")
    add_formatted_paragraph(doc, "Location and Way of Working", bold=True, color=GREEN)
    add_bullet(doc, f"Base location: {data.get('base_location', '')}")
    add_bullet(doc, f"Travel requirements: {data.get('travel_requirements', '')}")
    add_bullet(doc, f"Work model: {data.get('work_mode', '')}")

    doc.add_paragraph("")
    add_formatted_paragraph(doc, f"Your Role as a {designation}", bold=True, color=GREEN)
    add_formatted_paragraph(
        doc,
        data.get(
            "consultant_intro",
            f"As a {designation} at Deloitte, you will be expected to demonstrate the following competencies."
        )
    )
    for competency in competencies:
        add_bullet(
            doc,
            f"{competency.get('label', '')}: {competency.get('description', '')}"
        )

    # Save to BOTH Downloads and outputs folders for reliability
    download_path = DOWNLOADS_FOLDER / OUTPUT_FILE_NAME
    output_path = Path(OUTPUT_FOLDER) / OUTPUT_FILE_NAME

    doc.save(str(download_path))
    doc.save(str(output_path))

    return str(download_path)


# ==========================================================
# PROCESS UPLOADED FILE
# ==========================================================

def process_uploaded_file(uploaded_file):
    file_path = os.path.join(UPLOAD_FOLDER, uploaded_file.filename)
    uploaded_file.save(file_path)

    if uploaded_file.filename.lower().endswith(".pdf"):
        jd_text = extract_pdf(file_path)
    else:
        jd_text = extract_docx(file_path)

    if not jd_text.strip():
        return None, "No text found in uploaded file."

    structured_output = convert_jd(jd_text)
    download_path = save_output_docx(structured_output)

    return {
        "preview": build_preview_text(structured_output),
        "message": f"JD generated successfully and saved to: {download_path}",
        "download_url": "/download",
        "file_name": OUTPUT_FILE_NAME,
        "download_path": str(download_path),
    }, None


# ==========================================================
# FLASK ROUTES
# ==========================================================

@app.after_request
def add_cors_headers(response):
    response.headers["Access-Control-Allow-Origin"] = "*"
    response.headers["Access-Control-Allow-Headers"] = "Content-Type"
    response.headers["Access-Control-Allow-Methods"] = "GET, POST, OPTIONS"
    return response


@app.route("/", methods=["GET", "POST"])
def index():
    output = ""

    if request.method == "POST":
        try:
            uploaded_file = request.files.get("file")

            if not uploaded_file:
                return render_template("index.html", output="No file uploaded.")

            if uploaded_file.filename == "":
                return render_template("index.html", output="Please select a file.")

            if not allowed_file(uploaded_file.filename):
                return render_template("index.html", output="Only PDF and DOCX files are allowed.")

            result, error = process_uploaded_file(uploaded_file)

            if error:
                return render_template("index.html", output=error)

            return render_template(
                "index.html",
                output=result["preview"],
                download_ready=True
            )

        except Exception as e:
            traceback.print_exc()
            output = f"Error occurred:\n\n{str(e)}"

    return render_template("index.html", output=output, download_ready=False)


@app.route("/api/convert", methods=["POST", "OPTIONS"])
def api_convert():
    if request.method == "OPTIONS":
        return ("", 204)

    uploaded_file = request.files.get("file")

    if not uploaded_file:
        return jsonify({"success": False, "error": "No file uploaded."}), 400

    if uploaded_file.filename == "":
        return jsonify({"success": False, "error": "Please select a file."}), 400

    if not allowed_file(uploaded_file.filename):
        return jsonify({"success": False, "error": "Only PDF and DOCX files are allowed."}), 400

    try:
        result, error = process_uploaded_file(uploaded_file)

        if error:
            return jsonify({"success": False, "error": error}), 400

        return jsonify({"success": True, **result})
    except Exception as e:
        traceback.print_exc()
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/download")
def download():
    # Try Downloads folder first, fallback to outputs folder
    file_path = DOWNLOADS_FOLDER / OUTPUT_FILE_NAME
    if not file_path.exists():
        file_path = Path(OUTPUT_FOLDER) / OUTPUT_FILE_NAME

    return send_file(
        str(file_path),
        as_attachment=True,
        download_name=OUTPUT_FILE_NAME
    )


# ==========================================================
# RUN APP
# ==========================================================

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)