from flask import Flask, render_template, request, jsonify, send_file
import requests
import io
import re
import PyPDF2
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

app = Flask(__name__)

# ── PUT YOUR GROQ API KEY HERE ──────────────────────────────────────────────
GROQ_API_KEY = "{Enter API Key here}"
# ────────────────────────────────────────────────────────────────────────────

GROQ_API_URL = "https://api.groq.com/openai/v1/chat/completions"

GLOBAL_FORMAT_TEMPLATE = """
The JD must follow this EXACT Deloitte Global Format structure:

---
[Function] | [Service Area] | [Subservice Area] | [Skill – Grade/Designation]

# Your potential, unleashed.

India's impact on the global economy has increased at an exponential rate and Deloitte presents an opportunity to unleash and realize your potential amongst cutting edge leaders, and organizations shaping the future of the region, and indeed, the world beyond.

At Deloitte, your whole self to work, every day. Combine that with our drive to propel with purpose and you have the perfect playground to collaborate, innovate, grow, and make an impact that matters.

# The Team

[Write 2-3 sentences describing the team/practice area and what they do. Make it relevant to the role.]

# Your work profile

As a **[Grade/Designation]** in our **[Team Name]** you'll build and nurture positive working relationships with teams and clients with the intention to exceed client expectations.

As a part of our [Practice/Team] team, you'll build and nurture positive working relationships with teams and clients with the intention to exceed client expectations.

# Role Description
[1-2 sentence overview of the role's primary purpose]

- [Key responsibility 1]
- [Key responsibility 2]
- [Key responsibility 3]
- [Key responsibility 4]
- [Key responsibility 5]
- [Key responsibility 6 if needed]

# As a prospective candidate, you should possess:

[List key technical skills, tools, languages, frameworks required]

# Desired qualifications

- Total experience – [X-Y years]
- Relevant experience – [X-Y years]
- [Education requirement]
- [Certifications if any]

# Location and way of working.

Base location: [Location]
- [Travel requirement note]
- Hybrid is our default way of working. Each domain has customized the hybrid approach to their unique needs.

# Your role as a [Grade/Designation]

We expect our people to embrace and live our purpose by challenging themselves to identify issues that are most important for our clients, our people, and for society.

In addition to living our purpose, [Grade] across our organization must strive to be:

- Inspiring - Leading with integrity to build inclusion and motivation.
- Committed to creating purpose - Creating a sense of vision and purpose.
- Agile - Achieving high-quality results through collaboration and Team unity.
- Skilled at building diverse capability - Developing diverse capabilities for the future.
- Persuasive / Influencing - Persuading and influencing stakeholders.
- Collaborating - Partnering to build new solutions.
- Delivering value - Showing commercial acumen
- Committed to expanding business - Leveraging new business opportunities.
- Analytical Acumen - Leveraging data to recommend impactful approach and solutions through the power of analysis and visualization.
- Effective communication – Must be well abled to have well-structured and well-articulated conversations to achieve win-win possibilities.
- Engagement Management / Delivery Excellence - Effectively managing engagement(s) to ensure timely and proactive execution as well as course correction for the success of engagement(s)
- Managing change - Responding to changing environment with resilience
- Managing Quality & Risk - Delivering high quality results and mitigating risks with utmost integrity and precision
- Strategic Thinking & Problem Solving - Applying strategic mindset to solve business issues and complex problems.
- Tech Savvy - Leveraging ethical technology practices to deliver high impact for clients and for Deloitte.
- Empathetic leadership and inclusivity - creating a safe and thriving environment where everyone's valued for who they are, use empathy to understand others to adapt our behaviors and attitudes to become more inclusive.
---
"""

SYSTEM_PROMPT = f"""You are a professional HR content writer specializing in Deloitte India job descriptions.

Your task is to convert a client's job description into Deloitte's Global JD Format.

DELOITTE GLOBAL FORMAT TEMPLATE:
{GLOBAL_FORMAT_TEMPLATE}

RULES:
1. Map the client JD's role/title to an appropriate Deloitte Function | Service Area | Subservice Area | Skill – Grade/Designation header.
2. Infer the appropriate Deloitte grade/designation based on years of experience:
   - 0-2 years: Analyst / Consultant
   - 3-5 years: Senior Consultant
   - 6-8 years: Manager / Assistant Manager
   - 8-12 years: Senior Manager
   - 12+ years: Director / Partner
3. Rewrite the responsibilities, skills, and qualifications using Deloitte's tone — professional, purpose-driven, inspiring.
4. Keep ALL technical skills and requirements from the client JD — do not drop any.
5. Keep the location from the client JD.
6. The "Your role as a [Grade]" section with the bullet list of competencies is STANDARD — keep it exactly as shown, only updating the grade name.
7. Output clean, properly formatted markdown. Do NOT include any meta-commentary or instructions — only the final JD.
"""


def extract_text_from_file(file):
    filename = file.filename.lower()
    if filename.endswith('.pdf'):
        reader = PyPDF2.PdfReader(file)
        return "\n".join(page.extract_text() or "" for page in reader.pages)
    elif filename.endswith('.docx'):
        doc = Document(file)
        return "\n".join(p.text for p in doc.paragraphs)
    elif filename.endswith('.txt'):
        return file.read().decode('utf-8', errors='ignore')
    else:
        return file.read().decode('utf-8', errors='ignore')


def set_para_spacing(paragraph, before=0, after=0):
    """Set space before/after a paragraph in points."""
    pPr = paragraph._p.get_or_add_pPr()
    spacing = OxmlElement('w:spacing')
    spacing.set(qn('w:before'), str(before * 20))  # twips
    spacing.set(qn('w:after'), str(after * 20))
    pPr.append(spacing)


def add_deloitte_header(doc, role_title=""):
    """
    Word page header: Deloitte. logo (left) + role title centered below.
    Role title font size 12. Repeats on every page.
    """
    section = doc.sections[0]
    section.different_first_page_header_footer = False
    hdr = section.header
    hdr.is_linked_to_previous = False

    for p in hdr.paragraphs:
        p.clear()

    # ── Deloitte. logo ─────────────────────────────────────────────────────
    logo_para = hdr.paragraphs[0]
    logo_para.alignment = None

    r1 = logo_para.add_run("Deloitte")
    r1.bold = True
    r1.font.size = Pt(26)
    r1.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
    r1.font.name = "Arial"

    r2 = logo_para.add_run(".")
    r2.bold = True
    r2.font.size = Pt(26)
    r2.font.color.rgb = RGBColor(0x86, 0xBC, 0x25)
    r2.font.name = "Arial"

    set_para_spacing(logo_para, before=0, after=4)

    # ── Role title: size 12, centered ──────────────────────────────────────
    if role_title:
        title_para = hdr.add_paragraph()
        title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = title_para.add_run(role_title)
        r.font.size = Pt(12)
        r.font.bold = False
        r.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
        r.font.name = "Arial"
        set_para_spacing(title_para, before=0, after=4)


def set_body_font(run, bold=False, size=10, color=None):
    """Apply consistent body font to a run."""
    run.font.name = "Arial"
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = color


def add_inline_formatting(paragraph, text, font_size=10):
    """Handle **bold** inline markdown with consistent body font."""
    parts = re.split(r'(\*\*.*?\*\*)', text)
    for part in parts:
        if part.startswith('**') and part.endswith('**'):
            run = paragraph.add_run(part[2:-2])
            set_body_font(run, bold=True, size=font_size)
        else:
            run = paragraph.add_run(part)
            set_body_font(run, bold=False, size=font_size)


def markdown_to_docx(md_text):
    doc = Document()

    # Page margins
    for section in doc.sections:
        section.top_margin = Inches(1.2)
        section.bottom_margin = Inches(0.9)
        section.left_margin = Inches(1.2)
        section.right_margin = Inches(1.2)

    lines = md_text.split('\n')
    while lines and not lines[0].strip():
        lines.pop(0)

    # Extract role title — first pipe-separated line goes into Word page header
    role_title = ""
    skip_indices = set()
    for idx, line in enumerate(lines):
        stripped = line.strip().strip('*')
        if '|' in stripped and not stripped.startswith('#') and not stripped.startswith('-'):
            role_title = stripped
            skip_indices.add(idx)
            break

    add_deloitte_header(doc, role_title)

    # Deloitte green colors from sample:
    # H1 (The Team, Your role as...) → dark green #009A44
    # "Your potential, unleashed." → bold, lime green #86BC25
    # H2 subheadings → lime green #86BC25

    GREEN_DARK  = RGBColor(0x00, 0x9A, 0x44)   # # headings
    GREEN_LIGHT = RGBColor(0x86, 0xBC, 0x25)   # "Your potential..." + h2

    for i, line in enumerate(lines):
        if i in skip_indices:
            continue
        line = line.rstrip()

        # ── H1: "The Team", "Your role as..." ── dark green, 12pt bold
        if line.startswith('# '):
            text = line[2:]
            p = doc.add_paragraph()
            set_para_spacing(p, before=10, after=3)
            run = p.add_run(text)
            run.bold = True
            run.font.size = Pt(12)
            run.font.name = "Arial"
            run.font.color.rgb = GREEN_DARK

        # ── H2: subheadings ── lime green, 11pt bold
        elif line.startswith('## '):
            text = line[3:]
            p = doc.add_paragraph()
            set_para_spacing(p, before=8, after=2)
            run = p.add_run(text)
            run.bold = True
            run.font.size = Pt(11)
            run.font.name = "Arial"
            run.font.color.rgb = GREEN_LIGHT

        # ── H3 ── dark, 10pt bold
        elif line.startswith('### '):
            text = line[4:]
            p = doc.add_paragraph()
            set_para_spacing(p, before=6, after=2)
            run = p.add_run(text)
            run.bold = True
            run.font.size = Pt(10)
            run.font.name = "Arial"
            run.font.color.rgb = RGBColor(0x33, 0x33, 0x33)

        # ── Bullet points ── 10pt
        elif line.startswith('- ') or line.startswith('* '):
            p = doc.add_paragraph(style='List Bullet')
            add_inline_formatting(p, line[2:], font_size=10)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)

        # ── Skip --- separators ──
        elif line.startswith('---'):
            continue

        # ── Blank line → minimal spacer ──
        elif line.strip() == '':
            p = doc.add_paragraph('')
            set_para_spacing(p, before=0, after=0)
            p.paragraph_format.line_spacing = Pt(4)

        # ── Body text ── 10pt, with special handling for "Your potential, unleashed."
        else:
            p = doc.add_paragraph()
            set_para_spacing(p, before=2, after=2)

            # "Your potential, unleashed." → bold, lime green #86BC25
            stripped = line.strip().strip('*').rstrip('.')
            if 'your potential, unleashed' in stripped.lower():
                run = p.add_run(line.strip().strip('*'))
                run.bold = True
                run.font.size = Pt(10)
                run.font.name = "Arial"
                run.font.color.rgb = GREEN_LIGHT
            else:
                add_inline_formatting(p, line, font_size=10)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/convert', methods=['POST'])
def convert():
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded.'}), 400

    file = request.files['file']
    if not file.filename:
        return jsonify({'error': 'No file selected.'}), 400

    if GROQ_API_KEY == "your_groq_api_key_here":
        return jsonify({'error': 'Please set your Groq API key in app.py (GROQ_API_KEY variable).'}), 500

    try:
        client_jd = extract_text_from_file(file)
    except Exception as e:
        return jsonify({'error': f'Could not read file: {str(e)}'}), 400

    if not client_jd.strip():
        return jsonify({'error': 'File appears to be empty or unreadable.'}), 400

    try:
        headers = {
            "Authorization": f"Bearer {GROQ_API_KEY}",
            "Content-Type": "application/json"
        }
        payload = {
            "model": "llama-3.3-70b-versatile",
            "messages": [
                {"role": "system", "content": SYSTEM_PROMPT},
                {"role": "user", "content": f"Convert this client JD to Deloitte Global Format:\n\n{client_jd}"}
            ],
            "temperature": 0.4,
            "max_tokens": 4096
        }
        response = requests.post(GROQ_API_URL, headers=headers, json=payload, timeout=60)

        if response.status_code == 401:
            return jsonify({'error': 'Invalid Groq API key in app.py.'}), 401
        if response.status_code == 429:
            return jsonify({'error': 'Rate limit exceeded. Please wait a moment.'}), 429
        if not response.ok:
            return jsonify({'error': f'Groq API error: {response.status_code}'}), 500

        result = response.json()
        converted_md = result['choices'][0]['message']['content']
        return jsonify({'result': converted_md})

    except requests.exceptions.Timeout:
        return jsonify({'error': 'Request timed out. Please try again.'}), 504
    except Exception as e:
        return jsonify({'error': f'Unexpected error: {str(e)}'}), 500


@app.route('/download', methods=['POST'])
def download():
    md_text = request.json.get('markdown', '')
    if not md_text:
        return jsonify({'error': 'No content to download.'}), 400
    try:
        buf = markdown_to_docx(md_text)
        return send_file(
            buf,
            as_attachment=True,
            download_name='Deloitte_JD.docx',
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        )
    except Exception as e:
        return jsonify({'error': str(e)}), 500


if __name__ == '__main__':
    app.run(debug=True, port=5000)