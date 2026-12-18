from flask import Flask, request, jsonify, send_from_directory, send_file
import anthropic
import os
import json
import subprocess
import tempfile

app = Flask(__name__, static_folder='.')

# ── API KEY ─────────────────────────────────────────────────────────
# Set this as an environment variable, never hardcode it here:
#   export ANTHROPIC_API_KEY="your-key-here"      (Mac/Linux)
#   set ANTHROPIC_API_KEY=your-key-here            (Windows cmd)
# ──────────────────────────────────────────────────────────────────

API_KEY = os.environ.get("ANTHROPIC_API_KEY")
if not API_KEY:
    raise RuntimeError(
        "ANTHROPIC_API_KEY environment variable not set. "
        "Get a key from console.anthropic.com and set it before running."
    )

client = anthropic.Anthropic(api_key=API_KEY)

MASTER_RESUME = """ALEX MORGAN
alex.morgan@example.com | Pune, India | linkedin.com/in/example

SUMMARY
Data analyst with 2 years in healthcare claims operations, focused on data quality, reporting and Excel automation. Comfortable with Advanced Excel (VBA), Power BI, SQL and Python for cleaning, validating and summarising large datasets, and with turning the results into clear reports for operations leads.

EXPERIENCE
Data Analyst, Acme Health Analytics | Jul 2024 - Present
- Quality-checked ~40,000 healthcare claims a month against client rules, keeping a 99%+ QC audit score
- Maintained the team's Excel VBA reporting macro and updated it when the client's raw data layout changed
- Built a weekly Power BI view of claim volumes, turnaround time and error rates for the operations lead
- Trained 3 new joiners on the QC checklist and reviewed their output during onboarding

Analytics Intern, Brightpath Learning | Jan 2024 - Jun 2024
- Cleaned and merged enrolment data from 5 sources into one SQL table for monthly reporting
- Built an Excel dashboard comparing course enquiries, sign-ups and drop-offs by month

EDUCATION
B.Com (Hons.), Example University | 2021-2024 | CGPA: 8.0/10

SKILLS
Tools: Advanced Excel (VBA) | Power BI | SQL | Python (pandas) | PowerPoint
Analytics: Data Quality | Data Validation | Reporting | Dashboarding | KPI Tracking | Process Improvement

CERTIFICATIONS
Google Data Analytics (Coursera)

PROJECTS
- Claims Error Tracker: Python script that groups rejected claims by error type and flags the top recurring causes each week.
- Sales KPI Dashboard: Power BI dashboard on a public retail dataset with DAX measures for revenue, margin and growth."""

DOCX_BUILDER = r"""
const {
  Document, Packer, Paragraph, TextRun, AlignmentType,
  LevelFormat, BorderStyle, TabStopType
} = require('docx');
const fs = require('fs');

const data = JSON.parse(fs.readFileSync(process.argv[2], 'utf8'));
const ACCENT = "1F4E79";
const BLACK = "1A1A1A";
const GRAY = "555555";

const sectionHeader = (text) => new Paragraph({
  spacing: { before: 120, after: 40 },
  border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: ACCENT, space: 1 } },
  children: [new TextRun({ text, bold: true, size: 20, font: "Calibri", color: ACCENT })]
});

const bullet = (text) => new Paragraph({
  numbering: { reference: "bullets", level: 0 },
  spacing: { before: 20, after: 20 },
  children: [new TextRun({ text, size: 18, font: "Calibri", color: BLACK })]
});

const jobHeader = (title, company, dates) => new Paragraph({
  spacing: { before: 80, after: 20 },
  tabStops: [{ type: TabStopType.RIGHT, position: 9360 }],
  children: [
    new TextRun({ text: title, bold: true, size: 19, font: "Calibri", color: BLACK }),
    new TextRun({ text: `, ${company}`, size: 19, font: "Calibri", color: GRAY }),
    new TextRun({ text: `\t${dates}`, size: 17, font: "Calibri", color: GRAY, italics: true }),
  ]
});

const children = [
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 40 },
    children: [new TextRun({ text: "ALEX MORGAN", bold: true, size: 36, font: "Calibri", color: ACCENT })]
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 60 },
    children: [new TextRun({ text: "Pune, India  |  alex.morgan@example.com  |  linkedin.com/in/example", size: 17, font: "Calibri", color: GRAY })]
  }),
  sectionHeader("SUMMARY"),
  new Paragraph({
    spacing: { before: 40, after: 60 },
    children: [new TextRun({ text: data.summary, size: 18, font: "Calibri", color: BLACK })]
  }),
  sectionHeader("PROFESSIONAL EXPERIENCE"),
];

data.experience.forEach(job => {
  children.push(jobHeader(job.title, job.company, job.dates));
  job.bullets.forEach(b => children.push(bullet(b)));
});

children.push(sectionHeader("EDUCATION"));
children.push(new Paragraph({
  spacing: { before: 60, after: 20 },
  tabStops: [{ type: TabStopType.RIGHT, position: 9360 }],
  children: [
    new TextRun({ text: "B.Com (Hons.), Example University", bold: true, size: 19, font: "Calibri" }),
    new TextRun({ text: "\t2021 \u2013 2024", size: 17, font: "Calibri", color: GRAY, italics: true }),
  ]
}));
children.push(new Paragraph({
  spacing: { before: 0, after: 60 },
  children: [new TextRun({ text: "CGPA: 8.0 / 10", size: 17, font: "Calibri", color: GRAY })]
}));

children.push(sectionHeader("SKILLS & CERTIFICATIONS"));
children.push(new Paragraph({
  spacing: { before: 40, after: 20 },
  children: [
    new TextRun({ text: "Tools:  ", bold: true, size: 18, font: "Calibri" }),
    new TextRun({ text: data.skills.tools, size: 18, font: "Calibri" })
  ]
}));
children.push(new Paragraph({
  spacing: { before: 20, after: 20 },
  children: [
    new TextRun({ text: "Analytics:  ", bold: true, size: 18, font: "Calibri" }),
    new TextRun({ text: data.skills.analytics, size: 18, font: "Calibri" })
  ]
}));
children.push(new Paragraph({
  spacing: { before: 20, after: 60 },
  children: [
    new TextRun({ text: "Certifications:  ", bold: true, size: 18, font: "Calibri" }),
    new TextRun({ text: "Google Data Analytics \u2014 Coursera", size: 18, font: "Calibri" })
  ]
}));

children.push(sectionHeader("KEY PROJECTS"));
data.projects.forEach(p => {
  children.push(new Paragraph({
    spacing: { before: 40, after: 20 },
    children: [
      new TextRun({ text: p.name + ":  ", bold: true, size: 18, font: "Calibri" }),
      new TextRun({ text: p.description, size: 18, font: "Calibri" })
    ]
  }));
});

const doc = new Document({
  numbering: {
    config: [{
      reference: "bullets",
      levels: [{
        level: 0, format: LevelFormat.BULLET, text: "\u2022",
        alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 360, hanging: 200 } } }
      }]
    }]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 720, right: 900, bottom: 720, left: 900 }
      }
    },
    children
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync(process.argv[3], buffer);
});
"""

@app.route('/')
def index():
    return send_from_directory('.', 'index.html')

@app.route('/adapt', methods=['POST'])
def adapt():
    data = request.json
    jd = data.get('jd', '').strip()
    if not jd:
        return jsonify({'error': 'No JD provided'}), 400

    prompt = f"""You are an expert resume coach. Tailor this resume to the job description honestly without fabricating anything.

CANDIDATE RESUME:
{MASTER_RESUME}

JOB DESCRIPTION:
{jd}

Return ONLY a valid JSON object with this exact structure — no preamble, no markdown, no extra text:
{{
  "summary": "rewritten summary paragraph tailored to this JD",
  "experience": [
    {{
      "title": "Data Analyst",
      "company": "Acme Health Analytics",
      "dates": "Jul 2024 – Present",
      "bullets": ["bullet 1", "bullet 2", "bullet 3", "bullet 4"]
    }},
    {{
      "title": "Analytics Intern",
      "company": "Brightpath Learning",
      "dates": "Jan 2024 – Jun 2024",
      "bullets": ["bullet 1", "bullet 2"]
    }}
  ],
  "skills": {{
    "tools": "tools list tailored to JD separated by  ·  ",
    "analytics": "analytics skills tailored to JD separated by  ·  "
  }},
  "projects": [
    {{"name": "Claims Error Tracker", "description": "rewritten description"}},
    {{"name": "Sales KPI Dashboard", "description": "rewritten description"}}
  ],
  "keywords": ["kw1", "kw2", "kw3", "kw4", "kw5", "kw6", "kw7", "kw8"],
  "tips": ["tip 1", "tip 2", "tip 3"]
}}

Rules:
- Keep all numbers and achievements accurate — do not fabricate
- Mirror JD language naturally throughout
- Keep bullets concise and punchy
- Return ONLY the JSON object, nothing else"""

    message = client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=4000,
        messages=[{"role": "user", "content": prompt}]
    )

    raw = message.content[0].text.strip()
    raw = raw.replace('```json', '').replace('```', '').strip()
    resume_data = json.loads(raw)
    return jsonify(resume_data)

@app.route('/generate-docx', methods=['POST'])
def generate_docx():
    resume_data = request.json

    json_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "resume_data.json")
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(resume_data, f, ensure_ascii=False)

    output_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Tailored_Resume.docx")
    builder_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "builder.js")

    with open(builder_path, 'w', encoding='utf-8') as f:
        f.write(DOCX_BUILDER)

    import time
    result = subprocess.run(["node", builder_path, json_path, output_path], capture_output=True, text=True)
    if result.returncode != 0:
        return jsonify({"error": result.stderr}), 500
    time.sleep(0.5)


    return send_file(
        output_path,
        as_attachment=True,
        download_name='Tailored_Resume.docx',
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    )

if __name__ == '__main__':
    print("\n Resume Adapter is running!")
    print(" Open this in Chrome: http://localhost:5000\n")
    app.run(debug=False, port=5000)
