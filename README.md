# Resume Tailor AI

Paste a job description, get a tailored, ATS-ready `.docx` resume in under 20 seconds.

Built to solve a real problem during my own job search: manually rewriting resume bullets for every application is slow, and generic resumes underperform in ATS keyword matching. This tool automates the tailoring step while keeping every claim honest — it rewrites framing and emphasis, never fabricates skills or experience.

## How it works

1. **Frontend** (`index.html`) — paste a JD into a clean, single-page UI
2. **Backend** (`app.py`, Flask) — sends the JD + a master resume to Claude via the Anthropic API, with strict prompting to tailor language without inventing qualifications
3. **Claude** returns structured JSON: a rewritten summary, reordered/reframed bullets, a matched keyword list, and personalized application tips
4. **Document generation** (`builder.js`, Node.js + the `docx` library) — converts that JSON into a properly formatted `.docx` file, styled and ready to submit

## Tech stack

- **Backend:** Python, Flask, Anthropic API (Claude)
- **Document generation:** Node.js, [`docx`](https://www.npmjs.com/package/docx) library
- **Frontend:** Vanilla HTML/CSS/JS (no framework — kept intentionally simple)

## Why this approach

- **JSON-structured LLM output** rather than freeform text, so the same data can reliably drive both the on-screen preview and the generated Word document without re-parsing prose.
- **Explicit anti-fabrication instruction** in the prompt — the tool is designed to reframe and re-prioritize real experience, not invent new claims. A resume that gets you an interview you can't back up in person isn't actually useful.
- **Separation of concerns** between the LLM call (`app.py`) and document rendering (`builder.js`) — makes each piece independently testable and swappable (e.g., could plug in a different LLM or a PDF renderer without touching the other half).

## Setup

**Prerequisites:** Python 3.9+, Node.js 18+

```bash
# Install Python dependencies
pip install -r requirements.txt

# Install Node dependencies
npm install

# Set your Anthropic API key (get one at console.anthropic.com)
export ANTHROPIC_API_KEY="your-key-here"      # Mac/Linux
set ANTHROPIC_API_KEY=your-key-here           # Windows cmd

# Run the app
python app.py
```

Then open `http://localhost:5000` in your browser.

## Customizing for your own resume

The master resume is defined inline in `app.py` as the `MASTER_RESUME` constant. It ships with a made-up sample candidate (Alex Morgan) so the repo holds no real personal data. Replace it with your own experience, education and skills, and update the name and contact lines in the `.docx` builder (`app.py` and `builder.js`) and in `index.html` to match.

## Notes

This was built as a practical personal tool, not a production SaaS product — there's no user auth, no database, and it assumes a single user tailoring their own resume locally. Happy to extend it (multi-user support, PDF export, a resume version history) if there's interest.
