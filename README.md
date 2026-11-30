# Recruitment and Outreach Automation System

A Python-based, command-line automation project for organizing recruiter discovery, candidate-specific resume tailoring, Gmail outreach, follow-up tracking, reply synchronization, and outreach analytics.

> **Project status:** Repository starter scaffold based on the supplied technical specification. The PDF describes the intended architecture and workflows; it does not contain the implementation source code. The modules in this repository are therefore documented placeholders, not a fully working automation system.

## Overview

The system is designed to support candidate-focused outreach for US Corp-to-Corp (C2C) contract opportunities.

### Core capabilities in the proposed system

1. **Recruiter discovery:** Use Playwright to search LinkedIn posts for target roles and extract recruiter contact details.
2. **Strict filtering:** Filter by location, role relevance, and exclusion terms such as bench-marketing or full-time-only posts.
3. **AI resume tailoring:** Use an LLM provider (Gemini, Groq, or OpenRouter) to tailor resume content to a job description while preserving the source document's formatting.
4. **Gmail outreach:** Send personalized emails with a tailored resume attachment using Gmail SMTP.
5. **Threaded follow-ups:** Follow up on eligible unanswered messages using the original email's `Message-ID`, `In-Reply-To`, and `References` headers.
6. **Reply synchronization:** Scan Gmail via IMAP and update recruiter records when replies are detected.
7. **Analytics:** Track outreach outcomes and generate an HTML report.

## Architecture

```mermaid
flowchart TD
    A[CLI: main.py] --> B[LinkedIn Login / Scraper]
    B --> C[Recruiter Filtering]
    C --> D[(recruiters.csv)]
    D --> E[Review and Approval]
    E --> F[Resume Customizer]
    F --> G[AI Provider: Gemini / Groq / OpenRouter]
    G --> H[Customized Resume PDF]
    H --> I[Gmail SMTP Sender]
    I --> J[(email_sent_history.csv)]
    J --> K[Threaded Follow-up Sender]
    J --> L[IMAP Reply Detector]
    K --> J
    L --> J
    J --> M[Analytics Report]
```

## Repository structure

```text
recruitment-outreach-automation/
├── main.py
├── client_config.py
├── linkedin_login.py
├── linkedin_scraper.py
├── gmail_sender.py
├── resume_customizer.py
├── followup_sender.py
├── imap_reply_detector.py
├── analytics.py
├── lock_util.py
├── requirements.txt
├── .env.example
├── .gitignore
├── data/
│   ├── recruiters.csv
│   └── email_sent_history.csv
├── clients/
│   └── .gitkeep
├── scratch/
│   └── .gitkeep
└── reports/
    └── .gitkeep
```

The Python module files are starter placeholders. Implement each module according to the component descriptions below.

## Technology stack

| Area | Technology |
|---|---|
| Language | Python 3.10+ |
| Browser automation | Playwright |
| Data handling | pandas, CSV |
| Resume documents | python-docx, pdf2docx, docx2pdf, pypdf |
| AI integration | Gemini, Groq, OpenRouter |
| Email delivery | Gmail SMTP |
| Reply detection | Gmail IMAP over SSL |
| Configuration | python-dotenv |
| Terminal interface | rich |
| HTML parsing / HTTP | BeautifulSoup4, requests |

## Requirements

- Windows is the target operating system for the Microsoft Word COM-based DOCX-to-PDF conversion workflow.
- Python 3.10 or later.
- Microsoft Word installed and licensed for the `docx2pdf` workflow.
- A LinkedIn account, used in accordance with LinkedIn's terms and applicable policies.
- A Gmail account with 2-Step Verification and a Gmail App Password for SMTP/IMAP.
- An API key for at least one supported AI provider if AI resume customization is enabled.

## Installation (Windows)

### 1. Clone the repository

```bash
git clone https://github.com/YOUR-USERNAME/recruitment-outreach-automation.git
cd recruitment-outreach-automation
```

### 2. Create and activate a virtual environment

```bash
py -3.10 -m venv .venv
.venv\Scripts\activate
```

### 3. Install dependencies

```bash
python -m pip install --upgrade pip
pip install -r requirements.txt
playwright install chromium
```

### 4. Configure environment variables

Copy `.env.example` to `.env`:

```bash
copy .env.example .env
```

Open `.env` and add your own credentials and API keys. Never commit `.env`.

### 5. Add candidate resumes

Place authorized candidate resume templates in `clients/`. Update the candidate profiles and target role mappings in `client_config.py` when implementing that module.

### 6. Run the application

```bash
python main.py
```

> The included `main.py` is currently a scaffold entry point. The complete interactive menu and automation pipeline still need to be implemented.

## Environment configuration

The `.env.example` file lists the expected settings:

- LinkedIn email and password (if credential-based login is implemented).
- Gmail address and App Password.
- Gemini API key and model.
- OpenRouter API key and model.
- Groq API key and model.

Use provider-issued credentials. Do not paste secrets into source code, issue trackers, screenshots, or commit history.

## Data model

### `data/recruiters.csv`

Stores recruiter and job-post information collected by the scraper.

| Column | Description |
|---|---|
| `recruiter_name` | Recruiter name |
| `recruiter_email` | Email extracted from the post |
| `role` | Candidate role being targeted |
| `post_url` | LinkedIn post or update URL |
| `job_description` | Raw post text |
| `email_sent_status` | `pending`, `sent`, `failed`, or `mismatched_role` |
| `timestamp` | Scrape timestamp |

### `data/email_sent_history.csv`

Tracks outreach and follow-up activity. Recruiter email is the de-duplication key in the specification.

| Column | Description |
|---|---|
| `recruiter_name` | Recruiter name |
| `recruiter_email` | Recruiter email |
| `role` | Role applied for |
| `post_url` | Source post URL |
| `candidate` | Candidate name |
| `email_sent_status` | Communication status |
| `timestamp` | Original send timestamp |
| `subject` | Email subject |
| `message_id` | Original SMTP Message-ID |
| `followup_count` | Number of follow-ups |
| `last_followup_at` | Most recent follow-up timestamp |
| `replied` | `0` for no reply, `1` for reply detected |

CSV header templates are included in `data/`.

## Planned modules

| Module | Responsibility |
|---|---|
| `main.py` | CLI, setup validation, orchestration, batch execution |
| `client_config.py` | Candidate profiles, target roles, exclusions, resume paths |
| `linkedin_login.py` | Interactive browser login and session setup |
| `linkedin_scraper.py` | Search posts, extract emails and links, apply filters |
| `resume_customizer.py` | Parse and tailor DOCX/PDF resume content |
| `gmail_sender.py` | Compose and send personalized email with attachments |
| `followup_sender.py` | Send eligible follow-ups in the original email thread |
| `imap_reply_detector.py` | Detect recruiter replies and update CSV records |
| `analytics.py` | Summarize outreach and export an HTML report |
| `lock_util.py` | Coordinate Word COM document conversions |

## Suggested development sequence

1. Implement CSV loading, schema validation, and data de-duplication.
2. Build candidate configuration and the CLI.
3. Implement LinkedIn authentication and recruiter discovery, subject to platform rules.
4. Add filtering and a manual review/approval step.
5. Implement resume parsing and AI-assisted tailoring.
6. Add Gmail sending in **test mode** before any live sending.
7. Add reply synchronization and threaded follow-ups.
8. Build analytics and test the complete workflow with controlled test accounts.

## Responsible use and safety

- Use the automation only for authorized accounts, candidate profiles, and legitimate recruiting communication.
- Review LinkedIn's current terms and applicable laws before automating access or collection. Do not attempt to bypass access controls, CAPTCHAs, rate limits, or other platform safeguards.
- Prefer official APIs or permitted data sources where available.
- Keep a human approval step before sending messages. Verify recipient, role, message content, and attachment.
- Set conservative sending limits and respect provider policies, unsubscribe requests, and applicable anti-spam/privacy requirements.
- Never store account passwords or API keys in the repository. Use `.env` locally and rotate any secret that is accidentally exposed.
- Treat resumes, contact details, and email content as personal data. Restrict access, minimize retention, and obtain appropriate consent.
- Do not send AI-generated claims that are not supported by the candidate's actual experience.

## Configuration notes from the specification

- The documented LinkedIn search concept targets recent posts and US-based C2C roles, with role-specific exclusions.
- Gmail SMTP is documented with STARTTLS on port `587` and an SSL fallback on port `465`.
- Gmail IMAP is documented over SSL on port `993`.
- The follow-up workflow in the specification uses a default eligibility interval of seven days and threads messages using the original `Message-ID`.
- The AI resume customizer is described with Gemini as primary and Groq/OpenRouter as fallback providers.

These are design notes, not guarantees that external services will permit or support a particular automation workflow.

## Testing checklist

- [ ] Validate required configuration without printing secrets.
- [ ] Test CSV schema creation and migration.
- [ ] Test filtering against representative positive and negative examples.
- [ ] Confirm duplicate prevention per candidate and recruiter.
- [ ] Test resume parsing on different DOCX/PDF layouts.
- [ ] Verify AI output does not invent qualifications.
- [ ] Test email composition and attachment handling using a controlled mailbox.
- [ ] Verify follow-up thread headers.
- [ ] Test reply matching and analytics totals.
- [ ] Confirm logs do not expose credentials or sensitive personal data.

## Contributing

1. Fork the repository.
2. Create a feature branch: `git checkout -b feature/your-feature`.
3. Make focused changes and add tests.
4. Run the tests and review security implications.
5. Open a pull request describing the change.

## License

Choose and add a license before distributing this project. If you are unsure, review the implications of common open-source licenses before selecting one.
