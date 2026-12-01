# WorkDesk · HR Portal

An HR operations portal with four modules:

| Module | What it does |
|---|---|
| **Automations** | Monthly triggers that send a template to a saved recipient list, with automatic follow-ups while an action is pending, and a send-slot calendar that flags clashes and suggests free slots. |
| **Mailer & Meetings** | Upload a CSV/Excel of cases, pick a template, and send or schedule Outlook mails or meeting invites. To/CC come from variables such as `{EmpEmail}`, `{DMEmail}`, `{SPOCEmail}`. Recipient lists can be saved for reuse, follow-ups scheduled, and upcoming mails edited, cancelled or sent now from a pop-up. |
| **Newsletter Studio** | Upload a ZIP of mails, PDFs, Word/Excel files, notes and yearly figures, or fill the prescribed input sheet or form. It builds a newsletter in a chosen template, compares one period with another, writes an analysis, and can be rewritten with a prompt (Claude). |
| **Team Tracker** | Shared task board for two people: assign work, due-time countdowns, nudges, checklist, updates, work timer, and a task pop-up for every action. |
| **Admin** | Template library (upload/edit mail, meeting and newsletter templates), variable dictionary, and a CSV check that maps columns, shows template readiness and lists pending actions by status. |

## Repository layout

```
mock/             Clickable UI mock (single HTML file, sample data, nothing is sent)
desktop-mailer/   Working Python mailer for Windows + Outlook (Tkinter UI and CLI)
excel-macro/      VBA macro alternative to the Python mailer (no install needed)
samples/          Sample CSVs, newsletter input template (.xlsx/.csv) and a sample newsletter ZIP
docs/SPEC.md      Functional spec and data model, taken from the mock, for the build
```

## Try the mock

Open `mock/index.html` in a browser, or use the GitHub Pages site once Pages is enabled
(Settings → Pages → Deploy from a branch → `main` / root). The prompt-based newsletter editing
works only when the mock is opened inside Claude; everything else works in any browser.

## Run the desktop mailer (Windows)

```
pip install pywin32 openpyxl
cd desktop-mailer
python mailer_app.py                                    # UI
python csv_mailer.py ../samples/sample_mail_list.csv --dry-run   # CLI preview
```

It sends through the Outlook already signed in on the machine. See `docs/SPEC.md` for what the
production build should add (templates from Admin, To/CC variables, status filters, shared tracker).
