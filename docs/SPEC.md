# WorkDesk – functional spec (from the mock)

## Requirements traceability (HR brief)

| # | Requirement | Where in the mock |
|---|---|---|
| 1a | Automated monthly triggers, help understand send slots | Automations: monthly rules (first/last working day, a date, Nth weekday, weekend shift), next runs, Run now / Due now, send-slot calendar with clash, weekend and best-slot advice; dashboard "Monthly automations" panel |
| 1b | Shared with 2 employees | Shared workspace (artifact `db`): tasks, mailers, lists, automations, templates, activity sync live between Aashriha and Revati; "Viewing as" per person; status chip in the top bar |
| 1c | Make changes and alter as required | Edit automations, templates (Admin), recipient lists, scheduled mails, tasks |
| 2a | Dedicated / fixed newsletter format | Built-in layouts + uploaded HTML formats in Admin |
| 2b | Input details in a prescribed format and generate | Prescribed input sheet (Section, Title, Details) as Excel/CSV, Word with Section:/Title: lines, ZIP, PDF, mail, or the built-in form; figures sheet for comparisons |
| 2c | Make changes as required | Edit any story, sections/measures/period options, prompt-based rewrite with versions |
| 3a | Trigger mails from content + To list without manual entry | Saved recipient lists + templates with To/CC variables; Mailer or Automations send directly |
| 3b | Follow-up mails | Follow-up option in Mailer, follow-up rules in Automations (every N days, up to 3, only while Status is pending), Send follow-up from any sent mail |
| 3c | Understand the data and make changes when required | Admin CSV check (mapping, readiness, pending actions), per-row skip reasons, edit scheduled mails (subject, body, time), cancel / send now |


This spec describes what `mock/index.html` demonstrates, so the real build can start from it.
In the mock all state lives in the browser (localStorage); the build needs a shared backend.

## 1. Users and roles
- Two HR users today (Aashriha, Revati); design for N users.
- Every task, nudge, template change and mail run records *who* did it.

## 2. Variables (Admin → Variables)
Standard variables, referenced in templates as `{Name}`:

| Variable | Meaning |
|---|---|
| EmpName, EmpID, EmpEmail | Employee |
| DMName, DMEmail | Delivery manager |
| SPOCName, SPOCEmail | SPOC |
| Status | Case status (e.g. Pending, On hold, Completed) |
| ActionPending | Action pending from the person |
| DueDate | Due date of the action |
| CCEmail | Extra CC |
| SendTime | Optional per-row send time |

Custom variables can be added. CSV headers are matched automatically using synonyms
(e.g. "Employee Mail" → EmpEmail, "SPOC Mail" → SPOCEmail, "Pending Action" → ActionPending);
the user can override each mapping.

## 3. Templates (Admin → Templates)
```
Template {
  id, type: mail | meet | news, name,
  to:   "{EmpEmail}",                 // mail/meet: variable expression, ; separated
  cc:   "{DMEmail};{SPOCEmail}",
  when: "Pending, On hold",           // optional Status filter; other rows are skipped
  subject, body                       // body: plain text or HTML with {Variables}
}
```
- Upload formats: `.txt/.md` with header lines (`Type:`, `Name:`, `To:`, `CC:`, `When:`, `Subject:`) then
  the body; `.json` (one template or a list); `.html` with `{Stories}` = newsletter format.
- Newsletter format placeholders: `{Title} {Edition} {Period} {Intro} {Stories} {Comparison} {Closing} {Date}`.
- Templates from existing mails: upload an `.eml` (MIME multipart, quoted-printable/base64, encoded headers), paste a mail copied
  from Outlook (From/To/Cc/Subject lines), or pick any mail WorkDesk sent or scheduled. The person's values found in
  the recipient lists (emails, full and first names, action, due date, status, IDs) are replaced with `{Variables}`;
  matching is case-sensitive on word boundaries so ordinary words stay, and the change can be undone. Fixed
  addresses left in To/CC are flagged.
- Editor: variable chips, unknown-variable warning, live preview with a sample row, duplicate, delete,
  restore defaults.

## 4. Mailer & Meetings
- Input: CSV/Excel; columns mapped to variables (same mapping as Admin CSV check).
- Choose Mail or Meeting invite, template, Send now or Schedule (date/time), optional per-row SendTime,
  optional "open each in Outlook for review".
- Meeting options: duration (15–60 min), location (Teams / room / phone). To = required, CC = optional attendees.
- Per row: resolve To/CC; skip with a reason if no To address or Status not in the template's filter.
- Outbox / mailers list: Upcoming, Sent, All. Each item opens a pop-up with To, CC, time, subject, body;
  scheduled items can be cancelled or sent now.
```
OutboxItem { id, type, template, name, to, cc, subject, html, when, status: Scheduled|Invite|Sent|Review|Cancelled, dur?, loc? }
```

## 4b. Saved lists, follow-ups and automations
```
List { id, name, cols, rows, ts, by }
Automation { id, name, tpl, list, rule: first-work|last-work|day|nth, day, n, wd, time,
             fu: { on, days, tpl, max }, owner, active, lastRun }
OutboxItem += { fu (follow-up number), parent, auto (automation name), row (source row), edited }
```
- A run sends the template to every list row that passes the template's To/Status checks and schedules
  follow-ups at run + k × days (k = 1..max). Production must re-check Status before each follow-up and
  stop when the action is done or the person replied.
- Due detection: an active automation whose latest scheduled run is after `lastRun` shows "Due now".
  Production runs it from a scheduler (e.g. Spring `@Scheduled` / Quartz), not the browser.
- Send-slot calendar: runs, follow-ups and one-off scheduled mails per day; warns about two runs on one
  day, more than three sends on a day, and weekend sends; suggests free Tue–Thu mornings.

## 4c. Shared workspace
- The mock stores state in documents `ws/<key>` (tasks2, outbox, autos, lists, lib, feed2, stats2, vars)
  of the artifact database; each change is pushed and other viewers receive it live. Last writer wins
  per document. The colleague needs Contributor access to write.
- Production: a real backend with per-record writes, users from SSO, and notifications for nudges.

## 5. Newsletter Studio
- Sources: ZIP (folders allowed) or individual files: `.eml` (subject = headline), `.pdf`, `.docx`, `.xlsx`,
  `.txt/.md`, `.html`, and `.csv`; or the built-in form. Each story can be included, excluded or edited.
- Prescribed input: rows of `Section, Title, Details` (see `samples/newsletter_input_template.xlsx`);
  stories are grouped under their section in the newsletter.
- Figures: one CSV per year (`hr_metrics_2025.csv`, `Metric,Value`) or one CSV with a column per year,
  or a `Year` column.
- Options: template, newsletter colour, title, edition, reporting period (from/to dates), intro,
  closing note; sections multi-select (Intro, Stories, Key figures, Comparison table, Analysis, Closing);
  comparison on/off; compare-from and compare-to periods; measures multi-select.
- Comparison: change per measure (pts for % measures), lower-is-better for attrition/exits/time to hire
  etc., green/red direction, rule-based analysis (improved count, top gains, declines).
- Prompt edits: the AI may rewrite title, edition, intro, stories, analysis and closing only; it must
  never invent figures (figures always come from the data files). Each edit creates a version;
  any version can be restored.
- Output: inline-styled HTML (pastes into Outlook); production should also send it via the Mailer.

## 6. Team Tracker
```
Task { id, title, desc, owner, by, due, pri: Low|Normal|High, st: todo|doing|blocked|done,
       check: [{t, d}], notes: [{who, ts, t, sys}], nudges: [{from, ts, seen}],
       spent (ms), runAt?, archived? }
```
- Board: To do, In progress, Blocked, Done; drag to change status.
- Filters with counts: All, Assigned to me, Waiting on (other person), Due in 24h, Overdue, Nudges for me.
- Card shows title, owner/assigner, priority colour, live countdown (amber < 24h, red/pulsing < 1h,
  "Overdue by …"), checklist progress, update count, nudge bell.
- Task pop-up: edit title/details, status, reassign, due, priority; checklist; updates feed with automatic
  activity entries; work timer (start/stop, accumulates time); Nudge (other person's task), Mark done,
  Close (archive), Delete.
- Alerts: banner when nudged; toast when one of my tasks is due within an hour.

## 7. App shell
- Dashboard: greeting, quick actions, KPI tiles, mailer bar chart, newsletter preview card,
  tracker progress ring, upcoming mailers, reminders, activity feed, team panel.
- Appearance: Light / Dark / System, 12 accent colours + custom, Classic or Glass style,
  collapsible sidebar. Responsive down to 360px.

## 8. Suggested build
- Backend: Spring Boot (Java 21), PostgreSQL, scheduled jobs for deferred sends.
- Mail/meetings: Microsoft Graph (`Mail.Send`, `Calendars.ReadWrite`) with an Azure app registration
  approved by IT; or the Outlook desktop route for a single-user tool.
- Frontend: React (or keep the mock's HTML/CSS as the design reference).
- AI: Claude API for newsletter rewriting with the JSON contract above.
- Real-time: WebSocket or polling so nudges and task updates reach the other user.
