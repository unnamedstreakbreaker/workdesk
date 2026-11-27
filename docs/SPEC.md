# WorkDesk – functional spec (from the mock)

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

## 5. Newsletter Studio
- Sources: ZIP (folders allowed) or individual files: `.eml` (subject = headline), `.pdf`, `.txt/.md`,
  `.html`, and `.csv` figures. Each story can be included or excluded.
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
