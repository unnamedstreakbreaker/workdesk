"""
Mail Scheduler UI - pick a CSV/Excel file, pick a template, send now or schedule.

Needs csv_mailer.py in the same folder (reuses its file reading).
Setup (once):  pip install pywin32 openpyxl
Run:           python mailer_app.py

Templates are stored in templates.json next to this file.
Use {ColumnName} placeholders, e.g. {DMName}, {EmpName}, {EmpID}.
"""

import json
import re
import threading
import tkinter as tk
from datetime import datetime, timedelta
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from csv_mailer import fill, parse_time, read_rows

APP_DIR = Path(__file__).resolve().parent
TEMPLATES_FILE = APP_DIR / "templates.json"

DEFAULT_TEMPLATES = [
    {
        "name": "Employee details",
        "subject": "Employee details - {EmpName} ({EmpID})",
        "body": "Hi {DMName},<br><br>Please find the details below:<br>"
                "<b>Employee:</b> {EmpName}<br><b>Emp ID:</b> {EmpID}<br><br>Regards,<br>Sivamani",
    },
    {
        "name": "Reminder",
        "subject": "Reminder: action needed for {EmpName}",
        "body": "Hi {DMName},<br><br>This is a gentle reminder regarding {EmpName} ({EmpID}).<br>"
                "Please take the required action at the earliest.<br><br>Regards,<br>Sivamani",
    },
]


def load_templates() -> list[dict]:
    if TEMPLATES_FILE.exists():
        try:
            return json.loads(TEMPLATES_FILE.read_text(encoding="utf-8"))
        except (json.JSONDecodeError, OSError):
            pass
    save_templates(DEFAULT_TEMPLATES)
    return list(DEFAULT_TEMPLATES)


def save_templates(templates: list[dict]) -> None:
    TEMPLATES_FILE.write_text(json.dumps(templates, indent=2), encoding="utf-8")


class MailerApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Mail Scheduler")
        self.geometry("900x720")
        self.minsize(780, 620)
        self.rows: list[dict] = []
        self.templates = load_templates()
        self._build_ui()
        self._select_template(0)

    # ---------------- UI ----------------
    def _build_ui(self):
        pad = {"padx": 8, "pady": 4}

        # 1. File
        f1 = ttk.LabelFrame(self, text="1. Data file (CSV / Excel)")
        f1.pack(fill="x", **pad)
        self.file_var = tk.StringVar(value="No file selected")
        ttk.Button(f1, text="Choose file...", command=self.choose_file).pack(side="left", padx=6, pady=6)
        ttk.Label(f1, textvariable=self.file_var).pack(side="left", padx=6)

        self.tree = ttk.Treeview(self, show="headings", height=6)
        self.tree.pack(fill="x", padx=8)

        # 2. Template
        f2 = ttk.LabelFrame(self, text="2. Template")
        f2.pack(fill="both", expand=True, **pad)
        top = ttk.Frame(f2)
        top.pack(fill="x", padx=6, pady=4)
        ttk.Label(top, text="Template:").pack(side="left")
        self.tpl_combo = ttk.Combobox(top, state="readonly", width=35,
                                      values=[t["name"] for t in self.templates])
        self.tpl_combo.pack(side="left", padx=6)
        self.tpl_combo.bind("<<ComboboxSelected>>", lambda e: self._select_template(self.tpl_combo.current()))
        ttk.Button(top, text="Save", command=self.save_template).pack(side="left", padx=2)
        ttk.Button(top, text="Save as new...", command=self.save_template_as).pack(side="left", padx=2)
        ttk.Button(top, text="Delete", command=self.delete_template).pack(side="left", padx=2)

        ttk.Label(f2, text="Subject:").pack(anchor="w", padx=6)
        self.subject_var = tk.StringVar()
        ttk.Entry(f2, textvariable=self.subject_var).pack(fill="x", padx=6)
        ttk.Label(f2, text="Body (HTML allowed, use {ColumnName} placeholders):").pack(anchor="w", padx=6, pady=(4, 0))
        self.body_text = tk.Text(f2, height=7, wrap="word")
        self.body_text.pack(fill="both", expand=True, padx=6, pady=(0, 6))
        self.placeholder_var = tk.StringVar(value="Columns: (choose a file)")
        ttk.Label(f2, textvariable=self.placeholder_var, foreground="gray").pack(anchor="w", padx=6, pady=(0, 4))

        # 3. Schedule
        f3 = ttk.LabelFrame(self, text="3. When to send")
        f3.pack(fill="x", **pad)
        self.when_var = tk.StringVar(value="now")
        ttk.Radiobutton(f3, text="Send now", variable=self.when_var, value="now").grid(row=0, column=0, sticky="w", padx=6)
        ttk.Radiobutton(f3, text="Schedule at", variable=self.when_var, value="later").grid(row=0, column=1, sticky="w")
        later = datetime.now() + timedelta(hours=1)
        self.date_var = tk.StringVar(value=later.strftime("%Y-%m-%d"))
        self.hour_var = tk.StringVar(value=later.strftime("%H"))
        self.min_var = tk.StringVar(value="00")
        ttk.Entry(f3, textvariable=self.date_var, width=11).grid(row=0, column=2, padx=4)
        ttk.Spinbox(f3, from_=0, to=23, textvariable=self.hour_var, width=3, format="%02.0f").grid(row=0, column=3)
        ttk.Label(f3, text=":").grid(row=0, column=4)
        ttk.Spinbox(f3, from_=0, to=59, increment=5, textvariable=self.min_var, width=3, format="%02.0f").grid(row=0, column=5)
        ttk.Label(f3, text="(YYYY-MM-DD  HH:MM)", foreground="gray").grid(row=0, column=6, padx=6)
        self.use_col_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(f3, text="If a row has its own SendTime column value, use that instead",
                        variable=self.use_col_var).grid(row=1, column=0, columnspan=7, sticky="w", padx=6)
        self.review_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(f3, text="Open each mail in Outlook for review (I click Send myself)",
                        variable=self.review_var).grid(row=2, column=0, columnspan=7, sticky="w", padx=6, pady=(0, 4))

        # Actions
        f4 = ttk.Frame(self)
        f4.pack(fill="x", **pad)
        ttk.Button(f4, text="Preview first mail", command=self.preview).pack(side="left")
        self.send_btn = ttk.Button(f4, text="Send / Schedule", command=self.send_all)
        self.send_btn.pack(side="right")

        # Log
        self.log = tk.Text(self, height=8, state="disabled", background="#f6f6f6")
        self.log.pack(fill="both", expand=False, padx=8, pady=(0, 8))

    # ---------------- helpers ----------------
    def write_log(self, msg: str):
        def _do():
            self.log.configure(state="normal")
            self.log.insert("end", msg + "\n")
            self.log.see("end")
            self.log.configure(state="disabled")
        self.after(0, _do)

    def _current_body(self) -> str:
        return self.body_text.get("1.0", "end").rstrip("\n")

    def _select_template(self, idx: int):
        if not self.templates or idx < 0:
            return
        t = self.templates[idx]
        self.tpl_combo.current(idx)
        self.subject_var.set(t["subject"])
        self.body_text.delete("1.0", "end")
        self.body_text.insert("1.0", t["body"])

    def _refresh_combo(self, select: int):
        self.tpl_combo["values"] = [t["name"] for t in self.templates]
        self._select_template(select)

    # ---------------- templates ----------------
    def save_template(self):
        idx = self.tpl_combo.current()
        if idx < 0:
            return self.save_template_as()
        self.templates[idx]["subject"] = self.subject_var.get()
        self.templates[idx]["body"] = self._current_body()
        save_templates(self.templates)
        self.write_log(f"Template '{self.templates[idx]['name']}' saved.")

    def save_template_as(self):
        win = tk.Toplevel(self)
        win.title("New template name")
        name_var = tk.StringVar()
        ttk.Entry(win, textvariable=name_var, width=40).pack(padx=10, pady=10)

        def ok():
            name = name_var.get().strip()
            if not name:
                return
            self.templates.append({"name": name, "subject": self.subject_var.get(), "body": self._current_body()})
            save_templates(self.templates)
            self._refresh_combo(len(self.templates) - 1)
            self.write_log(f"Template '{name}' created.")
            win.destroy()

        ttk.Button(win, text="Save", command=ok).pack(pady=(0, 10))
        win.grab_set()

    def delete_template(self):
        idx = self.tpl_combo.current()
        if idx < 0 or len(self.templates) <= 1:
            return messagebox.showinfo("Delete", "Keep at least one template.")
        if messagebox.askyesno("Delete", f"Delete template '{self.templates[idx]['name']}'?"):
            self.templates.pop(idx)
            save_templates(self.templates)
            self._refresh_combo(0)

    # ---------------- file ----------------
    def choose_file(self):
        path = filedialog.askopenfilename(filetypes=[("CSV / Excel", "*.csv *.xlsx *.xlsm"), ("All files", "*.*")])
        if not path:
            return
        try:
            rows = read_rows(Path(path))
        except Exception as e:
            return messagebox.showerror("Could not read file", str(e))
        if not rows or "dmemail" not in rows[0]:
            return messagebox.showerror("Missing column", "The file needs a 'DMEmail' column.")
        self.rows = rows
        self.file_var.set(f"{Path(path).name}  -  {len(rows)} rows")
        cols = list(rows[0].keys())
        self.tree["columns"] = cols
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=120, stretch=True)
        self.tree.delete(*self.tree.get_children())
        for r in rows[:50]:
            self.tree.insert("", "end", values=[r.get(c, "") for c in cols])
        self.placeholder_var.set("Columns you can use: " + "  ".join("{" + c + "}" for c in cols))
        self.write_log(f"Loaded {len(rows)} rows from {path}")

    # ---------------- schedule ----------------
    def _global_time(self) -> datetime | None:
        if self.when_var.get() == "now":
            return None
        t = datetime.strptime(f"{self.date_var.get().strip()} {int(self.hour_var.get()):02d}:{int(self.min_var.get()):02d}",
                              "%Y-%m-%d %H:%M")
        if t <= datetime.now():
            raise ValueError("Scheduled time is in the past.")
        return t

    def _row_time(self, row: dict, global_t: datetime | None) -> datetime | None:
        if self.use_col_var.get() and row.get("sendtime"):
            t = parse_time(row["sendtime"])
            return t if t and t > datetime.now() else None
        return global_t

    def _unknown_placeholders(self) -> set[str]:
        used = set(re.findall(r"\{(\w+)\}", self.subject_var.get() + self._current_body()))
        return {p for p in used if p.lower() not in self.rows[0]} if self.rows else set()

    # ---------------- actions ----------------
    def preview(self):
        if not self.rows:
            return messagebox.showinfo("Preview", "Choose a data file first.")
        r = self.rows[0]
        try:
            when = self._row_time(r, self._global_time())
        except ValueError as e:
            return messagebox.showerror("Schedule", str(e))
        body = re.sub(r"<br\s*/?>", "\n", fill(self._current_body(), r))
        body = re.sub(r"<[^>]+>", "", body)
        when_txt = f"{when:%Y-%m-%d %H:%M}" if when else "now"
        msg = f"To: {r.get('dmemail')}\nCC: {r.get('ccemail', '') or '-'}\nWhen: {when_txt}"
        msg += f"\n\nSubject: {fill(self.subject_var.get(), r)}\n\n{body}"
        unknown = self._unknown_placeholders()
        if unknown:
            msg += "\n\nWARNING - not in file: " + ", ".join("{" + u + "}" for u in unknown)
        messagebox.showinfo("Preview (row 1)", msg)

    def send_all(self):
        if not self.rows:
            return messagebox.showinfo("Send", "Choose a data file first.")
        try:
            global_t = self._global_time()
        except ValueError as e:
            return messagebox.showerror("Schedule", str(e))
        unknown = self._unknown_placeholders()
        if unknown and not messagebox.askyesno(
                "Unknown placeholders",
                "These placeholders aren't columns in your file and will stay as-is:\n"
                + ", ".join("{" + u + "}" for u in unknown) + "\n\nContinue?"):
            return
        when_txt = f"scheduled for {global_t:%Y-%m-%d %H:%M}" if global_t else "sent now"
        action = "opened for review" if self.review_var.get() else when_txt
        if not messagebox.askyesno("Confirm", f"{len(self.rows)} mails will be {action}.\nContinue?"):
            return
        self.send_btn.configure(state="disabled")
        subject, body, review = self.subject_var.get(), self._current_body(), self.review_var.get()
        threading.Thread(target=self._worker, args=(subject, body, global_t, review), daemon=True).start()

    def _worker(self, subject, body, global_t, review):
        try:
            import pythoncom
            import win32com.client
            pythoncom.CoInitialize()
            outlook = win32com.client.Dispatch("Outlook.Application")
        except Exception as e:
            self.write_log(f"Could not start Outlook: {e}")
            self.after(0, lambda: self.send_btn.configure(state="normal"))
            return

        now_n = sched_n = skip_n = fail_n = 0
        for i, row in enumerate(self.rows, start=2):
            to_addr = row.get("dmemail", "")
            if not to_addr:
                skip_n += 1
                self.write_log(f"Row {i}: skipped (no DMEmail)")
                continue
            try:
                when = self._row_time(row, global_t)
                mail = outlook.CreateItem(0)
                mail.To = to_addr
                if row.get("ccemail"):
                    mail.CC = row["ccemail"]
                mail.Subject = fill(subject, row)
                mail.HTMLBody = fill(body, row)
                if when:
                    mail.DeferredDeliveryTime = when
                mail.Display() if review else mail.Send()
                if when:
                    sched_n += 1
                    self.write_log(f"Row {i}: {to_addr} -> scheduled {when:%Y-%m-%d %H:%M}")
                else:
                    now_n += 1
                    self.write_log(f"Row {i}: {to_addr} -> {'opened' if review else 'sent'}")
            except Exception as e:
                fail_n += 1
                self.write_log(f"Row {i}: FAILED - {e}")

        self.write_log(f"Done. Now: {now_n}  Scheduled: {sched_n}  Skipped: {skip_n}  Failed: {fail_n}")
        self.after(0, lambda: self.send_btn.configure(state="normal"))


if __name__ == "__main__":
    MailerApp().mainloop()
