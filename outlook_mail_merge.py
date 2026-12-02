import csv
import html
import os
import re
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import win32com.client as win32


def get_field(row, name):
    """Safely read a CSV cell. Short rows give None, so never call .strip() on it directly."""
    return (row.get(name) or "").strip()


def read_csv_rows(csv_path):
    """Reads the CSV and returns (headers, rows). Tries UTF-8 first, then Windows-1252 (Excel's default)."""
    last_error = None
    for encoding in ("utf-8-sig", "cp1252"):
        try:
            # newline='' is required by the csv module so line breaks inside quoted cells survive intact
            with open(csv_path, mode="r", encoding=encoding, newline="") as f:
                reader = csv.DictReader(f)
                headers = [h.strip() for h in reader.fieldnames] if reader.fieldnames else []
                # Use the stripped headers for the rows too, otherwise " Email" validates but row.get('Email') is empty
                reader.fieldnames = headers
                rows = list(reader)
            return headers, rows
        except UnicodeDecodeError as e:
            last_error = e
    raise last_error


def build_html_body(body_text, existing_html):
    """Inserts the message body above whatever Outlook already put in the new message (the default signature)."""
    text = body_text.replace("\r\n", "\n").replace("\r", "\n")
    formatted = html.escape(text).replace("\n", "<br>")
    body_block = (
        '<div style="font-family: Calibri, Arial, sans-serif; font-size: 11pt; color: #000000;">'
        f"{formatted}"
        "</div><br>"
    )
    match = re.search(r"<body[^>]*>", existing_html or "", re.IGNORECASE)
    if match:
        return existing_html[:match.end()] + body_block + existing_html[match.end():]
    return body_block + (existing_html or "")


class ClassicOutlookMailMergeApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Classic Outlook Mail Merge Tool")
        self.root.geometry("680x580")
        self.root.minsize(600, 500)

        self.is_running = False

        self.rows = []
        self.total_rows = 0
        self.current_index = 0
        self.sent_count = 0
        self.fail_count = 0
        self.folder_path = ""
        self.outlook = None

        self.setup_ui()

    def setup_ui(self):
        frame_inputs = ttk.LabelFrame(self.root, text=" Configuration ", padding=10)
        frame_inputs.pack(fill="x", padx=15, pady=10)

        ttk.Label(frame_inputs, text="CSV File Path:").grid(row=0, column=0, sticky="w", pady=5)
        self.entry_csv = ttk.Entry(frame_inputs, width=50)
        self.entry_csv.grid(row=0, column=1, padx=5, pady=5, sticky="ew")
        ttk.Button(frame_inputs, text="Browse...", command=self.browse_csv).grid(row=0, column=2, padx=5, pady=5)

        ttk.Label(frame_inputs, text="Attachments Folder:").grid(row=1, column=0, sticky="w", pady=5)
        self.entry_folder = ttk.Entry(frame_inputs, width=50)
        self.entry_folder.grid(row=1, column=1, padx=5, pady=5, sticky="ew")
        ttk.Button(frame_inputs, text="Browse...", command=self.browse_folder).grid(row=1, column=2, padx=5, pady=5)

        frame_inputs.columnconfigure(1, weight=1)

        frame_actions = ttk.Frame(self.root, padding=5)
        frame_actions.pack(fill="x", padx=15)

        self.btn_run = ttk.Button(frame_actions, text="Start Mail Merge", command=self.start_process)
        self.btn_run.pack(side="left", pady=5)

        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(frame_actions, variable=self.progress_var, maximum=100)
        self.progress_bar.pack(side="right", fill="x", expand=True, padx=(15, 0))

        frame_log = ttk.LabelFrame(self.root, text=" Processing Log & Error Reports ", padding=10)
        frame_log.pack(fill="both", expand=True, padx=15, pady=10)

        self.log_area = scrolledtext.ScrolledText(frame_log, state='disabled', wrap='word', height=15)
        self.log_area.pack(fill="both", expand=True)

    def browse_csv(self):
        filename = filedialog.askopenfilename(filetypes=[("CSV Files", "*.csv"), ("All Files", "*.*")])
        if filename:
            self.entry_csv.delete(0, tk.END)
            self.entry_csv.insert(0, filename)

    def browse_folder(self):
        folder = filedialog.askdirectory()
        if folder:
            self.entry_folder.delete(0, tk.END)
            self.entry_folder.insert(0, folder)

    def log(self, message):
        self.log_area.config(state='normal')
        self.log_area.insert(tk.END, message + "\n")
        self.log_area.see(tk.END)
        self.log_area.config(state='disabled')

    def start_process(self):
        if self.is_running:
            return

        csv_path = self.entry_csv.get().strip()
        self.folder_path = self.entry_folder.get().strip()

        if not csv_path or not os.path.isfile(csv_path):
            messagebox.showerror("Error", "Please select a valid CSV file.")
            return
        if not self.folder_path or not os.path.isdir(self.folder_path):
            messagebox.showerror("Error", "Please select a valid Attachments Directory.")
            return

        self.is_running = True
        self.btn_run.config(state="disabled")
        self.progress_var.set(0)
        self.log_area.config(state='normal')
        self.log_area.delete(1.0, tk.END)
        self.log_area.config(state='disabled')

        self.log("Connecting to Microsoft Outlook...")
        try:
            self.outlook = win32.Dispatch('Outlook.Application')
        except Exception as e:
            self.log(f"CRITICAL ERROR: Failed to connect to Outlook.\nDetails: {e}")
            self.finish_process()
            return

        try:
            headers, self.rows = read_csv_rows(csv_path)
        except Exception as e:
            self.log(f"CSV READ ERROR: {e}")
            self.finish_process()
            return

        # Attachment, Cc, and Bcc are optional
        required_cols = {'Email', 'Subject', 'Body'}
        missing = required_cols - set(headers)
        if missing:
            self.log(f"CSV ERROR: Missing headers: {', '.join(sorted(missing))}")
            self.finish_process()
            return

        self.total_rows = len(self.rows)
        if self.total_rows == 0:
            self.log("WARNING: CSV file is empty.")
            self.finish_process()
            return

        self.log(f"Found {self.total_rows} entries in CSV. Starting process...\n" + "-" * 50)

        self.current_index = 0
        self.sent_count = 0
        self.fail_count = 0

        self.process_next_row()

    def process_next_row(self):
        if self.current_index >= self.total_rows:
            self.log("-" * 50)
            self.log(f"JOB FINISHED: {self.sent_count} successfully sent, {self.fail_count} failed out of {self.total_rows} total.")
            self.finish_process()
            return

        row = self.rows[self.current_index]
        display_row_num = self.current_index + 1

        try:
            self.process_row(row, display_row_num)
        except Exception as e:
            # Safety net: one bad row must never stop the whole job
            self.fail_count += 1
            self.log(f"[Row {display_row_num}] UNEXPECTED ERROR: {e}")
        finally:
            self.current_index += 1
            self.progress_var.set((self.current_index / self.total_rows) * 100)
            self.root.after(500, self.process_next_row)

    def process_row(self, row, display_row_num):
        recipient = get_field(row, 'Email')
        cc_recipient = get_field(row, 'Cc')
        bcc_recipient = get_field(row, 'Bcc')
        subject = re.sub(r"[\r\n]+", " ", get_field(row, 'Subject'))
        body = get_field(row, 'Body')
        attachment_field = get_field(row, 'Attachment')

        if not recipient:
            self.log(f"[Row {display_row_num}] ERROR: Missing recipient email address. Skipped.")
            self.fail_count += 1
            return

        attachments_to_add = []

        # Handle multiple attachments split by semicolon
        if attachment_field:
            attachment_files = [f.strip() for f in attachment_field.split(';') if f.strip()]
            for att_file in attachment_files:
                if os.path.isabs(att_file):
                    full_attachment_path = att_file
                else:
                    full_attachment_path = os.path.join(self.folder_path, att_file)

                if not os.path.isfile(full_attachment_path):
                    self.log(f"[Row {display_row_num}] ATTACHMENT ERROR: File not found at '{full_attachment_path}'. Aborted.")
                    self.fail_count += 1
                    return
                attachments_to_add.append(full_attachment_path)

        try:
            mail = self.outlook.CreateItem(0)

            # Accessing the inspector makes Outlook insert the default signature (including its images)
            # into the new message, so it renders correctly for recipients.
            try:
                _ = mail.GetInspector
            except Exception:
                pass

            mail.To = recipient
            if cc_recipient:
                mail.Cc = cc_recipient
            if bcc_recipient:
                mail.Bcc = bcc_recipient
            mail.Subject = subject

            mail.HTMLBody = build_html_body(body, mail.HTMLBody)

            for abs_path in attachments_to_add:
                mail.Attachments.Add(os.path.abspath(abs_path))

            mail.Send()
            self.sent_count += 1
            self.log(f"[Row {display_row_num}] SUCCESS: Email sent to {recipient}")

        except Exception as e:
            self.fail_count += 1
            self.log(f"[Row {display_row_num}] OUTLOOK SEND ERROR for {recipient}: {e}")

    def finish_process(self):
        self.is_running = False
        self.outlook = None
        self.btn_run.config(state="normal")


if __name__ == "__main__":
    root = tk.Tk()
    app = ClassicOutlookMailMergeApp(root)
    root.mainloop()
