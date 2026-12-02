import csv
import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import win32com.client as win32

def get_default_signature_html():
    """Reads the default/newest Outlook HTML signature directly from the Windows Signatures directory."""
    sig_dir = os.path.join(os.environ.get('APPDATA', ''), 'Microsoft', 'Signatures')
    if not os.path.exists(sig_dir):
        return ""
    
    htm_files = [os.path.join(sig_dir, f) for f in os.listdir(sig_dir) if f.lower().endswith('.htm')]
    if not htm_files:
        return ""
    
    latest_sig_path = max(htm_files, key=os.path.getmtime)
    sig_folder_name = os.path.splitext(os.path.basename(latest_sig_path))[0] + "_files"
    
    try:
        with open(latest_sig_path, 'r', encoding='utf-8', errors='ignore') as f:
            html_content = f.read()
        
        abs_sig_folder = os.path.join(sig_dir, sig_folder_name).replace("\\", "/")
        html_content = html_content.replace(f'"{sig_folder_name}/', f'"file:///{abs_sig_folder}/')
        html_content = html_content.replace(f"'{sig_folder_name}/", f"'file:///{abs_sig_folder}/")
        return html_content
    except Exception:
        return ""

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
        self.signature_html = ""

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

        self.log("Loading default Outlook signature...")
        self.signature_html = get_default_signature_html()
        if self.signature_html:
            self.log("Signature loaded successfully.")
        else:
            self.log("Notice: No default HTML signature found. Sending without signature.")

        self.log("Connecting to Microsoft Outlook...")
        try:
            self.outlook = win32.Dispatch('Outlook.Application')
        except Exception as e:
            self.log(f"CRITICAL ERROR: Failed to connect to Outlook.\nDetails: {e}")
            self.finish_process()
            return

        try:
            with open(csv_path, mode='r', encoding='utf-8-sig') as f:
                reader = csv.DictReader(f)
                headers = [h.strip() for h in reader.fieldnames] if reader.fieldnames else []
                
                # Attachment, Cc, and Bcc are no longer strictly required
                required_cols = {'Email', 'Subject', 'Body'}
                if required_cols - set(headers):
                    self.log(f"CSV ERROR: Missing headers: {', '.join(required_cols - set(headers))}")
                    self.finish_process()
                    return
                self.rows = list(reader)
        except Exception as e:
            self.log(f"CSV READ ERROR: {e}")
            self.finish_process()
            return

        self.total_rows = len(self.rows)
        if self.total_rows == 0:
            self.log("WARNING: CSV file is empty.")
            self.finish_process()
            return

        self.log(f"Found {self.total_rows} entries in CSV. Starting process...\n" + "-"*50)
        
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
        
        recipient = row.get('Email', '').strip()
        cc_recipient = row.get('Cc', '').strip()
        bcc_recipient = row.get('Bcc', '').strip()
        subject = row.get('Subject', '').strip()
        body = row.get('Body', '').strip()
        attachment_field = row.get('Attachment', '').strip()

        if not recipient:
            self.log(f"[Row {display_row_num}] ERROR: Missing recipient email address. Skipped.")
            self.fail_count += 1
        else:
            attachment_valid = True
            attachments_to_add = []
            
            # Handle multiple attachments split by semicolon
            if attachment_field:
                attachment_files = [f.strip() for f in attachment_field.split(';') if f.strip()]
                for att_file in attachment_files:
                    if os.path.isabs(att_file):
                        full_attachment_path = att_file
                    else:
                        full_attachment_path = os.path.join(self.folder_path, att_file)

                    if not os.path.exists(full_attachment_path):
                        self.log(f"[Row {display_row_num}] ATTACHMENT ERROR: File not found at '{full_attachment_path}'. Aborted.")
                        self.fail_count += 1
                        attachment_valid = False
                        break  # Stop checking if one attachment fails
                    else:
                        attachments_to_add.append(full_attachment_path)

            if attachment_valid:
                try:
                    mail = self.outlook.CreateItem(0)
                    mail.To = recipient
                    if cc_recipient:
                        mail.Cc = cc_recipient
                    if bcc_recipient:
                        mail.Bcc = bcc_recipient
                    mail.Subject = subject

                    formatted_body_html = body.replace("\n", "<br>")

                    mail.HTMLBody = f"""
                    <div style="font-family: Calibri, Arial, sans-serif; font-size: 11pt; color: #000000;">
                        {formatted_body_html}
                    </div>
                    <br><br>
                    {self.signature_html}
                    """

                    # Add all verified attachments
                    for abs_path in attachments_to_add:
                        mail.Attachments.Add(os.path.abspath(abs_path))

                    mail.Send()
                    self.sent_count += 1
                    self.log(f"[Row {display_row_num}] SUCCESS: Email sent to {recipient}")

                except Exception as e:
                    self.fail_count += 1
                    self.log(f"[Row {display_row_num}] OUTLOOK SEND ERROR for {recipient}: {e}")

        self.current_index += 1
        self.progress_var.set((self.current_index / self.total_rows) * 100)
        self.root.after(500, self.process_next_row)

    def finish_process(self):
        self.is_running = False
        self.outlook = None
        self.btn_run.config(state="normal")

if __name__ == "__main__":
    root = tk.Tk()
    app = ClassicOutlookMailMergeApp(root)
    root.mainloop()
