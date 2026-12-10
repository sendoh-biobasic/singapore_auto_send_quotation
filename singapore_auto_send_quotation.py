import os
import re
import calendar
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd
import openpyxl

# 尝试导入 win32com 用于 Outlook 自动发信（支持直接发送或静默保存到草稿箱）
try:
    import win32com.client
    HAS_OUTLOOK = True
except ImportError:
    HAS_OUTLOOK = False


class BillingEmailAutomatorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Monthly & Blanket/Prepaid Email Automator")
        self.root.geometry("1220x780")

        self.summary_path = tk.StringVar()
        self.db_path = tk.StringVar()
        self.qt_folder = tk.StringVar()
        self.usage_folder = tk.StringVar()
        self.selected_sheet = tk.StringVar()
        self.account_type = tk.StringVar(value="Monthly")
        self.send_mode = tk.StringVar(value="draft")  # draft: 保存到Outlook草稿箱; send: 直接发送

        self.matched_records = []
        self._build_ui()

    def _build_ui(self):
        # 顶部文件选择区
        file_frame = ttk.LabelFrame(self.root, text="1. File & Directory Settings", padding=10)
        file_frame.pack(fill="x", padx=10, pady=6)

        # Summary Excel
        ttk.Label(file_frame, text="Account Summary Excel:").grid(row=0, column=0, sticky="w", pady=3)
        ttk.Entry(file_frame, textvariable=self.summary_path, width=82).grid(row=0, column=1, padx=5, pady=3)
        ttk.Button(file_frame, text="Browse...", command=self.load_summary_excel).grid(row=0, column=2, pady=3)

        # Database Excel
        ttk.Label(file_frame, text="Customer Database Excel:").grid(row=1, column=0, sticky="w", pady=3)
        ttk.Entry(file_frame, textvariable=self.db_path, width=82).grid(row=1, column=1, padx=5, pady=3)
        ttk.Button(file_frame, text="Browse...", command=self.load_db_excel).grid(row=1, column=2, pady=3)

        # Quotation 文件夹（Blanket 与 Prepaid 共用同一文件夹）
        ttk.Label(file_frame, text="Quotation Folder:").grid(row=2, column=0, sticky="w", pady=3)
        ttk.Entry(file_frame, textvariable=self.qt_folder, width=82).grid(row=2, column=1, padx=5, pady=3)
        ttk.Button(file_frame, text="Select Folder...", command=self.select_qt_folder).grid(row=2, column=2, pady=3)

        # Usage Excel 文件夹
        ttk.Label(file_frame, text="Usage Folder:").grid(row=3, column=0, sticky="w", pady=3)
        ttk.Entry(file_frame, textvariable=self.usage_folder, width=82).grid(row=3, column=1, padx=5, pady=3)
        ttk.Button(file_frame, text="Select Folder...", command=self.select_usage_folder).grid(row=3, column=2, pady=3)

        # 参数选择区
        opt_frame = ttk.LabelFrame(self.root, text="2. Matching Parameters & Sending Mode", padding=10)
        opt_frame.pack(fill="x", padx=10, pady=6)

        ttk.Label(opt_frame, text="Summary Sheet:").pack(side="left", padx=(0, 5))
        self.sheet_combo = ttk.Combobox(opt_frame, textvariable=self.selected_sheet, state="readonly", width=16)
        self.sheet_combo.pack(side="left", padx=(0, 18))

        ttk.Label(opt_frame, text="Account Type:").pack(side="left", padx=(0, 5))
        ttk.Radiobutton(opt_frame, text="Monthly (Col A)", variable=self.account_type, value="Monthly").pack(side="left", padx=4)
        ttk.Radiobutton(opt_frame, text="Blanket (Col G)", variable=self.account_type, value="Blanket").pack(side="left", padx=4)
        ttk.Radiobutton(opt_frame, text="Prepaid (Col M)", variable=self.account_type, value="Prepaid").pack(side="left", padx=(4, 18))

        ttk.Label(opt_frame, text="Outlook Mode:").pack(side="left", padx=(0, 5))
        ttk.Radiobutton(opt_frame, text="Save to Drafts", variable=self.send_mode, value="draft").pack(side="left", padx=4)
        ttk.Radiobutton(opt_frame, text="Send Directly", variable=self.send_mode, value="send").pack(side="left", padx=(4, 15))

        ttk.Button(opt_frame, text="Scan & Match", command=self.process_matching).pack(side="right", padx=5)

        # 中间预览表格
        table_frame = ttk.LabelFrame(self.root, text="3. Matching Results Preview (Double-click a row to preview email body)", padding=10)
        table_frame.pack(fill="both", expand=True, padx=10, pady=6)

        columns = ("bbap", "qt_num", "month_year", "contact", "email", "sales", "attachment", "usage_attachment", "status")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=12)
        headers = {
            "bbap": ("BBAP ID", 95),
            "qt_num": ("Quotation No.", 135),
            "month_year": ("Month Year", 125),
            "contact": ("Contact Person", 150),
            "email": ("Email", 200),
            "sales": ("Sales", 85),
            "attachment": ("QT Attachments", 200),
            "usage_attachment": ("Usage Attachment", 180),
            "status": ("Status", 115),
        }
        for col, (text, width) in headers.items():
            self.tree.heading(col, text=text)
            self.tree.column(col, width=width, anchor="w")

        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        self.tree.bind("<Double-1>", self.preview_selected_email)

        # 底部操作与日志区
        bottom_frame = ttk.Frame(self.root, padding=(10, 4, 10, 10))
        bottom_frame.pack(fill="x")

        self.send_btn = ttk.Button(bottom_frame, text="Process Outlook Emails", command=self.send_all_emails, state="disabled")
        self.send_btn.pack(side="right", padx=5)

        self.log_box = scrolledtext.ScrolledText(self.root, height=8, state="disabled", font=("Consolas", 9))
        self.log_box.pack(fill="x", padx=10, pady=(0, 10))

    def log(self, msg):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", msg + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def load_summary_excel(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if not path:
            return
        try:
            xls = pd.ExcelFile(path)
            sheets = xls.sheet_names
            self.summary_path.set(path)
            self.sheet_combo["values"] = sheets
            if sheets:
                self.selected_sheet.set(sheets[0])
            self.log(f"[Summary Loaded] {os.path.basename(path)} ({len(sheets)} sheets found: {', '.join(sheets)}).")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to read Summary Excel:\n{e}")

    def load_db_excel(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if not path:
            return
        try:
            xls = pd.ExcelFile(path)
            self.db_path.set(path)
            self.log(f"[Database Loaded] {os.path.basename(path)} (Sheets: {', '.join(xls.sheet_names)}).")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to read Customer Database Excel:\n{e}")

    def select_qt_folder(self):
        folder = filedialog.askdirectory()
        if folder:
            self.qt_folder.set(folder)
            self.log(f"[Quotation Folder Selected] {folder}")

    @staticmethod
    def parse_yymm(yymm_str):
        """将 '2611' 解析为 'November 2026'"""
        if len(yymm_str) == 4 and yymm_str.isdigit():
            yy = int(yymm_str[:2])
            mm = int(yymm_str[2:])
            if 1 <= mm <= 12:
                year_full = 2000 + yy
                month_name = calendar.month_name[mm]
                return f"{month_name} {year_full}"
        return yymm_str

    def scan_quotations(self, folder):
        """
        扫描文件夹内所有包含 [可选字母前缀]QT<3~4位数字>-<4位YYMM> 的报价文件，
        忽略 QT 前的英文字母（如 OQT411-2611.pdf、SQT411-2611.pdf、QT509-2612_v2.pdf），
        按数字编号（如 '411'）归类收集所有匹配文件。
        """
        qt_map = {}
        if not folder or not os.path.isdir(folder):
            return qt_map
        pattern = re.compile(r"^([A-Z]*QT(\d{3,4})-(\d{4}))", re.IGNORECASE)
        for fname in os.listdir(folder):
            fpath = os.path.join(folder, fname)
            if not os.path.isfile(fpath):
                continue
            stem, _ = os.path.splitext(fname)
            m = pattern.match(stem.strip())
            if m:
                qt_num = m.group(1).upper()
                digits = m.group(2)
                yymm = m.group(3)
                qt_map.setdefault(digits, []).append({
                    "qt_num": qt_num,
                    "digits": digits,
                    "yymm": yymm,
                    "filename": fname,
                    "path": fpath,
                })
        for digits in qt_map:
            qt_map[digits].sort(key=lambda x: x["filename"])
        return qt_map

    def select_usage_folder(self):
        folder = filedialog.askdirectory()
        if folder:
            self.usage_folder.set(folder)
            self.log(f"[Usage Folder Selected] {folder}")

    def scan_usage_files(self, folder):
        """
        扫描 Usage 文件夹内所有包含 BBAP-xxx / BBAP-xxxx / BBAP-xxxA 的 Excel 文件
        例如: 'November 2026 BBAP-055 Usage.xlsx' -> key 'BBAP-055'
              'November 2026 BBAP-679A Usage.xlsx' -> key 'BBAP-679A'
        """
        usage_map = {}
        if not folder or not os.path.isdir(folder):
            return usage_map
        pattern = re.compile(r"\b(BBAP-\d{3,4}[A-Z0-9]*)\b", re.IGNORECASE)
        for fname in os.listdir(folder):
            fpath = os.path.join(folder, fname)
            if not os.path.isfile(fpath):
                continue
            _, ext = os.path.splitext(fname)
            if ext.lower() not in (".xlsx", ".xls", ".xlsm"):
                continue
            m = pattern.search(fname)
            if m:
                bbap_key = m.group(1).upper()
                usage_map.setdefault(bbap_key, []).append({
                    "bbap": bbap_key,
                    "filename": fname,
                    "path": fpath,
                })
        return usage_map

    def load_database_map(self, db_path, acc_type):
        """
        读取 Customer Database Excel 对应 account_type 的 sheet（Monthly / Blanket / Prepaid）
        A列(0): BBAP, B列(1): Contact Person, E列(4): Email, F列(5): Sales
        """
        xl = pd.ExcelFile(db_path)
        sheet_names_lower = {s.strip().lower(): s for s in xl.sheet_names}
        target_key = acc_type.strip().lower()

        if target_key not in sheet_names_lower:
            raise ValueError(
                f"Sheet '{acc_type}' not found in Customer Database Excel. "
                f"Available sheets: {', '.join(xl.sheet_names)}"
            )

        target_sheet = sheet_names_lower[target_key]
        df = pd.read_excel(xl, sheet_name=target_sheet, header=None)
        db_map = {}
        for _, row in df.iterrows():
            bbap_val = str(row.iloc[0]).strip().upper() if pd.notna(row.iloc[0]) else ""
            if re.match(r"^BBAP-\d+", bbap_val):
                contact = str(row.iloc[1]).strip() if len(row) > 1 and pd.notna(row.iloc[1]) else ""
                email = str(row.iloc[4]).strip() if len(row) > 4 and pd.notna(row.iloc[4]) else ""
                sales = str(row.iloc[5]).strip() if len(row) > 5 and pd.notna(row.iloc[5]) else ""
                contact_clean = " / ".join([line.strip() for line in contact.splitlines() if line.strip()])
                db_map[bbap_val] = {
                    "contact": contact_clean,
                    "email": email,
                    "sales": sales,
                }
        return db_map, target_sheet

    def extract_summary_bbaps(self, summary_path, sheet_name, acc_type):
        """
        从 Summary Excel 指定月份 sheet 提取 BBAP 编号（自动兼容合并单元格与未合并单元格）：
        - Monthly -> A列 (col 1)
        - Blanket -> G列 (col 7)
        - Prepaid -> M列 (col 13)
        """
        wb = openpyxl.load_workbook(summary_path, data_only=True)
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"Sheet '{sheet_name}' not found in Summary Excel.")

        ws = wb[sheet_name]
        col_map = {
            "Monthly": 1,
            "Blanket": 7,
            "Prepaid": 13,
        }
        col_idx = col_map[acc_type]

        merged_value_map = {}
        for merged_range in ws.merged_cells.ranges:
            val = ws.cell(merged_range.min_row, merged_range.min_col).value
            if val is not None:
                for r in range(merged_range.min_row, merged_range.max_row + 1):
                    for c in range(merged_range.min_col, merged_range.max_col + 1):
                        merged_value_map[(r, c)] = val

        bbap_list = []
        seen_cells = set()
        for r in range(1, ws.max_row + 1):
            cell_val = ws.cell(r, col_idx).value
            if cell_val is None:
                cell_val = merged_value_map.get((r, col_idx))
            val = str(cell_val).strip().upper() if cell_val is not None else ""
            m = re.match(r"^BBAP-(\d{3,4})([A-Z0-9]*)$", val)
            if m:
                anchor_key = (r, col_idx)
                for merged_range in ws.merged_cells.ranges:
                    if (
                        merged_range.min_row <= r <= merged_range.max_row
                        and merged_range.min_col <= col_idx <= merged_range.max_col
                    ):
                        anchor_key = (merged_range.min_row, merged_range.min_col)
                        break
                if anchor_key in seen_cells:
                    continue
                seen_cells.add(anchor_key)
                bbap_list.append({
                    "bbap": val,
                    "digits": m.group(1),
                })
        return bbap_list

    def build_email_content(self, acc_type, contact, qt_num, month_year):
        """根据更新后的 V2 模板生成邮件 Subject 和 Body"""
        if acc_type == "Monthly":
            subject = f"Sequencing and Oligo Usage Quotation for {month_year}"
            body = (
                f"Dear {contact},\n\n"
                f"Please find attached quotation {qt_num} for your sequencing and oligo usage for "
                f"{month_year}. The quoted amount reflects your actual usage during this period.\n"
                f"The end users' usage breakdown is attached for your reference.\n\n"
                f"Kindly raise a Purchase Order (PO) against the quotation and send us a copy for "
                f"processing.\n\n"
                f"Thank you.\n\n"
                f"Best regards,\n"
                f"Bio Basic Asia Pacific"
            )
        else:
            # Prepaid OR Blanket top-up
            subject = f"Account Top-Up Quotation {qt_num}"
            body = (
                f"Dear {contact},\n\n"
                f"Please find attached quotation {qt_num} for account top-up, "
                f"together with your account summary sequencing and oligo usage for {month_year}.\n\n"
                f"Kindly raise a Purchase Order (PO) against the quotation and send us a copy for "
                f"processing.\n\n"
                f"If you require a different top-up amount, please reply with your preferred amount so we can "
                f"revise the quotation.\n\n"
                f"Thank you.\n\n"
                f"Best regards,\n"
                f"Bio Basic Asia Pacific"
            )
        return subject, body

    def process_matching(self):
        if not self.summary_path.get() or not self.db_path.get() or not self.qt_folder.get():
            messagebox.showwarning(
                "Missing Configuration",
                "Please select the Summary Excel, Customer Database Excel, and Quotation Folder first!"
            )
            return

        sheet = self.selected_sheet.get()
        if not sheet:
            messagebox.showwarning("Missing Parameter", "Please select a Summary Sheet!")
            return

        acc_type = self.account_type.get()

        # 清空表格
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.matched_records.clear()

        try:
            bbap_items = self.extract_summary_bbaps(self.summary_path.get(), sheet, acc_type)
            db_map, db_sheet_used = self.load_database_map(self.db_path.get(), acc_type)
            qt_map = self.scan_quotations(self.qt_folder.get())
            usage_map = self.scan_usage_files(self.usage_folder.get()) if self.usage_folder.get() else {}

            self.log(
                f"--- Matching Started [Summary: {sheet} | DB: {db_sheet_used} | Type: {acc_type}]: "
                f"{len(bbap_items)} records found ---"
            )

            ready_count = 0
            for item in bbap_items:
                bbap = item["bbap"]
                digits = item["digits"]

                db_info = db_map.get(bbap)
                qt_list = qt_map.get(digits, [])
                usage_list = usage_map.get(bbap, [])

                usage_info = sorted(usage_list, key=lambda x: x["filename"], reverse=True)[0] if usage_list else None
                usage_name = usage_info["filename"] if usage_info else "-"
                usage_path = usage_info["path"] if usage_info else ""

                if not db_info:
                    status = "No DB Match"
                    contact, email, sales = "-", "-", "-"
                else:
                    contact = db_info["contact"]
                    email = db_info["email"]
                    sales = db_info["sales"]
                    if not email or email == "-":
                        status = "Missing Email"
                    elif not qt_list:
                        status = "Missing QT File"
                    else:
                        status = "Ready"

                # 收集该数字编号下所有匹配的 Quotation 文件（如 OQT411-2611.pdf 与 SQT411-2611.pdf）
                qt_nums_list = []
                for q in qt_list:
                    if q["qt_num"] not in qt_nums_list:
                        qt_nums_list.append(q["qt_num"])
                qt_num = " / ".join(qt_nums_list) if qt_nums_list else "-"

                first_qt = qt_list[0] if qt_list else None
                month_year = self.parse_yymm(first_qt["yymm"]) if first_qt else "-"

                att_names = [q["filename"] for q in qt_list]
                att_paths = [q["path"] for q in qt_list]
                att_display = ", ".join(att_names) if att_names else "-"

                subject, body = "", ""
                if status == "Ready":
                    subject, body = self.build_email_content(acc_type, contact, qt_num, month_year)
                    ready_count += 1

                record = {
                    "bbap": bbap,
                    "qt_num": qt_num,
                    "month_year": month_year,
                    "contact": contact,
                    "email": email,
                    "sales": sales,
                    "attachment": att_display,
                    "attachment_paths": att_paths,
                    "usage_attachment": usage_name,
                    "usage_attachment_path": usage_path,
                    "status": status,
                    "subject": subject,
                    "body": body,
                }
                self.matched_records.append(record)
                self.tree.insert("", "end", values=(
                    bbap, qt_num, month_year, contact, email, sales, att_display, usage_name, status
                ))

            self.log(f"Matching Complete: {ready_count} of {len(bbap_items)} records are ready to process.")
            self.send_btn.configure(state="normal" if ready_count > 0 else "disabled")

        except Exception as e:
            messagebox.showerror("Processing Error", f"An error occurred during parsing or matching:\n{e}")
            self.log(f"[Error] {e}")

    def preview_selected_email(self, event):
        selected = self.tree.selection()
        if not selected:
            return
        idx = self.tree.index(selected[0])
        rec = self.matched_records[idx]
        if rec["status"] != "Ready":
            messagebox.showinfo("Status Info", f"Record status is '{rec['status']}'. No email content generated.")
            return

        win = tk.Toplevel(self.root)
        win.title(f"Email Preview - {rec['bbap']} ({rec['qt_num']})")
        win.geometry("720x500")

        qt_paths_display = "\n  - ".join(rec["attachment_paths"]) if rec.get("attachment_paths") else "None"
        usage_display = rec["usage_attachment_path"] if rec.get("usage_attachment_path") else "None"
        info_text = (
            f"To: {rec['email']}\n"
            f"Subject: {rec['subject']}\n"
            f"QT Attachments:\n  - {qt_paths_display}\n"
            f"Usage Attachment: {usage_display}"
        )
        ttk.Label(win, text=info_text, justify="left", padding=10).pack(fill="x")
        txt = scrolledtext.ScrolledText(win, wrap="word", font=("Arial", 10))
        txt.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        txt.insert("1.0", rec["body"])
        txt.configure(state="disabled")

    def send_all_emails(self):
        ready_items = [r for r in self.matched_records if r["status"] == "Ready"]
        if not ready_items:
            return

        if not HAS_OUTLOOK:
            messagebox.showerror("Missing Dependency", "pywin32 library not detected. Please run: pip install pywin32")
            return

        mode = self.send_mode.get()
        action_desc = "Send Directly" if mode == "send" else "Save Silently to Outlook Drafts"
        if not messagebox.askyesno("Confirm Action", f"Proceed to [{action_desc}] for {len(ready_items)} ready email(s)?"):
            return

        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
        except Exception as e:
            messagebox.showerror("Outlook Connection Failed", f"Unable to launch or connect to local Outlook client:\n{e}")
            return

        success_cnt = 0
        for rec in ready_items:
            try:
                mail = outlook.CreateItem(0)
                to_addr = rec["email"].replace("/", ";")
                mail.To = to_addr
                mail.Subject = rec["subject"]
                mail.Body = rec["body"]

                attached_list = []
                for qpath in rec.get("attachment_paths", []):
                    if qpath and os.path.exists(qpath):
                        mail.Attachments.Add(qpath)
                        attached_list.append(os.path.basename(qpath))

                if rec.get("usage_attachment_path") and os.path.exists(rec["usage_attachment_path"]):
                    mail.Attachments.Add(rec["usage_attachment_path"])
                    attached_list.append(rec["usage_attachment"])

                att_summary = ", ".join(attached_list) if attached_list else "None"
                if mode == "send":
                    mail.Send()
                    self.log(f"[Sent] {rec['bbap']} -> {to_addr} | Attachments: {att_summary}")
                else:
                    mail.Save()
                    self.log(f"[Saved to Drafts] {rec['bbap']} -> {to_addr} | Attachments: {att_summary}")
                success_cnt += 1
            except Exception as e:
                self.log(f"[Failed] {rec['bbap']} ({rec['email']}): {e}")

        messagebox.showinfo("Execution Complete", f"Completed! Successfully processed {success_cnt}/{len(ready_items)} email(s).")


if __name__ == "__main__":
    root = tk.Tk()
    app = BillingEmailAutomatorApp(root)
    root.mainloop()