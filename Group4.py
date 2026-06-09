import tkinter as tk
from tkinter import ttk, messagebox
import sqlite3
from datetime import datetime
import os

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False

# Project Manager: Mark Abaigar - oversees the entire project
DB_NAME = "complaints.db"
EXCEL_FILE = "complaints.xlsx"

# Developer (Backend): Virdel Jhonmer Cañete - responsible for all database functions
def init_db():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS complaints (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        title TEXT NOT NULL,
        description TEXT NOT NULL,
        priority TEXT NOT NULL,
        status TEXT NOT NULL,
        created_at TEXT NOT NULL
    )
    """)
    conn.commit()
    conn.close()


def add_complaint(title, description, priority):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("""
    INSERT INTO complaints (title, description, priority, status, created_at)
    VALUES (?, ?, ?, ?, ?)
    """, (
        title,
        description,
        priority,
        "Open",
        datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ))
    conn.commit()
    conn.close()


def get_complaints():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM complaints")
    rows = cursor.fetchall()
    conn.close()
    return rows


def get_complaint_by_id(issue_id):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM complaints WHERE id = ?", (issue_id,))
    row = cursor.fetchone()
    conn.close()
    return row


def update_status(issue_id, status):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("""
    UPDATE complaints
    SET status = ?
    WHERE id = ?
    """, (status, issue_id))
    conn.commit()
    conn.close()


def delete_complaint(issue_id):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("""
    DELETE FROM complaints
    WHERE id = ?
    """, (issue_id,))
    conn.commit()
    conn.close()

def export_to_excel():
    if not EXCEL_AVAILABLE:
        return False, "openpyxl not installed. Run: pip install openpyxl"

    complaints = get_complaints()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Complaints"

    header_font   = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill   = PatternFill("solid", start_color="1F3864")
    center_align  = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align    = Alignment(horizontal="left",   vertical="center", wrap_text=True)
    thin_border   = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin")
    )

    status_fills = {
        "Open":        PatternFill("solid", start_color="2E5C8A"),
        "In Progress": PatternFill("solid", start_color="5A3E00"),
        "Resolved":    PatternFill("solid", start_color="1E4D2B"),
        "Closed":      PatternFill("solid", start_color="3A3A3A"),
    }
    status_fonts = {
        "Open":        Font(name="Arial", color="7EC8FF", bold=True),
        "In Progress": Font(name="Arial", color="FFC84A", bold=True),
        "Resolved":    Font(name="Arial", color="5DBB7A", bold=True),
        "Closed":      Font(name="Arial", color="AAAAAA", bold=True),
    }
    priority_fonts = {
        "Low":      Font(name="Arial", color="4CAF50", bold=True),
        "Medium":   Font(name="Arial", color="FF9800", bold=True),
        "High":     Font(name="Arial", color="F44336", bold=True),
        "Critical": Font(name="Arial", color="9C27B0", bold=True),
    }

    ws.merge_cells("A1:F1")
    title_cell = ws["A1"]
    title_cell.value = "Complaint / Issue Tracker Report"
    title_cell.font = Font(name="Arial", bold=True, size=14, color="FFFFFF")
    title_cell.fill = PatternFill("solid", start_color="B5451B")
    title_cell.alignment = center_align

    ws.merge_cells("A2:F2")
    ts_cell = ws["A2"]
    ts_cell.value = f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}   |   Total Complaints: {len(complaints)}"
    ts_cell.font = Font(name="Arial", italic=True, size=9, color="888888")
    ts_cell.alignment = center_align

    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 16

    headers = ["ID", "Title", "Description", "Priority", "Status", "Created At"]
    col_widths = [6, 28, 45, 12, 14, 20]

    for col_idx, (header, width) in enumerate(zip(headers, col_widths), start=1):
        cell = ws.cell(row=3, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_align
        cell.border = thin_border
        ws.column_dimensions[cell.column_letter].width = width

    ws.row_dimensions[3].height = 20

    for row_idx, complaint in enumerate(complaints, start=4):
        c_id, c_title, c_desc, c_priority, c_status, c_created = complaint

        row_data = [c_id, c_title, c_desc, c_priority, c_status, c_created]
        row_fill = PatternFill("solid", start_color="2B2B2B") if row_idx % 2 == 0 else PatternFill("solid", start_color="1A1A1A")

        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = thin_border
            cell.font = Font(name="Arial", color="E0E0E0")
            cell.alignment = left_align if col_idx in (2, 3) else center_align
            cell.fill = row_fill

        priority_cell = ws.cell(row=row_idx, column=4)
        priority_cell.font = priority_fonts.get(c_priority, Font(name="Arial", color="E0E0E0"))

        status_cell = ws.cell(row=row_idx, column=5)
        status_cell.font  = status_fonts.get(c_status,  Font(name="Arial", color="E0E0E0"))
        status_cell.fill  = status_fills.get(c_status,  row_fill)

        ws.row_dimensions[row_idx].height = 40

    ws.freeze_panes = "A4"

    wb.save(EXCEL_FILE)
    return True, EXCEL_FILE


# Developer (Frontend): Janus Niño Homeres - responsible for UI and widgets
class ComplaintTrackerApp:

    def __init__(self, root):
        self.root = root
        self.root.title("Complaint / Issue Tracker")
        self.root.geometry("1000x620")
        self.root.configure(bg="#1a1a1a")
        self.create_widgets()
        self.load_data()

    def create_widgets(self):
        form_frame = tk.LabelFrame(
            self.root,
            text="Create New Complaint",
            padx=10, pady=10,
            bg="#2b2b2b", fg="#c8c8c8"
        )
        form_frame.pack(fill="x", padx=10, pady=10)

        # Client: Rexander Teddybear Estera - requested these input fields based on requirements
        tk.Label(form_frame, text="Title:", bg="#2b2b2b", fg="#c8c8c8").grid(row=0, column=0, sticky="w")
        self.title_entry = tk.Entry(form_frame, width=50)
        self.title_entry.grid(row=0, column=1, padx=5, pady=5)

        tk.Label(form_frame, text="Description:", bg="#2b2b2b", fg="#c8c8c8").grid(row=1, column=0, sticky="nw")
        self.desc_text = tk.Text(form_frame, width=50, height=5)
        self.desc_text.grid(row=1, column=1, padx=5, pady=5)

        tk.Label(form_frame, text="Priority:", bg="#2b2b2b", fg="#c8c8c8").grid(row=2, column=0, sticky="w")
        self.priority_var = tk.StringVar()
        self.priority_combo = ttk.Combobox(
            form_frame,
            textvariable=self.priority_var,
            values=["Low", "Medium", "High", "Critical"],
            state="readonly"
        )
        self.priority_combo.grid(row=2, column=1, sticky="w", padx=5, pady=5)
        self.priority_combo.current(1)

        btn_frame = tk.Frame(form_frame, bg="#2b2b2b")
        btn_frame.grid(row=3, column=1, sticky="w", pady=10)

        tk.Button(
            btn_frame, text="Add Complaint",
            bg="#b5451b", fg="#f0f0f0",
            command=self.add_issue
        ).pack(side="left", padx=(0, 8))

        # Excel export button in the form area
        self.excel_btn = tk.Button(
            btn_frame,
            text="⬇ Export to Excel",
            bg="#1e5c1e", fg="#f0f0f0",
            command=self.manual_export_excel
        )
        self.excel_btn.pack(side="left")

        self.excel_status = tk.Label(
            btn_frame, text="",
            bg="#2b2b2b", fg="#5dbb7a",
            font=("TkDefaultFont", 8)
        )
        self.excel_status.pack(side="left", padx=8)

        legend_frame = tk.Frame(self.root, bg="#1a1a1a")
        legend_frame.pack(fill="x", padx=10, pady=(0, 2))

        tk.Label(legend_frame, text="Status:", bg="#1a1a1a", fg="#888888", font=("TkDefaultFont", 8)).pack(side="left", padx=(0, 6))
        for label, bg, fg in [
            ("Open", "#2e5c8a", "#7ec8ff"),
            ("In Progress", "#5a3e00", "#ffc84a"),
            ("Resolved", "#1e4d2b", "#5dbb7a"),
            ("Closed", "#3a3a3a", "#aaaaaa"),
        ]:
            tk.Label(
                legend_frame, text=f"  {label}  ",
                bg=bg, fg=fg,
                font=("TkDefaultFont", 8, "bold"),
                relief="flat", padx=4, pady=1
            ).pack(side="left", padx=3)

        if not EXCEL_AVAILABLE:
            tk.Label(
                legend_frame,
                text="  ⚠ openpyxl not installed — Excel export disabled",
                bg="#1a1a1a", fg="#ff9800",
                font=("TkDefaultFont", 8)
            ).pack(side="left", padx=12)

        table_frame = tk.Frame(self.root, bg="#1a1a1a")
        table_frame.pack(fill="both", expand=True, padx=10, pady=5)

        columns = ("ID", "Title", "Priority", "Status", "Created")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings")

        for col in columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=150)

        self.tree.tag_configure("Open",        background="#2e5c8a", foreground="#7ec8ff")
        self.tree.tag_configure("In Progress", background="#5a3e00", foreground="#ffc84a")
        self.tree.tag_configure("Resolved",    background="#1e4d2b", foreground="#5dbb7a")
        self.tree.tag_configure("Closed",      background="#3a3a3a", foreground="#aaaaaa")

        self.tree.pack(side="left", fill="both", expand=True)
        self.tree.bind("<Double-1>", self.view_description)

        scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscroll=scrollbar.set)
        scrollbar.pack(side="right", fill="y")

        action_frame = tk.Frame(self.root, bg="#2b2b2b")
        action_frame.pack(fill="x", padx=10, pady=5)

        tk.Label(action_frame, text="Change Status:", bg="#2b2b2b", fg="#c8c8c8").pack(side="left")
        self.status_var = tk.StringVar()
        self.status_combo = ttk.Combobox(
            action_frame,
            textvariable=self.status_var,
            values=["Open", "In Progress", "Resolved", "Closed"],
            state="readonly"
        )
        self.status_combo.pack(side="left", padx=5)
        self.status_combo.current(0)

        tk.Button(action_frame, text="Update Status",    bg="#3a6ea5", fg="#f0f0f0", command=self.change_status).pack(side="left", padx=5)
        tk.Button(action_frame, text="Delete Complaint", bg="#8a0606", fg="#f0f0f0", command=self.remove_issue).pack(side="left", padx=5)
        tk.Button(action_frame, text="Refresh",          bg="#3d3d3d", fg="#c8c8c8", command=self.load_data).pack(side="left", padx=5)
        tk.Button(action_frame, text="View Description", bg="#4a4a1a", fg="#f0f0f0", command=self.view_description_btn).pack(side="left", padx=5)
        tk.Label(action_frame, text="  (or double-click a row)", bg="#2b2b2b", fg="#888888", font=("TkDefaultFont", 8)).pack(side="left")

    # QA Specialist: Ariz Fritz Nerida - responsible for testing these action methods
    def autosave_excel(self):
        """Silently export to Excel after every data-changing action."""
        if not EXCEL_AVAILABLE:
            return
        ok, result = export_to_excel()
        if ok:
            self.excel_status.config(
                text=f"✓ Auto-saved to {result}  ({datetime.now().strftime('%H:%M:%S')})",
                fg="#5dbb7a"
            )
        else:
            self.excel_status.config(text=f"✗ {result}", fg="#f44336")

    def manual_export_excel(self):
        if not EXCEL_AVAILABLE:
            messagebox.showerror("Missing Library", "openpyxl is not installed.\n\nRun in terminal:\n  pip install openpyxl")
            return
        ok, result = export_to_excel()
        if ok:
            messagebox.showinfo("Exported", f"Excel file saved:\n{os.path.abspath(result)}")
            self.excel_status.config(
                text=f"✓ Saved to {result}  ({datetime.now().strftime('%H:%M:%S')})",
                fg="#5dbb7a"
            )
        else:
            messagebox.showerror("Export Failed", result)

    def add_issue(self):
        title = self.title_entry.get().strip()
        description = self.desc_text.get("1.0", tk.END).strip()
        priority = self.priority_var.get()

        if not title or not description:
            messagebox.showwarning("Validation", "Please fill all fields.")
            return

        add_complaint(title, description, priority)
        messagebox.showinfo("Success", "Complaint added successfully.")
        self.title_entry.delete(0, tk.END)
        self.desc_text.delete("1.0", tk.END)
        self.load_data()
        self.autosave_excel()   

    def load_data(self):
        for row in self.tree.get_children():
            self.tree.delete(row)
        for complaint in get_complaints():
            status = complaint[4]
            tag = status if status in ("Open", "In Progress", "Resolved", "Closed") else ""
            self.tree.insert("", tk.END, values=(
                complaint[0], complaint[1], complaint[3], complaint[4], complaint[5]
            ), tags=(tag,))

    def change_status(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Selection", "Please select a complaint.")
            return
        issue_id = self.tree.item(selected[0])["values"][0]
        new_status = self.status_var.get()
        update_status(issue_id, new_status)
        messagebox.showinfo("Updated", f'Status updated to "{new_status}".')
        self.load_data()
        self.autosave_excel()  

    def remove_issue(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Selection", "Please select a complaint.")
            return
        issue_id = self.tree.item(selected[0])["values"][0]
        if messagebox.askyesno("Confirm Delete", "Are you sure you want to delete this complaint?"):
            delete_complaint(issue_id)
            self.load_data()
            messagebox.showinfo("Deleted", "Complaint deleted successfully.")
            self.autosave_excel()   

    def view_description_btn(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Selection", "Please select a complaint first.")
            return
        self._open_description_window(self.tree.item(selected[0])["values"][0])

    def view_description(self, event=None):
        selected = self.tree.selection()
        if not selected:
            return
        self._open_description_window(self.tree.item(selected[0])["values"][0])

    def _open_description_window(self, issue_id):
        complaint = get_complaint_by_id(issue_id)
        if not complaint:
            messagebox.showerror("Error", "Complaint not found.")
            return

        c_id, c_title, c_desc, c_priority, c_status, c_created = complaint

        popup = tk.Toplevel(self.root)
        popup.title(f"Complaint #{c_id} — Details")
        popup.geometry("520x420")
        popup.configure(bg="#2b2b2b")
        popup.grab_set()

        tk.Label(popup, text=f"Complaint #{c_id}", bg="#2b2b2b", fg="#b5451b",
                 font=("TkDefaultFont", 13, "bold")).pack(pady=(15, 2))
        tk.Label(popup, text=c_title, bg="#2b2b2b", fg="#f0f0f0",
                 font=("TkDefaultFont", 11, "bold"), wraplength=480).pack(padx=15)

        meta_frame = tk.Frame(popup, bg="#2b2b2b")
        meta_frame.pack(fill="x", padx=15, pady=8)

        priority_colors = {"Low": "#4caf50", "Medium": "#ff9800", "High": "#f44336", "Critical": "#9c27b0"}
        status_colors   = {"Open": "#7ec8ff", "In Progress": "#ffc84a", "Resolved": "#5dbb7a", "Closed": "#aaaaaa"}

        tk.Label(meta_frame, text="Priority: ",  bg="#2b2b2b", fg="#888888").pack(side="left")
        tk.Label(meta_frame, text=c_priority, bg="#2b2b2b", fg=priority_colors.get(c_priority, "#c8c8c8"),
                 font=("TkDefaultFont", 9, "bold")).pack(side="left")
        tk.Label(meta_frame, text="   Status: ", bg="#2b2b2b", fg="#888888").pack(side="left")
        tk.Label(meta_frame, text=c_status, bg="#2b2b2b", fg=status_colors.get(c_status, "#c8c8c8"),
                 font=("TkDefaultFont", 9, "bold")).pack(side="left")
        tk.Label(meta_frame, text=f"   Created: {c_created}", bg="#2b2b2b", fg="#666666",
                 font=("TkDefaultFont", 8)).pack(side="left")

        tk.Frame(popup, height=1, bg="#444444").pack(fill="x", padx=15, pady=(0, 8))
        tk.Label(popup, text="Description:", bg="#2b2b2b", fg="#c8c8c8",
                 font=("TkDefaultFont", 9, "bold"), anchor="w").pack(fill="x", padx=15)

        desc_frame = tk.Frame(popup, bg="#2b2b2b")
        desc_frame.pack(fill="both", expand=True, padx=15, pady=(4, 10))
        desc_scroll = tk.Scrollbar(desc_frame)
        desc_scroll.pack(side="right", fill="y")
        desc_box = tk.Text(desc_frame, wrap="word", bg="#1a1a1a", fg="#e0e0e0",
                           relief="flat", font=("TkDefaultFont", 10),
                           yscrollcommand=desc_scroll.set, state="normal", padx=8, pady=8)
        desc_box.insert("1.0", c_desc)
        desc_box.config(state="disabled")
        desc_box.pack(side="left", fill="both", expand=True)
        desc_scroll.config(command=desc_box.yview)

        tk.Button(popup, text="Close", bg="#3d3d3d", fg="#c8c8c8",
                  command=popup.destroy, width=12).pack(pady=(0, 15))


if __name__ == "__main__":
    init_db()
    root = tk.Tk()
    app = ComplaintTrackerApp(root)
    root.mainloop()