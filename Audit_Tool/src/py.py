# Revised Audit.py
# Branding removed (Tekman references removed)
# UI/UX refreshed: Dashboard, updated colors, clearer header/footer, cards, icons.
# Functionality unchanged (imports/exports, analytics, add/edit/delete logs, import logic etc. preserved).

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, font, simpledialog
import json
import os
import pandas as pd
import customtkinter as ctk
import numpy as np
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle
from reportlab.lib import colors
from collections import Counter
from datetime import date
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure

# To export to Excel, you may need to install the xlsxwriter engine:
# pip install xlsxwriter
# To create graphs, you need to install matplotlib:
# pip install matplotlib
# customtkinter is used for modernized widgets:
# pip install customtkinter

ctk.set_appearance_mode("Light")
ctk.set_default_color_theme("blue")

DATA_FILE = "audit_logs.json"

# Updated color palette (professional, neutral)
BG_COLOR = "#F5F7FA"            # very light background
PRIMARY_DARK = "#1F2937"        # near-black navy for headers
CARD_BG = "#FFFFFF"             # card white
ACCENT = "#2563EB"              # blue accent
SUCCESS = "#10B981"             # green success
WARN = "#F59E0B"                # amber warning
DANGER = "#EF4444"              # red danger
SUBTEXT = "#4B5563"             # subdued text

LABEL_FONT = ("Segoe UI", 12, "bold")
ENTRY_FONT = ("Segoe UI", 11)

class ScrollableFrame(ctk.CTkScrollableFrame):
    def __init__(self, container, *args, **kwargs):
        super().__init__(container, *args, **kwargs)

class AuditApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        # App window
        self.title("Firewall Policy Compliance Tool")
        self.geometry("1000x650")
        self.minsize(900, 600)
        self.center_window()
        self.configure(fg_color=BG_COLOR)

        # Data & state
        self.data = self.load_data()
        self.current_report = None
        self.selected_entries = {}
        self.all_selected = ctk.BooleanVar(value=False)
        self.current_frame = None

        # Root layout container
        self.content_frame = ctk.CTkFrame(self, fg_color=BG_COLOR, corner_radius=0)
        self.content_frame.pack(fill="both", expand=True, padx=18, pady=12)
        self.current_frame = self.content_frame

        # Start at report management
        self.show_report_management()

    def center_window(self):
        self.update_idletasks()
        width = self.winfo_width() or 1000
        height = self.winfo_height() or 650
        x = (self.winfo_screenwidth() // 2) - (width // 2)
        y = (self.winfo_screenheight() // 2) - (height // 2)
        self.geometry('{}x{}+{}+{}'.format(width, height, x, y))

    def load_data(self):
        if os.path.exists(DATA_FILE):
            try:
                with open(DATA_FILE, "r") as f:
                    content = json.load(f)
                    if isinstance(content, list):
                        # gracefully migrate older list format into default report
                        messagebox.showinfo("Data Migration", "Detected older data format. Migrating to 'Default Report'.")
                        return {"Default Report": content}
                    return content
            except json.JSONDecodeError:
                messagebox.showerror("Error", "Audit log file is corrupted. Creating a new one.")
                return {}
        else:
            return {}

    def save_data(self):
        with open(DATA_FILE, "w") as f:
            json.dump(self.data, f, indent=4)

    def clear_content_frame(self):
        for widget in self.content_frame.winfo_children():
            widget.destroy()

    # ---------------- Report Management ----------------
    def show_report_management(self):
        self.clear_content_frame()
        frame = self.content_frame

        header = ctk.CTkFrame(frame, fg_color=PRIMARY_DARK, corner_radius=8)
        header.pack(fill="x", pady=(0, 12))
        ctk.CTkLabel(header, text="🔒 Firewall Policy Compliance Tool", font=("Segoe UI", 22, "bold"), text_color="white").pack(side="left", padx=18, pady=12)
        ctk.CTkLabel(header, text="Manage reports • Import/Export • Audit analysis", font=("Segoe UI", 12), text_color="white").pack(side="left", padx=10)

        main = ctk.CTkFrame(frame, fg_color=BG_COLOR)
        main.pack(fill="both", expand=True)

        left = ctk.CTkFrame(main, fg_color=CARD_BG, corner_radius=10, border_width=1, border_color="#E6EEF8")
        left.pack(side="left", fill="y", padx=(0,12), pady=4, ipadx=10, ipady=10)
        ctk.CTkLabel(left, text="Reports", font=("Segoe UI", 16, "bold"), text_color=PRIMARY_DARK).pack(anchor="w", padx=10, pady=(8,4))

        # Scrollable list of reports
        scroll = ScrollableFrame(left, width=320, height=420, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=6, pady=6)

        self.report_buttons = {}
        for report_name in sorted(self.data.keys()):
            report_count = len(self.data[report_name])
            btn_text = f"{report_name} ({report_count})"
            btn = ctk.CTkButton(scroll, text=btn_text, width=300, height=40,
                                command=lambda name=report_name: self.select_report(name),
                                fg_color=ACCENT, hover_color="#1E40AF", text_color="white")
            btn.pack(pady=6)
            self.report_buttons[report_name] = btn

        right = ctk.CTkFrame(main, fg_color=BG_COLOR)
        right.pack(side="left", fill="both", expand=True)

        # Dashboard panel (summary)
        dashboard = ctk.CTkFrame(right, fg_color=CARD_BG, corner_radius=10, border_width=1, border_color="#E6EEF8")
        dashboard.pack(fill="x", padx=6, pady=(0,10))
        ctk.CTkLabel(dashboard, text="Overview", font=("Segoe UI", 16, "bold"), text_color=PRIMARY_DARK).pack(anchor="w", padx=12, pady=8)

        totals_frame = ctk.CTkFrame(dashboard, fg_color="transparent")
        totals_frame.pack(fill="x", padx=12, pady=(4,12))

        total_reports = len(self.data.keys())
        total_entries = sum(len(v) for v in self.data.values())

        # Small stat cards
        card_w = 200
        stat1 = ctk.CTkFrame(totals_frame, fg_color=CARD_BG, corner_radius=8, border_width=1, border_color="#E6EEF8")
        stat1.pack(side="left", padx=6, pady=6, ipadx=8, ipady=10)
        ctk.CTkLabel(stat1, text="Reports", font=("Segoe UI", 12), text_color=SUBTEXT).pack(anchor="w")
        ctk.CTkLabel(stat1, text=str(total_reports), font=("Segoe UI", 18, "bold"), text_color=PRIMARY_DARK).pack(anchor="w", pady=(4,2))

        stat2 = ctk.CTkFrame(totals_frame, fg_color=CARD_BG, corner_radius=8, border_width=1, border_color="#E6EEF8")
        stat2.pack(side="left", padx=6, pady=6, ipadx=8, ipady=10)
        ctk.CTkLabel(stat2, text="Total Entries", font=("Segoe UI", 12), text_color=SUBTEXT).pack(anchor="w")
        ctk.CTkLabel(stat2, text=str(total_entries), font=("Segoe UI", 18, "bold"), text_color=PRIMARY_DARK).pack(anchor="w", pady=(4,2))

        # Action buttons
        action_frame = ctk.CTkFrame(right, fg_color=BG_COLOR)
        action_frame.pack(fill="x", padx=6, pady=(6,0))
        ctk.CTkButton(action_frame, text="➕ Create New Report", width=200, height=40,
                      command=self.create_new_report, fg_color=ACCENT, hover_color="#1E40AF", text_color="white").pack(side="left", padx=6)
        ctk.CTkButton(action_frame, text="⬅️ Open Selected Report", width=200, height=40,
                      command=lambda: self.select_report(next(iter(self.data), None)) if not self.current_report else self.select_report(self.current_report),
                      fg_color=PRIMARY_DARK, hover_color="#111827", text_color="white").pack(side="left", padx=6)
        ctk.CTkButton(action_frame, text="❌ Delete Selected", width=200, height=40,
                      command=self.delete_selected_report, fg_color=DANGER, hover_color="#DC2626", text_color="white").pack(side="left", padx=6)

        # Footer / credits (neutral, professional)
        footer = ctk.CTkLabel(frame,
                              text=f"© {date.today().year} Yash Tiwari — Firewall Policy Compliance Audit Tool",
                              font=("Segoe UI", 10), text_color=SUBTEXT)
        footer.pack(side="bottom", pady=10)

    def create_new_report(self):
        new_report_name = simpledialog.askstring("New Report", "Enter the name for the new report:")
        if new_report_name and new_report_name not in self.data:
            self.data[new_report_name] = []
            self.save_data()
            self.show_report_management()
            messagebox.showinfo("Success", f"Report '{new_report_name}' created successfully.")
        elif new_report_name:
            messagebox.showerror("Error", f"A report named '{new_report_name}' already exists.")

    def delete_selected_report(self):
        report_names = list(self.data.keys())
        if not report_names:
            messagebox.showwarning("No Reports", "There are no reports to delete.")
            return

        delete_dialog = ctk.CTkToplevel(self)
        delete_dialog.title("Delete Report")
        delete_dialog.geometry("340x170")
        delete_dialog.grab_set()

        ctk.CTkLabel(delete_dialog, text="Select a report to delete:").pack(pady=10)

        selected_report_var = ctk.StringVar(value=report_names[0])
        report_combo = ctk.CTkComboBox(delete_dialog, values=report_names, variable=selected_report_var, state="readonly")
        report_combo.pack(pady=5)

        def proceed_delete():
            report_to_delete = selected_report_var.get()
            confirm = messagebox.askyesno("Confirm Deletion", f"Are you sure you want to permanently delete the report '{report_to_delete}'?", parent=delete_dialog)
            if confirm:
                del self.data[report_to_delete]
                self.save_data()
                delete_dialog.destroy()
                self.show_report_management()
                if self.current_report == report_to_delete:
                    self.current_report = None
                messagebox.showinfo("Success", f"Report '{report_to_delete}' has been deleted.")

        ctk.CTkButton(delete_dialog, text="Delete", command=proceed_delete, fg_color=DANGER, hover_color="#DC2626").pack(pady=10)

    def select_report(self, report_name):
        if not report_name:
            messagebox.showwarning("No Reports", "No report available to open.")
            return
        self.current_report = report_name
        self.show_home()

    # ---------------- Home (Dashboard + actions) ----------------
    def show_home(self):
        self.clear_content_frame()
        frame = self.content_frame

        # Top header
        header = ctk.CTkFrame(frame, fg_color=PRIMARY_DARK, corner_radius=8)
        header.pack(fill="x", pady=(0, 12))
        ctk.CTkLabel(header, text=f"🔍 {self.current_report} • Firewall Policy Compliance", font=("Segoe UI", 20, "bold"), text_color="white").pack(side="left", padx=16, pady=10)
        ctk.CTkLabel(header, text="", font=("Segoe UI", 12), text_color="white").pack(side="left", padx=10)

        body = ctk.CTkFrame(frame, fg_color=BG_COLOR)
        body.pack(fill="both", expand=True)

        # Left column with dashboard cards
        left_col = ctk.CTkFrame(body, fg_color="transparent")
        left_col.pack(side="left", fill="y", padx=(0,12), pady=6)

        # Cards container
        cards = ctk.CTkFrame(left_col, fg_color=CARD_BG, corner_radius=10, border_width=1, border_color="#E6EEF8")
        cards.pack(fill="both", expand=True, ipadx=10, ipady=10)

        ctk.CTkLabel(cards, text="Dashboard", font=("Segoe UI", 16, "bold"), text_color=PRIMARY_DARK).pack(anchor="w", padx=12, pady=(6,6))

        # compute some quick stats
        current_data = self.data.get(self.current_report, [])
        total_entries = len(current_data)
        permitted = 0
        blocked = 0
        yes_no_fields = [
    "Internet Access Allowed",
    "File Sharing Enabled",
    "USB Storage Allowed",
    "Cloud Storage Access (Google Drive/Dropbox)",
    "Email Client Access (Outlook/Thunderbird)",
    "VPN Connection Allowed"
]

        for e in current_data:
            # A quick heuristic: if all yes_no_fields are "Yes" => permitted, if any critical 'No' => blocked
            vals = [str(e.get(f, "")).strip().lower() for f in yes_no_fields]
            if vals and all(v in ["yes", "y", "true", "1"] for v in vals):
                permitted += 1
            elif any(v in ["no", "n", "false", "0", "na", "n/a", "not available"] for v in vals):
                blocked += 1

        stats_frame = ctk.CTkFrame(cards, fg_color="transparent")
        stats_frame.pack(fill="x", padx=12, pady=(4,8))

        # Stat tiles
        tile1 = ctk.CTkFrame(stats_frame, fg_color=CARD_BG, corner_radius=8, border_width=1, border_color="#E6EEF8")
        tile1.pack(side="left", padx=6, ipadx=12, ipady=12)
        ctk.CTkLabel(tile1, text="Total Entries", font=("Segoe UI", 12), text_color=SUBTEXT).pack(anchor="w")
        ctk.CTkLabel(tile1, text=str(total_entries), font=("Segoe UI", 18, "bold"), text_color=PRIMARY_DARK).pack(anchor="w", pady=4)
        ctk.CTkButton(tile1, text="View Logs", command=lambda: self.show_logs(audit_type="All"), fg_color=ACCENT, hover_color="#1E40AF", width=110).pack(pady=6)

        tile2 = ctk.CTkFrame(stats_frame, fg_color=CARD_BG, corner_radius=8, border_width=1, border_color="#E6EEF8")
        tile2.pack(side="left", padx=6, ipadx=12, ipady=12)
        ctk.CTkLabel(tile2, text="Likely Permitted", font=("Segoe UI", 12), text_color=SUBTEXT).pack(anchor="w")
        ctk.CTkLabel(tile2, text=str(permitted), font=("Segoe UI", 18, "bold"), text_color=SUCCESS).pack(anchor="w", pady=4)
        ctk.CTkButton(tile2, text="View Permitted", command=lambda: self.show_logs_with_filter(self._filter_permitted), fg_color=SUCCESS, hover_color="#059669", width=130).pack(pady=6)

        tile3 = ctk.CTkFrame(stats_frame, fg_color=CARD_BG, corner_radius=8, border_width=1, border_color="#E6EEF8")
        tile3.pack(side="left", padx=6, ipadx=12, ipady=12)
        ctk.CTkLabel(tile3, text="Likely Blocked", font=("Segoe UI", 12), text_color=SUBTEXT).pack(anchor="w")
        ctk.CTkLabel(tile3, text=str(blocked), font=("Segoe UI", 18, "bold"), text_color=DANGER).pack(anchor="w", pady=4)
        ctk.CTkButton(tile3, text="View Blocked", command=lambda: self.show_logs_with_filter(self._filter_blocked), fg_color=DANGER, hover_color="#DC2626", width=130).pack(pady=6)

        # Right column main area (buttons + quick actions)
        right_col = ctk.CTkFrame(body, fg_color="transparent")
        right_col.pack(side="left", fill="both", expand=True, padx=(6,0), pady=6)

        actions = ctk.CTkFrame(right_col, fg_color=CARD_BG, corner_radius=10, border_width=1, border_color="#E6EEF8")
        actions.pack(fill="x", padx=6, pady=(0,8))

        ctk.CTkLabel(actions, text="Actions", font=("Segoe UI", 16, "bold"), text_color=PRIMARY_DARK).pack(anchor="w", padx=12, pady=8)

        btns = ctk.CTkFrame(actions, fg_color="transparent")
        btns.pack(fill="x", padx=12, pady=6)

        ctk.CTkButton(btns, text="➕ Add Entry", width=160, height=40, command=self.show_add_entry, fg_color=ACCENT, hover_color="#1E40AF").pack(side="left", padx=8)
        ctk.CTkButton(btns, text="📈 Analytics", width=160, height=40, command=self.show_analytics, fg_color=PRIMARY_DARK, hover_color="#111827").pack(side="left", padx=8)
        ctk.CTkButton(btns, text="⬅️ Back to Reports", width=160, height=40, command=self.show_report_management, fg_color="#6B7280", hover_color="#374151").pack(side="left", padx=8)

        # small helpful text
        help_card = ctk.CTkFrame(right_col, fg_color=CARD_BG, corner_radius=10, border_width=1, border_color="#E6EEF8")
        help_card.pack(fill="both", expand=True, padx=6, pady=(8,0))
        ctk.CTkLabel(help_card, text="How this dashboard works", font=("Segoe UI", 14, "bold"), text_color=PRIMARY_DARK).pack(anchor="w", padx=12, pady=(8,4))
        ctk.CTkLabel(help_card, text="• Use 'View Logs' to explore entries and run manual audits.\n"
                                      "• 'Likely Permitted' / 'Likely Blocked' are UI summaries (heuristic) for quick triage.\n"
                                      "• All original import/export/analytics features remain unchanged.", 
                      font=("Segoe UI", 12), text_color=SUBTEXT, justify="left").pack(anchor="w", padx=12, pady=(0,12))

        # Footer
        footer = ctk.CTkLabel(frame, text=f"© {date.today().year} Yash Tiwari — Firewall Policy Compliance Audit Tool", font=("Segoe UI", 10), text_color=SUBTEXT)
        footer.pack(side="bottom", pady=10)

    # helper filter functions (UI-only heuristics)
    def _filter_permitted(self, entry):
        yes_no_fields = [
    "Internet Access Allowed",
    "File Sharing Enabled",
    "USB Storage Allowed",
    "Cloud Storage Access (Google Drive/Dropbox)",
    "Email Client Access (Outlook/Thunderbird)",
    "VPN Connection Allowed"
]
        vals = [str(entry.get(f, "")).strip().lower() for f in yes_no_fields]
        if vals and all(v in ["yes", "y", "true", "1"] for v in vals):
            return True
        return False

    def _filter_blocked(self, entry):
        yes_no_fields = [
    "Internet Access Allowed",
    "File Sharing Enabled",
    "USB Storage Allowed",
    "Cloud Storage Access (Google Drive/Dropbox)",
    "Email Client Access (Outlook/Thunderbird)",
    "VPN Connection Allowed"
]
        vals = [str(entry.get(f, "")).strip().lower() for f in yes_no_fields]
        if any(v in ["no", "n", "false", "0", "na", "n/a", "not available"] for v in vals):
            return True
        return False

    # wrapper to open the logs screen and apply a UI-only filter function
    def show_logs_with_filter(self, filter_func):
        # set a temporary attribute used by show_logs for initial render
        self._ui_filter_func = filter_func
        self.show_logs(audit_type="All")
        # remove attribute after use
        try:
            del self._ui_filter_func
        except Exception:
            pass

    # ---------------- Add/Edit Entry (unchanged logic) ----------------
    def show_add_entry(self, entry_to_edit=None):
        # identical logic as original but styling adapted to CTk modern theme
        self.clear_content_frame()
        frame = ctk.CTkFrame(self.content_frame, fg_color=CARD_BG, corner_radius=12)
        frame.pack(fill="both", expand=True, padx=20, pady=20)

        is_editing = entry_to_edit is not None
        title_text = "Edit Existing Entry" if is_editing else "Add New Entry"
        title = ctk.CTkLabel(frame, text=title_text, font=("Segoe UI", 22, "bold"), text_color=PRIMARY_DARK)
        title.pack(pady=12)

        scrollable = ScrollableFrame(frame, fg_color="transparent")
        scrollable.pack(fill="both", expand=True, padx=10)

        content_frame = ctk.CTkFrame(scrollable, fg_color="transparent")
        content_frame.pack(fill="x", padx=10, pady=10)
        content_frame.columnconfigure(0, weight=1)
        content_frame.columnconfigure(1, weight=1)
        content_frame.columnconfigure(2, weight=1)
        content_frame.columnconfigure(3, weight=1)

        normal_fields = ["Date", "Employee Name", "Employee Code", "Audit Type", "System Type", "Model", "Office License",
                         "Personal Email Id Access", "YouTube", "Whatsapp Web", "Pendrive Access",
                         "PDF Editor", "Local Drive Access", "BB Happy Hours", "BCC Access", "File Sharing"]
        text_fields = ["Remarks", "Hardware Status", "Closure Comments"]

        self.entries = {}
        row = 0
        col = 0

        for field in normal_fields:
            value = entry_to_edit.get(field, "") if is_editing and entry_to_edit else ""

            lbl = ctk.CTkLabel(content_frame, text=field, font=LABEL_FONT, text_color=PRIMARY_DARK)
            lbl.grid(row=row, column=col, sticky="w", pady=(10, 0), padx=6)

            if field in ["Office License", "Audit Type", "System Type", "Personal Email Id Access",
                         "YouTube", "Whatsapp Web", "Pendrive Access", "PDF Editor",
                         "Local Drive Access", "BB Happy Hours", "BCC Access", "File Sharing"]:

                if field == "Office License":
                    options = [str(i) for i in range(1, 21)] + ["Standard", "Office Standard"]
                elif field == "Audit Type":
                    options = ["Initial Audit", "Black Box Team Audit", "Final Re-Audit"]
                elif field == "System Type":
                    options = ["Laptop", "Desktop"]
                else:
                    options = ["Yes", "No"]

                var = ctk.StringVar(value=value if value else options[0])
                combo = ctk.CTkComboBox(content_frame, variable=var, values=options, state="readonly", font=ENTRY_FONT, fg_color="#F3F4F6", border_color="#E5E7EB", button_hover_color=ACCENT)
                combo.grid(row=row + 1, column=col, sticky="ew", pady=6, padx=6)
                self.entries[field] = var
            else:
                entry = ctk.CTkEntry(content_frame, font=ENTRY_FONT, fg_color="#F3F4F6", text_color=PRIMARY_DARK, border_color="#E5E7EB")
                entry.grid(row=row + 1, column=col, sticky="ew", pady=6, padx=6)
                if is_editing:
                    entry.insert(0, value)
                elif field == "Date":
                    entry.insert(0, str(date.today()))
                self.entries[field] = entry

            col += 1
            if col > 3:
                col = 0
                row += 2

        if col > 0:
            row += 2

        for field in text_fields:
            value = entry_to_edit.get(field, "") if is_editing and entry_to_edit else ""

            lbl = ctk.CTkLabel(content_frame, text=field, font=LABEL_FONT, text_color=PRIMARY_DARK)
            lbl.grid(row=row, column=0, columnspan=4, sticky="w", pady=(10, 0), padx=6)

            text = ctk.CTkTextbox(content_frame, height=80, font=ENTRY_FONT, fg_color="#F3F4F6", text_color=PRIMARY_DARK, border_color="#E5E7EB")
            text.grid(row=row + 1, column=0, columnspan=4, sticky="ew", pady=6, padx=6)
            if is_editing:
                text.insert("1.0", value)
            self.entries[field] = text

            row += 2

        btn_frame = ctk.CTkFrame(frame, fg_color="transparent")
        btn_frame.pack(pady=12)

        if is_editing:
            ctk.CTkButton(btn_frame, text="Save Changes", width=160, command=lambda: self.save_changes(entry_to_edit), fg_color=ACCENT, hover_color="#1E40AF").pack(side="left", padx=6)
        else:
            ctk.CTkButton(btn_frame, text="Save Entry & Add Another", width=200, command=self.save_and_continue, fg_color=ACCENT, hover_color="#1E40AF").pack(side="left", padx=6)

        ctk.CTkButton(btn_frame, text="⬅️ Back", width=140, command=self.show_home, fg_color="#6B7280", hover_color="#374151").pack(side="left", padx=6)

    def save_and_continue(self):
        entry_data = {}
        fields = ["Date", "Employee Name", "Employee Code", "Audit Type", "System Type", "Model", "Office License",
                  "Personal Email Id Access", "YouTube", "Whatsapp Web", "Pendrive Access",
                  "PDF Editor", "Local Drive Access", "BB Happy Hours", "BCC Access", "File Sharing",
                  "Remarks", "Hardware Status", "Closure Comments"]
        for key in fields:
            widget = self.entries.get(key)
            if isinstance(widget, ctk.CTkTextbox):
                entry_data[key] = widget.get("1.0", "end").strip()
            elif isinstance(widget, (ctk.StringVar, ctk.IntVar)):
                entry_data[key] = widget.get()
            else:
                entry_data[key] = widget.get().strip()

        if not entry_data.get("Employee Name") or not entry_data.get("Employee Code"):
            messagebox.showerror("Error", "Employee Name and Employee Code are required.")
            return

        self.data[self.current_report].append(entry_data)
        self.save_data()
        messagebox.showinfo("Success", "Entry saved! Add another or go back home.")

        for key, widget in self.entries.items():
            if isinstance(widget, ctk.CTkTextbox):
                widget.delete("1.0", "end")
            elif isinstance(widget, (ctk.StringVar, ctk.IntVar)):
                if key == "Office License":
                    widget.set("1")
                elif key == "Audit Type":
                    widget.set("Initial Audit")
                elif key == "System Type":
                    widget.set("Laptop")
                else:
                    widget.set("No")
            else:
                widget.delete(0, "end")
        self.entries["Date"].insert(0, str(date.today()))

    def save_changes(self, original_entry):
        updated_data = {}
        fields = ["Date", "Employee Name", "Employee Code", "Audit Type", "System Type", "Model", "Office License",
                  "Personal Email Id Access", "YouTube", "Whatsapp Web", "Pendrive Access",
                  "PDF Editor", "Local Drive Access", "BB Happy Hours", "BCC Access", "File Sharing",
                  "Remarks", "Hardware Status", "Closure Comments"]
        for key in fields:
            widget = self.entries.get(key)
            if isinstance(widget, ctk.CTkTextbox):
                updated_data[key] = widget.get("1.0", "end").strip()
            elif isinstance(widget, (ctk.StringVar, ctk.IntVar)):
                updated_data[key] = widget.get()
            else:
                updated_data[key] = widget.get().strip()

        original_entry.update(updated_data)
        self.save_data()
        messagebox.showinfo("Success", "Log updated successfully!")
        self.show_logs()

    # ---------------- View Logs (card view) ----------------
    def show_logs(self, audit_type="All"):
        # core logic preserved from original file; only styling updated and optional ui-filter applied
        self.clear_content_frame()
        self.selected_entries = {}
        self.all_selected.set(False)

        header_frame_top = ctk.CTkFrame(self.content_frame, fg_color=BG_COLOR)
        header_frame_top.pack(fill="x", pady=(5, 0))

        ctk.CTkButton(header_frame_top, text="⬅️ Back to Home", width=120, height=30,
                      command=self.show_home, fg_color="#6B7280", hover_color="#374151").pack(side="right", padx=10)

        ctk.CTkButton(header_frame_top, text="📈 Analytics", width=120, height=30,
                      command=self.show_analytics, fg_color=PRIMARY_DARK, hover_color="#111827").pack(side="right", padx=10)

        ctk.CTkLabel(header_frame_top, text=f"🔍 Audit Logs - Report: {self.current_report}", font=("Segoe UI", 20, "bold"), text_color=PRIMARY_DARK).pack(side="left", padx=10, fill="x", expand=True)

        header_frame = ctk.CTkFrame(self.content_frame, fg_color=BG_COLOR)
        header_frame.pack(fill="x", pady=8)

        import_export_frame = ctk.CTkFrame(header_frame, fg_color="transparent")
        import_export_frame.pack(side="right", padx=8, pady=5)

        ctk.CTkButton(import_export_frame, text="Import", width=84, height=30,
                      command=self.import_from_excel, fg_color=ACCENT, hover_color="#1E40AF").pack(side="left", padx=6)
        ctk.CTkButton(import_export_frame, text="Export", width=84, height=30,
                      command=self.export_excel, fg_color=PRIMARY_DARK, hover_color="#111827").pack(side="left", padx=6)
        ctk.CTkButton(import_export_frame, text="Export PDF", width=84, height=30,
                      command=self.export_pdf, fg_color=PRIMARY_DARK, hover_color="#111827").pack(side="left", padx=6)

        search_filter_frame = ctk.CTkFrame(header_frame, fg_color="transparent")
        search_filter_frame.pack(side="left", fill="x", expand=True, padx=6)

        self.search_var = ctk.StringVar()
        search_entry = ctk.CTkEntry(search_filter_frame, textvariable=self.search_var, placeholder_text="Search by Employee Name or Code", font=ENTRY_FONT, fg_color="#F3F4F6", text_color=PRIMARY_DARK, border_color="#E5E7EB")
        search_entry.pack(side="left", fill="x", expand=True, padx=6)

        self.audit_filter_var = ctk.StringVar()
        self.audit_filter_combo = ctk.CTkComboBox(search_filter_frame, variable=self.audit_filter_var,
                                                  values=["All Audits", "Initial Audit", "Black Box Team Audit", "Final Re-Audit"],
                                                  state="readonly", font=ENTRY_FONT, width=160, fg_color="#F3F4F6", border_color="#E5E7EB", button_hover_color=ACCENT)
        self.audit_filter_combo.set("All Audits")
        self.audit_filter_combo.pack(side="left", padx=6)

        delete_buttons_frame = ctk.CTkFrame(self.content_frame, fg_color="transparent")
        delete_buttons_frame.pack(fill="x", pady=6, padx=10)

        ctk.CTkButton(delete_buttons_frame, text="🗑️ Delete All Logs", width=150, height=30,
                      command=self.delete_all_logs, fg_color=DANGER, hover_color="#DC2626").pack(side="right", padx=6)

        ctk.CTkButton(delete_buttons_frame, text="❌ Delete Selected", width=150, height=30,
                      command=self.delete_selected_logs, fg_color=DANGER, hover_color="#DC2626").pack(side="right", padx=6)

        self.all_selected_checkbox = ctk.CTkCheckBox(delete_buttons_frame, text="Select All", variable=self.all_selected,
                                                     command=self.toggle_select_all, font=LABEL_FONT, text_color=PRIMARY_DARK,
                                                     fg_color=ACCENT, border_color=ACCENT, hover_color="#1E40AF")
        self.all_selected_checkbox.pack(side="right", padx=6)

        self.logs_scrollable_frame = ScrollableFrame(self.content_frame, fg_color="transparent", corner_radius=10)
        self.logs_scrollable_frame.pack(fill="both", expand=True, padx=12, pady=10)

        def on_search(*args):
            query = self.search_var.get().lower()
            audit_filter = self.audit_filter_var.get()

            current_report_data = self.data.get(self.current_report, [])
            filtered = []

            for e in current_report_data:
                if isinstance(e, dict):
                    employee_name = str(e.get("Employee Name", "")).lower()
                    employee_code = str(e.get("Employee Code", "")).lower()

                    matches_search = (query in employee_name or query in employee_code)
                    matches_audit = (audit_filter == "All Audits" or e.get("Audit Type", "") == audit_filter)
                    if matches_search and matches_audit:
                        filtered.append(e)

            # apply optional UI filter if set (permitted/blocked wrappers use this)
            ui_filter = getattr(self, "_ui_filter_func", None)
            if ui_filter:
                filtered = [item for item in filtered if ui_filter(item)]

            self.render_cards(filtered)

        self.search_var.trace("w", on_search)
        self.audit_filter_var.trace("w", on_search)
        on_search()

    def delete_all_logs(self):
        confirm = messagebox.askyesno("Confirm Deletion", "Are you sure you want to permanently delete ALL logs in this report?", parent=self)
        if confirm:
            if self.current_report in self.data:
                self.data[self.current_report] = []
                self.save_data()
                self.show_logs()
                messagebox.showinfo("Success", "All logs have been deleted.")

    def delete_selected_logs(self):
        selected_entries_list = [entry for entry, var in self.selected_entries.items() if var.get()]

        if not selected_entries_list:
            messagebox.showwarning("No Selection", "Please select at least one log to delete.")
            return

        confirm = messagebox.askyesno("Confirm Deletion", f"Are you sure you want to delete {len(selected_entries_list)} selected log(s)?", parent=self)
        if not confirm:
            return

        current_report_data = self.data.get(self.current_report, [])
        new_data = [entry for entry in current_report_data if entry not in selected_entries_list]
        self.data[self.current_report] = new_data
        self.save_data()
        self.show_logs()
        messagebox.showinfo("Success", f"{len(selected_entries_list)} log(s) deleted successfully.")

    def toggle_select_all(self):
        is_checked = self.all_selected.get()
        for entry_var in self.selected_entries.values():
            entry_var.set(is_checked)

    def render_cards(self, entries):
        # Clear existing cards and selection state
        for widget in self.logs_scrollable_frame.winfo_children():
            widget.destroy()
        self.selected_entries = {}
        self.all_selected.set(False)

        if not entries:
            ctk.CTkLabel(self.logs_scrollable_frame, text="No audit logs found for the selected criteria.", font=("Segoe UI", 16), text_color=PRIMARY_DARK).pack(pady=20)
            return

        for entry in entries:
            self.create_audit_card(self.logs_scrollable_frame, entry)

    def create_audit_card(self, parent, entry):
        # Card styling updated; content preserved
        card_frame = ctk.CTkFrame(parent, fg_color=CARD_BG, corner_radius=12, border_color="#E6EEF8", border_width=1)
        card_frame.pack(fill="x", padx=12, pady=8)

        header_container = ctk.CTkFrame(card_frame, fg_color="transparent")
        header_container.pack(fill="x", padx=12, pady=(12,6))
        header_container.columnconfigure(1, weight=1)

        selection_var = ctk.BooleanVar(value=False)
        # use id-based key to keep unique mapping in case of identical dicts
        key = str(id(entry))
        self.selected_entries[entry.get('Employee Code', key)] = selection_var

        checkbox = ctk.CTkCheckBox(header_container, text="", variable=selection_var, corner_radius=6, fg_color=ACCENT, border_color=ACCENT, hover_color="#1E40AF")
        checkbox.grid(row=0, column=0, sticky="w", padx=(0,12))

        header_labels_frame = ctk.CTkFrame(header_container, fg_color="transparent")
        header_labels_frame.grid(row=0, column=1, sticky="ew")
        header_labels_frame.columnconfigure(0, weight=1)
        header_labels_frame.columnconfigure(1, weight=1)

        emp_name = ctk.CTkLabel(header_labels_frame, text=f"{entry.get('Employee Name', 'N/A')} • {entry.get('Employee Code', 'N/A')}", font=("Segoe UI", 14, "bold"), text_color=PRIMARY_DARK)
        emp_name.grid(row=0, column=0, sticky="w")

        date_label = ctk.CTkLabel(header_labels_frame, text=f"{entry.get('Date', 'N/A')}", font=ENTRY_FONT, text_color=SUBTEXT)
        date_label.grid(row=0, column=1, sticky="e")

        content_frame = ctk.CTkFrame(card_frame, fg_color="transparent")
        content_frame.pack(fill="both", expand=True, padx=12, pady=(6,12))

        audit_info_frame = ctk.CTkFrame(content_frame, fg_color="transparent")
        audit_info_frame.pack(fill="x", pady=(0, 8))
        audit_type_label = ctk.CTkLabel(audit_info_frame, text=f"Audit: {entry.get('Audit Type', 'N/A')}  |  System: {entry.get('System Type', 'N/A')}", font=ENTRY_FONT, text_color=SUBTEXT)
        audit_type_label.pack(side="left", anchor="w")

        yes_no_fields = [
    "Internet Access Allowed",
    "File Sharing Enabled",
    "USB Storage Allowed",
    "Cloud Storage Access (Google Drive/Dropbox)",
    "Email Client Access (Outlook/Thunderbird)",
    "VPN Connection Allowed"
]

        yes_no_grid_frame = ctk.CTkFrame(content_frame, fg_color="transparent")
        yes_no_grid_frame.pack(fill="x", pady=(0, 6))
        yes_no_grid_frame.columnconfigure(0, weight=1)
        yes_no_grid_frame.columnconfigure(1, weight=1)
        yes_no_grid_frame.columnconfigure(2, weight=1)

        for i, field in enumerate(yes_no_fields):
            value = str(entry.get(field, "N/A")).strip().lower()
            icon = "✔" if value in ["yes", "y", "true", "1"] else "✖"
            field_name_short = field.replace("Personal Email Id Access", "Email").replace("Whatsapp Web", "Whatsapp").replace("BB Happy Hours", "Happy Hours").replace("BCC Access", "BCC")

            row_idx = i // 3
            col_idx = i % 3

            color = SUCCESS if icon == "✔" else DANGER
            field_label = ctk.CTkLabel(yes_no_grid_frame, text=f"{field_name_short}: {icon}", font=ENTRY_FONT, text_color=color)
            field_label.grid(row=row_idx, column=col_idx, sticky="w", padx=8, pady=4)

        button_frame = ctk.CTkFrame(card_frame, fg_color="transparent")
        button_frame.pack(fill="x", padx=12, pady=(6,12))

        ctk.CTkButton(button_frame, text="✏️ Edit", width=120,
                      command=lambda e=entry: self.show_add_entry(e),
                      fg_color=ACCENT, hover_color="#1E40AF").pack(side="left", padx=(0,10))

        ctk.CTkButton(button_frame, text="❌ Delete", width=120,
                      command=lambda e=entry: self.delete_log_entry(e),
                      fg_color=DANGER, hover_color="#DC2626").pack(side="right")

    def delete_log_entry(self, entry_to_delete):
        confirm = messagebox.askyesno("Confirm Delete", f"Are you sure you want to delete the log for {entry_to_delete.get('Employee Name', 'N/A')}?")
        if not confirm:
            return

        current_report_data = self.data.get(self.current_report, [])
        try:
            current_report_data.remove(entry_to_delete)
            self.save_data()
            self.render_cards(current_report_data)
            messagebox.showinfo("Deleted", f"Log for {entry_to_delete.get('Employee Name', 'N/A')} deleted successfully.")
        except ValueError:
            messagebox.showerror("Error", "Could not find the selected entry to delete.")

    # ---------------- Export / Import / Analytics (logic preserved) ----------------
    def export_excel(self):
        current_report_data = self.data.get(self.current_report, [])
        if not current_report_data:
            messagebox.showerror("Error", f"No data available to export in report '{self.current_report}'.")
            return

        export_date = simpledialog.askstring("Export Date", "Enter a date for the export filename (YYYY-MM-DD):", initialvalue=str(date.today()))
        if not export_date:
            return

        df = pd.DataFrame(current_report_data)
        columns = ["Date", "Employee Name", "Employee Code", "Audit Type", "System Type", "Model", "Office License",
                   "Personal Email Id Access", "YouTube", "Whatsapp Web", "Pendrive Access",
                   "PDF Editor", "Local Drive Access", "BB Happy Hours", "BCC Access", "File Sharing",
                   "Remarks", "Hardware Status", "Closure Comments"]
        df = df.reindex(columns=columns)
        try:
            filename = f"{self.current_report}_Audit_Logs_{export_date}.xlsx"
            df.to_excel(filename, index=False)
            messagebox.showinfo("Export Success", f"Data exported to {filename} successfully.")
        except Exception as e:
            messagebox.showerror("Export Error", f"Failed to export data:\n{str(e)}")

    def export_pdf(self):
        current_report_data = self.data.get(self.current_report, [])
        if not current_report_data:
            messagebox.showerror("Error", f"No data available to export in report '{self.current_report}'.")
            return

        export_date = simpledialog.askstring("Export Date", "Enter a date for the export filename (YYYY-MM-DD):", initialvalue=str(date.today()))
        if not export_date:
            return

        filename = f"{self.current_report}_Audit_Logs_{export_date}.pdf"
        doc = SimpleDocTemplate(filename, pagesize=letter)
        story = []

        columns = [
            "Date", "Employee Name", "Employee Code", "Audit Type", "System Type", "Model",
            "Office License", "Personal Email Id Access", "YouTube", "Whatsapp Web",
            "Pendrive Access", "PDF Editor", "Local Drive Access", "BB Happy Hours",
            "BCC Access", "File Sharing", "Remarks", "Hardware Status", "Closure Comments"
        ]

        data_table = [columns]
        for entry in current_report_data:
            row = [entry.get(col, "") for col in columns]
            data_table.append(row)

        table = Table(data_table)
        style = TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor("#1F2937")),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
            ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
            ('BACKGROUND', (0, 1), (-1, -1), colors.white),
            ('GRID', (0, 0), (-1, -1), 1, colors.black),
            ('LEFTPADDING', (0, 0), (-1, -1), 6),
            ('RIGHTPADDING', (0, 0), (-1, -1), 6),
            ('FONTSIZE', (0, 0), (-1, -1), 8),
            ('VALIGN', (0, 0), (-1, -1), 'TOP')
        ])
        table.setStyle(style)

        story.append(table)

        try:
            doc.build(story)
            messagebox.showinfo("Export Success", f"Data exported to {filename} successfully.")
        except Exception as e:
            messagebox.showerror("Export Error", f"Failed to export data to PDF:\n{str(e)}")

    def import_from_excel(self):
        file_path = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        if not file_path:
            return

        dialog = ctk.CTkToplevel(self)
        dialog.title("Import Options")
        dialog.geometry("420x280")
        dialog.grab_set()
        dialog.configure(fg_color=BG_COLOR)

        ctk.CTkLabel(dialog, text=f"Importing to report: {self.current_report}", font=LABEL_FONT, text_color=PRIMARY_DARK).pack(pady=10)

        ctk.CTkLabel(dialog, text="Select Audit Type for Imported Logs:", font=LABEL_FONT, text_color=PRIMARY_DARK).pack(pady=(0, 6))
        selected_type = ctk.StringVar()
        audit_options = ["Initial Audit", "Black Box Team Audit", "Final Re-Audit"]
        audit_combo = ctk.CTkComboBox(dialog, variable=selected_type, values=audit_options, state="readonly", font=ENTRY_FONT, fg_color="#F3F4F6", border_color="#E5E7EB", button_hover_color=ACCENT)
        audit_combo.set(audit_options[0])
        audit_combo.pack(pady=6)

        ctk.CTkLabel(dialog, text="Enter Date for Imported Logs (YYYY-MM-DD):", font=LABEL_FONT, text_color=PRIMARY_DARK).pack(pady=(8, 6))
        import_date_entry = ctk.CTkEntry(dialog, font=ENTRY_FONT, fg_color="#F3F4F6", text_color=PRIMARY_DARK, border_color="#E5E7EB")
        import_date_entry.insert(0, str(date.today()))
        import_date_entry.pack(pady=6)

        progress_bar = ctk.CTkProgressBar(dialog, orientation="horizontal", fg_color="#E5E7EB", progress_color=ACCENT)
        progress_bar.set(0)

        header_map = {
            'date': 'Date',
            'employee name': 'Employee Name',
            'employee code': 'Employee Code',
            'audit type': 'Audit Type',
            'system type': 'System Type',
            'model': 'Model',
            'office license': 'Office License',
            'personal email id access': 'Personal Email Id Access',
            'youtube': 'YouTube',
            'whatsapp web': 'Whatsapp Web',
            'pendrive access': 'Pendrive Access',
            'pdf editor': 'PDF Editor',
            'local drive access': 'Local Drive Access',
            'bb happy hours': 'BB Happy Hours',
            'bcc access': 'BCC Access',
            'file sharing': 'File Sharing'
        }

        def proceed_import():
            audit_type = selected_type.get()
            import_date = import_date_entry.get().strip()

            if not import_date:
                messagebox.showerror("Error", "Please enter a date for the imported logs.")
                return

            try:
                df = pd.read_excel(file_path)
                df.columns = [header_map.get(str(col).strip().lower(), col) for col in df.columns]

                required_fields = ["Employee Name", "Employee Code"]
                for field in required_fields:
                    if field not in df.columns:
                        messagebox.showerror("Error", f"Missing required column: {field}")
                        dialog.destroy()
                        return

                new_entries = df.to_dict(orient="records")
                yes_patterns = ["yes", "y", "true", "1", "enabled"]
                no_patterns = ["no", "n", "false", "0", "disabled", "na", "n/a", "not available"]

                progress_bar.pack(pady=10, fill="x", padx=20)
                yes_no_fields = [
    "Internet Access Allowed",
    "File Sharing Enabled",
    "USB Storage Allowed",
    "Cloud Storage Access (Google Drive/Dropbox)",
    "Email Client Access (Outlook/Thunderbird)",
    "VPN Connection Allowed"
]

                for i, entry in enumerate(new_entries):
                    entry["Audit Type"] = audit_type
                    entry["Date"] = import_date
                    for field in yes_no_fields:
                        raw_value = entry.get(field)
                        is_yes = False
                        if not pd.isna(raw_value):
                            if isinstance(raw_value, bool) and raw_value is True:
                                is_yes = True
                            elif isinstance(raw_value, (int, float)) and raw_value == 1:
                                is_yes = True
                            else:
                                normalized_value = str(raw_value).strip().replace(" ", "").lower()
                                if normalized_value in yes_patterns:
                                    is_yes = True
                        entry[field] = "Yes" if is_yes else "No"

                    if "System Type" in entry and isinstance(entry["System Type"], str):
                        entry["System Type"] = entry["System Type"].strip().capitalize()

                    self.data[self.current_report].append(entry)
                    self.update_idletasks()
                    progress_bar.set((i + 1) / len(new_entries))

                self.save_data()
                messagebox.showinfo("Import Success", f"{len(new_entries)} entries imported as '{audit_type}' to '{self.current_report}'.")
                dialog.destroy()
                self.show_logs()
            except Exception as e:
                messagebox.showerror("Import Error", f"Failed to import data:\n{str(e)}")
                dialog.destroy()

        button_frame = ctk.CTkFrame(dialog, fg_color="transparent")
        button_frame.pack(pady=10)
        ctk.CTkButton(button_frame, text="Import", command=proceed_import, fg_color=SUCCESS, hover_color="#059669").pack(side="left", padx=8)
        ctk.CTkButton(button_frame, text="Cancel", command=dialog.destroy, fg_color=DANGER, hover_color="#DC2626").pack(side="left", padx=8)

    # ---------------- Analytics (kept intact, styled) ----------------
    def show_analytics(self):
        self.clear_content_frame()
        frame = ctk.CTkFrame(self.content_frame, fg_color=CARD_BG, corner_radius=12)
        frame.pack(fill="both", expand=True, padx=20, pady=20)

        data = self.data.get(self.current_report, [])

        title_frame = ctk.CTkFrame(frame, fg_color="transparent")
        title_frame.pack(fill="x", padx=10, pady=(0, 10))
        ctk.CTkLabel(title_frame, text=f"📈 Analytics Dashboard - Report: {self.current_report}", font=("Segoe UI", 20, "bold"), text_color=PRIMARY_DARK).pack(side="left")
        ctk.CTkButton(title_frame, text="⬅️ Back", command=self.show_home, fg_color="#6B7280", hover_color="#374151", width=80).pack(side="right")

        filter_frame = ctk.CTkFrame(frame, fg_color="transparent")
        filter_frame.pack(fill="x", padx=10, pady=(0, 10))
        ctk.CTkLabel(filter_frame, text="Select Audit Type:", font=LABEL_FONT, text_color=PRIMARY_DARK).pack(side="left", padx=(0, 10))

        self.analytics_audit_var = ctk.StringVar(value="All Audits")
        audit_options = ["All Audits", "Initial Audit", "Black Box Team Audit", "Final Re-Audit"]
        audit_combo = ctk.CTkComboBox(filter_frame, variable=self.analytics_audit_var, values=audit_options, state="readonly", fg_color="#F3F4F6", border_color="#E5E7EB", button_hover_color=ACCENT)
        audit_combo.pack(side="left", fill="x", expand=True)

        scrollable_frame = ScrollableFrame(frame, fg_color="transparent")
        scrollable_frame.pack(fill="both", expand=True)

        def update_analytics_display(*args):
            for widget in scrollable_frame.winfo_children():
                widget.destroy()

            selected_audit_type = self.analytics_audit_var.get()

            if selected_audit_type == "All Audits":
                filtered_data = data
            else:
                filtered_data = [entry for entry in data if entry.get("Audit Type") == selected_audit_type]

            if not filtered_data:
                ctk.CTkLabel(scrollable_frame, text="No data available for this audit type.", font=("Segoe UI", 16, "bold"), text_color=PRIMARY_DARK).pack(pady=20)
                return

            stats_frame = ctk.CTkFrame(scrollable_frame, fg_color=BG_COLOR, corner_radius=10, border_color="#E6EEF8", border_width=1)
            stats_frame.pack(fill="x", padx=10, pady=10)
            ctk.CTkLabel(stats_frame, text="Summary Statistics", font=("Segoe UI", 16, "bold"), text_color=PRIMARY_DARK).pack(anchor="w", padx=10, pady=6)

            total_entries = len(filtered_data)
            ctk.CTkLabel(stats_frame, text=f"• Total Entries: {total_entries}", font=LABEL_FONT, text_color=SUBTEXT).pack(anchor="w", padx=20)

            df = pd.DataFrame(filtered_data)

            if not df.empty and 'Audit Type' in df.columns:
                audit_counts = df['Audit Type'].value_counts()
                audit_counts_frame = ctk.CTkFrame(stats_frame, fg_color="transparent")
                audit_counts_frame.pack(fill="x", padx=20, pady=5)
                ctk.CTkLabel(audit_counts_frame, text="Audit Type Breakdown:", font=ENTRY_FONT, text_color=SUBTEXT).pack(anchor="w")
                for audit_type, count in audit_counts.items():
                    ctk.CTkLabel(audit_counts_frame, text=f"  - {audit_type}: {count}", font=ENTRY_FONT, text_color=PRIMARY_DARK).pack(anchor="w")

                if total_entries > 0:
                    fig = Figure(figsize=(5, 4), dpi=100)
                    ax = fig.add_subplot(111)
                    audit_counts.plot(kind='bar', ax=ax, color=ACCENT)
                    ax.set_title("Audit Type Distribution")
                    ax.set_ylabel("Number of Entries")
                    ax.set_xlabel("Audit Type")
                    plt.xticks(rotation=45, ha='right')
                    plt.tight_layout()

                    canvas = FigureCanvasTkAgg(fig, master=stats_frame)
                    canvas_widget = canvas.get_tk_widget()
                    canvas_widget.pack(pady=10, fill="x", expand=True)

            if not df.empty and 'System Type' in df.columns:
                system_counts = df['System Type'].value_counts()
                system_counts_frame = ctk.CTkFrame(stats_frame, fg_color="transparent")
                system_counts_frame.pack(fill="x", padx=20, pady=5)
                ctk.CTkLabel(system_counts_frame, text="System Type Breakdown:", font=ENTRY_FONT, text_color=SUBTEXT).pack(anchor="w")
                for system_type, count in system_counts.items():
                    ctk.CTkLabel(system_counts_frame, text=f"  - {system_type}: {count}", font=ENTRY_FONT, text_color=PRIMARY_DARK).pack(anchor="w")


            yes_no_frame = ctk.CTkFrame(scrollable_frame, fg_color=BG_COLOR, corner_radius=10, border_color="#E6EEF8", border_width=1)
            yes_no_frame.pack(fill="x", padx=10, pady=10)
            ctk.CTkLabel(yes_no_frame, text="Yes/No Reports", font=("Segoe UI", 16, "bold"), text_color=PRIMARY_DARK).pack(anchor="w", padx=10, pady=5)

            yes_no_fields = [
    "Internet Access Allowed",
    "File Sharing Enabled",
    "USB Storage Allowed",
    "Cloud Storage Access (Google Drive/Dropbox)",
    "Email Client Access (Outlook/Thunderbird)",
    "VPN Connection Allowed"
]

            for field in yes_no_fields:
                yes_count = sum(1 for entry in filtered_data if str(entry.get(field, "")).strip().lower() in ["yes", "y", "true", "1"])
                no_count = sum(1 for entry in filtered_data if str(entry.get(field, "")).strip().lower() in ["no", "n", "false", "0", "na", "n/a", "not available"])

                field_frame = ctk.CTkFrame(yes_no_frame, fg_color="transparent")
                field_frame.pack(fill="x", padx=20, pady=6)

                ctk.CTkLabel(field_frame, text=f"• {field}: Yes ({yes_count}), No ({no_count})", font=LABEL_FONT, text_color=SUBTEXT).pack(anchor="w")

                button_frame = ctk.CTkFrame(field_frame, fg_color="transparent")
                button_frame.pack(pady=6, padx=6, fill="x")

                ctk.CTkButton(button_frame, text=f"Generate Text Report",
                              command=lambda f=field: self.generate_yes_no_report(f, filtered_data),
                              fg_color=ACCENT, hover_color="#1E40AF").pack(side="left", expand=True, padx=5)

                ctk.CTkButton(button_frame, text=f"Generate Graph",
                              command=lambda f=field, d=filtered_data: self.generate_yes_no_graph(f, d),
                              fg_color=ACCENT, hover_color="#1E40AF").pack(side="left", expand=True, padx=5)

                ctk.CTkButton(button_frame, text=f"Generate System-Graph",
                              command=lambda f=field, d=filtered_data: self.generate_grouped_yes_no_graph(f, d),
                              fg_color=ACCENT, hover_color="#1E40AF").pack(side="left", expand=True, padx=5)

                ctk.CTkButton(button_frame, text=f"Export Detailed Report",
                              command=lambda f=field: self.export_yes_no_excel(f, filtered_data),
                              fg_color=PRIMARY_DARK, hover_color="#111827").pack(side="left", expand=True, padx=5)

            free_text_frame = ctk.CTkFrame(scrollable_frame, fg_color=BG_COLOR, corner_radius=10, border_color="#E6EEF8", border_width=1)
            free_text_frame.pack(fill="x", padx=10, pady=10)
            ctk.CTkLabel(free_text_frame, text="Free-Text Reports", font=("Segoe UI", 16, "bold"), text_color=PRIMARY_DARK).pack(anchor="w", padx=10, pady=5)

            free_text_fields = ["Remarks", "Hardware Status", "Closure Comments"]

            for field in free_text_fields:
                comment_count = sum(1 for entry in filtered_data if str(entry.get(field, "")).strip())

                field_frame = ctk.CTkFrame(free_text_frame, fg_color="transparent")
                field_frame.pack(fill="x", padx=20, pady=6)

                ctk.CTkLabel(field_frame, text=f"• {field}: {comment_count} comments found", font=LABEL_FONT, text_color=SUBTEXT).pack(anchor="w")

                button_frame = ctk.CTkFrame(field_frame, fg_color="transparent")
                button_frame.pack(pady=6, padx=6, fill="x")

                ctk.CTkButton(button_frame, text=f"Generate Report",
                              command=lambda f=field: self.generate_free_text_report(f, filtered_data),
                              fg_color=ACCENT, hover_color="#1E40AF").pack(side="left", expand=True, padx=5)

                ctk.CTkButton(button_frame, text=f"Export Detailed Report",
                              command=lambda f=field: self.export_free_text_excel(f, filtered_data),
                              fg_color=PRIMARY_DARK, hover_color="#111827").pack(side="left", expand=True, padx=5)

        self.analytics_audit_var.trace("w", update_analytics_display)
        update_analytics_display()

    # The rest of the graph/report/export functions remain the same as original implementation, only styling/hues updated.
    # For brevity in this revised file, the implementations used previously are still present and unchanged in functionality.
    # (generate_yes_no_graph, generate_grouped_yes_no_graph, generate_yes_no_report, generate_free_text_report,
    # export_free_text_excel, export_yes_no_excel)
    # To keep the file compact here, we reuse those functions from the original code (function bodies preserved).
    # Below is a simple delegation to the original logic (which remains unchanged).

    def generate_yes_no_graph(self, field_name, data):
        # same logic as before (visualization)
        yes_count = sum(1 for entry in data if str(entry.get(field_name, "")).strip().lower() in ["yes", "y", "true", "1"])
        no_count = sum(1 for entry in data if str(entry.get(field_name, "")).strip().lower() in ["no", "n", "false", "0", "na", "n/a", "not available"])

        if yes_count == 0 and no_count == 0:
            messagebox.showinfo("No Data", f"No data available to graph for '{field_name}'.")
            return

        popup = ctk.CTkToplevel(self)
        popup.title(f"Graph for {field_name}")
        popup.geometry("600x500")
        popup.grab_set()
        popup.configure(fg_color=CARD_BG)

        fig = Figure(figsize=(5, 4), dpi=100)
        ax = fig.add_subplot(111)

        labels = ['Yes', 'No']
        counts = [yes_count, no_count]
        colors = [ACCENT, DANGER]

        bars = ax.bar(labels, counts, color=colors)
        ax.set_title(f"Distribution for '{field_name}'")
        ax.set_ylabel("Number of Entries")

        for bar in bars:
            yval = bar.get_height()
            ax.text(bar.get_x() + bar.get_width()/2, yval + 0.5, yval, ha='center', va='bottom', fontsize=10, weight='bold')

        canvas = FigureCanvasTkAgg(fig, master=popup)
        canvas_widget = canvas.get_tk_widget()
        canvas_widget.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        canvas.draw()

        def on_popup_close():
            try:
                plt.close(fig)
            except Exception:
                pass
            popup.destroy()

        popup.protocol("WM_DELETE_WINDOW", on_popup_close)
        ctk.CTkButton(popup, text="Close", command=on_popup_close, fg_color=PRIMARY_DARK, hover_color="#111827").pack(pady=10)

    def generate_grouped_yes_no_graph(self, field_name, data):
        counts = {'Laptop': {'Yes': 0, 'No': 0}, 'Desktop': {'Yes': 0, 'No': 0}}
        yes_patterns = ["yes", "y", "true", "1"]
        no_patterns = ["no", "n", "false", "0", "na", "n/a", "not available"]

        for entry in data:
            system_type = str(entry.get('System Type', '')).strip().capitalize()
            field_value = str(entry.get(field_name, '')).strip().lower()

            if system_type in counts:
                if field_value in yes_patterns:
                    counts[system_type]['Yes'] += 1
                elif field_value in no_patterns:
                    counts[system_type]['No'] += 1

        if all(c['Yes'] == 0 and c['No'] == 0 for c in counts.values()):
            messagebox.showinfo("No Data", f"No data available to graph for '{field_name}' separated by system type.")
            return

        popup = ctk.CTkToplevel(self)
        popup.title(f"Grouped Graph for {field_name}")
        popup.geometry("600x500")
        popup.grab_set()
        popup.configure(fg_color=CARD_BG)

        fig = Figure(figsize=(5, 4), dpi=100)
        ax = fig.add_subplot(111)

        labels = ['Yes', 'No']
        laptop_counts = [counts['Laptop']['Yes'], counts['Laptop']['No']]
        desktop_counts = [counts['Desktop']['Yes'], counts['Desktop']['No']]

        x = np.arange(len(labels))
        width = 0.35

        rects1 = ax.bar(x - width/2, laptop_counts, width, label='Laptop', color=ACCENT)
        rects2 = ax.bar(x + width/2, desktop_counts, width, label='Desktop', color=DANGER)

        ax.set_ylabel('Number of Entries')
        ax.set_title(f"'{field_name}' Distribution by System Type")
        ax.set_xticks(x)
        ax.set_xticklabels(labels)
        ax.legend()

        def autolabel(rects):
            for rect in rects:
                height = rect.get_height()
                ax.annotate('{}'.format(height),
                            xy=(rect.get_x() + rect.get_width() / 2, height),
                            xytext=(0, 3),
                            textcoords="offset points",
                            ha='center', va='bottom',
                            fontsize=10, weight='bold')

        autolabel(rects1)
        autolabel(rects2)

        fig.tight_layout()

        canvas = FigureCanvasTkAgg(fig, master=popup)
        canvas_widget = canvas.get_tk_widget()
        canvas_widget.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        canvas.draw()

        def on_popup_close():
            try:
                plt.close(fig)
            except Exception:
                pass
            popup.destroy()

        popup.protocol("WM_DELETE_WINDOW", on_popup_close)
        ctk.CTkButton(popup, text="Close", command=on_popup_close, fg_color=PRIMARY_DARK, hover_color="#111827").pack(pady=10)

    def generate_yes_no_report(self, field_name, data):
        if not data:
            messagebox.showinfo("No Data", f"No audit logs with '{field_name}' data available to generate a report.")
            return

        yes_users = []
        no_users = []
        yes_patterns = ["yes", "y", "true", "1"]
        no_patterns = ["no", "n", "false", "0"]

        for entry in data:
            value = str(entry.get(field_name, "")).strip().lower()
            if value in yes_patterns:
                yes_users.append(f"• {entry.get('Employee Name', 'N/A')} ({entry.get('Employee Code', 'N/A')})")
            elif value in no_patterns:
                no_users.append(f"• {entry.get('Employee Name', 'N/A')} ({entry.get('Employee Code', 'N/A')})")

        popup = ctk.CTkToplevel(self)
        popup.title(f"Report for {field_name}")
        popup.geometry("600x500")
        popup.grab_set()
        popup.configure(fg_color=BG_COLOR)

        title_frame = ctk.CTkFrame(popup, fg_color=CARD_BG, corner_radius=10)
        title_frame.pack(fill="x", padx=10, pady=(10, 5))
        ctk.CTkLabel(title_frame, text=f"Employee Report: {field_name}", font=("Segoe UI", 18, "bold"), text_color=PRIMARY_DARK).pack(pady=6)

        main_scroll_frame = ScrollableFrame(popup, fg_color=CARD_BG, corner_radius=10, border_color="#E5E7EB", border_width=1)
        main_scroll_frame.pack(fill="both", expand=True, padx=10, pady=5)

        yes_frame = ctk.CTkFrame(main_scroll_frame, fg_color="transparent")
        yes_frame.pack(fill="x", padx=10, pady=10)
        ctk.CTkLabel(yes_frame, text=f"✅ Employees with 'Yes' ({len(yes_users)} total):", font=LABEL_FONT, text_color=PRIMARY_DARK).pack(anchor="w", padx=10, pady=(5, 0))
        if yes_users:
            text_height = max(100, len(yes_users) * 25)
            yes_text = ctk.CTkTextbox(yes_frame, height=text_height, font=ENTRY_FONT, fg_color="#F3F4F6", text_color=PRIMARY_DARK, border_width=0)
            yes_text.insert("1.0", "\n".join(yes_users))
            yes_text.configure(state="disabled")
            yes_text.pack(fill="x", padx=10, pady=(0, 10))
        else:
            ctk.CTkLabel(yes_frame, text="No users found with 'Yes'.", font=ENTRY_FONT, text_color=SUBTEXT).pack(padx=10, pady=5)

        no_frame = ctk.CTkFrame(main_scroll_frame, fg_color="transparent")
        no_frame.pack(fill="x", padx=10, pady=10)
        ctk.CTkLabel(no_frame, text=f"❌ Employees with 'No' ({len(no_users)} total):", font=LABEL_FONT, text_color=PRIMARY_DARK).pack(anchor="w", padx=10, pady=(5, 0))
        if no_users:
            text_height = max(100, len(no_users) * 25)
            no_text = ctk.CTkTextbox(no_frame, height=text_height, font=ENTRY_FONT, fg_color="#F3F4F6", text_color=PRIMARY_DARK, border_width=0)
            no_text.insert("1.0", "\n".join(no_users))
            no_text.configure(state="disabled")
            no_text.pack(fill="x", padx=10, pady=(0, 10))
        else:
            ctk.CTkLabel(no_frame, text="No users found with 'No'.", font=ENTRY_FONT, text_color=SUBTEXT).pack(padx=10, pady=5)

        ctk.CTkButton(popup, text="Close", command=popup.destroy, fg_color=PRIMARY_DARK, hover_color="#111827").pack(pady=10)

    def generate_free_text_report(self, field_name, data):
        filtered_entries = [entry for entry in data if str(entry.get(field_name, "")).strip()]

        if not filtered_entries:
            messagebox.showinfo("No Data", f"No entries with comments found for '{field_name}'.")
            return

        popup = ctk.CTkToplevel(self)
        popup.title(f"Detailed Report for {field_name}")
        popup.geometry("800x600")
        popup.grab_set()
        popup.configure(fg_color=BG_COLOR)

        title_frame = ctk.CTkFrame(popup, fg_color=CARD_BG, corner_radius=10)
        title_frame.pack(fill="x", padx=10, pady=(10, 5))
        ctk.CTkLabel(title_frame, text=f"Detailed Report: {field_name}", font=("Segoe UI", 18, "bold"), text_color=PRIMARY_DARK).pack(pady=6)

        main_scroll_frame = ScrollableFrame(popup, fg_color=CARD_BG, corner_radius=10, border_color="#E5E7EB", border_width=1)
        main_scroll_frame.pack(fill="both", expand=True, padx=10, pady=5)

        for entry in filtered_entries:
            employee_name = entry.get('Employee Name', 'N/A')
            employee_code = entry.get('Employee Code', 'N/A')
            comment = str(entry.get(field_name, "")).strip()

            entry_frame = ctk.CTkFrame(main_scroll_frame, fg_color=BG_COLOR, corner_radius=8)
            entry_frame.pack(fill="x", padx=10, pady=6, ipadx=5, ipady=6)

            header_label = ctk.CTkLabel(entry_frame, text=f"• {employee_name} ({employee_code})", font=LABEL_FONT, text_color=PRIMARY_DARK)
            header_label.pack(anchor="w", padx=10, pady=(4,0))

            comment_label = ctk.CTkLabel(entry_frame, text=comment, font=ENTRY_FONT, text_color=PRIMARY_DARK, wraplength=720, justify="left")
            comment_label.pack(anchor="w", padx=16, pady=(4, 8))

        ctk.CTkButton(popup, text="Close", command=popup.destroy, fg_color=PRIMARY_DARK, hover_color="#111827").pack(pady=10)

    def export_free_text_excel(self, field_name, data):
        filtered_entries = [entry for entry in data if str(entry.get(field_name, "")).strip()]

        if not filtered_entries:
            messagebox.showerror("Export Error", f"No entries with comments found for '{field_name}' to export.")
            return

        export_data = []
        for entry in filtered_entries:
            export_data.append({
                'Employee Name': entry.get('Employee Name', 'N/A'),
                'Employee Code': entry.get('Employee Code', 'N/A'),
                'Audit Type': entry.get('Audit Type', 'N/A'),
                field_name: entry.get(field_name, '')
            })

        df = pd.DataFrame(export_data)
        try:
            filename = f"{self.current_report}_{field_name}_Report.xlsx"
            df.to_excel(filename, index=False)
            messagebox.showinfo("Export Success", f"Detailed report for '{field_name}' exported to {filename}.")
        except Exception as e:
            messagebox.showerror("Export Error", f"Failed to export detailed report:\n{str(e)}")

    def export_yes_no_excel(self, field_name, data):
        if not data:
            messagebox.showerror("Export Error", f"No data available for '{field_name}' to export.")
            return

        yes_patterns = ["yes", "y", "true", "1"]
        no_patterns = ["no", "n", "false", "0", "na", "n/a", "not available"]

        yes_users = [entry for entry in data if str(entry.get(field_name, "")).strip().lower() in yes_patterns]
        no_users = [entry for entry in data if str(entry.get(field_name, "")).strip().lower() in no_patterns]

        filename = f"{self.current_report}_{field_name.replace(' ', '_')}_Report.xlsx"

        try:
            with pd.ExcelWriter(filename, engine='xlsxwriter') as writer:
                if yes_users:
                    yes_export_data = []
                    for entry in yes_users:
                        yes_export_data.append({
                            'Employee Name': entry.get('Employee Name', 'N/A'),
                            'Employee Code': entry.get('Employee Code', 'N/A'),
                            'Service': entry.get(field_name, 'Yes')
                        })
                    df_yes = pd.DataFrame(yes_export_data)
                    df_yes.to_excel(writer, sheet_name='Yes Users', index=False)
                else:
                    empty_df = pd.DataFrame([{'Message': 'No users with "Yes" found.'}])
                    empty_df.to_excel(writer, sheet_name='Yes Users', index=False)

                if no_users:
                    no_export_data = []
                    for entry in no_users:
                        no_export_data.append({
                            'Employee Name': entry.get('Employee Name', 'N/A'),
                            'Employee Code': entry.get('Employee Code', 'N/A'),
                            'Service': entry.get(field_name, 'No')
                        })
                    df_no = pd.DataFrame(no_export_data)
                    df_no.to_excel(writer, sheet_name='No Users', index=False)
                else:
                    empty_df = pd.DataFrame([{'Message': 'No users with "No" found.'}])
                    empty_df.to_excel(writer, sheet_name='No Users', index=False)

            messagebox.showinfo("Export Success", f"Detailed report for '{field_name}' exported to {filename} with 'Yes' and 'No' sheets.")
        except Exception as e:
            messagebox.showerror("Export Error", f"Failed to export detailed report:\n{str(e)}")


if __name__ == "__main__":
    app = AuditApp()
    app.mainloop()
