import requests
import json
import pandas as pd
from datetime import datetime
import tkinter as tk
from tkinter import messagebox
import ttkbootstrap as ttk
from ttkbootstrap.constants import *
from ttkbootstrap.dialogs import Messagebox
from typing import List, Dict, Optional
import threading
from pathlib import Path
import platform

# Conditional import for document generation
try:
    from docx import Document
    from docx.shared import Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.lib import colors
    # --- START: ADDED IMPORTS FOR SINHALA FONT SUPPORT ---
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    # --- END: ADDED IMPORTS ---
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False


class ModernPoliceDataViewer:
    """
    A modern GUI application for viewing and managing police officer data
    fetched from a remote API.
    """
    def __init__(self):
        self.api_url = "https://script.googleusercontent.com/macros/echo?user_content_key=AehSKLi93CHRJIYfRWZts8f-uuUd6M67ZvHSuzP4qlP4f3i3w7RJq-xCdMhLwzJUFII6uKjq1AQx0oG2fh1xmf6yUhsmIb3c43pyxLWyCPdyH-rTG2PU_d9UGWCgFE3iySkCiGXNQymNuHOyG9Tfrteonxxw0WZ83oBs3JAwPmySGyBa-eFCHiRNE0dt7Q6Y3Tx0sWqRjwqu8xZ2uM9RiW9byeBra3UJ49KnTfUHIQWbbf_wzcJ1RrGLMf29U7NQZgI5r2RrPCJ_-Ru6j4rCjVm-hiFNPuFYtw&lib=MLuMLLQyiNi48Lr_65eR7hNJwMWpZI0Sl"
        self.data: List[Dict] = []
        self.filtered_data: List[Dict] = []
        self.error_message = None  # Store error messages for main thread

        # Create GUI with modern theme
        self.root = ttk.Window(
            title="Information Technology Division",
            themename="superhero",  # Dark theme
            size=(1400, 900),
            resizable=(True, True)
        )

        self.root.minsize(1200, 700)
        self.setup_gui()

        # Load data on startup
        self.root.after(1000, self.refresh_data_async)

    def get_documents_folder(self):
        """Get the user's Documents folder path, creating it if necessary."""
        try:
            home = Path.home()
            documents_path = home / "Documents"

            # Create a subfolder for police database exports
            export_folder = documents_path / "Police_Database_Exports"
            export_folder.mkdir(parents=True, exist_ok=True)

            return export_folder
        except Exception as e:
            # Fallback to current directory if Documents folder access fails
            print(f"Warning: Could not access Documents folder ({e}). Using current directory.")
            export_folder = Path.cwd() / "Police_Database_Exports"
            export_folder.mkdir(exist_ok=True)
            return export_folder

    def setup_gui(self):
        """Setup the modern GUI components using ttkbootstrap."""
        self.main_frame = ttk.Frame(self.root, padding=20)
        self.main_frame.pack(fill=BOTH, expand=TRUE)

        self.create_header()
        self.create_search_section()
        self.create_table_section()
        self.create_status_section()

    def create_header(self):
        """Create the header section with title and action buttons."""
        header_frame = ttk.Frame(self.main_frame)
        header_frame.pack(fill=X, pady=(0, 20))

        title_frame = ttk.Frame(header_frame)
        title_frame.pack(side=LEFT, fill=X, expand=TRUE)

        ttk.Label(
            title_frame,
            text="🚔 ITD Offices Detail's",
            font=("Segoe UI", 28, "bold"),
            bootstyle=PRIMARY
        ).pack(anchor=W)

        ttk.Label(
            title_frame,
            text="Modern interface for police personnel management",
            font=("Segoe UI", 12),
            bootstyle=SECONDARY
        ).pack(anchor=W)

        button_frame = ttk.Frame(header_frame)
        button_frame.pack(side=RIGHT, padx=5)

        ttk.Button(
            button_frame, text="📊 Export CSV", command=self.export_csv,
            bootstyle=SUCCESS, width=12
        ).pack(side=LEFT, padx=(0, 10))

        ttk.Button(
            button_frame, text="🔄 Refresh", command=self.refresh_data_async,
            bootstyle=PRIMARY, width=10
        ).pack(side=LEFT, padx=(0, 10))

        ttk.Button(
            button_frame, text="ℹ️ About", command=self.show_about,
            bootstyle=INFO, width=10
        ).pack(side=LEFT)

    def show_about(self):
        """Show About dialog with application information."""
        about_window = ttk.Toplevel(self.root)
        about_window.title("About Police Officer Database")
        about_window.geometry("700x650")
        about_window.transient(self.root)
        about_window.grab_set()
        about_window.resizable(False, False)

        self.root.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - 700) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - 650) // 2
        about_window.geometry(f"+{x}+{y}")

        main_frame = ttk.Frame(about_window, padding=30)
        main_frame.pack(fill=BOTH, expand=TRUE)

        ttk.Label(main_frame, text="🚔", font=("Segoe UI", 60), bootstyle=PRIMARY).pack()
        ttk.Label(main_frame, text="Police Officer Database", font=("Segoe UI", 24, "bold"), bootstyle=PRIMARY).pack(pady=(0, 10))

        info_frame = ttk.LabelFrame(main_frame, text="Application Information", padding=20, bootstyle=INFO)
        info_frame.pack(fill=X, pady=(20, 20))

        info_text = """
Version: 1.0.0
Release Date: August 2025
Deverloper: PC 97018 Rajapaksha

Key Features:
• Modern dark theme interface & advanced search
• Real-time data fetching from API
• Export data to CSV, TXT, HTML, Word, and PDF
• Automatic export to a dedicated Documents subfolder
• Detailed officer information display
"""
        ttk.Label(info_frame, text=info_text.strip(), font=("Segoe UI", 10), justify=LEFT).pack(anchor=W)

        export_path = self.get_documents_folder()
        export_text = f"📁 Files are exported to:\n{export_path}"
        export_frame = ttk.LabelFrame(main_frame, text="Export Location", padding=15, bootstyle=WARNING)
        export_frame.pack(fill=X, pady=(0, 20))
        ttk.Label(export_frame, text=export_text, font=("Segoe UI", 10), justify=LEFT).pack(anchor=W)

        ttk.Button(main_frame, text="✕ Close", command=about_window.destroy, bootstyle=SECONDARY, width=15).pack(pady=10)

    def create_search_section(self):
        """Create the enhanced search section."""
        search_frame = ttk.LabelFrame(self.main_frame, text="🔍 Advanced Search", padding=20, bootstyle=PRIMARY)
        search_frame.pack(fill=X, pady=(0, 20))

        input_frame = ttk.Frame(search_frame)
        input_frame.pack(fill=X)
        input_frame.columnconfigure(1, weight=1)

        self.search_var = tk.StringVar()
        self.search_var.trace_add('write', self.on_search_change)
        self.search_entry = ttk.Entry(input_frame, textvariable=self.search_var, font=("Segoe UI", 11), bootstyle=PRIMARY, width=50)
        self.search_entry.grid(row=0, column=1, sticky="we", padx=(10, 10))
        ttk.Label(input_frame, text="Search:", font=("Segoe UI", 11, "bold")).grid(row=0, column=0, sticky=W)
        ttk.Button(input_frame, text="✕", command=self.clear_search, bootstyle=SECONDARY, width=3).grid(row=0, column=2)

        filter_frame = ttk.LabelFrame(search_frame, text="Search Filters", padding=10, bootstyle=INFO)
        filter_frame.pack(fill=X, pady=(15, 5))

        self.search_filters = {}
        filter_options = [
            ("name", "👤 Name"), ("id", "🆔 Police ID"), ("reg_no", "📋 Reg No"),
            ("rank", "🎖️ Rank"), ("position", "💼 Position"), ("station", "🏢 Station"),
            ("contact", "📞 Contact"), ("division", "🏛️ Division")
        ]

        for i, (key, label) in enumerate(filter_options):
            var = tk.BooleanVar(value=True)
            self.search_filters[key] = var
            cb = ttk.Checkbutton(filter_frame, text=label, variable=var, command=self.on_filter_change, bootstyle=PRIMARY)
            cb.grid(row=i // 4, column=i % 4, sticky=W, padx=5, pady=2)
            filter_frame.columnconfigure(i % 4, weight=1)

        self.loading_progress = ttk.Progressbar(search_frame, mode=INDETERMINATE, bootstyle=PRIMARY)

    def on_filter_change(self):
        if hasattr(self, 'search_timer'): self.root.after_cancel(self.search_timer)
        self.search_timer = self.root.after(100, self.perform_search)

    def create_table_section(self):
        """Create the data table section."""
        table_frame = ttk.LabelFrame(self.main_frame, text="👥 Officers List - Double-click for details", padding=15, bootstyle=SUCCESS)
        table_frame.pack(fill=BOTH, expand=TRUE)

        columns = ("No", "Rank", "Reg No", "Police ID", "Name (EN)", "Name (SI)", "Position (EN)", "Station", "Contact", "Division")
        self.tree = ttk.Treeview(table_frame, columns=columns, show=HEADINGS, height=20, bootstyle=PRIMARY)

        column_widths = {"No": 50, "Rank": 120, "Reg No": 100, "Police ID": 100, "Name (EN)": 180, "Name (SI)": 180, "Position (EN)": 150, "Station": 160, "Contact": 120, "Division": 140}

        for col in columns:
            self.tree.heading(col, text=col, anchor=W)
            self.tree.column(col, width=column_widths.get(col, 120), anchor=W, stretch=tk.YES)

        v_scroll = ttk.Scrollbar(table_frame, orient=VERTICAL, command=self.tree.yview, bootstyle=PRIMARY)
        h_scroll = ttk.Scrollbar(table_frame, orient=HORIZONTAL, command=self.tree.xview, bootstyle=PRIMARY)
        self.tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

        self.tree.pack(side=LEFT, fill=BOTH, expand=TRUE)
        v_scroll.pack(side=RIGHT, fill=Y)
        h_scroll.pack(side=BOTTOM, fill=X)

        self.tree.bind("<Double-1>", self.on_row_double_click)
        self.create_context_menu()

    def create_context_menu(self):
        """Create a right-click context menu for the treeview."""
        self.context_menu = tk.Menu(self.root, tearoff=0)
        self.context_menu.add_command(label="👤 View Details", command=self.view_selected_details)
        self.context_menu.add_separator()
        self.context_menu.add_command(label="📋 Copy Police ID", command=self.copy_selected_id)
        self.context_menu.add_command(label="📋 Copy Reg No", command=self.copy_selected_reg_no)
        self.context_menu.add_command(label="📋 Copy Name", command=self.copy_selected_name)
        self.tree.bind("<Button-3>", self.show_context_menu)

    def show_context_menu(self, event):
        item = self.tree.identify_row(event.y)
        if item:
            self.tree.selection_set(item)
            self.context_menu.post(event.x_root, event.y_root)

    def copy_selected_reg_no(self):
        if self.tree.selection():
            reg_no = self.tree.item(self.tree.selection()[0])['values'][2]
            self.root.clipboard_clear()
            self.root.clipboard_append(str(reg_no))
            Messagebox.show_info("Registration number copied.", title="Copied")

    def create_status_section(self):
        """Create the status bar section."""
        status_frame = ttk.Frame(self.main_frame, padding=(0, 5))
        status_frame.pack(fill=X, side=BOTTOM)

        self.status_var = tk.StringVar(value="Ready - Loading data...")
        ttk.Label(status_frame, textvariable=self.status_var, font=("Segoe UI", 10), bootstyle=INFO).pack(side=LEFT)

        self.record_count_var = tk.StringVar()
        ttk.Label(status_frame, textvariable=self.record_count_var, font=("Segoe UI", 10, "bold"), bootstyle=SUCCESS).pack(side=RIGHT)

    def clear_search(self):
        self.search_var.set("")

    def view_selected_details(self):
        if self.tree.selection(): self.on_row_double_click(None)

    def copy_selected_id(self):
        if self.tree.selection():
            police_id = self.tree.item(self.tree.selection()[0])['values'][3]
            self.root.clipboard_clear()
            self.root.clipboard_append(str(police_id))
            Messagebox.show_info("Police ID copied.", title="Copied")

    def copy_selected_name(self):
        if self.tree.selection():
            name = self.tree.item(self.tree.selection()[0])['values'][4]
            self.root.clipboard_clear()
            self.root.clipboard_append(str(name))
            Messagebox.show_info("Officer name copied.", title="Copied")

    def fetch_data(self) -> bool:
        """Fetch data from the API."""
        try:
            response = requests.get(self.api_url, timeout=20)
            response.raise_for_status()
            self.data = response.json()
            if not isinstance(self.data, list): self.data = [self.data]
            self.filtered_data = self.data.copy()
            self.error_message = None
            return True
        except (requests.exceptions.RequestException, json.JSONDecodeError) as e:
            self.error_message = f"API Error: {e}\nPlease check the API connection and response format."
            self.data = self.filtered_data = []
            return False

    def refresh_data_async(self):
        """Refresh data asynchronously."""
        self.loading_progress.pack(pady=10, fill=X)
        self.loading_progress.start()
        self.status_var.set("🔄 Fetching data from server...")
        threading.Thread(target=lambda: self.root.after(0, self.on_data_fetched(self.fetch_data())), daemon=True).start()

    def on_data_fetched(self, success):
        """Handle data fetch completion."""
        self.loading_progress.stop()
        self.loading_progress.pack_forget()
        self.perform_search() # This will populate tree with potentially filtered data
        if success:
            self.status_var.set("✅ Data loaded successfully.")
        else:
            self.status_var.set("❌ API connection failed.")
            if self.error_message:
                Messagebox.show_error(self.error_message, title="API Error")

    def populate_tree(self):
        """Populate the treeview with officer data."""
        self.tree.delete(*self.tree.get_children())
        for i, officer in enumerate(self.filtered_data):
            values = (
                str(i + 1),
                officer.get('rank', ''), officer.get('reg_no', ''),
                officer.get('police_id', ''), officer.get('name_en', ''),
                officer.get('name_si', ''), officer.get('position_en', ''),
                officer.get('station', ''), officer.get('contact_number', ''),
                officer.get('division', '')
            )
            tags = ('oddrow',) if i % 2 else ('evenrow',)
            self.tree.insert("", tk.END, values=values, tags=tags)

        self.tree.tag_configure('oddrow', background='#2d3e50', foreground='#ecf0f1')
        self.tree.tag_configure('evenrow', background='#34495e', foreground='#ecf0f1')

        total = len(self.data)
        filtered = len(self.filtered_data)
        self.record_count_var.set(f"📊 Showing: {filtered} of {total} officers" if filtered != total else f"📊 Total: {total} officers")

    def on_search_change(self, *args):
        if hasattr(self, 'search_timer'): self.root.after_cancel(self.search_timer)
        self.search_timer = self.root.after(300, self.perform_search)

    def perform_search(self):
        """Perform search with active filters."""
        search_term = self.search_var.get().lower().strip()
        if not search_term:
            self.filtered_data = self.data.copy()
        else:
            self.filtered_data = []
            active_filters = {key for key, var in self.search_filters.items() if var.get()}
            for officer in self.data:
                match = False
                search_fields = []
                if 'name' in active_filters: search_fields.extend([str(officer.get('name_en','')), str(officer.get('name_si',''))])
                if 'id' in active_filters: search_fields.append(str(officer.get('police_id','')))
                if 'reg_no' in active_filters: search_fields.append(str(officer.get('reg_no','')))
                if 'rank' in active_filters: search_fields.append(str(officer.get('rank','')))
                if 'position' in active_filters: search_fields.extend([str(officer.get('position_en','')), str(officer.get('position_si',''))])
                if 'station' in active_filters: search_fields.append(str(officer.get('station','')))
                if 'contact' in active_filters: search_fields.append(str(officer.get('contact_number','')))
                if 'division' in active_filters: search_fields.append(str(officer.get('division','')))

                if any(search_term in field.lower() for field in search_fields):
                    self.filtered_data.append(officer)
        self.populate_tree()

    def on_row_double_click(self, event):
        """Handle double-click on a tree row."""
        if not self.tree.selection(): return
        values = self.tree.item(self.tree.selection()[0])['values']
        police_id = str(values[3])
        officer = next((o for o in self.data if str(o.get('police_id')) == police_id), None)
        if officer: self.show_officer_details_modal(officer)

    def show_officer_details_modal(self, officer: Dict):
        """Show officer details in a modal popup."""
        modal = ttk.Toplevel(self.root)
        modal.title(f"Officer Details - {officer.get('name_en', 'Unknown')}")
        modal.geometry("900x700")
        modal.transient(self.root)
        modal.grab_set()
        self.root.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - 900) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - 700) // 2
        modal.geometry(f"+{x}+{y}")
        modal.minsize(700, 600)

        main_container = ttk.Frame(modal, padding=20)
        main_container.pack(fill=BOTH, expand=TRUE)

        canvas = tk.Canvas(main_container, highlightthickness=0)
        scrollbar = ttk.Scrollbar(main_container, orient=VERTICAL, command=canvas.yview, bootstyle=PRIMARY)
        scrollable_frame = ttk.Frame(canvas)
        scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        self.create_officer_header(scrollable_frame, officer)
        self.create_details_sections(scrollable_frame, officer)
        self.create_modal_buttons(scrollable_frame, officer, modal)

        canvas.pack(side=LEFT, fill=BOTH, expand=TRUE)
        scrollbar.pack(side=RIGHT, fill=Y)

        def on_mousewheel(event):
            if canvas.winfo_exists():
                canvas.yview_scroll(int(-1*(event.delta/120)), "units")

        modal.bind("<MouseWheel>", on_mousewheel)


    def create_officer_header(self, parent, officer):
        header_frame = ttk.LabelFrame(parent, text="👤 Officer Information", padding=20, bootstyle=PRIMARY)
        header_frame.pack(fill=X, pady=(0, 15), padx=5)
        ttk.Label(header_frame, text=officer.get('name_en', 'Unknown'), font=("Segoe UI", 20, "bold"), bootstyle=PRIMARY).pack(anchor=W)
        if officer.get('name_si'):
            ttk.Label(header_frame, text=officer.get('name_si', ''), font=("Segoe UI", 16), bootstyle=SECONDARY).pack(anchor=W)
        ttk.Label(header_frame, text=f"🎖️ {officer.get('rank', 'N/A')} - {officer.get('position_en', 'N/A')}", font=("Segoe UI", 14, "bold"), bootstyle=SUCCESS).pack(anchor=W, pady=(10, 0))
        ttk.Label(header_frame, text=f"🏢 {officer.get('station', 'N/A')}", font=("Segoe UI", 12), bootstyle=INFO).pack(anchor=W)

    def create_details_sections(self, parent, officer):
        sections = [
            {"title": "🆔 Identification", "style": PRIMARY, "fields": [
                ("Police ID", officer.get('police_id')), ("Reg No", officer.get('reg_no')),
                ("NIC", officer.get('nic'))]},
            {"title": "👨‍💼 Position & Rank", "style": SUCCESS, "fields": [
                ("Rank", officer.get('rank')), ("Position (EN)", officer.get('position_en')),
                ("Position (SI)", officer.get('position_si')), ("Division", officer.get('division')),
                ("Station", officer.get('station'))]},
            {"title": "📅 Service Info", "style": INFO, "fields": [
                ("Enlistment Date", officer.get('enlistment_date')), ("Promotion Date", officer.get('promotion_date'))]},
            {"title": "👤 Personal Info", "style": WARNING, "fields": [
                ("DOB", officer.get('dob')), ("Ethnic Group", officer.get('ethnic_groups')),
                ("Marriage Status", officer.get('marriage_status'))]},
            {"title": "📞 Contact", "style": SECONDARY, "fields": [
                ("Contact", officer.get('contact_number')), ("Address", officer.get('address'))]}
        ]
        for sec in sections: self.create_detail_section(parent, sec["title"], sec["fields"], sec["style"])

    def create_detail_section(self, parent, title, fields, style):
        section_frame = ttk.LabelFrame(parent, text=title, padding=15, bootstyle=style)
        section_frame.pack(fill=X, pady=(0, 10), padx=5)
        for i, (label, value) in enumerate(fields):
            val_str = str(value if value is not None else 'Not specified')
            if val_str and val_str.strip() and val_str != 'Not specified':
                ttk.Label(section_frame, text=f"{label}:", font=("Segoe UI", 11, "bold"), width=15).grid(row=i, column=0, sticky="nw", pady=2, padx=5)
                ttk.Label(section_frame, text=val_str, font=("Segoe UI", 11), wraplength=550, justify=LEFT).grid(row=i, column=1, sticky="w", pady=2)
        section_frame.columnconfigure(1, weight=1)

    def create_modal_buttons(self, parent, officer, modal):
        button_frame = ttk.Frame(parent, padding=(0, 20))
        button_frame.pack(fill=X, pady=(20,0), padx=5)

        export_mb = ttk.Menubutton(button_frame, text="📄 Export Details", bootstyle=PRIMARY, width=15)
        export_mb.pack(side=LEFT, padx=(0,10))
        export_menu = tk.Menu(export_mb, tearoff=0)
        export_mb.configure(menu=export_menu)
        export_menu.add_command(label="Export as Text (.txt)", command=lambda: self.export_officer_details(officer, 'txt'))
        export_menu.add_command(label="Export as HTML (.html)", command=lambda: self.export_officer_details(officer, 'html'))
        if DOCX_AVAILABLE:
            export_menu.add_command(label="Export as Word (.docx)", command=lambda: self.export_officer_details(officer, 'docx'))
        if PDF_AVAILABLE:
            export_menu.add_command(label="Export as PDF (.pdf)", command=lambda: self.export_officer_details(officer, 'pdf'))

        ttk.Button(button_frame, text="✕ Close", command=modal.destroy, bootstyle=SECONDARY, width=10).pack(side=RIGHT)

    def export_officer_details(self, officer, format_type):
        try:
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            officer_id = officer.get('police_id', 'unknown')
            export_folder = self.get_documents_folder()

            export_map = {'txt': self._export_as_txt, 'html': self._export_as_html, 'docx': self._export_as_docx, 'pdf': self._export_as_pdf}
            export_map.get(format_type)(officer, officer_id, timestamp, export_folder)
        except Exception as e:
            Messagebox.show_error(f"Failed to export: {e}", title="Export Error")

    def _export_as_txt(self, officer, officer_id, timestamp, export_folder):
        filename = export_folder / f"officer_details_{officer_id}_{timestamp}.txt"
        with open(filename, 'w', encoding='utf-8') as f:
            f.write(f"POLICE OFFICER DETAILS - {officer.get('name_en')}\n{'='*50}\n\n")
            for key, value in officer.items():
                f.write(f"{key.replace('_', ' ').title():<20}: {value if value is not None else ''}\n")
            f.write(f"\n\nGenerated on: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        Messagebox.show_info(f"Exported to:\n{filename}", title="Export Success")

    def _export_as_html(self, officer, officer_id, timestamp, export_folder):
        filename = export_folder / f"officer_details_{officer_id}_{timestamp}.html"
        html_content = f"""<html><head><title>Officer Details</title><style>body{{font-family:sans-serif;margin:2em;}} table{{width:100%;border-collapse:collapse;}} th,td{{padding:8px;border:1px solid #ddd;text-align:left;}} th{{background-color:#f2f2f2;}}</style></head><body><h1>Officer Details: {officer.get('name_en')}</h1><table>"""
        for key, value in officer.items():
            html_content += f"<tr><th>{key.replace('_', ' ').title()}</th><td>{value if value is not None else ''}</td></tr>"
        html_content += f"</table><p>Generated on: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}</p></body></html>"
        with open(filename, 'w', encoding='utf-8') as f: f.write(html_content)
        Messagebox.show_info(f"Exported to:\n{filename}", title="Export Success")

    def _export_as_docx(self, officer, officer_id, timestamp, export_folder):
        if not DOCX_AVAILABLE:
            Messagebox.show_warning("Word export requires 'python-docx'. Please install it (`pip install python-docx`) and restart.", title="Missing Package")
            return
        filename = export_folder / f"officer_details_{officer_id}_{timestamp}.docx"
        doc = Document()
        doc.add_heading(f"Officer Details: {officer.get('name_en')}", 0)
        table = doc.add_table(rows=1, cols=2)
        table.style = 'Table Grid'
        hdr_cells = table.rows[0].cells
        hdr_cells[0].text = 'Field'
        hdr_cells[1].text = 'Value'
        for key, value in officer.items():
            row_cells = table.add_row().cells
            row_cells[0].text = key.replace('_', ' ').title()
            row_cells[1].text = str(value if value is not None else '')
        doc.add_paragraph(f"\nGenerated on: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        doc.save(filename)
        Messagebox.show_info(f"Exported to:\n{filename}", title="Export Success")

    def _export_as_pdf(self, officer, officer_id, timestamp, export_folder):
        if not PDF_AVAILABLE:
            Messagebox.show_warning("PDF export requires 'reportlab'. Please install it (`pip install reportlab`) and restart.", title="Missing Package")
            return

        # --- START: MODIFICATION FOR SINHALA FONT ---
        try:
            # On Windows, fonts are usually in C:\Windows\Fonts
            # Common Sinhala fonts: 'iskpota.ttf' (Iskoola Pota), 'Nirmala.ttf' (Nirmala UI)
            sinhala_font_path = "C:/Windows/Fonts/iskpota.ttf" # <-- CHANGE THIS PATH IF NEEDED
            font_name = 'IskoolaPota'
            pdfmetrics.registerFont(TTFont(font_name, sinhala_font_path))
        except Exception as e:
            Messagebox.show_error(f"Failed to load Sinhala font from '{sinhala_font_path}'. Sinhala text may not display correctly.\n\nError: {e}", title="Font Error")
            font_name = 'Helvetica' # Fallback to a default font

        filename = str(export_folder / f"officer_details_{officer_id}_{timestamp}.pdf")
        doc = SimpleDocTemplate(filename, pagesize=A4, topMargin=inch, bottomMargin=inch)

        styles = getSampleStyleSheet()

        # Create a new ParagraphStyle that uses our registered font
        sinhala_style = ParagraphStyle('SinhalaStyle', parent=styles['Normal'], fontName=font_name)
        sinhala_h1_style = ParagraphStyle('SinhalaH1', parent=styles['h1'], fontName=font_name)

        story = [Paragraph(f"Officer Details: {officer.get('name_en', '')}", sinhala_h1_style)]
        if officer.get('name_si'):
            story.append(Paragraph(officer.get('name_si'), sinhala_h1_style))

        story.append(Spacer(1, 0.25*inch))

        # Prepare data for the table, wrapping each cell value in a Paragraph
        data = []
        for key, value in officer.items():
            key_paragraph = Paragraph(key.replace('_', ' ').title(), styles['Normal'])
            value_paragraph = Paragraph(str(value if value is not None else ''), sinhala_style)
            data.append([key_paragraph, value_paragraph])

        table = Table(data, colWidths=[1.8*inch, 4.5*inch])
        table.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (0,-1), colors.lightgrey),
            ('TEXTCOLOR',(0,0),(-1,-1),colors.black),
            ('ALIGN', (0,0), (-1,-1), 'LEFT'),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'), # Better vertical alignment
            ('FONTNAME', (0,0), (0,-1), 'Helvetica-Bold'),
            ('BOTTOMPADDING', (0,0), (-1,-1), 6),
            ('TOPPADDING', (0,0), (-1,-1), 6),
            ('BACKGROUND',(1,0),(-1,-1),colors.beige),
            ('GRID', (0,0), (-1,-1), 1, colors.black)
        ]))
        # --- END: MODIFICATION FOR SINHALA FONT ---

        story.append(table)
        story.append(Spacer(1, 0.25*inch))
        story.append(Paragraph(f"Generated on: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}", styles['Normal']))

        try:
            doc.build(story)
            Messagebox.show_info(f"Exported to:\n{filename}", title="Export Success")
        except Exception as e:
            Messagebox.show_error(f"An error occurred while building the PDF:\n{e}", "PDF Export Error")

    def export_csv(self):
        """Export current filtered data to a CSV file."""
        if not self.filtered_data:
            Messagebox.show_warning("No data to export.", title="No Data")
            return
        try:
            df = pd.DataFrame(self.filtered_data)
            export_folder = self.get_documents_folder()
            filename = export_folder / f"police_officers_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
            df.to_csv(filename, index=False, encoding='utf-8-sig')
            Messagebox.show_info(f"Data exported to:\n{filename}", title="Export Success")
        except Exception as e:
            Messagebox.show_error(f"Failed to export CSV: {e}", title="Export Error")

    def run(self):
        """Start the application's main event loop."""
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        self.root.mainloop()

    def on_closing(self):
        """Handle application closing."""
        self.root.destroy()


def main():
    """Main application entry point."""
    try:
        import ttkbootstrap
    except ImportError:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror("Dependency Error", "ttkbootstrap is required.\nPlease install it using: pip install ttkbootstrap")
        return

    try:
        app = ModernPoliceDataViewer()
        app.run()
    except Exception as e:
        print(f"❌ A critical error occurred during application startup: {e}")
        # Use a Tkinter messagebox as ttkbootstrap might not be fully initialized
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror("Application Error", f"A critical error occurred: {e}\n\nThe application will now close.")

if __name__ == "__main__":
    main()