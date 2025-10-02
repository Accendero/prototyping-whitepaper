import sys

try:
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
except ImportError:
    print("Fatal Error: Tkinter is not installed or not in the system's path.")
    print("This is a required dependency for the GUI.")
    print("\nInstallation instructions:")
    print("--------------------------")
    print("On Debian/Ubuntu: sudo apt-get install python3-tk")
    print("On Fedora/CentOS/RHEL: sudo dnf install python3-tkinter")
    print("On macOS (using Homebrew): brew install python-tk")
    print("On Windows: Tkinter is usually included with Python. If not, please reinstall Python from python.org, ensuring the 'tcl/tk and IDLE' checkbox is selected during installation.")
    sys.exit(1)

import pandas as pd
import openpyxl
import os
from datetime import datetime
import sqlite3
from src.validator import ExcelValidator
from src.style import StyleManager

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Lab Data Export Application")
        self.geometry("1400x1100")
        self.configure(background='white')

        self.style_manager = StyleManager(self)
        self.db_conn = None
        self.db_path = "data/instrument_data.db"
        self.imported_data = pd.DataFrame()
        self.required_columns = [
            "Source File", "Experiment ID", "Experiment Name", "Experiment Date",
            "Technician Name", "Successful Run?"
        ]
        self.validator = ExcelValidator([col for col in self.required_columns if col != "Source File"])
        self.selected_items = {}

        self._create_widgets()

        self.connect_to_db()
        self.protocol("WM_DELETE_WINDOW", self.on_closing)

    def _create_widgets(self):
        self._create_header()
        self._create_nav_bar()
        self._create_subtitle_bar()

        # Main content frame
        main_content = ttk.Frame(self, style="TFrame", padding=(20, 10))
        main_content.pack(fill=tk.BOTH, expand=True)
        main_content.grid_rowconfigure(0, weight=1)
        main_content.grid_columnconfigure(0, weight=2, minsize=970)
        main_content.grid_columnconfigure(1, weight=1, minsize=370)

        # Left pane for import and review
        left_pane = ttk.Frame(main_content, style="TFrame")
        left_pane.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        left_pane.grid_rowconfigure(1, weight=1)
        left_pane.grid_columnconfigure(0, weight=1)

        # Right pane for export configuration
        right_pane = ttk.Frame(main_content, style="TFrame")
        right_pane.grid(row=0, column=1, sticky="nsew", padx=(10, 0))
        right_pane.grid_rowconfigure(0, weight=1)
        right_pane.grid_columnconfigure(0, weight=1)

        self._create_import_section(left_pane)
        self._create_review_section(left_pane)
        self._create_status_section(left_pane)
        self._create_export_section(right_pane)

    def _create_header(self):
        header_frame = ttk.Frame(self, style="Header.TFrame", height=60)
        header_frame.pack(fill=tk.X)
        header_frame.pack_propagate(False)

        title = ttk.Label(header_frame, text="Accendero Software", style="Header.TLabel", font=("Arial", 20, "bold"))
        title.pack(side=tk.LEFT, padx=20, pady=10)

        separator = ttk.Label(header_frame, text="| Lab Data Export Application", style="Header.TLabel", font=("Arial", 18))
        separator.pack(side=tk.LEFT, pady=10)

        # Database status on the right
        db_status_frame = ttk.Frame(header_frame, style="Header.TFrame")
        db_status_frame.pack(side=tk.RIGHT, padx=20, pady=10)

        self.db_status_indicator = ttk.Label(db_status_frame, text="●", style="DB.Disconnected.TLabel", font=("Arial", 20))
        self.db_status_indicator.pack(side=tk.LEFT, anchor='center')

        self.db_status_label = ttk.Label(db_status_frame, text="Database Disconnected", style="Header.TLabel")
        self.db_status_label.pack(side=tk.LEFT, padx=(5,0), anchor='center')

    def _create_nav_bar(self):
        nav_bar = ttk.Frame(self, style="Nav.TFrame", height=70)
        nav_bar.pack(fill=tk.X)
        nav_bar.pack_propagate(False)

        # Active navigation item
        active_nav_item = ttk.Frame(nav_bar, style="Nav.Active.TFrame")
        active_nav_item.place(relx=0.5, rely=0.5, anchor='center', width=440, height=40)

        num_label = ttk.Label(active_nav_item, text="1", style="Nav.Active.TLabel", font=("Arial", 14, "bold"))
        num_label.pack(side=tk.LEFT, padx=(20, 10))

        nav_text = ttk.Label(active_nav_item, text="Import → Select → Export Experiments", style="Nav.Active.TLabel", font=("Arial", 14, "bold"))
        nav_text.pack(side=tk.LEFT)

    def _create_subtitle_bar(self):
        subtitle_bar = ttk.Frame(self, style="Subtitle.TFrame", height=50)
        subtitle_bar.pack(fill=tk.X)
        subtitle_bar.pack_propagate(False)

        title_label = ttk.Label(subtitle_bar, text="Experiment Data Export Workflow", style="Subtitle.TLabel", font=("Arial", 20, "bold"))
        title_label.pack(side=tk.LEFT, padx=30, pady=(10,0))

    def _create_import_section(self, parent):
        import_section_frame = ttk.Frame(parent, style="TFrame")
        import_section_frame.grid(row=0, column=0, sticky="ew")
        import_section_frame.grid_columnconfigure(0, weight=1)
        import_section_frame.grid_columnconfigure(1, weight=1)

        ttk.Label(import_section_frame, text="Step 1: Import Experiment Metadata", font=("Arial", 16, "bold")).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))

        # Drag and drop area
        dnd_frame = ttk.Frame(import_section_frame, style="InputArea.TFrame", width=500, height=180)
        dnd_frame.grid(row=1, column=0, sticky="ns", padx=(0, 10))
        dnd_frame.pack_propagate(False)

        dnd_frame.bind("<Button-1>", lambda e: self.browse_files())

        dnd_content = ttk.Frame(dnd_frame, style="InputArea.TFrame")
        dnd_content.place(relx=0.5, rely=0.5, anchor='center')

        upload_icon = ttk.Label(dnd_content, text="📤", font=("Arial", 40), style="Muted.TLabel")
        upload_icon.pack()
        upload_icon.bind("<Button-1>", lambda e: self.browse_files())

        dnd_label = ttk.Label(dnd_content, text="Drag and drop Excel files here", font=("Arial", 14, "bold"), style="Muted.TLabel")
        dnd_label.pack()
        dnd_label.bind("<Button-1>", lambda e: self.browse_files())

        browse_label = ttk.Label(dnd_content, text="or click to browse", style="Muted.TLabel")
        browse_label.pack()
        browse_label.bind("<Button-1>", lambda e: self.browse_files())

        # Import Status Panel
        status_panel = ttk.Frame(import_section_frame)
        status_panel.grid(row=1, column=1, sticky="nsew", padx=(10, 0))

        status_header = ttk.Frame(status_panel)
        status_header.pack(fill=tk.X, pady=(0, 5))

        ttk.Label(status_header, text="Import Status", font=("Arial", 14, "bold")).pack(side=tk.LEFT)
        clear_imports_button = ttk.Button(status_header, text="Clear All Imports", style="Secondary.TButton", command=self.clear_imports)
        clear_imports_button.pack(side=tk.RIGHT)

        self.import_status_list = tk.Listbox(status_panel, height=5, borderwidth=1, relief="solid", font=("Arial", 10))
        self.import_status_list.pack(fill=tk.BOTH, expand=True)

    def _create_review_section(self, parent):
        review_frame = ttk.Frame(parent, style="TFrame")
        review_frame.grid(row=1, column=0, sticky="nsew", pady=(20, 0))
        review_frame.grid_rowconfigure(2, weight=1)
        review_frame.grid_columnconfigure(0, weight=1)

        ttk.Label(review_frame, text="Step 2: Review and Select Experiments", font=("Arial", 16, "bold")).grid(row=0, column=0, sticky="w", pady=(0, 10))

        # Filter controls
        filter_bar = ttk.Frame(review_frame, style="TFrame", borderwidth=1, relief="solid")
        filter_bar.grid(row=1, column=0, sticky="ew", pady=5, ipady=10)

        ttk.Label(filter_bar, text="Filters:", font=("Arial", 12, "bold")).pack(side=tk.LEFT, padx=10)

        ttk.Label(filter_bar, text="Technician:").pack(side=tk.LEFT, padx=(0, 5))
        self.technician_filter = ttk.Combobox(filter_bar, values=["All Technicians"], width=20)
        self.technician_filter.set("All Technicians")
        self.technician_filter.pack(side=tk.LEFT, padx=5)

        ttk.Label(filter_bar, text="Date Range:").pack(side=tk.LEFT, padx=(15, 5))
        self.start_date_filter = ttk.Entry(filter_bar, width=12)
        self.start_date_filter.pack(side=tk.LEFT, padx=5)
        ttk.Label(filter_bar, text="to").pack(side=tk.LEFT)
        self.end_date_filter = ttk.Entry(filter_bar, width=12)
        self.end_date_filter.pack(side=tk.LEFT, padx=5)

        ttk.Label(filter_bar, text="Status:").pack(side=tk.LEFT, padx=(15, 5))
        self.status_filter = ttk.Combobox(filter_bar, values=["All Runs", "Successful Only", "Failed Only"], width=15)
        self.status_filter.set("All Runs")
        self.status_filter.pack(side=tk.LEFT, padx=5)

        apply_button = ttk.Button(filter_bar, text="Apply Filters", command=self.apply_filters)
        apply_button.pack(side=tk.LEFT, padx=10)

        clear_button = ttk.Button(filter_bar, text="Clear Filters", style="Secondary.TButton", command=self.clear_filters)
        clear_button.pack(side=tk.LEFT, padx=5)

        # Selection Controls & Table
        table_container = ttk.Frame(review_frame)
        table_container.grid(row=2, column=0, sticky="nsew", pady=(10,0))
        table_container.grid_rowconfigure(1, weight=1)
        table_container.grid_columnconfigure(0, weight=1)

        selection_bar = ttk.Frame(table_container)
        selection_bar.grid(row=0, column=0, sticky="ew", pady=5)

        self.select_all_var = tk.BooleanVar()
        select_all_check = ttk.Checkbutton(selection_bar, text="Select All/None", variable=self.select_all_var, command=self.toggle_select_all)
        select_all_check.pack(side=tk.LEFT)

        select_successful_button = ttk.Button(selection_bar, text="Select Successful Only", style="Secondary.TButton", command=self.select_successful)
        select_successful_button.pack(side=tk.LEFT, padx=10)

        self.selection_count_frame = ttk.Frame(selection_bar, style="Info.TFrame")
        self.selection_count_frame.pack(side=tk.LEFT, padx=10)
        self.selection_count_label = ttk.Label(self.selection_count_frame, text="0 of 0 Selected", style="Info.TLabel")
        self.selection_count_label.pack(padx=10, pady=2)

        # Experiment Table
        table_frame = ttk.Frame(table_container)
        table_frame.grid(row=1, column=0, sticky="nsew")
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

        cols = ["Select"] + self.required_columns
        self.tree = ttk.Treeview(table_frame, columns=cols, show="headings", style="Treeview")

        self.tree.heading("Select", text="[ ]")
        self.tree.column("Select", width=50, anchor="center", stretch=False)
        self.tree.bind("<Button-1>", self.on_tree_click)

        for col in self.required_columns:
            self.tree.heading(col, text=col, command=lambda c=col: self.sort_table(c, False))
            self.tree.column(col, width=150, minwidth=100)

        self.tree.grid(row=0, column=0, sticky="nsew")

        scrollbar = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscroll=scrollbar.set)
        scrollbar.grid(row=0, column=1, sticky="ns")

    def _create_export_section(self, parent):
        export_frame = ttk.Frame(parent, style="TFrame", borderwidth=1, relief="solid")
        export_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(export_frame, text="Step 3: Export Configuration", font=("Arial", 15, "bold")).pack(pady=10, padx=20, anchor="w")

        # Export Summary
        summary_frame = ttk.Frame(export_frame, style="Info.TFrame")
        summary_frame.pack(fill=tk.X, padx=20, pady=10)

        ttk.Label(summary_frame, text="Export Summary", style="Info.TLabel", font=("Arial", 12, "bold")).grid(row=0, column=0, columnspan=2, sticky="w", padx=10, pady=(5,10))

        ttk.Label(summary_frame, text="Selected Experiments:", style="Info.TLabel").grid(row=1, column=0, sticky="w", padx=10, pady=2)
        self.summary_selected = ttk.Label(summary_frame, text="0", style="Info.TLabel")
        self.summary_selected.grid(row=1, column=1, sticky="e", padx=10)

        ttk.Label(summary_frame, text="Valid in Database:", style="Info.TLabel").grid(row=2, column=0, sticky="w", padx=10, pady=2)
        self.summary_valid = ttk.Label(summary_frame, text="0", style="Info.TLabel")
        self.summary_valid.grid(row=2, column=1, sticky="e", padx=10)

        # Export Button
        self.export_button = ttk.Button(export_frame, text="EXPORT TO EXCEL", style="Success.TButton", command=self.export_to_excel, state="disabled")
        self.export_button.pack(fill=tk.X, padx=20, pady=20, ipady=15)

        # Additional Actions
        actions_frame = ttk.Frame(export_frame, style="TFrame")
        actions_frame.pack(fill=tk.X, padx=20, pady=10)

        reset_button = ttk.Button(actions_frame, text="Reset All", style="Secondary.TButton", command=self.reset_all)
        reset_button.pack(side=tk.RIGHT, fill=tk.X, expand=True, padx=(5,0))

        save_button = ttk.Button(actions_frame, text="Save Selection", style="Secondary.TButton")
        save_button.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0,5))


    def _create_status_section(self, parent):
        status_frame = ttk.Frame(parent, style="TFrame")
        status_frame.grid(row=2, column=0, sticky="ew", pady=(10,0))
        status_frame.grid_columnconfigure(0, weight=1)

        ttk.Label(status_frame, text="Status Messages", font=("Arial", 16, "bold")).grid(row=0, column=0, sticky="w", pady=(0, 5))

        self.status_messages = tk.Text(status_frame, height=8, state="disabled", wrap="word", relief="solid", borderwidth=1, font=("Arial", 10))
        self.status_messages.grid(row=1, column=0, sticky="ew")

        scrollbar = ttk.Scrollbar(status_frame, orient=tk.VERTICAL, command=self.status_messages.yview)
        self.status_messages.configure(yscrollcommand=scrollbar.set)
        scrollbar.grid(row=1, column=1, sticky="ns")

        colors = self.style_manager.colors
        self.status_messages.tag_config("SUCCESS", foreground=colors["success"])
        self.status_messages.tag_config("INFO", foreground=colors["primary"])
        self.status_messages.tag_config("WARN", foreground=colors["warning"])
        self.status_messages.tag_config("ERROR", foreground=colors["error"])
        self.status_messages.tag_config("MUTED", foreground=colors["dark_gray"])

    def log_status(self, message, level="INFO"):
        self.status_messages.config(state="normal")
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.status_messages.insert(tk.END, f"[{timestamp}] ", "MUTED")
        self.status_messages.insert(tk.END, f"{message}\n", level)
        self.status_messages.config(state="disabled")
        self.status_messages.see(tk.END)

    def reset_all(self):
        if not messagebox.askokcancel("Confirm Reset", "Are you sure you want to clear all imported data and reset the application?"):
            return

        # Clear data structures
        self.imported_data = pd.DataFrame()
        self.selected_items.clear()

        # Reset UI elements
        self.import_status_list.delete(0, tk.END)
        self.clear_filters() # This also updates the table

        # Clear status messages
        self.status_messages.config(state="normal")
        self.status_messages.delete("1.0", tk.END)
        self.status_messages.config(state="disabled")

        # Reset summary panel
        self.summary_selected.config(text="0")
        self.summary_valid.config(text="0")
        self.export_button.config(state="disabled")

        self.log_status("Application has been reset to its initial state.", "INFO")


    def update_experiment_table(self, data=None):
        self.tree.delete(*self.tree.get_children())
        self.selected_items.clear()
        df_to_display = self.imported_data if data is None else data

        for i, row in df_to_display.iterrows():
            # Use alternating row tags for styling
            tag = "oddrow" if i % 2 == 0 else "evenrow"
            item_id = self.tree.insert("", tk.END, values=["[ ]"] + list(row), tags=(tag,))
            self.selected_items[item_id] = False

        self.update_selection_count()
        if not self.imported_data.empty:
            technicians = ["All Technicians"] + sorted(self.imported_data["Technician Name"].unique())
            self.technician_filter['values'] = technicians

    def sort_table(self, col, reverse):
        # Detach all rows to prevent visual updates during sort
        all_items = self.tree.get_children("")
        self.tree.detach(*all_items)

        # Get data for sorting
        data = [(self.tree.set(k, col), k) for k in all_items]

        # Simple string sort for now
        data.sort(reverse=reverse)

        # Re-insert items in sorted order and re-apply alternating row colors
        for index, (val, k) in enumerate(data):
            self.tree.move(k, "", index)
            tag = "oddrow" if index % 2 == 0 else "evenrow"
            self.tree.item(k, tags=(tag,))

        # Update heading command for next sort
        self.tree.heading(col, command=lambda: self.sort_table(col, not reverse))

    def apply_filters(self):
        filtered_df = self.imported_data.copy()

        technician = self.technician_filter.get()
        if technician != "All Technicians":
            filtered_df = filtered_df[filtered_df["Technician Name"] == technician]

        start_date = self.start_date_filter.get()
        end_date = self.end_date_filter.get()
        if start_date and end_date:
            try:
                filtered_df = filtered_df[
                    (pd.to_datetime(filtered_df["Experiment Date"]) >= pd.to_datetime(start_date)) &
                    (pd.to_datetime(filtered_df["Experiment Date"]) <= pd.to_datetime(end_date))
                ]
            except ValueError:
                self.log_status("Invalid date format. Please use YYYY-MM-DD.", "ERROR")
                return

        status = self.status_filter.get()
        if status != "All Runs":
            success_values = ['yes', 'true', '1'] if status == "Successful Only" else ['no', 'false', '0']
            filtered_df = filtered_df[filtered_df["Successful Run?"].astype(str).str.lower().isin(success_values)]

        self.update_experiment_table(filtered_df)
        self.log_status(f"Filters applied. Showing {len(filtered_df)} experiments.", "INFO")

    def clear_filters(self):
        self.technician_filter.set("All Technicians")
        self.start_date_filter.delete(0, tk.END)
        self.end_date_filter.delete(0, tk.END)
        self.status_filter.set("All Runs")
        self.update_experiment_table()
        self.log_status("Filters cleared.", "INFO")

    def on_tree_click(self, event):
        if self.tree.identify_region(event.x, event.y) != "cell": return
        if self.tree.identify_column(event.x) != "#1": return

        item_id = self.tree.identify_row(event.y)
        if item_id:
            self.selected_items[item_id] = not self.selected_items[item_id]
            new_text = "[x]" if self.selected_items[item_id] else "[ ]"
            self.tree.set(item_id, "Select", new_text)
            self.update_selection_count()
            self.validate_selection_against_db()

    def update_selection_count(self):
        selected_count = sum(self.selected_items.values())
        total_items = len(self.tree.get_children())
        self.selection_count_label.config(text=f"{selected_count} of {total_items} Selected")

    def toggle_select_all(self):
        new_state = self.select_all_var.get()
        for item_id in self.tree.get_children():
            self.selected_items[item_id] = new_state
            self.tree.set(item_id, "Select", "[x]" if new_state else "[ ]")
        self.update_selection_count()
        self.validate_selection_against_db()

    def select_successful(self):
        for item_id in self.tree.get_children():
            values = self.tree.item(item_id, 'values')
            success_status = str(values[-1]).lower()
            is_successful = success_status in ['yes', 'true', '1']
            self.selected_items[item_id] = is_successful
            self.tree.set(item_id, "Select", "[x]" if is_successful else "[ ]")
        self.update_selection_count()
        self.validate_selection_against_db()

    def get_selected_experiment_ids(self):
        selected_ids = []
        for item_id, is_selected in self.selected_items.items():
            if is_selected:
                exp_id = self.tree.item(item_id, 'values')[2] # Col 0: Select, 1: Source, 2: Exp ID
                selected_ids.append(exp_id)
        return selected_ids

    def validate_selection_against_db(self):
        if not self.db_conn:
            self.log_status("Database not connected. Cannot validate.", "ERROR")
            return []

        selected_ids = self.get_selected_experiment_ids()
        self.summary_selected.config(text=str(len(selected_ids)))

        if not selected_ids:
            self.summary_valid.config(text="0")
            self.export_button.config(state="disabled")
            return []

        cursor = self.db_conn.cursor()
        query = f"SELECT ID FROM Experiment WHERE ID IN ({','.join('?' for _ in selected_ids)})"
        cursor.execute(query, selected_ids)
        found_ids = {row[0] for row in cursor.fetchall()}
        not_found_ids = set(selected_ids) - found_ids

        self.summary_valid.config(text=str(len(found_ids)))

        if not_found_ids:
            self.log_status(f"Validation: {len(not_found_ids)} selected experiment(s) not found in database: {', '.join(not_found_ids)}", "WARN")
        else:
            self.log_status("Validation: All selected experiments found in database.", "INFO")

        self.export_button.config(state="normal" if found_ids else "disabled")
        return list(found_ids)

    def export_to_excel(self):
        valid_ids = self.validate_selection_against_db()
        if not valid_ids:
            messagebox.showwarning("Export Error", "No valid experiments selected for export.")
            return

        filepath = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile=f"LabExport_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
            title="Save Exported Data"
        )
        if not filepath: return

        try:
            cursor = self.db_conn.cursor()
            query = f"""
                SELECT e.Name, e.Date, s.Sample_Name, d.Timestamp, d.Channel, d.Value
                FROM Data d
                JOIN Experiment e ON d.Experiment_ID = e.ID
                JOIN Sample s ON d.Sample_ID = s.ID
                WHERE e.ID IN ({','.join('?' for _ in valid_ids)})
                ORDER BY e.Name, d.Timestamp
            """
            df = pd.read_sql_query(query, self.db_conn, params=valid_ids)
            df.columns = ["Experiment Name", "Experiment Date", "Sample Name", "Timestamp", "Channel", "Value"]

            if df.empty:
                self.log_status("No data records found for the selected valid experiments.", "WARN")
                return

            with pd.ExcelWriter(filepath, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name="Exported Data")
                ws = writer.sheets["Exported Data"]
                for cell in ws["1:1"]: cell.font = openpyxl.styles.Font(bold=True)
                for col in ws.columns:
                    max_len = max(len(str(cell.value)) for cell in col)
                    ws.column_dimensions[col[0].column_letter].width = max_len + 2

            self.log_status(f"Export completed successfully: {filepath}", "SUCCESS")
            messagebox.showinfo("Export Successful", f"Data exported to:\n{filepath}")
        except Exception as e:
            self.log_status(f"An error occurred during export: {e}", "ERROR")
            messagebox.showerror("Export Error", f"An error occurred: {e}")

    def connect_to_db(self):
        try:
            self.db_conn = sqlite3.connect(self.db_path)
            self.db_status_indicator.config(style="DB.Connected.TLabel")
            self.db_status_label.config(text="Database Connected")
            self.log_status(f"Successfully connected to database at {self.db_path}", "SUCCESS")
        except sqlite3.Error as e:
            self.db_status_indicator.config(style="DB.Disconnected.TLabel")
            self.db_status_label.config(text="Database Disconnected")
            self.log_status(f"Failed to connect to database: {e}", "ERROR")

    def on_closing(self):
        if self.db_conn: self.db_conn.close()
        self.destroy()

    def browse_files(self):
        filepaths = filedialog.askopenfilenames(title="Select Excel files", filetypes=(("Excel files", "*.xlsx"),))
        if filepaths:
            for filepath in filepaths: self.validate_and_import_file(filepath)

    def validate_and_import_file(self, filepath):
        filename = os.path.basename(filepath)
        try:
            df = self.validator.validate(filepath)
            if df["Experiment ID"].duplicated().any():
                self.log_status(f"Duplicate Experiment IDs found within {filename}.", "WARN")

            if not self.imported_data.empty:
                duplicates = set(df["Experiment ID"]) & set(self.imported_data["Experiment ID"])
                if duplicates:
                    self.log_status(f"Duplicate Experiment IDs found across files: {duplicates}", "WARN")

            df['Source File'] = filename
            # Reorder columns to match Treeview
            df = df[self.required_columns[1:]]

            self.imported_data = pd.concat([self.imported_data, df], ignore_index=True).reindex(columns=self.required_columns)
            self.update_experiment_table()

            self.import_status_list.insert(tk.END, f"SUCCESS: {filename} - {len(df)} experiments imported.")
            self.import_status_list.itemconfig(tk.END, {'bg':'#e8f5e9', 'fg': self.style_manager.colors['text_dark']})
            self.log_status(f"Successfully imported {filename}", "INFO")
        except Exception as e:
            self.import_status_list.insert(tk.END, f"ERROR: {filename} - {e}")
            self.import_status_list.itemconfig(tk.END, {'bg':'#ffebee', 'fg': self.style_manager.colors['text_dark']})
            self.log_status(f"Failed to import {filename}: {e}", "ERROR")

    def clear_imports(self):
        if not self.imported_data.empty:
            self.imported_data = pd.DataFrame()
            self.import_status_list.delete(0, tk.END)
            self.update_experiment_table()
            self.log_status("All imported data has been cleared.", "INFO")

    def reset_all(self):
        if messagebox.askokcancel("Confirm Reset", "Clear all imported data and start over?"):
            self.clear_imports()
            self.clear_filters()
            self.status_messages.config(state="normal")
            self.status_messages.delete("1.0", tk.END)
            self.status_messages.config(state="disabled")
            self.summary_selected.config(text="0")
            self.summary_valid.config(text="0")
            self.export_button.config(state="disabled")
            self.log_status("Application has been reset.", "INFO")

if __name__ == "__main__":
    app = App()
    app.mainloop()