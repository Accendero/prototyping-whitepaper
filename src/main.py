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

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Lab Data Export Application")
        self.geometry("1400x1100")

        self.db_conn = None
        self.db_path = "data/instrument_data.db"
        self.imported_data = pd.DataFrame()
        self.required_columns = [
            "Experiment ID", "Experiment Name", "Experiment Date",
            "Technician Name", "Successful Run?"
        ]
        self.validator = ExcelValidator(self.required_columns)

        self._create_header_section()

        # Main frame
        main_frame = ttk.Frame(self, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        main_frame.grid_rowconfigure(1, weight=1)
        main_frame.grid_columnconfigure(0, weight=3)
        main_frame.grid_columnconfigure(1, weight=1)

        self._create_import_section(main_frame)
        self._create_review_section(main_frame)
        self._create_export_section(main_frame)
        self._create_status_section(main_frame)

        # Final setup after all UI elements are created
        self.connect_to_db()
        self.protocol("WM_DELETE_WINDOW", self.on_closing)

    def _create_header_section(self):
        header_frame = ttk.Frame(self, padding="10")
        header_frame.pack(fill=tk.X)

        title_label = ttk.Label(header_frame, text="Lab Data Export Application", font=("Arial", 16, "bold"))
        title_label.pack(side=tk.LEFT, expand=True)

        self.db_status_label = ttk.Label(header_frame, text="Database: Not Connected", foreground="red")
        self.db_status_label.pack(side=tk.RIGHT)

    def _create_import_section(self, parent):
        import_frame = ttk.LabelFrame(parent, text="Step 1: Import Experiment Metadata", padding="10")
        import_frame.grid(row=0, column=0, sticky="ew", padx=5, pady=5)

        browse_button = ttk.Button(import_frame, text="Browse for Excel Files", command=self.browse_files)
        browse_button.pack(pady=10)

        self.import_status_list = tk.Listbox(import_frame, height=5)
        self.import_status_list.pack(fill=tk.X, expand=True, pady=5)

        clear_imports_button = ttk.Button(import_frame, text="Clear All Imports", command=self.clear_imports)
        clear_imports_button.pack(pady=5)

    def _create_review_section(self, parent):
        review_frame = ttk.LabelFrame(parent, text="Step 2: Review and Select Experiments", padding="10")
        review_frame.grid(row=1, column=0, columnspan=2, sticky="nsew", padx=5, pady=5)
        review_frame.grid_rowconfigure(1, weight=1)
        review_frame.grid_columnconfigure(0, weight=1)

        # Filter controls
        filter_bar = ttk.Frame(review_frame)
        filter_bar.grid(row=0, column=0, sticky="ew", pady=5)

        # Technician Filter
        ttk.Label(filter_bar, text="Technician:").pack(side=tk.LEFT, padx=(0, 5))
        self.technician_filter = ttk.Combobox(filter_bar, values=["All Technicians"])
        self.technician_filter.set("All Technicians")
        self.technician_filter.pack(side=tk.LEFT, padx=5)

        # Date Range Filter
        ttk.Label(filter_bar, text="Date Range:").pack(side=tk.LEFT, padx=(15, 5))
        self.start_date_filter = ttk.Entry(filter_bar, width=12)
        self.start_date_filter.pack(side=tk.LEFT, padx=5)
        ttk.Label(filter_bar, text="to").pack(side=tk.LEFT)
        self.end_date_filter = ttk.Entry(filter_bar, width=12)
        self.end_date_filter.pack(side=tk.LEFT, padx=5)

        # Success Filter
        ttk.Label(filter_bar, text="Status:").pack(side=tk.LEFT, padx=(15, 5))
        self.status_filter = ttk.Combobox(filter_bar, values=["All Runs", "Successful Only", "Failed Only"])
        self.status_filter.set("All Runs")
        self.status_filter.pack(side=tk.LEFT, padx=5)

        apply_button = ttk.Button(filter_bar, text="Apply Filters", command=self.apply_filters)
        apply_button.pack(side=tk.LEFT, padx=10)

        clear_button = ttk.Button(filter_bar, text="Clear Filters", command=self.clear_filters)
        clear_button.pack(side=tk.LEFT, padx=5)

        # Selection Controls
        selection_bar = ttk.Frame(review_frame)
        selection_bar.grid(row=1, column=0, sticky="ew", pady=5)

        self.select_all_var = tk.BooleanVar()
        select_all_check = ttk.Checkbutton(selection_bar, text="Select All/None", variable=self.select_all_var, command=self.toggle_select_all)
        select_all_check.pack(side=tk.LEFT)

        select_successful_button = ttk.Button(selection_bar, text="Select Successful Only", command=self.select_successful)
        select_successful_button.pack(side=tk.LEFT, padx=10)

        self.selection_count_label = ttk.Label(selection_bar, text="0 of 0 Selected")
        self.selection_count_label.pack(side=tk.LEFT, padx=10)

        # Experiment Table
        table_frame = ttk.Frame(review_frame)
        table_frame.grid(row=2, column=0, sticky="nsew")
        review_frame.grid_rowconfigure(2, weight=1) # Make table expandable
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

        cols = ["Select"] + self.required_columns
        self.tree = ttk.Treeview(table_frame, columns=cols, show="headings")

        # Special 'Select' column
        self.tree.heading("Select", text="[ ]")
        self.tree.column("Select", width=50, anchor="center", stretch=False)
        self.tree.bind("<Button-1>", self.on_tree_click)

        for col in self.required_columns:
            self.tree.heading(col, text=col, command=lambda c=col: self.sort_table(c, False))
            self.tree.column(col, width=150)

        self.tree.grid(row=0, column=0, sticky="nsew")

        scrollbar = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscroll=scrollbar.set)
        scrollbar.grid(row=0, column=1, sticky="ns")

        self.selected_items = {} # Maps item ID to boolean selected state

    def _create_export_section(self, parent):
        export_frame = ttk.LabelFrame(parent, text="Step 3: Export Configuration", padding="10")
        export_frame.grid(row=1, column=2, sticky="ns", padx=5, pady=5, rowspan=2)
        export_frame.grid_columnconfigure(0, weight=1)

        # Export Summary
        summary_frame = ttk.LabelFrame(export_frame, text="Export Summary")
        summary_frame.grid(row=0, column=0, sticky="ew", pady=10)
        summary_frame.grid_columnconfigure(1, weight=1)

        ttk.Label(summary_frame, text="Selected Experiments:").grid(row=0, column=0, sticky="w", padx=5, pady=2)
        self.summary_selected = ttk.Label(summary_frame, text="0")
        self.summary_selected.grid(row=0, column=1, sticky="e", padx=5)

        ttk.Label(summary_frame, text="Valid in Database:").grid(row=1, column=0, sticky="w", padx=5, pady=2)
        self.summary_valid = ttk.Label(summary_frame, text="0")
        self.summary_valid.grid(row=1, column=1, sticky="e", padx=5)

        # Export Button
        self.export_button = ttk.Button(export_frame, text="EXPORT TO EXCEL", command=self.export_to_excel, state="disabled")
        self.export_button.grid(row=1, column=0, sticky="ew", pady=20, ipady=10)

        # Reset Button
        reset_button = ttk.Button(export_frame, text="Reset All", command=self.reset_all)
        reset_button.grid(row=2, column=0, sticky="ew", pady=10)


    def _create_status_section(self, parent):
        status_frame = ttk.LabelFrame(parent, text="Status Messages", padding="10")
        status_frame.grid(row=2, column=0, columnspan=2, sticky="ew", padx=5, pady=5)
        status_frame.grid_columnconfigure(0, weight=1)

        self.status_messages = tk.Text(status_frame, height=5, state="disabled", wrap="word", relief="sunken", borderwidth=1)
        self.status_messages.grid(row=0, column=0, sticky="ew")

        scrollbar = ttk.Scrollbar(status_frame, orient=tk.VERTICAL, command=self.status_messages.yview)
        self.status_messages.configure(yscrollcommand=scrollbar.set)
        scrollbar.grid(row=0, column=1, sticky="ns")

        self.status_messages.tag_config("SUCCESS", foreground="#4caf50")
        self.status_messages.tag_config("INFO", foreground="#2196f3")
        self.status_messages.tag_config("WARN", foreground="#ff9800")
        self.status_messages.tag_config("ERROR", foreground="#f44336")

    def log_status(self, message, level="INFO"):
        self.status_messages.config(state="normal")
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.status_messages.insert(tk.END, f"[{timestamp}] ", "INFO")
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
            item_id = self.tree.insert("", tk.END, values=["[ ]"] + list(row))
            self.selected_items[item_id] = False

        self.update_selection_count()
        # Update technician filter dropdown
        if not self.imported_data.empty:
            technicians = ["All Technicians"] + sorted(self.imported_data["Technician Name"].unique())
            self.technician_filter['values'] = technicians

    def sort_table(self, col, reverse):
        data = [(self.tree.set(k, col), k) for k in self.tree.get_children("")]

        # Handle numeric sorting for appropriate columns if necessary in future
        # For now, all are treated as strings which is fine for these columns
        data.sort(reverse=reverse)

        for index, (val, k) in enumerate(data):
            self.tree.move(k, "", index)

        self.tree.heading(col, command=lambda: self.sort_table(col, not reverse))

    def apply_filters(self):
        filtered_df = self.imported_data.copy()

        # Technician filter
        technician = self.technician_filter.get()
        if technician != "All Technicians":
            filtered_df = filtered_df[filtered_df["Technician Name"] == technician]

        # Date range filter
        start_date = self.start_date_filter.get()
        end_date = self.end_date_filter.get()
        if start_date and end_date:
            filtered_df = filtered_df[
                (pd.to_datetime(filtered_df["Experiment Date"]) >= pd.to_datetime(start_date)) &
                (pd.to_datetime(filtered_df["Experiment Date"]) <= pd.to_datetime(end_date))
            ]

        # Status filter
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
        region = self.tree.identify_region(event.x, event.y)
        if region != "cell":
            return

        column = self.tree.identify_column(event.x)
        if column == "#1": # Check if the 'Select' column was clicked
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
            new_text = "[x]" if new_state else "[ ]"
            self.tree.set(item_id, "Select", new_text)
        self.update_selection_count()
        self.validate_selection_against_db()

    def select_successful(self):
        for item_id in self.tree.get_children():
            values = self.tree.item(item_id, 'values')
            success_status = str(values[-1]).lower()
            if success_status in ['yes', 'true', '1']:
                self.selected_items[item_id] = True
                self.tree.set(item_id, "Select", "[x]")
            else:
                self.selected_items[item_id] = False
                self.tree.set(item_id, "Select", "[ ]")
        self.update_selection_count()
        self.validate_selection_against_db()

    def get_selected_experiment_ids(self):
        selected_ids = []
        for item_id, is_selected in self.selected_items.items():
            if is_selected:
                # Values are [Select, ExpID, ExpName, ...]
                exp_id = self.tree.item(item_id, 'values')[1]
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

        if found_ids:
            self.export_button.config(state="normal")
        else:
            self.export_button.config(state="disabled")

        return list(found_ids)


    def export_to_excel(self):
        valid_ids = self.validate_selection_against_db()
        if not valid_ids:
            self.log_status("No valid experiments selected for export.", "WARN")
            return

        default_filename = f"LabExport_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        filepath = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile=default_filename,
            title="Save Exported Data"
        )

        if not filepath:
            self.log_status("Export cancelled by user.", "INFO")
            return

        try:
            cursor = self.db_conn.cursor()
            query = f"""
                SELECT
                    e.Name AS "Experiment Name",
                    e.Date AS "Experiment Date",
                    s.Sample_Name AS "Sample Name",
                    d.Timestamp AS "Timestamp",
                    d.Channel AS "Channel",
                    d.Value AS "Value"
                FROM Data d
                JOIN Experiment e ON d.Experiment_ID = e.ID
                JOIN Sample s ON d.Sample_ID = s.ID
                WHERE e.ID IN ({','.join('?' for _ in valid_ids)})
                ORDER BY e.Name, d.Timestamp
            """
            cursor.execute(query, valid_ids)

            results = cursor.fetchall()
            if not results:
                self.log_status("No data records found for the selected valid experiments.", "WARN")
                return

            df = pd.DataFrame(results, columns=[desc[0] for desc in cursor.description])

            # Use openpyxl to format header
            with pd.ExcelWriter(filepath, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name="Exported Data")
                worksheet = writer.sheets["Exported Data"]
                for cell in worksheet["1:1"]:
                    cell.font = openpyxl.styles.Font(bold=True)
                for column_cells in worksheet.columns:
                    length = max(len(str(cell.value)) for cell in column_cells)
                    worksheet.column_dimensions[column_cells[0].column_letter].width = length + 2


            self.log_status(f"Export completed successfully: {filepath}", "SUCCESS")

        except Exception as e:
            self.log_status(f"An error occurred during export: {e}", "ERROR")

    def connect_to_db(self):
        try:
            self.db_conn = sqlite3.connect(self.db_path)
            self.db_status_label.config(text="Database: Connected", foreground="#4caf50")
            self.log_status(f"Successfully connected to database at {self.db_path}", "INFO")
        except sqlite3.Error as e:
            self.db_status_label.config(text="Database: Connection Failed", foreground="#f44336")
            self.log_status(f"Failed to connect to database: {e}", "ERROR")

    def on_closing(self):
        if self.db_conn:
            self.db_conn.close()
        self.destroy()

    def browse_files(self):
        filepaths = filedialog.askopenfilenames(
            title="Select Excel files",
            filetypes=(("Excel files", "*.xlsx"), ("All files", "*.*"))
        )
        if not filepaths:
            return

        for filepath in filepaths:
            self.validate_and_import_file(filepath)

    def validate_and_import_file(self, filepath):
        filename = os.path.basename(filepath)
        try:
            df = self.validator.validate(filepath)

            # FR-1.2: Check for duplicate Experiment IDs within the file
            if df["Experiment ID"].duplicated().any():
                self.log_status(f"Duplicate Experiment IDs found within {filename}. They will be included but may cause issues.", "WARN")

            # Check for duplicate Experiment IDs across files
            if not self.imported_data.empty:
                new_ids = set(df["Experiment ID"])
                existing_ids = set(self.imported_data["Experiment ID"])
                duplicates = new_ids.intersection(existing_ids)
                if duplicates:
                    self.log_status(f"Duplicate Experiment IDs found across files: {', '.join(map(str, duplicates))}", "WARN")

            # Add source file column and append data
            df['Source File'] = filename
            self.imported_data = pd.concat([self.imported_data, df], ignore_index=True)

            self.update_experiment_table()
            # Update import status list
            self.import_status_list.insert(tk.END, f"SUCCESS: {filename} - {len(df)} experiments imported.")
            self.import_status_list.itemconfig(tk.END, {'bg':'#e8f5e9'})
            self.log_status(f"Successfully imported {filename}", "INFO")

        except Exception as e:
            self.import_status_list.insert(tk.END, f"ERROR: {filename} - {e}")
            self.import_status_list.itemconfig(tk.END, {'bg':'#ffebee'})
            self.log_status(f"Failed to import {filename}: {e}", "ERROR")

    def clear_imports(self):
        if not self.imported_data.empty:
            self.imported_data = pd.DataFrame()
            self.import_status_list.delete(0, tk.END)
            self.update_experiment_table()
            self.log_status("All imported data has been cleared.", "INFO")


if __name__ == "__main__":
    app = App()
    app.mainloop()