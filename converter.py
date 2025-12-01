import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import os
import threading
import datetime
import json

try:
    import pyodbc
except ImportError:
    pyodbc = None

class ExcelToSQLConverter:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel/CSV to SQL Converter")
        # Slightly taller window and allow resizing so bottom controls are always reachable
        self.root.geometry("750x850")
        self.root.resizable(True, True)

        # Style configuration
        self.style = ttk.Style()
        self.style.configure("TButton", padding=6)
        self.style.configure("TLabel", padding=5)

        # Variables
        self.file_path = tk.StringVar()
        self.table_name = tk.StringVar()
        # By default, create a fresh table for the user each time
        self.include_create = tk.BooleanVar(value=True)
        self.drop_table = tk.BooleanVar(value=True)
        self.status_msg = tk.StringVar(value="Ready")
        self.db_server = tk.StringVar()
        self.db_name = tk.StringVar()
        self.db_user = tk.StringVar()
        self.db_password = tk.StringVar()
        self.use_windows_auth = tk.BooleanVar(value=True)
        # Missing value handling: "drop" or "keep"
        self.cleaning_mode = tk.StringVar(value="drop")

        self._create_widgets()
        # Load any saved settings (server, db, options, window size)
        self.load_settings()

    def _create_widgets(self):
        # --- File Selection Section ---
        frame_file = ttk.LabelFrame(self.root, text="Source File", padding=10)
        frame_file.pack(fill="x", padx=10, pady=10)

        entry_file = ttk.Entry(frame_file, textvariable=self.file_path, state="readonly")
        entry_file.pack(side="left", fill="x", expand=True, padx=(0, 10))

        btn_browse = ttk.Button(frame_file, text="Browse", command=self.browse_file)
        btn_browse.pack(side="right")

        # --- Configuration Section ---
        frame_config = ttk.LabelFrame(self.root, text="Configuration", padding=10)
        frame_config.pack(fill="x", padx=10, pady=5)

        # Table Name
        lbl_table = ttk.Label(frame_config, text="Table Name:")
        lbl_table.grid(row=0, column=0, sticky="w")
        entry_table = ttk.Entry(frame_config, textvariable=self.table_name)
        entry_table.grid(row=0, column=1, sticky="ew", padx=10)

        # Checkboxes
        chk_create = ttk.Checkbutton(frame_config, text="Include CREATE TABLE statement", variable=self.include_create)
        chk_create.grid(row=1, column=0, columnspan=2, sticky="w", pady=(10, 0))

        chk_drop = ttk.Checkbutton(frame_config, text="Add DROP TABLE IF EXISTS", variable=self.drop_table)
        chk_drop.grid(row=2, column=0, columnspan=2, sticky="w")

        # Missing value handling
        ttk.Label(frame_config, text="Missing values:").grid(row=3, column=0, sticky="w", pady=(8, 0))
        cmb_cleaning = ttk.Combobox(
            frame_config,
            textvariable=self.cleaning_mode,
            state="readonly",
            values=(
                "drop",  # internal value
                "keep",
            )
        )
        # Show user-friendly text via mapping in tooltip/logs; keep internal values simple
        cmb_cleaning.grid(row=3, column=1, sticky="ew", padx=10, pady=(8, 0))
        cmb_cleaning.set("drop")

        frame_config.columnconfigure(1, weight=1)

        # --- Database Connection Section ---
        frame_db = ttk.LabelFrame(self.root, text="Database Connection (SQL Server)", padding=10)
        frame_db.pack(fill="x", padx=10, pady=5)

        ttk.Label(frame_db, text="Server (host or host\\instance):").grid(row=0, column=0, sticky="w")
        entry_server = ttk.Entry(frame_db, textvariable=self.db_server)
        entry_server.grid(row=0, column=1, sticky="ew", padx=10, pady=2)

        ttk.Label(frame_db, text="Database name:").grid(row=1, column=0, sticky="w")
        entry_db = ttk.Entry(frame_db, textvariable=self.db_name)
        entry_db.grid(row=1, column=1, sticky="ew", padx=10, pady=2)

        chk_windows = ttk.Checkbutton(
            frame_db,
            text="Use Windows Authentication",
            variable=self.use_windows_auth,
            command=self.toggle_auth_state
        )
        chk_windows.grid(row=2, column=0, columnspan=2, sticky="w", pady=(8, 2))

        ttk.Label(frame_db, text="Username:").grid(row=3, column=0, sticky="w")
        self.entry_username = ttk.Entry(frame_db, textvariable=self.db_user)
        self.entry_username.grid(row=3, column=1, sticky="ew", padx=10, pady=2)

        ttk.Label(frame_db, text="Password:").grid(row=4, column=0, sticky="w")
        self.entry_password = ttk.Entry(frame_db, textvariable=self.db_password, show="*")
        self.entry_password.grid(row=4, column=1, sticky="ew", padx=10, pady=2)

        # Test Connection button
        btn_test_conn = ttk.Button(frame_db, text="Test Connection", command=self.test_connection)
        btn_test_conn.grid(row=5, column=0, columnspan=2, sticky="e", pady=(8, 0))

        frame_db.columnconfigure(1, weight=1)
        # Ensure auth fields reflect initial state
        self.toggle_auth_state()

        # --- Bottom Section (Log + Actions) ---
        frame_bottom = ttk.Frame(self.root)
        frame_bottom.pack(fill="both", expand=True, padx=10, pady=5)

        frame_log = ttk.LabelFrame(frame_bottom, text="Conversion Log", padding=10)
        frame_log.pack(fill="both", expand=True)

        self.txt_log = tk.Text(frame_log, height=10, state="disabled", font=("Consolas", 9))
        self.txt_log.pack(fill="both", expand=True, side="left")
        
        scrollbar = ttk.Scrollbar(frame_log, orient="vertical", command=self.txt_log.yview)
        scrollbar.pack(side="right", fill="y")
        self.txt_log.config(yscrollcommand=scrollbar.set)

        # Save log button
        btn_save_log = ttk.Button(frame_log, text="Save Log...", command=self.save_log_to_file)
        btn_save_log.pack(anchor="ne", pady=(5, 0))

        # --- Action Section ---
        frame_action = ttk.Frame(frame_bottom, padding=10)
        frame_action.pack(fill="x", pady=(8, 0))

        self.progress = ttk.Progressbar(frame_action, mode='indeterminate')
        self.progress.pack(fill="x", pady=(0, 10))

        self.btn_convert = ttk.Button(frame_action, text="Convert & Load", command=self.start_conversion)
        self.btn_convert.pack(fill="x")

        lbl_status = ttk.Label(frame_action, textvariable=self.status_msg, anchor="center")
        lbl_status.pack(fill="x", pady=5)

    def log(self, message):
        """Adds a message to the log window safely."""
        self.txt_log.config(state="normal")
        self.txt_log.insert("end", message + "\n")
        self.txt_log.see("end")
        self.txt_log.config(state="disabled")

    def toggle_auth_state(self):
        """Enable/disable username/password fields based on auth mode."""
        state = "disabled" if self.use_windows_auth.get() else "normal"
        self.entry_username.config(state=state)
        self.entry_password.config(state=state)

    def save_log_to_file(self):
        """Save the current contents of the log window to a text file."""
        log_text = self.txt_log.get("1.0", "end").strip()
        if not log_text:
            messagebox.showinfo("Save Log", "There is no log content to save yet.")
            return

        filename = filedialog.asksaveasfilename(
            title="Save Log",
            defaultextension=".txt",
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")],
            initialfile="conversion_log.txt",
        )
        if not filename:
            return

        try:
            with open(filename, "w", encoding="utf-8") as f:
                f.write(log_text)
            messagebox.showinfo("Save Log", f"Log saved successfully to:\n{filename}")
        except Exception as e:
            messagebox.showerror("Save Log Failed", f"Could not save log file:\n{e}")

    def test_connection(self):
        """Test database connection using current settings."""
        if pyodbc is None:
            messagebox.showerror(
                "Missing dependency",
                "pyodbc is required to connect to SQL Server.\n"
                "Install it with: pip install pyodbc"
            )
            return

        if not self.db_server.get().strip():
            messagebox.showwarning("Warning", "Please enter the SQL Server name before testing the connection.")
            return
        if not self.db_name.get().strip():
            messagebox.showwarning("Warning", "Please enter the database name before testing the connection.")
            return
        if (not self.use_windows_auth.get()) and (not self.db_user.get().strip() or not self.db_password.get()):
            messagebox.showwarning("Warning", "Please enter SQL login credentials before testing the connection.")
            return

        try:
            conn_str = self.build_connection_string()
            self.log("Testing database connection...")
            with pyodbc.connect(conn_str, timeout=5) as conn:
                cursor = conn.cursor()
                cursor.execute("SELECT 1")
                cursor.fetchone()
            messagebox.showinfo("Connection Successful", "Successfully connected to the database.")
            self.status_msg.set("Connection test successful.")
        except Exception as e:
            self.log(f"Connection test failed: {e}")
            messagebox.showerror("Connection Failed", f"Could not connect to the database:\n{e}")
            self.status_msg.set("Connection test failed.")

    def browse_file(self):
        filetypes = (
            ('Excel/CSV files', '*.xlsx *.xls *.csv'),
            ('All files', '*.*')
        )
        filename = filedialog.askopenfilename(title='Open file', filetypes=filetypes)
        if filename:
            self.file_path.set(filename)
            # Auto-suggest table name based on filename
            base_name = os.path.splitext(os.path.basename(filename))[0]
            # Clean up name (replace spaces with underscores)
            clean_name = "".join([c if c.isalnum() else "_" for c in base_name])
            self.table_name.set(clean_name)
            self.status_msg.set("File loaded. Ready to convert.")
            self.log(f"Loaded: {filename}")

    def get_sql_type(self, dtype):
        """Maps pandas dtypes to SQL Server data types."""
        if pd.api.types.is_bool_dtype(dtype):
            return "BIT"
        if pd.api.types.is_integer_dtype(dtype):
            return "INT"
        elif pd.api.types.is_float_dtype(dtype):
            # Common numeric type in SQL Server
            return "DECIMAL(18,4)"
        elif pd.api.types.is_datetime64_any_dtype(dtype):
            # Use DATETIME2 for better precision
            return "DATETIME2"
        else:
            # Default to NVARCHAR for Unicode support
            return "NVARCHAR(255)"

    def quote_identifier(self, name: str) -> str:
        """
        Safely quote SQL Server identifiers using square brackets.
        Handles embedded closing brackets by doubling them.
        """
        if name is None:
            return ""
        safe = str(name).replace("]", "]]")
        return f"[{safe}]"

    def start_conversion(self):
        if pyodbc is None:
            messagebox.showerror(
                "Missing dependency",
                "pyodbc is required to load data into SQL Server.\n"
                "Install it with: pip install pyodbc"
            )
            return
        if not self.file_path.get():
            messagebox.showwarning("Warning", "Please select an Excel or CSV file.")
            return
        if not self.table_name.get():
            messagebox.showwarning("Warning", "Please enter a table name.")
            return
        if not self.db_server.get().strip():
            messagebox.showwarning("Warning", "Please enter the SQL Server name.")
            return
        if not self.db_name.get().strip():
            messagebox.showwarning("Warning", "Please enter the database name.")
            return
        if (not self.use_windows_auth.get()) and (not self.db_user.get().strip() or not self.db_password.get()):
            messagebox.showwarning("Warning", "Please enter SQL login credentials.")
            return

        # Disable button during processing
        self.btn_convert.config(state="disabled")
        self.progress.start(10)
        self.status_msg.set("Importing data...")
        self.log("Starting import...")
        
        # Run in separate thread to keep GUI responsive
        threading.Thread(target=self.convert_logic, daemon=True).start()

    def convert_logic(self):
        try:
            file_p = self.file_path.get()
            tbl_name = self.table_name.get()
            
            # Use root.after for thread-safe GUI updates
            self.root.after(0, lambda: self.log("Reading file..."))
            
            # Read file based on extension
            if file_p.lower().endswith('.csv'):
                df = pd.read_csv(file_p)
            else:
                try:
                    df = pd.read_excel(file_p)
                except ImportError:
                    raise Exception("Missing 'openpyxl'. Run: pip install openpyxl")

            # Cleaning step based on user preference
            mode = self.cleaning_mode.get()
            if mode == "drop":
                self.root.after(0, lambda: self.log("Cleaning data: dropping rows with any missing values..."))
            else:
                self.root.after(0, lambda: self.log("Cleaning data: keeping rows with missing values."))

            df = self.clean_dataframe(df)

            if df.empty:
                raise Exception(
                    "After cleaning, there are no rows left to import.\n"
                    "Tip: Try switching 'Missing values' to 'keep' if your file has many blanks."
                )

            self.root.after(0, lambda: self.log(f"{len(df)} rows ready for import. Connecting to database..."))
            rows_inserted = self.load_into_database(df, tbl_name)

            # Finish
            self.root.after(0, lambda: self.finish_success(rows_inserted))

        except Exception as e:
            self.root.after(0, lambda: self.finish_error(str(e)))

    def clean_dataframe(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        Cleans the dataframe by normalizing column names and removing rows with NA values.
        """
        cleaned = df.copy()
        cleaned.columns = [c.strip().replace(" ", "_").replace("-", "_") for c in cleaned.columns]

        mode = self.cleaning_mode.get()
        if mode == "drop":
            cleaned = cleaned.dropna()
        # if mode is "keep", do not drop missing values

        cleaned = cleaned.reset_index(drop=True)
        return cleaned

    def get_settings_path(self) -> str:
        """Returns the path to the JSON file where settings are stored."""
        # Store next to the script by default
        base_dir = os.path.dirname(os.path.abspath(__file__))
        return os.path.join(base_dir, "converter_settings.json")

    def load_settings(self):
        """Load saved settings (if any) from disk into the UI."""
        try:
            settings_path = self.get_settings_path()
            if not os.path.exists(settings_path):
                return

            with open(settings_path, "r", encoding="utf-8") as f:
                data = json.load(f)

            self.db_server.set(data.get("db_server", ""))
            self.db_name.set(data.get("db_name", ""))
            self.db_user.set(data.get("db_user", ""))
            # Do not restore the password for safety
            self.use_windows_auth.set(data.get("use_windows_auth", True))
            self.include_create.set(data.get("include_create", True))
            self.drop_table.set(data.get("drop_table", True))
            self.cleaning_mode.set(data.get("cleaning_mode", "drop"))

            # Window size/position
            geometry = data.get("geometry")
            if geometry:
                self.root.geometry(geometry)

            # Ensure auth fields are in sync with restored mode
            self.toggle_auth_state()

        except Exception as e:
            # Non-fatal: just log and continue with defaults
            self.log(f"Warning: Could not load saved settings ({e}). Using defaults.")

    def save_settings(self):
        """Save current settings (server, db, options, window size) to disk."""
        try:
            settings = {
                "db_server": self.db_server.get().strip(),
                "db_name": self.db_name.get().strip(),
                "db_user": self.db_user.get().strip(),
                "use_windows_auth": self.use_windows_auth.get(),
                "include_create": self.include_create.get(),
                "drop_table": self.drop_table.get(),
                "cleaning_mode": self.cleaning_mode.get(),
                "geometry": self.root.winfo_geometry(),
            }

            settings_path = self.get_settings_path()
            with open(settings_path, "w", encoding="utf-8") as f:
                json.dump(settings, f, indent=2)

        except Exception as e:
            # Non-fatal: log but don't interrupt user flow
            self.log(f"Warning: Could not save settings ({e}).")

    def build_connection_string(self) -> str:
        """Constructs the SQL Server connection string using the provided inputs."""
        driver = "{ODBC Driver 17 for SQL Server}"
        server = self.db_server.get().strip()
        database = self.db_name.get().strip()

        if self.use_windows_auth.get():
            return f"DRIVER={driver};SERVER={server};DATABASE={database};Trusted_Connection=yes;"

        username = self.db_user.get().strip()
        password = self.db_password.get()
        return (
            f"DRIVER={driver};SERVER={server};DATABASE={database};"
            f"UID={username};PWD={password};"
        )

    def load_into_database(self, df: pd.DataFrame, table_name: str) -> int:
        """Creates the table (optional) and loads the data into SQL Server."""
        conn_str = self.build_connection_string()
        tbl_quoted = self.quote_identifier(table_name)
        columns = df.columns.tolist()

        # Replace pandas NA/NaN with None so pyodbc sends proper NULLs
        def _row_with_nulls(row):
            return tuple(None if pd.isna(v) else v for v in row)

        rows = [_row_with_nulls(row) for row in df.itertuples(index=False, name=None)]

        if not rows:
            return 0

        cols_joined = ", ".join(self.quote_identifier(c) for c in columns)
        placeholders = ", ".join(["?"] * len(columns))
        insert_stmt = f"INSERT INTO {tbl_quoted} ({cols_joined}) VALUES ({placeholders})"

        try:
            with pyodbc.connect(conn_str) as conn:
                cursor = conn.cursor()
                cursor.fast_executemany = True

                # Check if the target table already exists
                cursor.execute("SELECT OBJECT_ID(?)", (table_name,))
                obj_id_row = cursor.fetchone()
                table_exists = bool(obj_id_row and obj_id_row[0] is not None)

                # Handle create/drop options with existence checks
                if self.include_create.get():
                    # User wants us to define the table schema
                    if table_exists and not self.drop_table.get():
                        raise Exception(
                            f"Table '{table_name}' already exists in database '{self.db_name.get().strip()}'. "
                            "Either enable 'Add DROP TABLE IF EXISTS' to recreate it, or uncheck "
                            "'Include CREATE TABLE statement' to load data into the existing table."
                        )

                    if self.drop_table.get():
                        cursor.execute(f"DROP TABLE IF EXISTS {tbl_quoted};")

                    create_cols = []
                    for col_name, dtype in df.dtypes.items():
                        sql_type = self.get_sql_type(dtype)
                        col_quoted = self.quote_identifier(col_name)
                        create_cols.append(f"    {col_quoted} {sql_type}")
                    create_stmt = f"CREATE TABLE {tbl_quoted} (\n" + ",\n".join(create_cols) + "\n);"
                    cursor.execute(create_stmt)
                else:
                    # User expects the table to already exist
                    if not table_exists:
                        raise Exception(
                            f"Table '{table_name}' does not exist in database '{self.db_name.get().strip()}'. "
                            "Check the name or enable 'Include CREATE TABLE statement' to create it."
                        )

                cursor.executemany(insert_stmt, rows)
                conn.commit()

        except pyodbc.Error as db_err:
            raise Exception(
                "A database error occurred while writing data.\n"
                "Please check that:\n"
                "- The table name is valid and you have permissions on the database.\n"
                "- Column types in SQL Server are compatible with the Excel/CSV data.\n\n"
                f"Technical details: {db_err}"
            ) from db_err

        return len(rows)

    def finish_success(self, row_count: int):
        db_label = f"{self.db_name.get().strip()}.{self.table_name.get().strip()}"
        msg = f"Success! {row_count} rows loaded into {db_label}."
        self.log(msg)
        self.reset_ui("Import Complete!")
        # Persist current settings for next run
        self.save_settings()
        messagebox.showinfo("Success", msg)

    def finish_error(self, error_msg):
        self.log(f"Error: {error_msg}")
        self.reset_ui("Error Occurred")
        messagebox.showerror("Error", error_msg)

    def reset_ui(self, status):
        self.progress.stop()
        self.btn_convert.config(state="normal")
        self.status_msg.set(status)

if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelToSQLConverter(root)

    def on_close():
        # Try to save settings on close as well
        try:
            app.save_settings()
        except Exception:
            pass
        root.destroy()

    root.protocol("WM_DELETE_WINDOW", on_close)
    root.mainloop()