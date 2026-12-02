import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
import pandas as pd
from datetime import datetime
import math

BG = "#0B0D17"
PANEL = "#151827"
CARD = "#1B2032"
CARD2 = "#22283C"
WHITE = "#F5F4FF"
MUTED = "#929BB5"
PURPLE = "#A855F7"
PINK = "#EC4899"
CYAN = "#06B6D4"
GREEN = "#22C55E"
ORANGE = "#F59E0B"
BLUE = "#3B82F6"

RGB = [PURPLE, PINK, ORANGE, "#EAB308", GREEN, CYAN, BLUE]


class ExcelAutomationPro:

    def __init__(self, root):
        self.root = root
        self.root.title("Excel Automation Pro | Premium Edition")
        self.root.geometry("1350x820")
        self.root.minsize(1050, 680)
        self.root.configure(bg=BG)

        self.df = None
        self.cleaned = None
        self.logs = []
        self.file_name = "No file selected"
        self.rgb_index = 0

        self.duplicates = tk.BooleanVar(value=True)
        self.empty_rows = tk.BooleanVar(value=True)
        self.empty_cols = tk.BooleanVar(value=True)
        self.fill_missing = tk.BooleanVar(value=False)

        self.setup_style()
        self.build_ui()
        self.clock()
        self.animate_rgb()
        self.log("Excel Automation Pro initialized.")
        self.root.protocol("WM_DELETE_WINDOW", self.close)

    def setup_style(self):
        s = ttk.Style()
        s.theme_use("clam")

        s.configure(
            "Treeview",
            background=CARD,
            foreground=WHITE,
            fieldbackground=CARD,
            rowheight=34,
            borderwidth=0,
            font=("Segoe UI", 9)
        )

        s.configure(
            "Treeview.Heading",
            background=CARD2,
            foreground="#D9D4F2",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            padding=10
        )

        s.map(
            "Treeview",
            background=[("selected", "#45316D")],
            foreground=[("selected", WHITE)]
        )

        s.configure(
            "Vertical.TScrollbar",
            background=CARD2,
            troughcolor=BG,
            bordercolor=BG,
            arrowcolor=WHITE
        )

    def build_ui(self):

        # RGB top line
        self.rgb_line = tk.Canvas(
            self.root, height=4,
            bg=BG, highlightthickness=0
        )
        self.rgb_line.pack(fill="x")

        # Header
        header = tk.Frame(self.root, bg=BG)
        header.pack(fill="x", padx=28, pady=(17, 13))

        left = tk.Frame(header, bg=BG)
        left.pack(side="left")

        logo = tk.Canvas(
            left, width=48, height=48,
            bg=BG, highlightthickness=0
        )
        logo.pack(side="left", padx=(0, 12))

        logo.create_rounded = None
        logo.create_rectangle(
            5, 5, 43, 43,
            fill="#292044", outline=PURPLE, width=2
        )
        logo.create_text(
            24, 24, text="EX",
            fill=WHITE, font=("Segoe UI", 13, "bold")
        )

        heading = tk.Frame(left, bg=BG)
        heading.pack(side="left")

        tk.Label(
            heading, text="EXCEL AUTOMATION PRO",
            bg=BG, fg=WHITE,
            font=("Segoe UI", 20, "bold")
        ).pack(anchor="w")

        tk.Label(
            heading, text="INTELLIGENT DATA CLEANING WORKSPACE",
            bg=BG, fg=PURPLE,
            font=("Segoe UI", 8, "bold")
        ).pack(anchor="w", pady=(3, 0))

        # Live clock
        clockbox = tk.Frame(
            header, bg=PANEL,
            padx=18, pady=9,
            highlightbackground="#39304F",
            highlightthickness=1
        )
        clockbox.pack(side="right")

        self.time_label = tk.Label(
            clockbox, text="00:00:00",
            bg=PANEL, fg="#C4A5FF",
            font=("Consolas", 21, "bold")
        )
        self.time_label.pack(anchor="e")

        self.date_label = tk.Label(
            clockbox, text="Loading date...",
            bg=PANEL, fg=MUTED,
            font=("Segoe UI", 9)
        )
        self.date_label.pack(anchor="e")

        # Main layout
        body = tk.Frame(self.root, bg=BG)
        body.pack(fill="both", expand=True, padx=25, pady=(5, 18))

        # Sidebar
        sidebar = tk.Frame(
            body, bg=PANEL, width=205,
            padx=13, pady=18
        )
        sidebar.pack(side="left", fill="y", padx=(0, 17))
        sidebar.pack_propagate(False)

        tk.Label(
            sidebar, text="WORKSPACE",
            bg=PANEL, fg=MUTED,
            font=("Segoe UI", 9, "bold")
        ).pack(anchor="w", pady=(0, 16))

        self.side_item(sidebar, "◈  Dashboard", PURPLE)
        self.side_item(sidebar, "▤  Data Cleaner", PINK)
        self.side_item(sidebar, "▦  Excel Preview", CYAN)
        self.side_item(sidebar, "◷  Activity Logs", GREEN)

        tk.Frame(sidebar, bg="#30344A", height=1).pack(
            fill="x", pady=18
        )

        tk.Label(
            sidebar, text="SYSTEM STATUS",
            bg=PANEL, fg=MUTED,
            font=("Segoe UI", 9, "bold")
        ).pack(anchor="w", pady=(0, 12))

        self.status_label = tk.Label(
            sidebar, text="●  SYSTEM ONLINE",
            bg=PANEL, fg=GREEN,
            font=("Segoe UI", 9, "bold")
        )
        self.status_label.pack(anchor="w")

        tk.Label(
            sidebar, text="Python Data Engine",
            bg=PANEL, fg=MUTED,
            font=("Segoe UI", 8)
        ).pack(anchor="w", pady=5)

        tk.Frame(sidebar, bg="#30344A", height=1).pack(
            fill="x", pady=18
        )

        tk.Label(
            sidebar, text="VERSION",
            bg=PANEL, fg=MUTED,
            font=("Segoe UI", 8, "bold")
        ).pack(anchor="w")

        tk.Label(
            sidebar, text="PREMIUM 2.0",
            bg=PANEL, fg="#C4A5FF",
            font=("Segoe UI", 12, "bold")
        ).pack(anchor="w", pady=5)

        tk.Label(
            sidebar, text="Designed with Python",
            bg=PANEL, fg=MUTED,
            font=("Segoe UI", 8)
        ).pack(anchor="w")

        # Main content
        main = tk.Frame(body, bg=BG)
        main.pack(side="left", fill="both", expand=True)

        self.build_main(main)

    def side_item(self, parent, text, color):
        item = tk.Frame(parent, bg=PANEL, padx=10, pady=11)
        item.pack(fill="x", pady=3)

        tk.Label(
            item, text=text,
            bg=PANEL, fg=color,
            font=("Segoe UI", 10, "bold")
        ).pack(anchor="w")

    def build_main(self, parent):

        title_row = tk.Frame(parent, bg=BG)
        title_row.pack(fill="x", pady=(0, 15))

        tk.Label(
            title_row, text="Dashboard Overview",
            bg=BG, fg=WHITE,
            font=("Segoe UI", 17, "bold")
        ).pack(side="left")

        self.file_label = tk.Label(
            title_row, text="NO FILE LOADED",
            bg=BG, fg=MUTED,
            font=("Segoe UI", 8, "bold")
        )
        self.file_label.pack(side="right", pady=8)

        # Stats
        stats = tk.Frame(parent, bg=BG)
        stats.pack(fill="x", pady=(0, 15))

        self.stats = {}

        for name, color, icon in [
            ("TOTAL ROWS", PURPLE, "▤"),
            ("COLUMNS", PINK, "▦"),
            ("DUPLICATES", GREEN, "◈"),
            ("MISSING CELLS", ORANGE, "◇")
        ]:
            card = tk.Frame(
                stats, bg=CARD,
                padx=15, pady=14,
                highlightbackground="#292E44",
                highlightthickness=1
            )
            card.pack(
                side="left", fill="both",
                expand=True, padx=(0, 9)
            )

            tk.Label(
                card, text=icon,
                bg=CARD, fg=color,
                font=("Segoe UI", 17, "bold")
            ).pack(anchor="w")

            tk.Label(
                card, text=name,
                bg=CARD, fg=MUTED,
                font=("Segoe UI", 8, "bold")
            ).pack(anchor="w", pady=(5, 2))

            value = tk.Label(
                card, text="0",
                bg=CARD, fg=color,
                font=("Segoe UI", 24, "bold")
            )
            value.pack(anchor="w")
            self.stats[name] = value

        # Toolbar
        toolbar = tk.Frame(parent, bg=BG)
        toolbar.pack(fill="x", pady=(0, 13))

        self.make_button(
            toolbar, "IMPORT FILE", self.import_file, PURPLE
        )
        self.make_button(
            toolbar, "CLEAN DATA", self.clean_data, GREEN
        )
        self.make_button(
            toolbar, "EXPORT EXCEL", self.export_file, PINK
        )
        self.make_button(
            toolbar, "RESET", self.reset, "#65708F"
        )

        # Options
        options = tk.Frame(
            parent, bg=PANEL,
            padx=15, pady=12,
            highlightbackground="#292E44",
            highlightthickness=1
        )
        options.pack(fill="x", pady=(0, 13))

        tk.Label(
            options, text="CLEANING CONFIGURATION",
            bg=PANEL, fg=WHITE,
            font=("Segoe UI", 9, "bold")
        ).pack(anchor="w", pady=(0, 9))

        for name, variable, color in [
            ("Remove duplicates", self.duplicates, PURPLE),
            ("Remove empty rows", self.empty_rows, PINK),
            ("Remove empty columns", self.empty_cols, CYAN),
            ("Fill missing values", self.fill_missing, GREEN)
        ]:
            tk.Checkbutton(
                options, text=name,
                variable=variable,
                bg=PANEL, fg="#D8D8EA",
                activebackground=PANEL,
                activeforeground=color,
                selectcolor=CARD2,
                font=("Segoe UI", 9),
                cursor="hand2"
            ).pack(side="left", padx=(0, 12))

        # Preview
        preview = tk.Frame(
            parent, bg=PANEL,
            padx=13, pady=12,
            highlightbackground="#292E44",
            highlightthickness=1
        )
        preview.pack(fill="both", expand=True, pady=(0, 13))

        preview_head = tk.Frame(preview, bg=PANEL)
        preview_head.pack(fill="x", pady=(0, 10))

        tk.Label(
            preview_head, text="DATA PREVIEW",
            bg=PANEL, fg=WHITE,
            font=("Segoe UI", 10, "bold")
        ).pack(side="left")

        tk.Label(
            preview_head, text="MAX 100 ROWS",
            bg=PANEL, fg=CYAN,
            font=("Segoe UI", 8, "bold")
        ).pack(side="right")

        table_frame = tk.Frame(preview, bg=PANEL)
        table_frame.pack(fill="both", expand=True)

        self.table = ttk.Treeview(
            table_frame, show="headings"
        )
        self.table.pack(side="left", fill="both", expand=True)

        sy = ttk.Scrollbar(
            table_frame, orient="vertical",
            command=self.table.yview,
            style="Vertical.TScrollbar"
        )
        sy.pack(side="right", fill="y")

        sx = ttk.Scrollbar(
            preview, orient="horizontal",
            command=self.table.xview
        )
        sx.pack(fill="x")

        self.table.configure(
            yscrollcommand=sy.set,
            xscrollcommand=sx.set
        )

        # Activity log
        logpanel = tk.Frame(
            parent, bg=PANEL,
            padx=12, pady=9
        )
        logpanel.pack(fill="x")

        loghead = tk.Frame(logpanel, bg=PANEL)
        loghead.pack(fill="x")

        tk.Label(
            loghead, text="LIVE ACTIVITY",
            bg=PANEL, fg=PURPLE,
            font=("Segoe UI", 9, "bold")
        ).pack(side="left")

        tk.Label(
            loghead, text="● LIVE",
            bg=PANEL, fg=GREEN,
            font=("Segoe UI", 8, "bold")
        ).pack(side="right")

        self.logbox = tk.Text(
            logpanel, height=3,
            bg="#101321", fg="#85E7B5",
            insertbackground=WHITE,
            font=("Consolas", 9),
            relief="flat", bd=0,
            state="disabled"
        )
        self.logbox.pack(fill="x", pady=(7, 0))

    def make_button(self, parent, text, command, color):
        tk.Button(
            parent, text=text,
            command=command,
            bg=color, fg="#10111B",
            activebackground=WHITE,
            activeforeground=BG,
            relief="flat", bd=0,
            padx=17, pady=11,
            cursor="hand2",
            font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=(0, 9))

    def clock(self):
        now = datetime.now()
        self.time_label.config(text=now.strftime("%H:%M:%S"))
        self.date_label.config(
            text=now.strftime("%A  |  %d %B %Y")
        )
        self.root.after(1000, self.clock)

    def animate_rgb(self):
        self.rgb_line.delete("all")
        width = self.root.winfo_width()

        segment = max(width // len(RGB), 1)

        for i, color in enumerate(RGB):
            self.rgb_line.create_rectangle(
                i * segment, 0,
                (i + 1) * segment + 2, 4,
                fill=color, outline=color
            )

        self.rgb_index += 1
        RGB.append(RGB.pop(0))
        self.root.after(650, self.animate_rgb)

    def log(self, message):
        if not hasattr(self, "logbox"):
            return

        self.logbox.configure(state="normal")
        self.logbox.insert(
            "end",
            f"[{datetime.now():%H:%M:%S}]  {message}\n"
        )
        self.logbox.see("end")
        self.logbox.configure(state="disabled")

    def update_stats(self, df=None):
        if df is None:
            values = [0, 0, 0, 0]
        else:
            values = [
                len(df),
                len(df.columns),
                int(df.duplicated().sum()),
                int(df.isna().sum().sum())
            ]

        for key, value in zip(self.stats, values):
            self.stats[key].config(text=f"{value:,}")

    def show_preview(self, df):
        self.table.delete(*self.table.get_children())

        cols = [str(c) for c in df.columns]
        self.table["columns"] = cols

        for col in cols:
            self.table.heading(col, text=col)
            self.table.column(
                col, width=145, minwidth=90,
                anchor="center"
            )

        for _, row in df.head(100).iterrows():
            values = [
                "" if pd.isna(v) else str(v)
                for v in row.tolist()
            ]
            self.table.insert("", "end", values=values)

    def import_file(self):
        path = filedialog.askopenfilename(
            filetypes=[
                ("Excel and CSV", "*.xlsx *.xlsm *.csv"),
                ("All files", "*.*")
            ]
        )

        if not path:
            return

        try:
            ext = Path(path).suffix.lower()

            if ext == ".csv":
                df = pd.read_csv(path)
            elif ext in (".xlsx", ".xlsm"):
                df = pd.read_excel(path)
            else:
                raise ValueError("Unsupported file format.")

            if len(df.columns) == 0:
                raise ValueError("No columns found.")

            self.df = df
            self.cleaned = None
            self.logs = []

            self.file_label.config(
                text=Path(path).name.upper(),
                fg=CYAN
            )

            self.update_stats(df)
            self.show_preview(df)
            self.log(f"Imported {Path(path).name}")

            messagebox.showinfo(
                "Import Successful",
                f"Rows: {len(df)}\nColumns: {len(df.columns)}"
            )

        except Exception as e:
            self.log(f"Import failed: {e}")
            messagebox.showerror("Import Error", str(e))

    def clean_data(self):
        if self.df is None:
            messagebox.showwarning(
                "No File", "Please import a file first."
            )
            return

        try:
            df = self.df.copy()
            report = []

            if self.empty_rows.get():
                before = len(df)
                df = df.dropna(how="all")
                report.append(
                    f"Empty rows removed: {before-len(df)}"
                )

            if self.empty_cols.get():
                before = len(df.columns)
                df = df.dropna(axis=1, how="all")
                report.append(
                    f"Empty columns removed: {before-len(df.columns)}"
                )

            if self.duplicates.get():
                before = len(df)
                df = df.drop_duplicates()
                report.append(
                    f"Duplicates removed: {before-len(df)}"
                )

            if self.fill_missing.get():
                for col in df.columns:
                    if not df[col].isna().any():
                        continue

                    if pd.api.types.is_numeric_dtype(df[col]):
                        median = df[col].median()
                        if pd.notna(median):
                            df[col] = df[col].fillna(median)
                    else:
                        mode = df[col].mode(dropna=True)
                        if not mode.empty:
                            df[col] = df[col].fillna(mode.iloc[0])

                report.append("Missing values filled where possible.")

            report.append(f"Final rows: {len(df)}")
            report.append(f"Final columns: {len(df.columns)}")
            report.append(
                f"Missing cells: {int(df.isna().sum().sum())}"
            )

            self.cleaned = df
            self.logs = report

            self.update_stats(df)
            self.show_preview(df)

            for item in report:
                self.log(item)

            messagebox.showinfo(
                "Cleaning Complete",
                "\n".join(report)
            )

        except Exception as e:
            self.log(f"Cleaning error: {e}")
            messagebox.showerror("Cleaning Error", str(e))

    def export_file(self):
        if self.cleaned is None:
            messagebox.showwarning(
                "No Data", "Please clean your data first."
            )
            return

        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile="Cleaned_Data.xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")]
        )

        if not path:
            return

        try:
            with pd.ExcelWriter(
                path, engine="openpyxl"
            ) as writer:

                self.cleaned.to_excel(
                    writer, index=False,
                    sheet_name="Cleaned_Data"
                )

                pd.DataFrame({
                    "Cleaning Summary": self.logs
                }).to_excel(
                    writer, index=False,
                    sheet_name="Cleaning_Report"
                )

            self.log(f"Export completed: {Path(path).name}")

            messagebox.showinfo(
                "Export Successful",
                f"Saved successfully:\n{path}"
            )

        except Exception as e:
            self.log(f"Export error: {e}")
            messagebox.showerror("Export Error", str(e))

    def reset(self):
        self.df = None
        self.cleaned = None
        self.logs = []

        self.table.delete(*self.table.get_children())
        self.table["columns"] = ()
        self.update_stats()

        self.file_label.config(
            text="NO FILE LOADED", fg=MUTED
        )

        self.log("Workspace reset.")

    def close(self):
        self.root.destroy()


if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelAutomationPro(root)
    root.mainloop()
