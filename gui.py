"""Desktop interface for loading, analysing, and exporting CSV data."""

import os
import csv

import customtkinter as ctk
from customtkinter import filedialog
from tksheet import Sheet
from tkinter import messagebox
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from main import (
    load_csv,
    detect_column_types,
    average,
    search,
    filter_data,
    extreme_rows,
    grouped_average,
    count_by_column
)

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

# Colors matching the mockup
BG_APP = "#061428"
BG_SIDEBAR = "#0A1A33"
BG_CARD = "#0D213F"
BG_PANEL = "#0B1C36"
BG_INPUT = "#0A1628"
ACCENT = "#1A6FE8"
ACCENT_HOVER = "#1558C0"
ACCENT_GREEN = "#12B76A"
ACCENT_GREEN_HOVER = "#0E9F5A"
BORDER = "#1A3A5C"
TEXT_MUTED = "#8BA3C7"
BADGE_TEXT = "#1E6FE8"
BADGE_NUM = "#12B76A"


class CSVDataAnalyser(ctk.CTk):
    """Main application window for the CSV analyser."""

    def __init__(self):
        super().__init__()
        self.title("CSV Data Analyser")
        self.geometry("1280x860")
        self.minsize(1100, 720)
        self.configure(fg_color=BG_APP)

        self.header = []
        self.liste = []
        self.column_types = {}
        self.current_data = []
        self.current_headers = []

        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self.menu_buttons = {}
        self.panels = {}

        self._build_sidebar()
        self._build_main()

    # ------------------------------------------------------------------
    # SIDEBAR
    # ------------------------------------------------------------------
    def _build_sidebar(self):
        self.sidebar = ctk.CTkFrame(
            self, width=230, corner_radius=0, fg_color=BG_SIDEBAR
        )
        self.sidebar.grid(row=0, column=0, sticky="nsew")
        self.sidebar.grid_propagate(False)

        # Build the application logo and title.
        logo_wrap = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        logo_wrap.pack(pady=(28, 4), padx=18, anchor="w")

        logo_box = ctk.CTkFrame(
            logo_wrap, width=52, height=52, corner_radius=12, fg_color=ACCENT
        )
        logo_box.pack(side="left")
        logo_box.pack_propagate(False)
        ctk.CTkLabel(
            logo_box,
            text="CSV",
            font=ctk.CTkFont(size=14, weight="bold"),
            text_color="white",
        ).place(relx=0.5, rely=0.5, anchor="center")

        ctk.CTkLabel(
            self.sidebar,
            text="CSV Data\nAnalyser",
            font=ctk.CTkFont(size=22, weight="bold"),
            text_color="white",
            justify="left",
        ).pack(padx=18, anchor="w", pady=(10, 2))

        ctk.CTkLabel(
            self.sidebar,
            text="Analyse • Explore • Discover",
            font=ctk.CTkFont(size=12),
            text_color=TEXT_MUTED,
        ).pack(padx=18, anchor="w", pady=(0, 22))

        # Navigation menu.
        menu = [
            ("🏠", "Home", "home"),
            ("📊", "Data Analysis", "basic"),
            ("👥", "Group Analysis", "group"),
            ("🔍", "Search & Filter", "search"),
            ("📥", "Export Results", "export"),
            ("ℹ️", "About", "about"),
        ]
        for icon, label, key in menu:
            btn = ctk.CTkButton(
                self.sidebar,
                text=f"  {icon}   {label}",
                anchor="w",
                height=42,
                corner_radius=10,
                fg_color="transparent",
                hover_color="#122A4E",
                text_color="#D0DCF0",
                font=ctk.CTkFont(size=14),
                command=lambda k=key, t=label: self._navigate(k, t),
            )
            btn.pack(fill="x", padx=12, pady=3)
            self.menu_buttons[label] = btn

        self._highlight_menu("Home")

        # Application footer.
        bottom = ctk.CTkFrame(
            self.sidebar, fg_color="#0C2244", corner_radius=12, height=46
        )
        bottom.pack(side="bottom", fill="x", padx=14, pady=18)
        bottom.pack_propagate(False)
        ctk.CTkLabel(
            bottom,
            text="  🐍  Built with Python",
            font=ctk.CTkFont(size=13),
            text_color=TEXT_MUTED,
        ).pack(expand=True)

    def _highlight_menu(self, active: str):
        for name, btn in self.menu_buttons.items():
            if name == active:
                btn.configure(fg_color=ACCENT, text_color="white")
            else:
                btn.configure(fg_color="transparent", text_color="#D0DCF0")

    def _reset_panel_highlights(self):
        for panel in self.panels.values():
            panel.configure(border_width=1, border_color=BORDER)

    def _focus_panel(self, key: str):
        self._reset_panel_highlights()
        panel = self.panels.get(key)
        if panel is not None:
            panel.configure(border_width=2, border_color=ACCENT)

    def _navigate(self, key: str, title: str):
        self._highlight_menu(title)
        if key == "about":
            messagebox.showinfo(
                "About",
                "CSV Data Analyser\n\n"
                "Load, explore and analyse CSV files.\n"
                "Average • Min/Max • Count • Search • Filter • Group • Export",
            )
            return
        if key == "home":
            self._reset_panel_highlights()
            return
        self._focus_panel(key)

    # ------------------------------------------------------------------
    # MAIN
    # ------------------------------------------------------------------
    def _build_main(self):
        self.main = ctk.CTkFrame(self, fg_color=BG_APP, corner_radius=0)
        self.main.grid(row=0, column=1, sticky="nsew")
        self.main.grid_columnconfigure(0, weight=1)
        self.main.grid_rowconfigure(0, weight=0)
        self.main.grid_rowconfigure(1, weight=0)
        self.main.grid_rowconfigure(2, weight=1)
        self.main.grid_rowconfigure(3, weight=0)

        self._build_load_bar()
        self._build_file_info()
        self._build_preview()
        self._build_analysis()

    def _build_load_bar(self):
        bar = ctk.CTkFrame(
            self.main, fg_color="#0C3D8C", corner_radius=14, height=78
        )
        bar.grid(row=0, column=0, sticky="ew", padx=16, pady=(16, 8))
        bar.grid_propagate(False)
        bar.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            bar, text="📁", font=ctk.CTkFont(size=28)
        ).grid(row=0, column=0, rowspan=2, padx=(18, 8), pady=12)

        ctk.CTkLabel(
            bar,
            text="Load a CSV File",
            font=ctk.CTkFont(size=20, weight="bold"),
            text_color="white",
        ).grid(row=0, column=1, sticky="sw", pady=(14, 0))

        ctk.CTkLabel(
            bar,
            text="Choose a CSV file to start your analysis",
            font=ctk.CTkFont(size=13),
            text_color="#B8D0F5",
        ).grid(row=1, column=1, sticky="nw", pady=(0, 14))

        self.load_btn = ctk.CTkButton(
            bar,
            text="📁  Load CSV File",
            width=160,
            height=42,
            corner_radius=10,
            fg_color=ACCENT,
            hover_color=ACCENT_HOVER,
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self._load_file,
        )
        self.load_btn.grid(row=0, column=2, rowspan=2, padx=16)

    def _build_file_info(self):
        # Display file details and column badges.
        info = ctk.CTkFrame(
            self.main,
            fg_color=BG_CARD,
            corner_radius=12,
            border_width=1,
            border_color="#1A5C45",
        )
        info.grid(row=1, column=0, sticky="ew", padx=16, pady=6)
        info.grid_columnconfigure(0, weight=1)

        top = ctk.CTkFrame(info, fg_color="transparent")
        top.grid(row=0, column=0, sticky="ew", padx=10, pady=(8, 2))

        self.check_label = ctk.CTkLabel(
            top,
            text="✓",
            width=36,
            height=36,
            corner_radius=18,
            fg_color=ACCENT_GREEN,
            text_color="white",
            font=ctk.CTkFont(size=18, weight="bold"),
        )
        self.check_label.pack(side="left", padx=(4, 8))
        self.check_label.pack_forget()

        self.file_name_label = ctk.CTkLabel(
            top,
            text="File: No file loaded",
            font=ctk.CTkFont(size=13, weight="bold"),
        )
        self.file_name_label.pack(side="left", padx=6)

        self.rows_label = ctk.CTkLabel(
            top, text="Rows: —", font=ctk.CTkFont(size=13, weight="bold")
        )
        self.rows_label.pack(side="left", padx=10)

        self.columns_label = ctk.CTkLabel(
            top, text="Columns: —", font=ctk.CTkFont(size=13, weight="bold")
        )
        self.columns_label.pack(side="left", padx=10)

        types_row = ctk.CTkFrame(info, fg_color="transparent")
        types_row.grid(row=1, column=0, sticky="ew", padx=12, pady=(2, 10))
        ctk.CTkLabel(
            types_row,
            text="Column Types:",
            font=ctk.CTkFont(size=13, weight="bold"),
        ).pack(side="left", padx=(4, 8))
        self.types_frame = ctk.CTkFrame(types_row, fg_color="transparent")
        self.types_frame.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(
            self.types_frame, text="—", text_color=TEXT_MUTED, font=ctk.CTkFont(size=13)
        ).pack(side="left")

    def _build_preview(self):
        preview = ctk.CTkFrame(
            self.main, fg_color=BG_CARD, corner_radius=12, border_width=1, border_color=BORDER
        )
        preview.grid(row=2, column=0, sticky="nsew", padx=16, pady=6)
        preview.grid_columnconfigure(0, weight=1)
        preview.grid_rowconfigure(1, weight=1)

        title_row = ctk.CTkFrame(preview, fg_color="transparent")
        title_row.grid(row=0, column=0, sticky="w", padx=14, pady=(10, 4))
        ctk.CTkLabel(
            title_row, text="👁  Data Preview", font=ctk.CTkFont(size=16, weight="bold")
        ).pack(side="left")

        self.sheet = Sheet(
            preview,
            headers=["Column 1", "Column 2", "Column 3"],
            data=[["—", "—", "—"], ["—", "—", "—"]],
        )
        self.sheet.grid(row=1, column=0, sticky="nsew", padx=12, pady=(2, 12))
        self.sheet.enable_bindings()
        self.sheet.set_options(
            header_bg="#1A56C4",
            header_fg="white",
            table_bg="#0A1628",
            table_fg="#E8F0FF",
            index=False,
            show_horizontal_grid=True,
            show_vertical_grid=True,
            font=("Segoe UI", 12, "normal"),
            header_font=("Segoe UI", 12, "bold"),
            top_left_bg="#1A56C4",
        )
        self.sheet.bind("<Configure>", self._on_sheet_configure)
        self.after(120, self._adjust_sheet)

    def _on_sheet_configure(self, event):
        if event.widget is not self.sheet:
            return
        if event.width < 80 or event.height < 80:
            return
        self._adjust_sheet(event.width, event.height)

    def _adjust_sheet(self, width=None, height=None):
        try:
            width = width or max(self.sheet.winfo_width(), 1)
            height = height or max(self.sheet.winfo_height(), 1)
        except Exception:
            return
        if width < 80 or height < 80:
            return
        n_cols = max(1, len(self.sheet.headers() or []))
        n_rows = max(1, len(self.sheet.get_sheet_data() or []))
        col_width = max(70, (width - 24) // n_cols)
        visible_rows = min(n_rows, 14)
        row_height = max(24, min(44, (height - 28) // max(visible_rows, 1)))
        font_size = max(10, min(16, row_height // 2))
        self.sheet.set_all_column_widths(width=col_width)
        self.sheet.set_all_row_heights(height=row_height)
        self.sheet.set_options(
            font=("Segoe UI", font_size, "normal"),
            header_font=("Segoe UI", min(18, font_size + 1), "bold"),
        )

    def _card(self, parent, col):
        card = ctk.CTkFrame(
            parent,
            fg_color=BG_PANEL,
            corner_radius=12,
            border_width=1,
            border_color=BORDER,
        )
        card.grid(row=1, column=col, sticky="nsew", padx=6, pady=(4, 12))
        return card

    def _build_analysis(self):
        wrap = ctk.CTkFrame(self.main, fg_color="transparent")
        wrap.grid(row=3, column=0, sticky="ew", padx=16, pady=(4, 14))
        for i in range(4):
            wrap.grid_columnconfigure(i, weight=1)

        ctk.CTkLabel(
            wrap,
            text="🧪  Data Analysis",
            font=ctk.CTkFont(size=16, weight="bold"),
        ).grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 4))

        # ---- Basic Calculations ----
        p0 = self._card(wrap, 0)
        self.panels["basic"] = p0
        ctk.CTkLabel(
            p0, text="📊  Basic Calculations", font=ctk.CTkFont(size=14, weight="bold")
        ).pack(anchor="w", padx=12, pady=(12, 6))

        row = ctk.CTkFrame(p0, fg_color="transparent")
        row.pack(fill="x", padx=12, pady=2)
        ctk.CTkLabel(row, text="Column:", font=ctk.CTkFont(size=12), text_color=TEXT_MUTED).pack(
            side="left"
        )
        self.column_menu = ctk.CTkOptionMenu(
            row,
            values=["—"],
            width=110,
            height=28,
            fg_color=BG_INPUT,
            button_color="#1E3A5F",
            dropdown_fg_color=BG_INPUT,
        )
        self.column_menu.pack(side="left", padx=6)

        self.avg_btn = ctk.CTkButton(
            p0,
            text="Σ   Calculate Average",
            height=32,
            corner_radius=8,
            fg_color=ACCENT,
            hover_color=ACCENT_HOVER,
            command=self._calculate_average,
        )
        self.avg_btn.pack(fill="x", padx=12, pady=3)

        self.max_btn = ctk.CTkButton(
            p0,
            text="⬆   Find Maximum",
            height=32,
            corner_radius=8,
            fg_color=ACCENT,
            hover_color=ACCENT_HOVER,
            command=self._calculate_maximum,
        )
        self.max_btn.pack(fill="x", padx=12, pady=3)

        self.min_btn = ctk.CTkButton(
            p0,
            text="⬇   Find Minimum",
            height=32,
            corner_radius=8,
            fg_color=ACCENT,
            hover_color=ACCENT_HOVER,
            command=self._calculate_minimum,
        )
        self.min_btn.pack(fill="x", padx=12, pady=3)

        self.count_btn = ctk.CTkButton(
            p0,
            text="#   Count Values",
            height=32,
            corner_radius=8,
            fg_color=ACCENT,
            hover_color=ACCENT_HOVER,
            command=self._count_values,
        )
        self.count_btn.pack(fill="x", padx=12, pady=3)

        self.reset_btn = ctk.CTkButton(
            p0,
            text="↺   Reset Table",
            height=32,
            corner_radius=8,
            fg_color="#334155",
            hover_color="#475569",
            command=self._reset_table,
        )
        self.reset_btn.pack(fill="x", padx=12, pady=(3, 12))

        # ---- Search & Filter ----
        p1 = self._card(wrap, 1)
        self.panels["search"] = p1
        ctk.CTkLabel(
            p1, text="🔍  Search & Filter", font=ctk.CTkFont(size=14, weight="bold")
        ).pack(anchor="w", padx=12, pady=(12, 6))

        srow = ctk.CTkFrame(p1, fg_color="transparent")
        srow.pack(fill="x", padx=12, pady=2)
        ctk.CTkLabel(srow, text="Search:", font=ctk.CTkFont(size=12), text_color=TEXT_MUTED).pack(
            side="left"
        )
        self.search_entry = ctk.CTkEntry(
            srow,
            placeholder_text="Enter value...",
            width=120,
            height=28,
            fg_color=BG_INPUT,
            border_color="#1E3A5F",
        )
        self.search_entry.pack(side="left", padx=6)

        self.search_btn = ctk.CTkButton(
            p1,
            text="🔍  Search",
            height=34,
            corner_radius=8,
            fg_color=ACCENT,
            hover_color=ACCENT_HOVER,
            command=self._do_search,
        )
        self.search_btn.pack(fill="x", padx=12, pady=4)

        frow = ctk.CTkFrame(p1, fg_color="transparent")
        frow.pack(fill="x", padx=12, pady=(6, 2))
        ctk.CTkLabel(frow, text="Filter:", font=ctk.CTkFont(size=12), text_color=TEXT_MUTED).pack(
            side="left"
        )

        controls = ctk.CTkFrame(p1, fg_color="transparent")
        controls.pack(fill="x", padx=12, pady=2)
        self.search_column_menu = ctk.CTkOptionMenu(
            controls,
            values=["—"],
            width=72,
            height=28,
            fg_color=BG_INPUT,
            button_color="#1E3A5F",
            dropdown_fg_color=BG_INPUT,
        )
        self.search_column_menu.pack(side="left", padx=(0, 4))
        self.operator_menu = ctk.CTkOptionMenu(
            controls,
            values=["==", "!=", ">", "<", ">=", "<="],
            width=52,
            height=28,
            fg_color=BG_INPUT,
            button_color="#1E3A5F",
            dropdown_fg_color=BG_INPUT,
        )
        self.operator_menu.pack(side="left", padx=4)
        self.filter_entry = ctk.CTkEntry(
            controls,
            placeholder_text="Value",
            width=56,
            height=28,
            fg_color=BG_INPUT,
            border_color="#1E3A5F",
        )
        self.filter_entry.pack(side="left", padx=4)

        self.filter_btn = ctk.CTkButton(
            p1,
            text="▽  Apply Filter",
            height=34,
            corner_radius=8,
            fg_color=ACCENT,
            hover_color=ACCENT_HOVER,
            command=self._do_filter,
        )
        self.filter_btn.pack(fill="x", padx=12, pady=(4, 12))

        # ---- Group Analysis ----
        p2 = self._card(wrap, 2)
        self.panels["group"] = p2
        ctk.CTkLabel(
            p2, text="👥  Group Analysis", font=ctk.CTkFont(size=14, weight="bold")
        ).pack(anchor="w", padx=12, pady=(12, 6))

        grow = ctk.CTkFrame(p2, fg_color="transparent")
        grow.pack(fill="x", padx=12, pady=4)
        ctk.CTkLabel(grow, text="Group By:", font=ctk.CTkFont(size=12), text_color=TEXT_MUTED).pack(
            side="left"
        )
        self.group_column_menu = ctk.CTkOptionMenu(
            grow,
            values=["—"],
            width=110,
            height=28,
            fg_color=BG_INPUT,
            button_color="#1E3A5F",
            dropdown_fg_color=BG_INPUT,
        )
        self.group_column_menu.pack(side="left", padx=6)

        vrow = ctk.CTkFrame(p2, fg_color="transparent")
        vrow.pack(fill="x", padx=12, pady=4)
        ctk.CTkLabel(vrow, text="Value:", font=ctk.CTkFont(size=12), text_color=TEXT_MUTED).pack(
            side="left"
        )
        self.value_column_menu = ctk.CTkOptionMenu(
            vrow,
            values=["—"],
            width=110,
            height=28,
            fg_color=BG_INPUT,
            button_color="#1E3A5F",
            dropdown_fg_color=BG_INPUT,
        )
        self.value_column_menu.pack(side="left", padx=6)

        self.group_btn = ctk.CTkButton(
            p2,
            text="📊  Show Group Average",
            height=34,
            corner_radius=8,
            fg_color=ACCENT,
            hover_color=ACCENT_HOVER,
            command=self._calculate_group_average,
        )
        self.group_btn.pack(fill="x", padx=12, pady=(8, 12))

        # ---- Export ----
        p3 = self._card(wrap, 3)
        self.panels["export"] = p3
        ctk.CTkLabel(
            p3, text="⬇️  Export Results", font=ctk.CTkFont(size=14, weight="bold")
        ).pack(anchor="w", padx=12, pady=(12, 6))

        erow = ctk.CTkFrame(p3, fg_color="transparent")
        erow.pack(fill="x", padx=12, pady=6)
        ctk.CTkLabel(erow, text="Format:", font=ctk.CTkFont(size=12), text_color=TEXT_MUTED).pack(
            side="left"
        )
        self.export_format = ctk.CTkOptionMenu(
            erow,
            values=["CSV", "Excel"],
            width=100,
            height=28,
            fg_color=BG_INPUT,
            button_color="#1E3A5F",
            dropdown_fg_color=BG_INPUT,
        )
        self.export_format.pack(side="left", padx=6)
        self.export_format.set("CSV")

        self.export_btn = ctk.CTkButton(
            p3,
            text="📥 Export",
            height=40,
            corner_radius=10,
            fg_color=ACCENT_GREEN,
            hover_color=ACCENT_GREEN_HOVER,
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self._export,
        )
        self.export_btn.pack(fill="x", padx=12, pady=(10, 12))
    def _sync_sheet(self, headers, data):
        """Update the displayed table and track the current result set."""
        self.current_headers = list(headers)
        self.current_data = [list(r) for r in data]
        self.sheet.headers(self.current_headers)
        self.sheet.set_sheet_data(self.current_data)
        self.after(50, self._adjust_sheet)
    # ------------------------------------------------------------------
    # ACTIONS
    # ------------------------------------------------------------------
    def _load_file(self):
        """Open a CSV file and initialize the data and analysis controls."""
        path = filedialog.askopenfilename(filetypes=[("CSV files", "*.csv")])
        if not path:
            return
        data, headers = load_csv(path)
        if data is None:
            messagebox.showerror("Error", "Could not load the CSV file.")
            return

        self.liste = data
        self.header = headers
        self.column_types = detect_column_types(self.liste, self.header)
        self.current_data = [r[:] for r in self.liste]
        self.current_headers = self.header[:]

        self.sheet.headers(self.header)
        self.sheet.set_sheet_data(self.liste)
        self.after(50, self._adjust_sheet)

        self.check_label.pack(side="left", padx=(4, 8),before=self.file_name_label)
        self.file_name_label.configure(text=f"File: {os.path.basename(path)}")
        self.rows_label.configure(text=f"Rows: {len(self.liste)}")
        self.columns_label.configure(text=f"Columns: {len(self.header)}")

        for w in self.types_frame.winfo_children():
            w.destroy()
        for _col, t in self.column_types.items():
            if t == "numeric":
                color, txt = BADGE_NUM, "Numeric"
            elif t == "text":
                color, txt = BADGE_TEXT, "Text"
            else:
                color, txt = "#64748B", "Unknown"
            ctk.CTkLabel(
                self.types_frame,
                text=txt,
                fg_color=color,
                text_color="white",
                corner_radius=8,
                font=ctk.CTkFont(size=11, weight="bold"),
                padx=10,
                pady=3,
            ).pack(side="left", padx=3)

        all_cols = list(self.header) or ["—"]
        self.column_menu.configure(values=all_cols)
        self.column_menu.set(all_cols[0])

        self.numeric_columns = [c for c, t in self.column_types.items() if t == "numeric"]
        self.search_column_menu.configure(values=all_cols)
        self.search_column_menu.set(all_cols[0])
        self.group_column_menu.configure(values=all_cols)
        self.group_column_menu.set(all_cols[0])
        self.value_column_menu.configure(values=self.numeric_columns or ["No numeric"])
        self.value_column_menu.set(self.numeric_columns[0] if self.numeric_columns else "No numeric")

    def _calculate_average(self):
        """Calculate and display the average for the selected numeric column."""
        col = self.column_menu.get()
        if col not in self.column_types or self.column_types[col] != "numeric":
            self.avg_btn.configure(text="Σ   Select numeric column")
            return
        result = average(self.liste, col, self.header)
        if result is None:
            self.avg_btn.configure(text="Σ   No valid values")
        else:
            self.avg_btn.configure(text=f"Σ   Average: {result:.2f}")

    def _calculate_maximum(self):
        """Display all rows that contain the selected column's maximum."""
        col = self.column_menu.get()
        if col not in self.column_types or self.column_types[col] != "numeric":
            self.max_btn.configure(text="⬆   Select numeric column")
            return
        rows = extreme_rows(self.liste, col, self.header, "max")
        if rows:
            self.current_data = rows
            self.current_headers = self.header[:]
            self.sheet.headers(self.header)
            self.sheet.set_sheet_data(rows)
            self.after(50, self._adjust_sheet)
            self.max_btn.configure(text="⬆   Maximum displayed")
        else:
            self.max_btn.configure(text="⬆   No valid values")

    def _calculate_minimum(self):
        """Display all rows that contain the selected column's minimum."""
        col = self.column_menu.get()
        if col not in self.column_types or self.column_types[col] != "numeric":
            self.min_btn.configure(text="⬇   Select numeric column")
            return
        rows = extreme_rows(self.liste, col, self.header, "min")
        if rows:
            self.current_data = rows
            self.current_headers = self.header[:]
            self.sheet.headers(self.header)
            self.sheet.set_sheet_data(rows)
            self.after(50, self._adjust_sheet)
            self.min_btn.configure(text="⬇   Minimum displayed")
        else:
            self.min_btn.configure(text="⬇   No valid values")

    def _reset_table(self):
        """Restore the table to the complete originally loaded dataset."""
        if not self.liste:
            return
        self.current_data = [r[:] for r in self.liste]
        self.current_headers = self.header[:]
        self.sheet.headers(self.header)
        self.sheet.set_sheet_data(self.liste)
        self.after(50, self._adjust_sheet)
        self.avg_btn.configure(text="Σ   Calculate Average")
        self.max_btn.configure(text="⬆   Find Maximum")
        self.min_btn.configure(text="⬇   Find Minimum")
        self.count_btn.configure(text="#   Count Values")
        self.search_btn.configure(text="🔍  Search")
        self.filter_btn.configure(text="▽  Apply Filter")
        self.group_btn.configure(text="📊  Show Group Average")

    def _count_values(self):
        """Replace the table with value counts and percentages."""
        if not self.liste:
            self.count_btn.configure(text="#   Load a file first")
            return

        col = self.column_menu.get()
        real_col = next((h for h in self.header if str(h).strip().lower() == str(col).strip().lower()), None)
        if real_col is None:
            self.count_btn.configure(text="#   Select a column")
            return

        counts = count_by_column(self.liste, self.header, real_col)
        total = sum(counts.values()) or 1

        detail = sorted(counts.items(), key=lambda kv: kv[1], reverse=True)
        rows = [[k, v, f"{v / total * 100:.1f}%"] for k, v in detail]

        # Keep the count summary as the current exportable result.
        self._sync_sheet([real_col, "Count", "Share"], rows)

        self.count_btn.configure(text=f"#   {len(counts)} distinct / {total} rows")

    def _do_search(self):
        """Search the original dataset and display matching rows."""
        if not self.liste:
            self.search_btn.configure(text="Load a file first")
            return
        col = self.search_column_menu.get()
        value = self.search_entry.get().strip()
        if not value:
            self.search_btn.configure(text="Enter a value")
            return
        results = search(self.liste, self.header, col, value)
        self.current_data = results
        self.current_headers = self.header[:]
        self.sheet.headers(self.header)
        self.sheet.set_sheet_data(results)
        self.after(50, self._adjust_sheet)
        self.search_btn.configure(
            text=f"Found: {len(results)}" if results else "No results"
        )

    def _do_filter(self):
        """Apply a type-aware filter and display the matching rows."""
        if not self.liste:
            self.filter_btn.configure(text="Load a file first")
            return
        col = self.search_column_menu.get()
        op = self.operator_menu.get()
        value = self.filter_entry.get().strip()
        if not value:
            self.filter_btn.configure(text="Enter a value")
            return
        try:
            results = filter_data(
                self.liste, self.header, col, op, value, self.column_types
            )
            self.current_data = results
            self.current_headers = self.header[:]
            self.sheet.headers(self.header)
            self.sheet.set_sheet_data(results)
            self.after(50, self._adjust_sheet)
            self.filter_btn.configure(text=f"Found: {len(results)}")
        except (ValueError, KeyError) as err:
            self.filter_btn.configure(text="Invalid filter")
            print(err)

    def _calculate_group_average(self):
        """Calculate grouped averages and display them in the table."""
        if not self.liste:
            self.group_btn.configure(text="Load a file first")
            return
        group = self.group_column_menu.get()
        value = self.value_column_menu.get()
        if value not in self.column_types or self.column_types[value] != "numeric":
            self.group_btn.configure(text="Select numeric value")
            return
        try:
            results = grouped_average(self.liste, self.header, group, value)
        except (ValueError, KeyError) as err:
            self.group_btn.configure(text="Calculation error")
            print(err)
            return
        if results:
            self.current_data = [[g, a] for g, a in results.items()]
            self.current_headers = [group, f"Average {value}"]
            self.sheet.headers(self.current_headers)
            self.sheet.set_sheet_data(self.current_data)
            self.after(50, self._adjust_sheet)
            self.group_btn.configure(text="Group average shown")
        else:
            self.group_btn.configure(text="No valid results")

    def _export(self):
        """Export the currently displayed result set in the selected format."""
        if not self.current_data:
            messagebox.showwarning("No data", "There is no data to export.")
            return
        fmt = self.export_format.get()
        if fmt == "CSV":
            self._export_csv()
        else:
            self._export_excel()

    def _export_csv(self):
        """Save the current result set as a UTF-8 CSV file."""
        file_path = filedialog.asksaveasfilename(
            defaultextension=".csv", filetypes=[("CSV files", "*.csv")]
        )
        if not file_path:
            return
        try:
            with open(file_path, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f)
                writer.writerow(self.current_headers)
                writer.writerows(self.current_data)
            messagebox.showinfo("Export successful", "CSV exported successfully.")
        except (OSError, csv.Error) as err:
            messagebox.showerror("Export error", str(err))

    def _export_excel(self):
        """Save the current result set as a formatted Excel workbook."""
        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")]
        )
        if not file_path:
            return
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "Analysis Results"
            ws.append(self.current_headers)
            for row in self.current_data:
                ws.append(row)
            header_font = Font(bold=True, color="FFFFFF")
            header_fill = PatternFill(fill_type="solid", fgColor="1A6FE8")
            for cell in ws[1]:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    cell.alignment = Alignment(vertical="center")
            for column_cells in ws.columns:
                max_length = 0
                letter = get_column_letter(column_cells[0].column)
                for cell in column_cells:
                    value = str(cell.value) if cell.value is not None else ""
                    max_length = max(max_length, len(value))
                ws.column_dimensions[letter].width = min(max_length + 2, 40)
            ws.freeze_panes = "A2"
            wb.save(file_path)
            messagebox.showinfo("Export successful", "Excel exported successfully.")
        except (OSError, ValueError) as err:
            messagebox.showerror("Export error", str(err))


if __name__ == "__main__":
    app = CSVDataAnalyser()
    app.mainloop()
