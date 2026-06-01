"""
Android Contact Location Filter
--------------------------------
Parses a .vcf (vCard) file exported from an Android device,
then filters and sorts contacts whose display name contains
any of the location keywords the user specifies.

Requirements: Python 3.8+  (tkinter is included in the standard
Windows Python installer – no extra pip installs needed)

Run:  python contact_location_filter.py
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import re
import csv
import os
import zipfile
from datetime import datetime
from xml.sax.saxutils import escape
from pathlib import Path


# ─────────────────────────────────────────────
#  Minimal XLSX writer (no external libraries)
# ─────────────────────────────────────────────

def _col_letter(idx: int) -> str:
    """0-based column index -> Excel column letter (0->A, 26->AA)."""
    letters = ""
    idx += 1
    while idx:
        idx, rem = divmod(idx - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def write_xlsx(path: str, headers: list[str], rows: list[list[str]]) -> None:
    """Write a simple single-sheet .xlsx file using only the standard library.

    All cells are written as inline strings, which keeps the file valid in
    Excel, LibreOffice and Google Sheets without needing a shared-strings table.
    """
    def cell(r: int, c: int, value) -> str:
        ref = f"{_col_letter(c)}{r}"
        text = "" if value is None else str(value)
        return (f'<c r="{ref}" t="inlineStr">'
                f'<is><t xml:space="preserve">{escape(text)}</t></is></c>')

    sheet_rows = []
    all_rows = [headers] + rows
    for r_i, row in enumerate(all_rows, start=1):
        cells = "".join(cell(r_i, c_i, val) for c_i, val in enumerate(row))
        sheet_rows.append(f'<row r="{r_i}">{cells}</row>')

    last_col = _col_letter(max(len(headers) - 1, 0))
    dimension = f"A1:{last_col}{len(all_rows)}"

    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<dimension ref="{dimension}"/>'
        '<sheetData>' + "".join(sheet_rows) + '</sheetData>'
        '</worksheet>'
    )

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '</Types>'
    )

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )

    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="Contacts" sheetId="1" r:id="rId1"/></sheets>'
        '</workbook>'
    )

    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '</Relationships>'
    )

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)



# ─────────────────────────────────────────────
#  VCF parser
# ─────────────────────────────────────────────

def parse_vcf(filepath: str) -> list[dict]:
    """Return a list of contact dicts parsed from a .vcf file."""
    contacts = []
    current: dict | None = None

    with open(filepath, "r", encoding="utf-8", errors="replace") as fh:
        for raw_line in fh:
            line = raw_line.rstrip("\r\n")

            if line.upper() == "BEGIN:VCARD":
                current = {}
                continue

            if line.upper() == "END:VCARD":
                if current is not None:
                    contacts.append(current)
                current = None
                continue

            if current is None:
                continue

            # Handle folded lines (lines that start with a space/tab are continuations)
            if line and line[0] in (" ", "\t"):
                # Append to previous value
                key = list(current.keys())[-1] if current else None
                if key:
                    current[key] = current[key] + line.lstrip()
                continue

            if ":" not in line:
                continue

            prop, _, value = line.partition(":")
            # Strip any ;PARAM=x parts from the property name for the primary key
            prop_name = prop.split(";")[0].upper()
            current[prop_name] = value.strip()

    return contacts


def get_display_name(contact: dict) -> str:
    """Extract the best display name from a contact dict."""
    if "FN" in contact:
        return contact["FN"]
    if "N" in contact:
        # N: Surname;Given;Middle;Prefix;Suffix
        parts = contact["N"].split(";")
        name = " ".join(p for p in reversed(parts) if p).strip()
        return name if name else "(no name)"
    return "(no name)"


def get_phones(contact: dict) -> str:
    """Collect all TEL values from a contact."""
    phones = [v for k, v in contact.items() if k.startswith("TEL")]
    return ", ".join(phones)


def get_emails(contact: dict) -> str:
    """Collect all EMAIL values from a contact."""
    emails = [v for k, v in contact.items() if k.startswith("EMAIL")]
    return ", ".join(emails)


# ─────────────────────────────────────────────
#  Main Application Window
# ─────────────────────────────────────────────

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Android Contact Location Filter")
        self.geometry("960x680")
        self.minsize(720, 500)
        self.resizable(True, True)
        self.configure(bg="#f0f2f5")

        self._vcf_path: str | None = None
        self._all_contacts: list[dict] = []
        self._filtered: list[dict] = []

        self._build_ui()

    # ── UI construction ──────────────────────

    def _build_ui(self):
        # ── Top bar ─────────────────────────
        top = tk.Frame(self, bg="#1a73e8", padx=12, pady=8)
        top.pack(fill="x")

        tk.Label(
            top,
            text="📱 Android Contact Location Filter",
            font=("Segoe UI", 14, "bold"),
            bg="#1a73e8",
            fg="white",
        ).pack(side="left")

        # ── File selection row ───────────────
        file_row = tk.Frame(self, bg="#f0f2f5", padx=12, pady=8)
        file_row.pack(fill="x")

        tk.Label(file_row, text="VCF File:", bg="#f0f2f5",
                 font=("Segoe UI", 10)).pack(side="left")

        self._file_var = tk.StringVar(value="No file selected")
        tk.Label(
            file_row,
            textvariable=self._file_var,
            bg="#e8f0fe",
            relief="sunken",
            font=("Segoe UI", 9),
            width=55,
            anchor="w",
            padx=4,
        ).pack(side="left", padx=6)

        tk.Button(
            file_row,
            text="Browse…",
            command=self._browse_vcf,
            bg="#1a73e8",
            fg="white",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            padx=10,
            cursor="hand2",
        ).pack(side="left")

        self._load_btn = tk.Button(
            file_row,
            text="Load Contacts",
            command=self._load_contacts,
            bg="#34a853",
            fg="white",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            padx=10,
            cursor="hand2",
            state="disabled",
        )
        self._load_btn.pack(side="left", padx=6)

        self._status_var = tk.StringVar(value="")
        tk.Label(
            file_row,
            textvariable=self._status_var,
            bg="#f0f2f5",
            fg="#5f6368",
            font=("Segoe UI", 9, "italic"),
        ).pack(side="left", padx=8)

        # ── Location keywords ────────────────
        loc_frame = tk.LabelFrame(
            self, text="  Location Keywords  ",
            bg="#f0f2f5",
            font=("Segoe UI", 10, "bold"),
            padx=10, pady=6,
        )
        loc_frame.pack(fill="x", padx=12, pady=(0, 4))

        tk.Label(
            loc_frame,
            text="Enter location names to search for in contact names (one per line):",
            bg="#f0f2f5",
            font=("Segoe UI", 9),
        ).pack(anchor="w")

        entry_row = tk.Frame(loc_frame, bg="#f0f2f5")
        entry_row.pack(fill="x", pady=4)

        self._locations_text = tk.Text(
            entry_row,
            height=4,
            font=("Segoe UI", 10),
            relief="solid",
            borderwidth=1,
            wrap="word",
        )
        self._locations_text.pack(side="left", fill="x", expand=True)
        self._locations_text.insert("1.0", "e.g.\nIslamabad\nRawalpindi\nLahore")

        self._locations_text.bind("<FocusIn>", self._clear_placeholder)

        sb = ttk.Scrollbar(entry_row, command=self._locations_text.yview)
        sb.pack(side="left", fill="y")
        self._locations_text.configure(yscrollcommand=sb.set)

        btn_col = tk.Frame(loc_frame, bg="#f0f2f5")
        btn_col.pack(side="left", padx=(8, 0))

        tk.Button(
            btn_col,
            text="🔍  Filter & Sort",
            command=self._apply_filter,
            bg="#1a73e8",
            fg="white",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
            padx=14,
            pady=6,
            cursor="hand2",
        ).pack(fill="x", pady=(0, 4))

        tk.Button(
            btn_col,
            text="↩  Show All",
            command=self._show_all,
            bg="#fbbc04",
            fg="#202124",
            font=("Segoe UI", 9),
            relief="flat",
            padx=10,
            pady=4,
            cursor="hand2",
        ).pack(fill="x", pady=(0, 4))

        tk.Button(
            btn_col,
            text="💾  Export CSV",
            command=self._export_csv,
            bg="#34a853",
            fg="white",
            font=("Segoe UI", 9),
            relief="flat",
            padx=10,
            pady=4,
            cursor="hand2",
        ).pack(fill="x", pady=(0, 4))

        tk.Button(
            btn_col,
            text="📊  Export Excel",
            command=self._export_excel,
            bg="#188038",
            fg="white",
            font=("Segoe UI", 9),
            relief="flat",
            padx=10,
            pady=4,
            cursor="hand2",
        ).pack(fill="x")

        # ── Match type ───────────────────────
        opt_row = tk.Frame(self, bg="#f0f2f5", padx=12)
        opt_row.pack(fill="x")

        tk.Label(opt_row, text="Match type:", bg="#f0f2f5",
                 font=("Segoe UI", 9)).pack(side="left")

        self._match_mode = tk.StringVar(value="any")
        for val, lbl in [("any", "Any keyword (OR)"), ("all", "All keywords (AND)")]:
            tk.Radiobutton(
                opt_row,
                text=lbl,
                variable=self._match_mode,
                value=val,
                bg="#f0f2f5",
                font=("Segoe UI", 9),
            ).pack(side="left", padx=6)

        self._case_var = tk.BooleanVar(value=False)
        tk.Checkbutton(
            opt_row,
            text="Case-sensitive",
            variable=self._case_var,
            bg="#f0f2f5",
            font=("Segoe UI", 9),
        ).pack(side="left", padx=12)

        # ── Results table ────────────────────
        table_frame = tk.Frame(self, bg="#f0f2f5", padx=12, pady=6)
        table_frame.pack(fill="both", expand=True)

        self._result_label = tk.Label(
            table_frame,
            text="Results",
            bg="#f0f2f5",
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        )
        self._result_label.pack(anchor="w")

        cols = ("Name", "Matched Location", "Phone", "Email")
        self._tree = ttk.Treeview(table_frame, columns=cols, show="headings", height=16)

        col_widths = {"Name": 250, "Matched Location": 150, "Phone": 200, "Email": 220}
        for col in cols:
            self._tree.heading(col, text=col,
                                command=lambda c=col: self._sort_by_col(c))
            self._tree.column(col, width=col_widths[col], anchor="w")

        vsb = ttk.Scrollbar(table_frame, orient="vertical",
                            command=self._tree.yview)
        hsb = ttk.Scrollbar(table_frame, orient="horizontal",
                            command=self._tree.xview)
        self._tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        hsb.pack(side="bottom", fill="x")
        vsb.pack(side="right", fill="y")
        self._tree.pack(fill="both", expand=True)

        # Alternating row colours
        self._tree.tag_configure("even", background="#f8f9fa")
        self._tree.tag_configure("odd",  background="#ffffff")

    # ── Helpers ──────────────────────────────

    def _clear_placeholder(self, _event=None):
        content = self._locations_text.get("1.0", "end-1c")
        if content.startswith("e.g."):
            self._locations_text.delete("1.0", "end")

    def _get_keywords(self) -> list[str]:
        raw = self._locations_text.get("1.0", "end-1c")
        lines = [ln.strip() for ln in raw.splitlines()]
        return [ln for ln in lines if ln and not ln.startswith("e.g.")]

    # ── File loading ─────────────────────────

    def _browse_vcf(self):
        path = filedialog.askopenfilename(
            title="Select Android VCF export",
            filetypes=[("vCard files", "*.vcf *.vcard"), ("All files", "*.*")],
        )
        if path:
            self._vcf_path = path
            self._file_var.set(path)
            self._load_btn.configure(state="normal")
            self._status_var.set("")

    def _load_contacts(self):
        if not self._vcf_path:
            return
        try:
            self._all_contacts = parse_vcf(self._vcf_path)
            n = len(self._all_contacts)
            self._status_var.set(f"✔ {n} contact{'s' if n != 1 else ''} loaded")
            self._filtered = list(self._all_contacts)
            self._populate_tree(self._filtered, keywords=[])
        except Exception as exc:
            messagebox.showerror("Error loading file", str(exc))

    # ── Filtering ────────────────────────────

    def _apply_filter(self):
        keywords = self._get_keywords()
        if not keywords:
            messagebox.showinfo("No keywords", "Please enter at least one location name.")
            return
        if not self._all_contacts:
            messagebox.showinfo("No contacts", "Please load a VCF file first.")
            return

        case = self._case_var.get()
        mode = self._match_mode.get()

        def matches(contact: dict) -> list[str]:
            name = get_display_name(contact)
            haystack = name if case else name.lower()
            hit = []
            for kw in keywords:
                needle = kw if case else kw.lower()
                if needle in haystack:
                    hit.append(kw)
            return hit

        result: list[tuple[dict, list[str]]] = []
        for c in self._all_contacts:
            found = matches(c)
            if mode == "any" and found:
                result.append((c, found))
            elif mode == "all" and len(found) == len(keywords):
                result.append((c, found))

        # Sort: primary = first matched keyword order, secondary = name A-Z
        kw_order = {kw: i for i, kw in enumerate(keywords)}

        def sort_key(item):
            _, hits = item
            primary = min(kw_order.get(h, 999) for h in hits)
            name = get_display_name(item[0]).lower()
            return (primary, name)

        result.sort(key=sort_key)

        self._filtered = [c for c, _ in result]
        self._populate_tree(
            self._filtered,
            keywords=keywords,
            matched_map={id(c): hits for c, hits in result},
        )

        n = len(result)
        self._result_label.configure(
            text=f"Results — {n} contact{'s' if n != 1 else ''} matched"
        )

    def _show_all(self):
        self._filtered = list(self._all_contacts)
        self._populate_tree(self._filtered, keywords=[])
        self._result_label.configure(
            text=f"Results — all {len(self._all_contacts)} contacts"
        )

    # ── Table population ─────────────────────

    def _populate_tree(
        self,
        contacts: list[dict],
        keywords: list[str],
        matched_map: dict | None = None,
    ):
        for row in self._tree.get_children():
            self._tree.delete(row)

        for i, contact in enumerate(contacts):
            name = get_display_name(contact)
            hits = (matched_map or {}).get(id(contact), [])
            location_str = ", ".join(hits) if hits else ""
            phone = get_phones(contact)
            email = get_emails(contact)
            tag = "even" if i % 2 == 0 else "odd"
            self._tree.insert(
                "", "end",
                values=(name, location_str, phone, email),
                tags=(tag,),
            )

    # ── Column sort ──────────────────────────

    _sort_asc: dict = {}

    def _sort_by_col(self, col: str):
        asc = not self._sort_asc.get(col, True)
        self._sort_asc[col] = asc

        col_idx = {"Name": 0, "Matched Location": 1, "Phone": 2, "Email": 3}[col]
        rows = [
            (self._tree.set(child, col), child)
            for child in self._tree.get_children("")
        ]
        rows.sort(key=lambda t: t[0].lower(), reverse=not asc)

        for idx, (_, child) in enumerate(rows):
            self._tree.move(child, "", idx)
            tag = "even" if idx % 2 == 0 else "odd"
            self._tree.item(child, tags=(tag,))

    # ── Export ───────────────────────────────

    HEADERS = ["Name", "Phone", "Email", "Organisation", "Note"]

    def _build_rows(self) -> list[list[str]]:
        """Return the data rows (no header) for the currently filtered set."""
        rows = []
        for c in self._filtered:
            rows.append([
                get_display_name(c),
                get_phones(c),
                get_emails(c),
                c.get("ORG", ""),
                c.get("NOTE", ""),
            ])
        return rows

    def _export_csv(self):
        if not self._filtered:
            messagebox.showinfo("Nothing to export", "Apply a filter or load contacts first.")
            return

        path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV file", "*.csv")],
            initialfile="filtered_contacts.csv",
            title="Save filtered contacts as CSV",
        )
        if not path:
            return

        try:
            with open(path, "w", newline="", encoding="utf-8-sig") as fh:
                writer = csv.writer(fh)
                writer.writerow(self.HEADERS)
                writer.writerows(self._build_rows())
        except Exception as exc:
            messagebox.showerror("Export failed", str(exc))
            return

        messagebox.showinfo("Exported", f"Saved {len(self._filtered)} contacts to:\n{path}")

    def _export_excel(self):
        if not self._filtered:
            messagebox.showinfo("Nothing to export", "Apply a filter or load contacts first.")
            return

        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
            initialfile="filtered_contacts.xlsx",
            title="Save filtered contacts as Excel",
        )
        if not path:
            return

        try:
            write_xlsx(path, self.HEADERS, self._build_rows())
        except Exception as exc:
            messagebox.showerror("Export failed", str(exc))
            return

        messagebox.showinfo("Exported", f"Saved {len(self._filtered)} contacts to:\n{path}")


# ─────────────────────────────────────────────
#  Entry point
# ─────────────────────────────────────────────

if __name__ == "__main__":
    app = App()
    app.mainloop()
