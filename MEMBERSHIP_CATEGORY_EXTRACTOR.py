"""
MEMBERSHIP CATEGORY EXTRACTION PIPELINE
Requirements:
    py -m pip install openpyxl pyinstaller pywin32

Workflow:
1. Select a Verint RAW workbook (headers on row 29, data from row 30).
2. Select the CLEANED template workbook containing sheets:
       Cleaned
       To_Copy_BI
3. Select the FOR BI destination workbook.
4. CHECK FILES previews RAW row count, qualifying categorized rows, and BI append row.
5. EXTRACT:
       - Match Cleaned headers to RAW headers by header NAME, never by column position.
       - Rebuild the Cleaned sheet.
       - Rebuild To_Copy_BI with only records having at least one populated
         category field after Local Start Time; categorized = 1.
       - For Membership, match To_Copy_BI headers to CATEGORIZED_MEMBERSHIP headers
         using explicit aliases, then write each field to its matched destination column.
       - For Membership, fill down formulas in CATEGORIZED_MEMBERSHIP columns A and AA:AL.
"""

import os
import threading
import zipfile
import posixpath
import xml.etree.ElementTree as ET
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter
import win32com.client

RAW_HEADER_ROW = 29
RAW_DATA_START_ROW = 30
CLEANED_SHEET_NAME = "Cleaned"
TO_COPY_SHEET_NAME = "To_Copy_BI"
BI_SHEET_NAME = "Sheet1"  # The supplied BI workbook has one sheet.
BI_HEADER_ROW = 1
BI_FIRST_DATA_ROW = 2
EXTRACTOR_KIND = 'membership'
BI_FORMULA_COL = 1

# CLEANED / To_Copy_BI header -> CATEGORIZED_MEMBERSHIP destination header.
# Names intentionally differ between the two workbooks; aliases preserve the
# intended field placement without relying on identical header text or fixed positions.
DEST_HEADER_ALIASES = {
    "Contact ID": "Contact ID",
    "Employee": "Employee",
    "Local Start Time": "Local Start Time",
    "categorized": "Categorized",
    "_Membership Status": "_Membership Status",
    "_Membership Status-Plan Status": "_Membership Status - Plan Status",
    "_Membership Status-Plan Status-Enrollment": "Membership Status - Plan Status - Enrollment - L3",
    "_Membership Status-Plan Status-Disenrollment": "Membership Status - Plan Status - Disenrollment",
    "_Membership Status-Plan Status-Disenrollment-Voluntary": "Membership Status - Plan Status - Disenrollment - Voluntary Disenrollment - L4",
    "_Membership Status-Plan Status-Disenrollment-Involunta": "Membership Status - Plan Status - Disenrollment - Involuntary Disenrollment - L4",
    "_Membership Status-Plan Status-Reinstatement": "Membership Status - Plan Status - Reinstatement - L3",
    "_Membership Status-Membership Changes": "_Membership Status - Membership Changes",
    "_Membership Status-MM Changes-Add Dependent": "Membership Status - Membership Changes - Add Dependent - L3",
    "_Membership Status-MM Changes-Remove Dependent": "Membership Status - Membership Changes - Remove Dependent - L3",
    "_Membership Status-MM Changes-Other Insurance": "_Membership Status - Membership Changes - Other Insurance Information",
    "_Membership Status-MM Changes-OtherIns-Add": "Membership Status - Membership Changes - Other Insurance Information - Add Other Insurance - L4",
    "_Membership Status-MM Changes-OtherIns-Update": "Membership Status - Membership Changes - Other Insurance Information - Update Other Insurance - L4",
    "_Membership Status-MM Changes-OtherIns-Remove": "Membership Status - Membership Changes - Other Insurance Information - Remove Other Insurance - L4",
    "_Membership Status-Demographic Update": "_Membership Status - Demographic Update",
    "_Membership Status-Demo Update-Name Change": "Membership Status - Demographic Update - Name Change - L3",
    "_Membership Status-Demo Update-Address Change": "Membership Status - Demographic Update - Address Change - L3",
    "_Membership Status-Demo Update-Phone Number": "Membership Status - Demographic Update - Phone Number Update - L3",
    "_Membership Status-Demo Update-Gender Update": "Membership Status - Demographic Update - Gender Update - L3",
    "_Membership Status-Demo Update-Email Update": "Membership Status - Demographic Update - Email Update - L3",
    "_Membership Status-Demo Update-AuthorizedRep": "Membership Status - Demographic Update - Authorize Representative - L3",
}

def normalize_header(value):
    """Normalize only case and whitespace; preserve meaningful header wording."""
    if value is None:
        return ""
    return " ".join(str(value).strip().split()).casefold()

def is_filled(value):
    """Treat 0 as a populated value; only None/empty text are blank."""
    return value is not None and str(value).strip() != ""

def contact_id_as_text(value):
    if value is None:
        return None
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        return format(value, ".0f")
    return str(value).strip()

def find_sheet_case_insensitive(workbook, expected_name):
    for sheet_name in workbook.sheetnames:
        if sheet_name.casefold() == expected_name.casefold():
            return workbook[sheet_name]
    raise ValueError(
        f"Required sheet '{expected_name}' was not found. "
        f"Available sheets: {', '.join(workbook.sheetnames)}"
    )

def get_header_map(ws, header_row):
    result = {}
    for col in range(1, ws.max_column + 1):
        key = normalize_header(ws.cell(header_row, col).value)
        if key and key not in result:
            result[key] = col
    return result

def _excel_col_index(cell_ref):
    """Convert an Excel cell reference such as HN30 to a 1-based column index."""
    col = 0
    for char in cell_ref:
        if not char.isalpha():
            break
        col = col * 26 + (ord(char.upper()) - 64)
    return col

def _xlsx_sheet_xml_path(zf, sheet_name):
    """Resolve a worksheet name to its XML path inside the XLSX ZIP package."""
    main_ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    rel_ns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    pkg_rel_ns = "{http://schemas.openxmlformats.org/package/2006/relationships}"

    workbook_root = ET.fromstring(zf.read("xl/workbook.xml"))
    relationship_id = None
    for sheet in workbook_root.findall(f".//{main_ns}sheet"):
        if sheet.attrib.get("name", "").casefold() == sheet_name.casefold():
            relationship_id = sheet.attrib.get(f"{rel_ns}id")
            break
    if not relationship_id:
        raise ValueError(f"Could not locate RAW worksheet '{sheet_name}'.")

    rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    target = None
    for rel in rels_root.findall(f"{pkg_rel_ns}Relationship"):
        if rel.attrib.get("Id") == relationship_id:
            target = rel.attrib.get("Target")
            break
    if not target:
        raise ValueError(f"Could not resolve XML path for RAW worksheet '{sheet_name}'.")

    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join("xl", target))

def _xlsx_shared_strings(zf):
    """Read shared strings once; supports rich-text strings split across runs."""
    path = "xl/sharedStrings.xml"
    if path not in zf.namelist():
        return []
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    strings = []
    with zf.open(path) as stream:
        for _, element in ET.iterparse(stream, events=("end",)):
            if element.tag == f"{ns}si":
                strings.append("".join(
                    text_node.text or ""
                    for text_node in element.iter(f"{ns}t")
                ))
                element.clear()
    return strings

def iter_xlsx_rows_fast(path, sheet_name, start_row, needed_columns):
    """
    Stream selected cell values directly from worksheet XML.
    This avoids openpyxl's Python-level conversion of every cell in a wide RAW row.
    Yields (Excel row number, {zero_based_column_index: value}).
    """
    main_ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    row_tag = f"{main_ns}row"
    cell_tag = f"{main_ns}c"
    value_tag = f"{main_ns}v"
    inline_text_tag = f"{main_ns}t"
    needed = set(needed_columns)

    with zipfile.ZipFile(path, "r") as zf:
        sheet_path = _xlsx_sheet_xml_path(zf, sheet_name)
        shared_strings = _xlsx_shared_strings(zf)

        with zf.open(sheet_path) as stream:
            for _, row_element in ET.iterparse(stream, events=("end",)):
                if row_element.tag != row_tag:
                    continue

                try:
                    row_number = int(row_element.attrib.get("r", "0"))
                except ValueError:
                    row_number = 0

                if row_number >= start_row:
                    values = {}
                    for cell in row_element.findall(cell_tag):
                        col_number = _excel_col_index(cell.attrib.get("r", ""))
                        zero_index = col_number - 1
                        if zero_index not in needed:
                            continue

                        cell_type = cell.attrib.get("t")
                        value_element = cell.find(value_tag)

                        if cell_type == "inlineStr":
                            value = "".join(
                                node.text or "" for node in cell.iter(inline_text_tag)
                            )
                        elif value_element is None or value_element.text is None:
                            value = None
                        else:
                            raw_value = value_element.text
                            if cell_type == "s":
                                try:
                                    value = shared_strings[int(raw_value)]
                                except (ValueError, IndexError):
                                    value = ""
                            elif cell_type == "b":
                                value = raw_value == "1"
                            elif cell_type in ("str", "e"):
                                value = raw_value
                            else:
                                # Preserve Excel numeric values as int/float.
                                try:
                                    number = float(raw_value)
                                    value = int(number) if number.is_integer() else number
                                except ValueError:
                                    value = raw_value

                        values[zero_index] = value

                    yield row_number, values

                row_element.clear()

def clear_sheet_data(ws, first_data_row=2):
    """
    Remove prior intermediate records in one worksheet operation.
    These are rebuildable staging sheets; retain the header row and sheet layout.
    """
    if ws.max_row >= first_data_row:
        ws.delete_rows(first_data_row, ws.max_row - first_data_row + 1)

class ExtractionApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Membership Category Extraction Pipeline")
        self.root.geometry("940x760")
        self.root.minsize(860, 700)

        self.raw_path = tk.StringVar()  # resolved path of the selected dropdown item
        self.raw_folder = tk.StringVar()
        self.raw_file = tk.StringVar()
        self.raw_files = []
        self.cleaned_path = tk.StringVar()
        self.bi_path = tk.StringVar()
        self.raw_count_text = tk.StringVar(value="RAW data rows: Not checked")
        self.qual_count_text = tk.StringVar(value="Categorized rows: Not checked")
        self.bi_row_text = tk.StringVar(value="FOR BI next paste row: Not checked")
        self.status_text = tk.StringVar(value="Select all three workbooks.")
        self.status_detail = tk.StringVar(value="Ready.")
        self.progress_value = tk.DoubleVar(value=0)
        self.progress_mode = "determinate"

        self.preview = None
        self.build_ui()

    def build_ui(self):
        outer = ttk.Frame(self.root, padding=14)
        outer.pack(fill="both", expand=True)
        outer.columnconfigure(0, weight=1)

        ttk.Label(
            outer, text="MEMBERSHIP CATEGORY EXTRACTION",
            font=("Segoe UI", 17, "bold")
        ).grid(row=0, column=0, sticky="w", pady=(0, 3))

        ttk.Label(
            outer,
            text="RAW → Cleaned → To_Copy_BI → FOR BI",
            font=("Segoe UI", 10)
        ).grid(row=1, column=0, sticky="w", pady=(0, 10))

        self.raw_folder_row(outer, 2)
        self.file_row(outer, 7, "2. CLEANED TEMPLATE WORKBOOK", self.cleaned_path, self.pick_cleaned)
        self.file_row(outer, 9, "3. CATEGORIZED_MEMBERSHIP 2026 DESTINATION WORKBOOK", self.bi_path, self.pick_bi)

        ttk.Separator(outer).grid(row=11, column=0, sticky="ew", pady=9)

        self.check_btn = ttk.Button(
            outer, text="CHECK FILES", command=self.check_files, width=22
        )
        self.check_btn.grid(row=12, column=0, sticky="w", pady=(2, 5))

        # Put live status ABOVE the pre-check and EXTRACT button so it is visible
        # immediately in the default window size (not clipped below the fold).
        status_box = ttk.LabelFrame(outer, text="LIVE PROCESSING STATUS", padding=9)
        status_box.grid(row=13, column=0, sticky="ew", pady=(4, 7))
        status_box.columnconfigure(0, weight=1)
        ttk.Label(
            status_box, textvariable=self.status_text, wraplength=880,
            font=("Segoe UI", 10, "bold")
        ).grid(row=0, column=0, sticky="w", pady=(0, 4))
        self.progress_bar = ttk.Progressbar(
            status_box, variable=self.progress_value, maximum=100,
            mode="determinate", length=880
        )
        self.progress_bar.grid(row=1, column=0, sticky="ew", pady=(0, 4))
        ttk.Label(
            status_box, textvariable=self.status_detail, wraplength=880
        ).grid(row=2, column=0, sticky="w")

        info = ttk.LabelFrame(outer, text="PRE-EXTRACTION CHECK", padding=9)
        info.grid(row=14, column=0, sticky="ew", pady=5)
        info.columnconfigure(0, weight=1)

        ttk.Label(info, textvariable=self.raw_count_text, font=("Segoe UI", 9, "bold")).grid(
            row=0, column=0, sticky="w", pady=2
        )
        ttk.Label(info, textvariable=self.qual_count_text, font=("Segoe UI", 9, "bold")).grid(
            row=1, column=0, sticky="w", pady=2
        )
        ttk.Label(info, textvariable=self.bi_row_text, font=("Segoe UI", 9, "bold")).grid(
            row=2, column=0, sticky="w", pady=2
        )

        ttk.Label(
            outer,
            text=("Filtering rule: keep a record only when at least one category field "
                  "after Local Start Time is populated. The categorized flag will be 1."),
            wraplength=880
        ).grid(row=15, column=0, sticky="w", pady=(5, 7))

        self.extract_btn = ttk.Button(
            outer, text="EXTRACT", command=self.extract, width=22
        )
        self.extract_btn.grid(row=16, column=0, sticky="w", pady=(1, 4))
        outer.rowconfigure(13, weight=0)

    def raw_folder_row(self, parent, row):
        ttk.Label(parent, text="1. RAW VERINT FOLDER", font=("Segoe UI", 10, "bold")).grid(
            row=row, column=0, sticky="w", pady=(7, 3)
        )
        folder_frame = ttk.Frame(parent)
        folder_frame.grid(row=row + 1, column=0, sticky="ew")
        folder_frame.columnconfigure(0, weight=1)
        ttk.Entry(folder_frame, textvariable=self.raw_folder).grid(
            row=0, column=0, sticky="ew", padx=(0, 8)
        )
        ttk.Button(folder_frame, text="Browse Folder...", command=self.pick_raw).grid(
            row=0, column=1, padx=(0, 8)
        )
        ttk.Button(folder_frame, text="Refresh", command=self.refresh_raw_files).grid(
            row=0, column=2
        )

        ttk.Label(parent, text="Select RAW Excel file:").grid(
            row=row + 2, column=0, sticky="w", pady=(7, 3)
        )
        self.raw_dropdown = ttk.Combobox(
            parent, textvariable=self.raw_file, state="readonly"
        )
        self.raw_dropdown.grid(row=row + 3, column=0, sticky="ew")
        self.raw_dropdown.bind("<<ComboboxSelected>>", self.on_raw_selected)

    def on_raw_selected(self, event=None):
        selected = self.raw_file.get()
        self.raw_path.set(next(
            (path for path in self.raw_files if os.path.basename(path) == selected), ""
        ))
        self.preview = None
        self.reset_preview()
        self.status_text.set("RAW file selected. Click CHECK FILES to validate it.")

    def pick_raw(self):
        folder = filedialog.askdirectory(title="Select folder containing Verint RAW Excel files")
        if not folder:
            return
        self.raw_folder.set(folder)
        self.refresh_raw_files()

    def refresh_raw_files(self):
        folder = self.raw_folder.get().strip()
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning("RAW folder", "Please select a valid RAW folder first.")
            return
        self.raw_files = sorted(
            [
                os.path.join(folder, name) for name in os.listdir(folder)
                if name.lower().endswith((".xlsx", ".xlsm"))
                and not name.startswith("~$")
            ],
            key=lambda path: os.path.basename(path).casefold()
        )
        names = [os.path.basename(path) for path in self.raw_files]
        self.raw_dropdown["values"] = names
        if names:
            self.raw_dropdown.current(0)
            self.on_raw_selected()
            self.status_text.set(f"{len(names)} RAW Excel file(s) found. Select the file to process.")
        else:
            self.raw_file.set("")
            self.raw_path.set("")
            self.status_text.set("No .xlsx or .xlsm files found in the selected folder.")
            messagebox.showinfo("No RAW files", "No .xlsx or .xlsm files found in that folder.")

    def file_row(self, parent, row, label, variable, command):
        ttk.Label(parent, text=label, font=("Segoe UI", 10, "bold")).grid(
            row=row, column=0, sticky="w", pady=(7, 3)
        )
        frame = ttk.Frame(parent)
        frame.grid(row=row + 1, column=0, sticky="ew")
        frame.columnconfigure(0, weight=1)
        ttk.Entry(frame, textvariable=variable).grid(
            row=0, column=0, sticky="ew", padx=(0, 8)
        )
        ttk.Button(frame, text="Browse...", command=command).grid(row=0, column=1)

    def pick_file(self, variable, title):
        path = filedialog.askopenfilename(
            title=title,
            filetypes=[("Excel workbooks", "*.xlsx *.xlsm")]
        )
        if path:
            variable.set(path)
            self.preview = None
            self.reset_preview()
            self.status_text.set("File selection changed. Click CHECK FILES again.")

    def pick_cleaned(self):
        self.pick_file(self.cleaned_path, "Select CLEANED template workbook")

    def pick_bi(self):
        self.pick_file(self.bi_path, "Select FOR BI destination workbook")

    def reset_preview(self):
        self.raw_count_text.set("RAW rows in used range: Not checked")
        self.qual_count_text.set("Categorized rows: Not checked")
        self.bi_row_text.set("FOR BI next paste row: Not checked")

    def validate_paths(self):
        paths = [
            self.raw_path.get().strip(),
            self.cleaned_path.get().strip(),
            self.bi_path.get().strip()
        ]
        if any(not p or not os.path.isfile(p) for p in paths):
            raise ValueError(
                "Please select a RAW folder and choose a RAW file from the dropdown, "
                "then select the CLEANED and FOR BI workbooks."
            )
        if len({os.path.abspath(p).casefold() for p in paths}) != 3:
            raise ValueError("RAW, CLEANED, and FOR BI must be three different files.")
        return paths

    def inspect_workbooks(self):
        """Fast pre-check: validate headers and workbook structure without scanning 400k RAW rows."""
        raw_path, cleaned_path, bi_path = self.validate_paths()

        raw_wb = load_workbook(raw_path, read_only=True, data_only=True)
        raw_ws = raw_wb.active
        cleaned_wb = load_workbook(cleaned_path, read_only=True, data_only=False)
        cleaned_ws = find_sheet_case_insensitive(cleaned_wb, CLEANED_SHEET_NAME)
        to_copy_ws = find_sheet_case_insensitive(cleaned_wb, TO_COPY_SHEET_NAME)

        raw_headers = get_header_map(raw_ws, RAW_HEADER_ROW)
        cleaned_headers = get_header_map(cleaned_ws, 1)

        # CLEANED is the master template. A CLEANED header missing from RAW is
        # OPTIONAL: its destination column remains blank. Only essential fields
        # needed to identify/filter records must exist in RAW.
        required_raw_headers = ["Contact ID", "Local Start Time"]
        missing_required_raw = [
            name for name in required_raw_headers
            if normalize_header(name) not in raw_headers
        ]
        if missing_required_raw:
            raw_wb.close()
            cleaned_wb.close()
            raise ValueError(
                "RAW row 29 is missing essential header(s): "
                + ", ".join(missing_required_raw)
                + ". These fields are required to identify records and preserve the call date."
            )

        if normalize_header("Local Start Time") not in cleaned_headers:
            raw_wb.close()
            cleaned_wb.close()
            raise ValueError("The CLEANED sheet must contain a 'Local Start Time' header.")

        to_copy_headers = get_header_map(to_copy_ws, 1)
        required_to_copy = ["Contact ID", "Employee", "Local Start Time", "categorized"]
        missing_to_copy = [h for h in required_to_copy if normalize_header(h) not in to_copy_headers]
        if missing_to_copy:
            raw_wb.close()
            cleaned_wb.close()
            raise ValueError("To_Copy_BI is missing required headers: " + ", ".join(missing_to_copy))

        # Count actual header fields, not max_column. Excel/openpyxl can report
        # extra columns when blank cells have formatting applied (e.g. A:AX).
        cleaned_width = len(cleaned_headers)
        to_copy_width = len(to_copy_headers)
        raw_row_estimate = max(0, raw_ws.max_row - RAW_DATA_START_ROW + 1)
        raw_wb.close()
        cleaned_wb.close()

        if to_copy_width != cleaned_width + 1:
            raise ValueError(
                f"To_Copy_BI has {to_copy_width} actual header columns but Cleaned has {cleaned_width}. "
                "Expected To_Copy_BI to have one additional 'categorized' column."
            )

        # Fast BI append estimate from the worksheet's used range. The exact last
        # populated row is rechecked during EXTRACT using a reverse scan in memory.
        bi_wb = load_workbook(bi_path, read_only=True, data_only=False)
        bi_ws = bi_wb.active
        next_row_estimate = max(BI_FIRST_DATA_ROW, bi_ws.max_row + 1)
        formula = bi_ws.cell(BI_FIRST_DATA_ROW, BI_FORMULA_COL).value
        membership_formula_columns = list(range(27, 39))  # AA:AL
        membership_formulas = {
            col: bi_ws.cell(BI_FIRST_DATA_ROW, col).value
            for col in membership_formula_columns
        }
        bi_wb.close()

        if not isinstance(formula, str) or not formula.startswith("="):
            raise ValueError("CATEGORIZED_MEMBERSHIP 2026 column A must have its formula in A2.")

        missing_membership_formulas = [
            get_column_letter(col)
            for col, value in membership_formulas.items()
            if not isinstance(value, str) or not value.startswith("=")
        ]
        if missing_membership_formulas:
            raise ValueError(
                "CATEGORIZED_MEMBERSHIP 2026 is missing row 2 formula(s) in: "
                + ", ".join(missing_membership_formulas)
            )

        return {
            "raw_count": raw_row_estimate,
            "raw_count_is_estimate": True,
            "qualifying_count": None,
            "next_bi_row": next_row_estimate,
            "next_bi_row_is_estimate": True,
            "cleaned_width": cleaned_width,
            "to_copy_width": to_copy_width,
        }

    def _set_live_status(self, message, detail="", percent=None, busy=False):
        """Update widgets safely from either the UI thread or a worker thread."""
        def apply():
            self.status_text.set(message)
            if detail:
                self.status_detail.set(detail)
            if busy:
                self.progress_bar.stop()
                self.progress_bar.configure(mode="indeterminate")
                self.progress_bar.start(12)
            else:
                self.progress_bar.stop()
                self.progress_bar.configure(mode="determinate")
                if percent is not None:
                    self.progress_value.set(max(0, min(100, percent)))
        self.root.after(0, apply)

    def check_files(self):
        if getattr(self, "checking", False):
            return
        self.checking = True
        self.preview = None
        self.check_btn.config(state="disabled")
        self.extract_btn.config(state="disabled")
        self.progress_value.set(0)
        self._set_live_status(
            "Checking selected workbooks...", "Opening RAW, checking headers, and counting records.", busy=True
        )
        threading.Thread(target=self._check_files_worker, daemon=True).start()

    def _check_files_worker(self):
        try:
            preview = self.inspect_workbooks()
            self.root.after(0, lambda: self._finish_check_files(preview))
        except Exception as exc:
            self.root.after(0, lambda err=str(exc): self._check_files_error(err))

    def _finish_check_files(self, preview):
        self.checking = False
        self.check_btn.config(state="normal")
        self.extract_btn.config(state="normal")
        self.preview = preview
        self.raw_count_text.set(
            f"RAW rows in used range (estimate): {preview['raw_count']:,}"
        )
        self.qual_count_text.set(
            "Categorized rows: Will be counted during EXTRACT"
        )
        self.bi_row_text.set(
            f"FOR BI estimated next paste row: {preview['next_bi_row']:,}"
        )
        self.progress_value.set(100)
        self.status_text.set("Validation complete.")
        self.status_detail.set("All three workbooks passed the pre-extraction check. Ready to EXTRACT.")

    def _check_files_error(self, error):
        self.checking = False
        self.check_btn.config(state="normal")
        self.extract_btn.config(state="normal")
        self.preview = None
        self.progress_bar.stop()
        self.progress_bar.configure(mode="determinate")
        self.progress_value.set(0)
        self.status_text.set("Validation failed.")
        self.status_detail.set("See the error message for details.")
        messagebox.showerror("Check files error", error)

    def extract(self):
        if self.preview is None:
            messagebox.showwarning("Check required", "Click CHECK FILES before EXTRACT.")
            return

        p = self.preview
        confirm = messagebox.askyesno(
            "Confirm extraction",
            f"RAW rows in used range (estimate): {p['raw_count']:,}\n"
            "Categorized records: counted during extraction\n"
            f"FOR BI estimated next paste row: {p['next_bi_row']:,}\n\n"
            "The CLEANED and FOR BI workbooks will be updated.\n\n"
            "Continue?"
        )
        if not confirm:
            return

        self.extract_btn.config(state="disabled")
        self.check_btn.config(state="disabled")
        self.progress_value.set(0)
        self._set_live_status("Starting extraction...", "Preparing extraction.", percent=0)
        threading.Thread(target=self.run_extraction, daemon=True).start()

    def run_extraction(self):
        excel = None
        raw_wb = cleaned_wb = bi_wb = None
        saved = False
        try:
            raw_path, cleaned_path, bi_path = self.validate_paths()
            self._set_live_status("Step 1/5 · Opening workbooks",
                                  "Opening RAW, CLEANED, and FOR BI through Excel for bulk processing.", percent=3)
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.ScreenUpdating = False
            excel.EnableEvents = False
            try:
                old_calculation = excel.Calculation
                excel.Calculation = -4135
            except Exception:
                old_calculation = None

            raw_wb = excel.Workbooks.Open(raw_path, UpdateLinks=0, ReadOnly=True)
            cleaned_wb = excel.Workbooks.Open(cleaned_path, UpdateLinks=0, ReadOnly=False)
            bi_wb = excel.Workbooks.Open(bi_path, UpdateLinks=0, ReadOnly=False)
            if cleaned_wb.ReadOnly or bi_wb.ReadOnly:
                raise RuntimeError("CLEANED or FOR BI opened as Read-Only. Close them in other Excel windows and retry.")

            raw_ws = raw_wb.ActiveSheet
            cleaned_ws = self._com_get_sheet(cleaned_wb, CLEANED_SHEET_NAME)
            to_copy_ws = self._com_get_sheet(cleaned_wb, TO_COPY_SHEET_NAME)
            bi_ws = bi_wb.Worksheets(1)

            self._set_live_status("Step 2/5 · Matching headers",
                                  "Matching CLEANED headers to RAW by header name.", percent=8)
            raw_last_col = raw_ws.Cells(RAW_HEADER_ROW, raw_ws.Columns.Count).End(-4159).Column
            raw_header_values = self._com_range_2d(
                raw_ws.Range(raw_ws.Cells(RAW_HEADER_ROW, 1), raw_ws.Cells(RAW_HEADER_ROW, raw_last_col)).Value2,
                1, raw_last_col
            )[0]
            raw_headers = {}
            for col, value in enumerate(raw_header_values, 1):
                key = normalize_header(value)
                if key and key not in raw_headers:
                    raw_headers[key] = col

            clean_last_col = cleaned_ws.Cells(1, cleaned_ws.Columns.Count).End(-4159).Column
            clean_header_values = self._com_range_2d(
                cleaned_ws.Range(cleaned_ws.Cells(1, 1), cleaned_ws.Cells(1, clean_last_col)).Value2,
                1, clean_last_col
            )[0]
            clean_headers = {}
            for col, value in enumerate(clean_header_values, 1):
                key = normalize_header(value)
                if key and key not in clean_headers:
                    clean_headers[key] = col

            copy_last_col = to_copy_ws.Cells(1, to_copy_ws.Columns.Count).End(-4159).Column
            copy_header_values = self._com_range_2d(
                to_copy_ws.Range(to_copy_ws.Cells(1, 1), to_copy_ws.Cells(1, copy_last_col)).Value2,
                1, copy_last_col
            )[0]
            copy_headers = {}
            for col, value in enumerate(copy_header_values, 1):
                key = normalize_header(value)
                if key and key not in copy_headers:
                    copy_headers[key] = col

            required = ["Contact ID", "Employee", "Local Start Time", "categorized"]
            missing = [h for h in required if normalize_header(h) not in copy_headers]
            if missing:
                raise ValueError("To_Copy_BI is missing required headers: " + ", ".join(missing))
            contact_clean_col = clean_headers.get(normalize_header("Contact ID"))
            local_clean_col = clean_headers.get(normalize_header("Local Start Time"))
            if not contact_clean_col or not local_clean_col:
                raise ValueError("Cleaned sheet must contain Contact ID and Local Start Time.")

            clean_to_raw = {}
            for col, header in enumerate(clean_header_values, 1):
                key = normalize_header(header)
                if key and key in raw_headers:
                    clean_to_raw[col] = raw_headers[key]
            if contact_clean_col not in clean_to_raw or local_clean_col not in clean_to_raw:
                raise ValueError("RAW row 29 is missing Contact ID or Local Start Time.")

            category_clean_cols = [
                col for col in range(local_clean_col + 1, clean_last_col + 1)
                if is_filled(clean_header_values[col - 1])
            ]
            category_raw_cols = [clean_to_raw[c] for c in category_clean_cols if c in clean_to_raw]

            copy_to_clean = []
            for copy_col, header in enumerate(copy_header_values, 1):
                key = normalize_header(header)
                if key == normalize_header("categorized"):
                    continue
                if key not in clean_headers:
                    raise ValueError(f"To_Copy_BI header '{header}' has no matching header in Cleaned.")
                copy_to_clean.append((copy_col - 1, clean_headers[key] - 1))

            cat_output_col = copy_headers[normalize_header("categorized")] - 1
            copy_contact_col = copy_headers[normalize_header("Contact ID")]
            copy_local_col = copy_headers[normalize_header("Local Start Time")]

            raw_last_row = raw_ws.Cells(raw_ws.Rows.Count, clean_to_raw[contact_clean_col]).End(-4162).Row
            raw_count = max(0, raw_last_row - RAW_DATA_START_ROW + 1)
            try:
                date_format = raw_ws.Cells(RAW_DATA_START_ROW, clean_to_raw[local_clean_col]).NumberFormat
            except Exception:
                date_format = "General"

            needed_cols = sorted(set(clean_to_raw.values()))
            col_groups = []
            for col in needed_cols:
                if not col_groups or col > col_groups[-1][-1] + 1:
                    col_groups.append([col])
                else:
                    col_groups[-1].append(col)
            col_lookup = {}
            for gi, group in enumerate(col_groups):
                for offset, col in enumerate(group):
                    col_lookup[col] = (gi, offset)
            clean_sources = [col_lookup.get(clean_to_raw.get(c)) for c in range(1, clean_last_col + 1)]
            contact_group, contact_offset = col_lookup[clean_to_raw[contact_clean_col]]
            category_sources = [col_lookup[c] for c in category_raw_cols if c in col_lookup]

            self._set_live_status("Step 3/5 · Preparing staging sheets",
                                  "Clearing previous records while preserving headers and workbook layout.", percent=12)
            self._com_clear_data(cleaned_ws, clean_last_col)
            self._com_clear_data(to_copy_ws, copy_last_col)
            cleaned_ws.Columns(contact_clean_col).NumberFormat = "@"
            to_copy_ws.Columns(copy_contact_col).NumberFormat = "@"

            chunk_size = 10000
            clean_count = cat_count = 0
            clean_out = copy_out = 2
            self._set_live_status("Step 4/5 · Extracting RAW in bulk",
                                  f"Processing {raw_count:,} RAW rows in {chunk_size:,}-row blocks.", percent=15)

            for block_start in range(RAW_DATA_START_ROW, raw_last_row + 1, chunk_size):
                block_end = min(block_start + chunk_size - 1, raw_last_row)
                block_len = block_end - block_start + 1
                group_data = []
                for group in col_groups:
                    vals = raw_ws.Range(
                        raw_ws.Cells(block_start, group[0]),
                        raw_ws.Cells(block_end, group[-1])
                    ).Value2
                    group_data.append(self._com_range_2d(vals, block_len, group[-1] - group[0] + 1))

                cleaned_rows, copy_rows = [], []
                for ri in range(block_len):
                    contact_id = group_data[contact_group][ri][contact_offset]
                    if not is_filled(contact_id):
                        continue
                    clean_row = []
                    for src in clean_sources:
                        if src is None:
                            clean_row.append(None)
                        else:
                            gi, off = src
                            clean_row.append(group_data[gi][ri][off])
                    clean_row[contact_clean_col - 1] = contact_id_as_text(contact_id)
                    cleaned_rows.append(tuple(clean_row))
                    clean_count += 1

                    if any(is_filled(group_data[gi][ri][off]) for gi, off in category_sources):
                        out_row = [None] * copy_last_col
                        for out_idx, clean_idx in copy_to_clean:
                            out_row[out_idx] = clean_row[clean_idx]
                        out_row[copy_contact_col - 1] = contact_id_as_text(contact_id)
                        out_row[cat_output_col] = 1
                        copy_rows.append(tuple(out_row))
                        cat_count += 1

                if cleaned_rows:
                    self._com_write_rows(cleaned_ws, clean_out, 1, cleaned_rows, clean_last_col)
                    clean_out += len(cleaned_rows)
                if copy_rows:
                    self._com_write_rows(to_copy_ws, copy_out, 1, copy_rows, copy_last_col)
                    copy_out += len(copy_rows)

                scanned = block_end - RAW_DATA_START_ROW + 1
                pct = 15 + scanned / max(raw_count, 1) * 48
                self._set_live_status(
                    "Step 4/5 · Extracting RAW in bulk",
                    f"Scanned {scanned:,} / {raw_count:,} | Cleaned: {clean_count:,} | Categorized: {cat_count:,}",
                    percent=pct
                )

            cleaned_ws.Columns(local_clean_col).NumberFormat = date_format
            to_copy_ws.Columns(copy_local_col).NumberFormat = date_format

            self._set_live_status("Step 5/5 · Appending FOR BI",
                                  f"Appending {cat_count:,} categorized records in bulk.", percent=68)

            # Membership uses explicit header aliases, like Claims: source and
            # destination names may differ, but each source field is routed to
            # its corresponding destination header (not blindly by column index).
            # Formula columns A and AA:AL are excluded from extracted-value writes.
            if EXTRACTOR_KIND == "membership":
                bi_last_col = bi_ws.Cells(BI_HEADER_ROW, bi_ws.Columns.Count).End(-4159).Column
                if bi_last_col < 38:
                    raise ValueError(
                        "CATEGORIZED_MEMBERSHIP 2026 must contain columns A:AL, "
                        "including formula columns AA:AL."
                    )
                bi_header_values = self._com_range_2d(
                    bi_ws.Range(bi_ws.Cells(BI_HEADER_ROW, 1), bi_ws.Cells(BI_HEADER_ROW, bi_last_col)).Value2,
                    1, bi_last_col
                )[0]
                bi_headers = {}
                for col, value in enumerate(bi_header_values, 1):
                    key = normalize_header(value)
                    if key and key not in bi_headers:
                        bi_headers[key] = col

                alias_lookup = {
                    normalize_header(source): normalize_header(destination)
                    for source, destination in DEST_HEADER_ALIASES.items()
                }
                dest_map = {}
                missing_aliases = []
                for source_col, header in enumerate(copy_header_values, 1):
                    source_key = normalize_header(header)
                    if not source_key:
                        continue
                    destination_key = alias_lookup.get(source_key, source_key)
                    destination_col = bi_headers.get(destination_key)
                    if destination_col is None:
                        missing_aliases.append(str(header))
                        continue
                    if destination_col in (1, *range(27, 39)):
                        raise ValueError(
                            f"Membership source header '{header}' maps to protected formula column "
                            f"{get_column_letter(destination_col)}."
                        )
                    dest_map[destination_col] = source_col

                if missing_aliases:
                    raise ValueError(
                        "No matching CATEGORIZED_MEMBERSHIP destination header for To_Copy_BI header(s): "
                        + ", ".join(missing_aliases)
                    )
                contact_dest_col = bi_headers.get(normalize_header("Contact ID"))
                local_dest_col = bi_headers.get(normalize_header("Local Start Time"))
                if not contact_dest_col or not local_dest_col:
                    raise ValueError("CATEGORIZED_MEMBERSHIP must contain Contact ID and Local Start Time headers.")
                write_groups = []
                for dest_col in sorted(dest_map):
                    if not write_groups or dest_col > write_groups[-1][-1] + 1:
                        write_groups.append([dest_col])
                    else:
                        write_groups[-1].append(dest_col)

            # Provider Inquiry retains its existing alias-based destination mapping.
            elif EXTRACTOR_KIND == "provider_inquiry":
                bi_last_col = bi_ws.Cells(BI_HEADER_ROW, bi_ws.Columns.Count).End(-4159).Column
                bi_header_values = self._com_range_2d(
                    bi_ws.Range(bi_ws.Cells(BI_HEADER_ROW, 1), bi_ws.Cells(BI_HEADER_ROW, bi_last_col)).Value2,
                    1, bi_last_col
                )[0]
                bi_headers = {}
                for col, value in enumerate(bi_header_values, 1):
                    key = normalize_header(value)
                    if key and key not in bi_headers:
                        bi_headers[key] = col

                def destination_alias(value):
                    key = normalize_header(value)
                    if key.startswith("_"):
                        key = key[1:]
                    for suffix in (" - l2", " - l3", " - l4"):
                        if key.endswith(suffix):
                            key = key[:-len(suffix)].strip()
                    return key

                source_by_alias = {}
                categorized_source_col = copy_headers.get(normalize_header("categorized"))
                for source_col, header in enumerate(copy_header_values, 1):
                    key = normalize_header(header)
                    if key != normalize_header("categorized"):
                        source_by_alias.setdefault(destination_alias(header), source_col)
                dest_map = {}
                for dest_col, header in enumerate(bi_header_values, 1):
                    if dest_col == 1 or not is_filled(header):
                        continue
                    alias = destination_alias(header)
                    if alias in source_by_alias:
                        dest_map[dest_col] = source_by_alias[alias]
                if not dest_map:
                    raise ValueError("No matching headers found between To_Copy_BI and FOR BI.")
                contact_dest_col = bi_headers.get(normalize_header("Contact ID"))
                local_dest_col = bi_headers.get(normalize_header("Local Start Time"))
                if not contact_dest_col or not local_dest_col:
                    raise ValueError("FOR BI must contain Contact ID and Local Start Time headers.")
                write_groups = []
                for dest_col in sorted(dest_map):
                    if not write_groups or dest_col > write_groups[-1][-1] + 1:
                        write_groups.append([dest_col])
                    else:
                        write_groups[-1].append(dest_col)
            else:
                copy_width = copy_last_col
                bi_capacity = bi_ws.Columns.Count - 1
                if copy_width > bi_capacity:
                    raise ValueError(f"To_Copy_BI has {copy_width} columns but FOR BI only has {bi_capacity} columns available from B onward.")
                dest_map = {2 + i: i + 1 for i in range(copy_width)}
                contact_dest_col = 2 + copy_contact_col - 1
                local_dest_col = 2 + copy_local_col - 1
                write_groups = [list(range(2, 2 + copy_width))]

            # Append position is based on Contact ID, avoiding formula-only rows in column A.
            last_data_row = bi_ws.Cells(bi_ws.Rows.Count, contact_dest_col).End(-4162).Row
            paste_start = max(last_data_row + 1, BI_FIRST_DATA_ROW)
            formula_columns = [BI_FORMULA_COL]
            if EXTRACTOR_KIND == "membership":
                formula_columns.extend(range(27, 39))  # AA:AL

            formula_templates = {}
            for formula_col in formula_columns:
                formula = bi_ws.Cells(BI_FIRST_DATA_ROW, formula_col).FormulaR1C1
                if not isinstance(formula, str) or not formula.startswith("="):
                    raise ValueError(
                        f"CATEGORIZED_MEMBERSHIP 2026 cell "
                        f"{get_column_letter(formula_col)}2 must contain a formula to fill down."
                    )
                formula_templates[formula_col] = formula

            bi_ws.Columns(contact_dest_col).NumberFormat = "@"

            appended = 0
            for source_start in range(2, copy_out, chunk_size):
                source_end = min(source_start + chunk_size - 1, copy_out - 1)
                nrows = source_end - source_start + 1
                source_values = self._com_range_2d(
                    to_copy_ws.Range(
                        to_copy_ws.Cells(source_start, 1),
                        to_copy_ws.Cells(source_end, copy_last_col)
                    ).Value2,
                    nrows, copy_last_col
                )
                dest_start = paste_start + appended
                for group in write_groups:
                    src_cols = [dest_map[c] for c in group]
                    payload = [tuple(row[src - 1] for src in src_cols) for row in source_values]
                    self._com_write_rows(bi_ws, dest_start, group[0], payload, len(group))

                dest_end = dest_start + nrows - 1
                for formula_col, formula_value in formula_templates.items():
                    bi_ws.Range(
                        bi_ws.Cells(dest_start, formula_col),
                        bi_ws.Cells(dest_end, formula_col)
                    ).FormulaR1C1 = formula_value
                appended += nrows
                pct = 68 + appended / max(cat_count, 1) * 25
                self._set_live_status(
                    "Step 5/5 · Appending FOR BI",
                    f"Transferred {appended:,} / {cat_count:,} categorized records.",
                    percent=pct
                )

            bi_ws.Columns(contact_dest_col).NumberFormat = "@"
            bi_ws.Columns(local_dest_col).NumberFormat = date_format

            self._set_live_status("Saving workbooks",
                                  "Saving CLEANED and FOR BI.", percent=96)
            cleaned_wb.Save()
            bi_wb.Save()
            saved = True
            self.root.after(0, lambda: self.finish_success(clean_count, cat_count, appended, paste_start))
        except Exception as exc:
            self.root.after(0, lambda err=str(exc): self.finish_error(err))
        finally:
            for workbook in (raw_wb, cleaned_wb, bi_wb):
                try:
                    if workbook is not None:
                        workbook.Close(SaveChanges=(saved and workbook is not raw_wb))
                except Exception:
                    pass
            try:
                if excel is not None:
                    excel.Quit()
            except Exception:
                pass

    @staticmethod
    def _com_get_sheet(workbook, sheet_name):
        for index in range(1, workbook.Worksheets.Count + 1):
            sheet = workbook.Worksheets(index)
            if str(sheet.Name).casefold() == sheet_name.casefold():
                return sheet
        raise ValueError(f"Required sheet '{sheet_name}' was not found in {workbook.Name}.")

    @staticmethod
    def _com_range_2d(values, row_count, col_count):
        if row_count == 1 and col_count == 1:
            return [[values]]
        if row_count == 1:
            if isinstance(values, (tuple, list)) and len(values) == 1 and isinstance(values[0], (tuple, list)):
                return [list(values[0])]
            return [list(values)]
        if col_count == 1:
            return [[row[0] if isinstance(row, (tuple, list)) else row] for row in values]
        return [list(row) for row in values]

    @staticmethod
    def _com_write_rows(ws, start_row, start_col, rows, width):
        if not rows:
            return
        end_row = start_row + len(rows) - 1
        end_col = start_col + width - 1
        ws.Range(ws.Cells(start_row, start_col), ws.Cells(end_row, end_col)).Value = tuple(tuple(row) for row in rows)

    @staticmethod
    def _com_clear_data(ws, width):
        search = ws.Range(ws.Cells(2, 1), ws.Cells(ws.Rows.Count, width))
        last = search.Find(What="*", After=search.Cells(1, 1), LookIn=-4123, LookAt=2,
                           SearchOrder=1, SearchDirection=2, MatchCase=False)
        if last is not None:
            ws.Range(ws.Cells(2, 1), ws.Cells(last.Row, width)).ClearContents()

    def finish_success(self, raw_count, cat_count, appended, start_row):
        self.extract_btn.config(state="normal")
        self.check_btn.config(state="normal")
        self.progress_value.set(100)
        self.status_detail.set("All processing steps completed.")
        self.preview = None
        self.status_text.set(
            f"SUCCESS. Cleaned: {raw_count:,} records | "
            f"To_Copy_BI: {cat_count:,} records | "
            f"FOR BI appended: {appended:,} records starting row {start_row:,}."
        )
        self.reset_preview()

    def finish_error(self, error):
        self.extract_btn.config(state="normal")
        self.check_btn.config(state="normal")
        self.progress_bar.stop()
        self.progress_bar.configure(mode="determinate")
        self.status_text.set("Extraction stopped due to an error. Check the message.")
        self.status_detail.set("If an error occurs, check the CLEANED and FOR BI workbooks before running the extraction again.")
        messagebox.showerror("Extraction error", error)

if __name__ == "__main__":
    root = tk.Tk()
    try:
        style = ttk.Style()
        if "vista" in style.theme_names():
            style.theme_use("vista")
    except Exception:
        pass
    app = ExtractionApp(root)
    root.mainloop()
