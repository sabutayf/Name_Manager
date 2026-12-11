"""
name_manager.py

Name Manager window for Excel defined names.

Three layers, kept separate so each can change independently:
  1. Data     - NameEntry + load_names() parse workbook.xml (Excel built-in names are
                never listed, see SAFE_PREFIXES)
  2. Filters  - applied in this order:
                  scope_classifier  SCOPE_CLASSIFIER + apply_scope()   (one of three)
                  filter_list       FILTER_LIST + apply_filters()      (any number)
                  logical_classifier  AND / OR: how the ticked filter_list items combine
  3. UI       - NameManagerWindow (tkinter)

To add a new filter, add ONE entry to FILTER_LIST. The UI builds its checkboxes
from that dict, so nothing else needs touching.
"""

import os
import re
import zipfile
from dataclasses import dataclass
from typing import Optional

try:
    import tkinter as tk
    from tkinter import messagebox, ttk
except ImportError:      # reported to the user in run()
    tk = ttk = messagebox = None

from lxml import etree

import jpa_tool

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


# --------------------------------------------------------------------------
# 1. Data
# --------------------------------------------------------------------------

# Names starting with these (any case) are Excel's own: print areas and titles,
# filter ranges, future-function and parameter names, chart names. They are never
# listed, so they cannot be removed by accident. Keep in step with the safe-list
# in the hidden-names cleaner.
SAFE_PREFIXES = ("_xl", "_FilterDatabase")
_SAFE_PREFIXES_LOWER = tuple(p.lower() for p in SAFE_PREFIXES)


def is_protected(name: str) -> bool:
    return name.lower().startswith(_SAFE_PREFIXES_LOWER)


ERROR_TOKENS = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NULL!", "#NUM!")

# Text inside "quotes" is a literal, not a reference, so strip it before checking.
_STRING_LITERAL = re.compile(r'"(?:[^"]|"")*"')

# External reference forms in workbook.xml:
#   [1]Sheet1!$A$1   '[1]My Sheet'!$A$1   [1]!SomeName      (index into externalLinks)
#   'C:\dir\[Book.xlsx]Sheet1'!$A$1                         (direct file path)
_EXTERNAL = re.compile(
    r"\[\d+\][^!\[\]]*!"
    r"|\[[^\]]+\.(?:xlsx|xlsm|xlsb|xls)\]",
    re.IGNORECASE,
)


@dataclass
class NameEntry:
    name: str
    sheet: Optional[str]    # None = global (workbook scope); otherwise the sheet it is local to
    refers_to: str
    hidden: bool

    @property
    def scope(self) -> str:
        return "Workbook" if self.sheet is None else self.sheet

    @property
    def _formula(self) -> str:
        return _STRING_LITERAL.sub("", self.refers_to)

    @property
    def has_error(self) -> bool:
        f = self._formula.upper()
        return any(tok in f for tok in ERROR_TOKENS)

    @property
    def is_external(self) -> bool:
        return bool(_EXTERNAL.search(self._formula))


def load_names(workbook_xml: bytes):
    """Parse the bytes of xl/workbook.xml.

    Returns (entries, protected_count): the names to list, and how many of Excel's
    own names (SAFE_PREFIXES) were left out."""
    root = etree.fromstring(workbook_xml)
    sheets = [s.get("name") for s in root.findall("m:sheets/m:sheet", NS)]

    entries, protected = [], 0
    for dn in root.findall("m:definedNames/m:definedName", NS):
        name = dn.get("name", "")
        if is_protected(name):
            protected += 1
            continue

        local_id = dn.get("localSheetId")
        if local_id is None:
            sheet = None
        else:
            idx = int(local_id)
            sheet = sheets[idx] if idx < len(sheets) else f"Sheet #{idx}"

        entries.append(
            NameEntry(
                name=name,
                sheet=sheet,
                refers_to=dn.text or "",
                hidden=dn.get("hidden", "0").lower() in ("1", "true"),
            )
        )
    return entries, protected


# --------------------------------------------------------------------------
# 2. Filters
# --------------------------------------------------------------------------

# ---- scope_classifier: the first filter. Exactly one is always selected. ----

GLOBAL = "global"
ANY_SHEET = "any_sheet"
ACTIVE_SHEET = "active_sheet"
ALL = "all"


def _is_local_to(entry, sheet):
    return (sheet is not None and entry.sheet is not None
            and entry.sheet.casefold() == sheet.casefold())


# key -> (label shown to the user, test applied to (NameEntry, active sheet name))
SCOPE_CLASSIFIER = {
    GLOBAL:       ("Global names",          lambda e, active: e.sheet is None),
    ANY_SHEET:    ("Local to any sheet",    lambda e, active: e.sheet is not None),
    ACTIVE_SHEET: ("Local to active sheet", lambda e, active: _is_local_to(e, active)),
    ALL:          ("All names",             lambda e, active: True),   # global + every sheet's local names
}
DEFAULT_SCOPE = ALL


def apply_scope(entries, scope_classifier, active_sheet=None):
    """Keep only the entries in the chosen scope."""
    test = SCOPE_CLASSIFIER[scope_classifier][1]
    return [e for e in entries if test(e, active_sheet)]


# ---- filter_list: applied to what the scope_classifier let through ----------

# key -> (label shown to the user, test applied to a NameEntry)
FILTER_LIST = {
    "external": ("Names with external references", lambda e: e.is_external),
    "errors":   ("Names with errors",              lambda e: e.has_error),
    "hidden":   ("Hidden names",                   lambda e: e.hidden),
    "visible":  ("Visible names",                  lambda e: not e.hidden),
}

# ---- logical_classifier: how several ticked filter_list items combine --------

AND = "AND"
OR = "OR"


def apply_filters(entries, selected_keys, logical_classifier):
    """Return the entries matching the selected filter_list items.

    No filters ticked -> everything is shown.
    AND -> an entry must pass every ticked filter.
    OR  -> an entry must pass at least one ticked filter.
    """
    tests = [FILTER_LIST[k][1] for k in selected_keys]
    if not tests:
        return list(entries)

    combine = all if logical_classifier == AND else any
    return [e for e in entries if combine(t(e) for t in tests)]


# ---- Re-reading the workbook (used by the Refresh button) ------------------

class RefreshError(Exception):
    """The saved workbook could not be re-read."""


class ExcelLinkError(Exception):
    """The running Excel could not be asked for its current state."""


def read_names_from_file(path):
    """(entries, protected_count) from the saved workbook at `path`."""
    with zipfile.ZipFile(path) as z:
        wb_part = jpa_tool.workbook_part(z)
        data = z.read(wb_part)
    return load_names(data)


def read_excel_state(workbook_path):
    """Ask the running Excel about this workbook: (active sheet name, has unsaved changes).

    Needs the pywin32 package and the workbook open in Excel. Raises ExcelLinkError,
    with a reason fit to show the user, if either is not the case."""
    try:
        import win32com.client
    except ImportError:
        raise ExcelLinkError("the 'pywin32' package is not installed")
    try:
        excel = win32com.client.GetActiveObject("Excel.Application")
        target = os.path.normcase(os.path.abspath(workbook_path))
        for wb in excel.Workbooks:
            if os.path.normcase(os.path.abspath(wb.FullName)) == target:
                return wb.ActiveSheet.Name, not wb.Saved
    except Exception:
        raise ExcelLinkError("Excel did not respond - is a cell being edited?")
    raise ExcelLinkError("this workbook was not found in the running Excel")


# --------------------------------------------------------------------------
# Close with Excel
# --------------------------------------------------------------------------
# The add-in starts this script as  Excel -> cmd.exe -> python  and does not wait
# for it, so the window would otherwise outlive Excel. Windows only; if anything
# here fails or the chain is different (e.g. run from a terminal), the window
# simply behaves normally and has to be closed by hand.

def _find_excel_pid():
    """PID of the Excel that launched this script, or None."""
    if os.name != "nt":
        return None
    try:
        import ctypes
        from ctypes import wintypes

        class PROCESSENTRY32(ctypes.Structure):
            _fields_ = [
                ("dwSize", wintypes.DWORD), ("cntUsage", wintypes.DWORD),
                ("th32ProcessID", wintypes.DWORD), ("th32DefaultHeapID", ctypes.c_size_t),
                ("th32ModuleID", wintypes.DWORD), ("cntThreads", wintypes.DWORD),
                ("th32ParentProcessID", wintypes.DWORD), ("pcPriClassBase", wintypes.LONG),
                ("dwFlags", wintypes.DWORD), ("szExeFile", ctypes.c_wchar * 260),
            ]

        k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        k32.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
        k32.CreateToolhelp32Snapshot.argtypes = [wintypes.DWORD, wintypes.DWORD]
        k32.Process32FirstW.argtypes = [wintypes.HANDLE, ctypes.POINTER(PROCESSENTRY32)]
        k32.Process32NextW.argtypes = [wintypes.HANDLE, ctypes.POINTER(PROCESSENTRY32)]
        k32.CloseHandle.argtypes = [wintypes.HANDLE]

        snap = k32.CreateToolhelp32Snapshot(0x2, 0)       # TH32CS_SNAPPROCESS
        procs = {}                                         # pid -> (parent pid, exe name)
        try:
            entry = PROCESSENTRY32()
            entry.dwSize = ctypes.sizeof(PROCESSENTRY32)
            ok = k32.Process32FirstW(snap, ctypes.byref(entry))
            while ok:
                procs[entry.th32ProcessID] = (entry.th32ParentProcessID, entry.szExeFile.lower())
                ok = k32.Process32NextW(snap, ctypes.byref(entry))
        finally:
            k32.CloseHandle(snap)

        parent_pid, _ = procs.get(os.getpid(), (None, ""))
        parent = procs.get(parent_pid)
        if not parent or parent[1] != "cmd.exe":
            return None
        grand_pid = parent[0]
        grand = procs.get(grand_pid)
        if grand and grand[1] == "excel.exe":
            return grand_pid
    except Exception:
        pass
    return None


def _process_has_exited(pid):
    """True only when Windows confirms the process no longer exists."""
    try:
        import ctypes
        k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        k32.OpenProcess.restype = ctypes.c_void_p
        handle = k32.OpenProcess(0x00100000, False, pid)   # SYNCHRONIZE
        if not handle:
            return ctypes.get_last_error() == 87           # ERROR_INVALID_PARAMETER: no such process
        try:
            return k32.WaitForSingleObject(ctypes.c_void_p(handle), 0) == 0   # signalled = exited
        finally:
            k32.CloseHandle(ctypes.c_void_p(handle))
    except Exception:
        return False


# --------------------------------------------------------------------------
# 3. UI
# --------------------------------------------------------------------------

class NameManagerWindow:
    COLUMNS = (
        ("name", "Name", 220),
        ("scope", "Scope", 110),
        ("refers_to", "Refers To", 420),
        ("hidden", "Hidden", 60),
    )

    def __init__(self, master, entries, protected_count=0, active_sheet=None,
                 refresh_source=None):
        self.master = master
        self.entries = entries
        self.protected_count = protected_count
        self.active_sheet = active_sheet     # the active sheet, as of the last refresh
        # refresh_source() -> (entries, protected_count, active_sheet or None, note)
        # and raises RefreshError. None = no refresh available (button disabled).
        self.refresh_source = refresh_source

        master.title("Name Manager")
        master.geometry("1000x500")
        master.columnconfigure(0, weight=1)
        master.rowconfigure(0, weight=1)

        self._build_list()
        self._build_side_panel()
        self._build_status_bar()
        self.refresh()

    # ---- layout ----------------------------------------------------------

    def _build_list(self):
        frame = ttk.Frame(self.master)
        frame.grid(row=0, column=0, sticky="nsew", padx=(8, 4), pady=8)
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)

        self.tree = ttk.Treeview(
            frame, columns=[c[0] for c in self.COLUMNS], show="headings"
        )
        for key, heading, width in self.COLUMNS:
            self.tree.heading(key, text=heading)
            self.tree.column(key, width=width, anchor="w", stretch=(key == "refers_to"))

        vsb = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

    def _build_side_panel(self):
        panel = ttk.Frame(self.master)
        panel.grid(row=0, column=1, sticky="ns", padx=(4, 8), pady=8)

        # scope_classifier: one of three, mutually exclusive, applied first
        scope_box = ttk.LabelFrame(panel, text="Scope")
        scope_box.pack(fill="x")
        self.scope_classifier = tk.StringVar(value=DEFAULT_SCOPE)
        self.scope_classifier.trace_add("write", lambda *_: self.refresh())
        for key, (label, _test) in SCOPE_CLASSIFIER.items():
            if key == ACTIVE_SHEET:
                # the active-sheet option has a Refresh button beside it
                row = ttk.Frame(scope_box)
                row.pack(fill="x", padx=8, pady=2)
                self.active_radio = ttk.Radiobutton(
                    row, variable=self.scope_classifier, value=key)
                self.active_radio.pack(side="left")
                self.refresh_button = ttk.Button(
                    row, text="Refresh", width=8, command=self.do_refresh,
                    state="normal" if self.refresh_source else "disabled")
                self.refresh_button.pack(side="right", padx=(8, 0))
                self._update_active_label()
            else:
                ttk.Radiobutton(
                    scope_box, text=label, variable=self.scope_classifier, value=key,
                ).pack(anchor="w", padx=8, pady=2)

        # filter_list: one checkbox per FILTER_LIST entry
        filter_box = ttk.LabelFrame(panel, text="Filter")
        filter_box.pack(fill="x", pady=(10, 0))
        self.filter_vars = {}
        for key, (label, _test) in FILTER_LIST.items():
            var = tk.BooleanVar(value=False)
            var.trace_add("write", lambda *_: self.refresh())
            self.filter_vars[key] = var
            ttk.Checkbutton(filter_box, text=label, variable=var).pack(
                anchor="w", padx=8, pady=2
            )

        # logical_classifier: AND / OR, mutually exclusive
        logic_box = ttk.LabelFrame(panel, text="Combine selected filters with")
        logic_box.pack(fill="x", pady=(10, 0))
        self.logical_classifier = tk.StringVar(value=AND)
        self.logical_classifier.trace_add("write", lambda *_: self.refresh())
        ttk.Radiobutton(
            logic_box, text="AND  (must match all)",
            variable=self.logical_classifier, value=AND,
        ).pack(anchor="w", padx=8, pady=2)
        ttk.Radiobutton(
            logic_box, text="OR  (match any)",
            variable=self.logical_classifier, value=OR,
        ).pack(anchor="w", padx=8, pady=2)

        ttk.Button(panel, text="Clear filters", command=self.clear_filters).pack(
            fill="x", pady=(10, 0)
        )

    def _build_status_bar(self):
        self.status = tk.StringVar()
        ttk.Label(self.master, textvariable=self.status, anchor="w").grid(
            row=1, column=0, columnspan=2, sticky="ew", padx=8, pady=(0, 6)
        )

    # ---- behaviour -------------------------------------------------------

    def selected_keys(self):
        return [k for k, v in self.filter_vars.items() if v.get()]

    def _update_active_label(self):
        label = SCOPE_CLASSIFIER[ACTIVE_SHEET][0]
        if self.active_sheet:
            self.active_radio.configure(text=f"{label} ({self.active_sheet})", state="normal")
        else:
            # no active sheet known (e.g. run outside Excel)
            self.active_radio.configure(text=label, state="disabled")

    def do_refresh(self):
        """Re-read the names from the saved workbook and the active sheet from Excel."""
        try:
            entries, protected, active_sheet, note = self.refresh_source()
        except RefreshError as e:
            messagebox.showwarning("Name Manager", str(e), parent=self.master)
            return

        self.entries = entries
        self.protected_count = protected
        if active_sheet is not None:          # keep the old one if Excel could not be asked
            self.active_sheet = active_sheet
        self._update_active_label()
        self.refresh()

        text = "Refreshed."
        if self.active_sheet:
            text += f" Active sheet: {self.active_sheet}."
        if note:
            text += " " + note
        self.status.set(text + "  |  " + self.status.get())

    def clear_filters(self):
        """Unticks the filter_list items. The scope is left as chosen."""
        for var in self.filter_vars.values():
            var.set(False)

    def refresh(self):
        in_scope = apply_scope(
            self.entries, self.scope_classifier.get(), self.active_sheet
        )
        shown = apply_filters(
            in_scope, self.selected_keys(), self.logical_classifier.get()
        )
        self.tree.delete(*self.tree.get_children())
        for e in shown:
            self.tree.insert(
                "", "end",
                values=(e.name, e.scope, e.refers_to, "Yes" if e.hidden else ""),
            )

        scope_label = SCOPE_CLASSIFIER[self.scope_classifier.get()][0].lower()
        text = (f"Showing {len(shown)} of {len(in_scope)} in scope ({scope_label})"
                f"  |  {len(self.entries)} names listed in the workbook")
        if self.protected_count:
            text += f"  |  {self.protected_count} Excel built-in names not listed"
        self.status.set(text)


def show_name_manager(entries, protected_count=0, active_sheet=None, title="",
                      on_ready=None, refresh_source=None):
    root = tk.Tk()
    NameManagerWindow(root, entries, protected_count, active_sheet, refresh_source)
    if title:
        root.title(f"Name Manager - {title}")
    # If the add-in starts Python with a hidden window style, Windows can hide the
    # first window the process shows. Hiding and re-showing makes it appear.
    root.update()
    root.withdraw()
    root.deiconify()
    root.lift()
    root.attributes("-topmost", True)               # surface above Excel ...
    root.after(300, lambda: root.attributes("-topmost", False))   # ... then behave normally
    root.focus_force()
    if on_ready:
        root.after(100, on_ready)                   # tell the add-in the window is up

    excel_pid = _find_excel_pid()
    if excel_pid:
        def close_if_excel_gone():
            if _process_has_exited(excel_pid):
                root.destroy()
            else:
                root.after(2000, close_if_excel_gone)
        root.after(2000, close_if_excel_gone)
    root.mainloop()


# --------------------------------------------------------------------------
# Entry point (jpa_tool)
# --------------------------------------------------------------------------

def add_arguments(parser):
    # Passed by the add-in: the sheet that is active in Excel (for the
    # "local to active sheet" scope). Optional, so the script also runs standalone.
    parser.add_argument("--sheet", help="Name of the active sheet")


def run(args, res):
    if tk is None:
        raise jpa_tool.ToolError(
            "The Name Manager window needs Python's 'tkinter' component, which is not "
            "installed on this computer. Please ask IT to install a standard Python "
            "that includes tkinter.")

    entries, protected = read_names_from_file(args.workbook)

    hidden = sum(e.hidden for e in entries)
    local = sum(e.sheet is not None for e in entries)
    res.log(f"Defined names listed: {len(entries):,}  |  global: {len(entries) - local:,}  |  "
            f"local to a sheet: {local:,}  |  hidden: {hidden:,}")
    if protected:
        res.log(f"Excel built-in names not listed (protected): {protected:,}")

    if not entries:
        if protected:
            return res.nothing("This workbook has no names other than Excel's own built-in "
                               "names, which the Name Manager does not list.")
        return res.nothing("No defined names found in this workbook.")

    def signal_ready():
        # The add-in does not wait for this window to close. It waits only until
        # this marker file (or the result file, on failure) appears.
        if args.result:
            try:
                open(args.result + ".ready", "w").close()
            except OSError:
                pass

    def reload():
        """For the Refresh button: names from the saved file, active sheet from Excel."""
        try:
            new_entries, new_protected = read_names_from_file(args.workbook)
        except Exception as e:
            raise RefreshError(f"The workbook could not be re-read:\n{e}")
        sheet, note = None, ""
        try:
            sheet, unsaved = read_excel_state(args.workbook)
            if unsaved:
                note = ("Unsaved changes in Excel are not shown - save the workbook "
                        "and refresh again to include them.")
        except ExcelLinkError as e:
            note = f"Active sheet not updated ({e})."
        return new_entries, new_protected, sheet, note

    show_name_manager(entries, protected, args.sheet,
                      os.path.basename(args.workbook), signal_ready, reload)
    return res.done()


if __name__ == "__main__":
    jpa_tool.main(__doc__, add_arguments, run, output="none")
