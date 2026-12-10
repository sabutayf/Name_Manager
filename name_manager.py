"""
name_manager.py

Name Manager window for Excel defined names.

Three layers, kept separate so each can change independently:
  1. Data     - NameEntry + load_names() parse workbook.xml
  2. Filters  - FILTER_LIST (what can be filtered) + apply_filters() (AND / OR logic)
  3. UI       - NameManagerWindow (tkinter)

To add a new filter later, add ONE entry to FILTER_LIST. The UI builds
its checkboxes from that dict, so nothing else needs touching.
"""

import re
import zipfile
from dataclasses import dataclass

try:
    import tkinter as tk
    from tkinter import ttk
except ImportError:      # reported to the user in run()
    tk = ttk = None

from lxml import etree

import jpa_tool

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


# --------------------------------------------------------------------------
# 1. Data
# --------------------------------------------------------------------------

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
    scope: str          # "Workbook" or the sheet name
    refers_to: str
    hidden: bool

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


def load_names(workbook_xml: bytes) -> list[NameEntry]:
    """Parse the bytes of xl/workbook.xml into NameEntry objects."""
    root = etree.fromstring(workbook_xml)
    sheets = [s.get("name") for s in root.findall("m:sheets/m:sheet", NS)]

    entries = []
    for dn in root.findall("m:definedNames/m:definedName", NS):
        local_id = dn.get("localSheetId")
        if local_id is None:
            scope = "Workbook"
        else:
            idx = int(local_id)
            scope = sheets[idx] if idx < len(sheets) else f"Sheet #{idx}"

        entries.append(
            NameEntry(
                name=dn.get("name", ""),
                scope=scope,
                refers_to=dn.text or "",
                hidden=dn.get("hidden", "0").lower() in ("1", "true"),
            )
        )
    return entries


# --------------------------------------------------------------------------
# 2. Filters
# --------------------------------------------------------------------------

# key -> (label shown to the user, test applied to a NameEntry)
FILTER_LIST = {
    "external": ("Names with external references", lambda e: e.is_external),
    "errors":   ("Names with errors",              lambda e: e.has_error),
    "hidden":   ("Hidden names",                   lambda e: e.hidden),
    "visible":  ("Visible names",                  lambda e: not e.hidden),
}

AND = "AND"
OR = "OR"


def apply_filters(entries, selected_keys, logical_classifier):
    """Return the entries matching the selected filters.

    No filters ticked -> everything is shown.
    AND -> an entry must pass every ticked filter.
    OR  -> an entry must pass at least one ticked filter.
    """
    tests = [FILTER_LIST[k][1] for k in selected_keys]
    if not tests:
        return list(entries)

    combine = all if logical_classifier == AND else any
    return [e for e in entries if combine(t(e) for t in tests)]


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

    def __init__(self, master, entries):
        self.master = master
        self.entries = entries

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

        # filter_list: one checkbox per FILTER_LIST entry
        filter_box = ttk.LabelFrame(panel, text="Filter")
        filter_box.pack(fill="x")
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

    def clear_filters(self):
        for var in self.filter_vars.values():
            var.set(False)

    def refresh(self):
        shown = apply_filters(
            self.entries, self.selected_keys(), self.logical_classifier.get()
        )
        self.tree.delete(*self.tree.get_children())
        for e in shown:
            self.tree.insert(
                "", "end",
                values=(e.name, e.scope, e.refers_to, "Yes" if e.hidden else ""),
            )
        self.status.set(f"Showing {len(shown)} of {len(self.entries)} names")


def show_name_manager(entries):
    root = tk.Tk()
    NameManagerWindow(root, entries)
    root.lift()
    root.attributes("-topmost", True)               # surface above Excel ...
    root.after(300, lambda: root.attributes("-topmost", False))   # ... then behave normally
    root.focus_force()
    root.mainloop()


# --------------------------------------------------------------------------
# Entry point (jpa_tool)
# --------------------------------------------------------------------------

def add_arguments(parser):
    # Read-only tool: no extra arguments needed beyond the workbook path.
    pass


def run(args, res):
    if tk is None:
        raise jpa_tool.ToolError(
            "The Name Manager window needs Python's 'tkinter' component, which is not "
            "installed on this computer. Please ask IT to install a standard Python "
            "that includes tkinter.")

    with zipfile.ZipFile(args.workbook) as z:
        wb_part = jpa_tool.workbook_part(z)
        workbook_bytes = z.read(wb_part)

    entries = load_names(workbook_bytes)

    hidden = sum(e.hidden for e in entries)
    res.log(f"Defined names - total: {len(entries):,}  |  hidden: {hidden:,}  |  "
            f"visible: {len(entries) - hidden:,}")

    if not entries:
        return res.nothing("No defined names found in this workbook.")

    show_name_manager(entries)   # blocks until the window is closed
    return res.done("Name Manager closed. The workbook was not changed.")


if __name__ == "__main__":
    jpa_tool.main(__doc__, add_arguments, run, output="none")