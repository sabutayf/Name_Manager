"""
jpa_tool.py - the shared interface between the JPA Python Tools add-in (VBA)
and every script in this folder.

THE CONTRACT
============
Every tool script:

  * takes the workbook path as its first positional argument;
  * takes the output path with -o / --output when it writes a file. The output
    is never the input: the add-in replaces the workbook itself, after the
    script has finished, so a script can never damage the original;
  * accepts --result <path> and, on exit, writes a UTF-8 result file there:

        status=ok | nothing | blocked | error
        summary=<one line, shown as the message box heading>
        output=<path of the file written, if any>
        [report]
        <free text: any number of lines, shown below the summary>

  * exits with   0 = ok          (done; output written if the tool writes one)
                 3 = nothing     (nothing to do; no output written)
                 2 = blocked     (refused because proceeding would be unsafe)
                 1 = error       (failed; message in summary, detail in report)
  * never prompts for input (the add-in runs scripts hidden and waits).

Scripts can still be run by hand from a command prompt: the report is printed
as it is built, and --result is optional.

WRITING A SCRIPT
================
    import jpa_tool

    def add_arguments(p):                    # tool-specific arguments only
        p.add_argument("--sheet", required=True)

    def run(args, res):
        res.log("Something worth reporting")       # report line (also printed)
        if nothing_found:
            return res.nothing("Nothing found - the workbook is unchanged.")
        if unsafe:
            raise jpa_tool.Blocked("Why it is unsafe")
        if bad_input:
            raise jpa_tool.ToolError("What the user needs to fix")
        res.output = args.output
        return res.done("One-line summary")

    if __name__ == "__main__":
        jpa_tool.main(__doc__, add_arguments, run, output="required")

Any other exception is reported as an error, with the traceback in the report.
"""

import argparse
import os
import posixpath
import sys
import tempfile
import traceback
import zipfile

EXIT_OK, EXIT_ERROR, EXIT_BLOCKED, EXIT_NOTHING = 0, 1, 2, 3
_EXIT_CODES = {"ok": EXIT_OK, "error": EXIT_ERROR, "blocked": EXIT_BLOCKED, "nothing": EXIT_NOTHING}

WORKBOOK_EXTENSIONS = (".xlsx", ".xlsm")
REPORT_AUTHOR = "JPA Financial Modelling"


# --------------------------------------------------------------------------
# Outcomes
# --------------------------------------------------------------------------
class ToolError(Exception):
    """A problem the user can fix (bad input, missing sheet, ...). No traceback is shown."""


class Blocked(Exception):
    """The tool declined to proceed because doing so would be unsafe.

    Optional detail lines are added to the report."""

    def __init__(self, summary, details=None):
        super().__init__(summary)
        self.details = list(details or [])


class Result:
    """Collects the outcome of a run. Scripts call log(), done() and nothing()."""

    def __init__(self):
        self.status = None
        self.summary = ""
        self.output = ""
        self.lines = []

    def log(self, *parts):
        """Add a line to the report (and print it, for command-line use)."""
        text = " ".join(str(p) for p in parts)
        self.lines.append(text)
        print(text, flush=True)

    def done(self, summary="Done."):
        self.status, self.summary = "ok", summary
        return self

    def nothing(self, summary="Nothing to do."):
        self.status, self.summary = "nothing", summary
        return self


# --------------------------------------------------------------------------
# Entry point
# --------------------------------------------------------------------------
class _Parser(argparse.ArgumentParser):
    """argparse exits with code 2 on bad arguments, which would read as 'blocked'."""

    def error(self, message):
        raise ToolError("Invalid arguments: " + message)


def main(description, add_arguments=None, run=None, *, output="required",
         dry_run=False, check_input=True, extensions=WORKBOOK_EXTENSIONS):
    """Parse arguments, run the tool, write the result file and exit.

    output       "required" - -o must be given (unless --dry-run is used)
                 "optional" - -o may be given
                 "none"     - the tool writes no file
    dry_run      add a --dry-run switch (the tool reports, but writes nothing)
    check_input  check the workbook exists, has a supported extension and is
                 a readable (unencrypted) package. False for tools that work
                 on the open workbook through Excel.
    extensions   extensions accepted when check_input is True
    """
    _utf8_console()
    res = Result()
    result_path = _peek_result_path(sys.argv[1:])
    try:
        p = _Parser(description=(description or "").strip().splitlines()[0] if description else None)
        p.add_argument("workbook", help="Path to the workbook")
        if output != "none":
            p.add_argument("-o", "--output", help="Output file (never the input file)")
        if dry_run:
            p.add_argument("--dry-run", action="store_true",
                           help="Report what would be done; write nothing")
        p.add_argument("--result", help="Write the outcome to this file (used by the add-in)")
        if add_arguments:
            add_arguments(p)
        args = p.parse_args()
        if output == "none":
            args.output = None
        if not dry_run:
            args.dry_run = False

        if check_input:
            check_workbook(args.workbook, extensions)
        if args.output:
            if os.path.abspath(args.output).lower() == os.path.abspath(args.workbook).lower():
                raise ToolError("The output file must be different from the input workbook.")
        elif output == "required" and not args.dry_run:
            raise ToolError("No output file given (-o).")

        run(args, res)
        if res.status is None:
            res.done()
    except Blocked as e:
        res.status, res.summary = "blocked", str(e)
        for line in e.details:
            res.log(line)
    except ToolError as e:
        res.status, res.summary = "error", str(e)
    except KeyboardInterrupt:
        res.status, res.summary = "error", "Cancelled."
    except Exception as e:  # noqa: BLE001 - every failure must reach the add-in
        res.status = "error"
        res.summary = "Unexpected error: %s: %s" % (type(e).__name__, e)
        res.lines.append("")
        res.lines.append(traceback.format_exc())

    if res.status == "error":
        print("ERROR: " + res.summary, file=sys.stderr)
    _write_result(result_path, res)
    sys.exit(_EXIT_CODES.get(res.status, EXIT_ERROR))


def _peek_result_path(argv):
    """Find --result before argparse runs, so argument errors are still reported."""
    for i, a in enumerate(argv):
        if a == "--result" and i + 1 < len(argv):
            return argv[i + 1]
        if a.startswith("--result="):
            return a.split("=", 1)[1]
    return None


def _one_line(s):
    return " ".join(str(s or "").split())


def _write_result(path, res):
    if not path:
        return
    text = ("status=%s\nsummary=%s\noutput=%s\n[report]\n%s\n"
            % (res.status, _one_line(res.summary), _one_line(res.output), "\n".join(res.lines)))
    tmp = path + ".tmp"
    try:
        with open(tmp, "w", encoding="utf-8", newline="\r\n") as fh:
            fh.write(text)
        os.replace(tmp, path)
    except OSError as e:
        print("Could not write the result file %s: %s" % (path, e), file=sys.stderr)


def _utf8_console():
    """Never fail on a sheet name the console code page cannot show."""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass


# --------------------------------------------------------------------------
# Input checks
# --------------------------------------------------------------------------
def check_workbook(path, extensions=WORKBOOK_EXTENSIONS):
    if not os.path.isfile(path):
        raise ToolError("Workbook not found: %s" % path)
    ext = os.path.splitext(path)[1].lower()
    if ext not in extensions:
        raise ToolError("Unsupported file type '%s'. Supported: %s."
                        % (ext, ", ".join(extensions)))
    if not zipfile.is_zipfile(path):
        raise ToolError("The file cannot be read as an Excel package. It is probably encrypted "
                        "(password to open, or a sensitivity label). Save an unencrypted copy "
                        "and run the tool on that.")


# --------------------------------------------------------------------------
# Package helpers (Open XML)
# --------------------------------------------------------------------------
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def rels_path_for(part):
    d, f = posixpath.split(part)
    return posixpath.join(d, "_rels", f + ".rels")


def resolve_target(source_part, target):
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(source_part), target))


def read_rels(z, part):
    """{rId: (type, target part, target mode)} for a part ('' = the package)."""
    from lxml import etree
    rp = rels_path_for(part) if part else "_rels/.rels"
    if rp not in z.namelist():
        return {}
    out = {}
    for rel in etree.fromstring(z.read(rp)).iter("{%s}Relationship" % NS_PKG_REL):
        mode = rel.get("TargetMode", "Internal")
        target = rel.get("Target", "")
        out[rel.get("Id")] = (rel.get("Type", ""),
                              target if mode == "External" else resolve_target(part, target),
                              mode)
    return out


def workbook_part(z):
    for typ, target, _ in read_rels(z, "").values():
        if typ.endswith("/officeDocument"):
            return target
    return "xl/workbook.xml"


def list_sheets(z, kinds=("worksheet",)):
    """[(name, part, state, kind)] in tab order. kinds: worksheet, chartsheet, ..."""
    from lxml import etree
    wb_part = workbook_part(z)
    rels = read_rels(z, wb_part)
    root = etree.fromstring(z.read(wb_part))
    out = []
    for sh in root.iter("{*}sheet"):
        rid = next((v for k, v in sh.attrib.items() if k.endswith("}id")), None)
        typ, target, _ = rels.get(rid, ("", "", ""))
        kind = typ.rsplit("/", 1)[-1]
        if kind in kinds and target in z.namelist():
            out.append((sh.get("name", ""), target, sh.get("state", "visible"), kind))
    return out


def related_part(z, part, type_suffix):
    """First part related to `part` whose relationship type ends with type_suffix."""
    for typ, target, mode in read_rels(z, part).values():
        if typ.endswith(type_suffix) and mode != "External":
            return target
    return None


def rewrite_package(src, dst, replacements, removals=()):
    """Copy the package src to dst, replacing the parts in `replacements`
    ({part: bytes}) and leaving out `removals`. Every other part is copied
    byte-for-byte. Written to a temporary file beside dst, then moved into
    place, so dst is never left half-written."""
    removals = set(removals)
    folder = os.path.dirname(os.path.abspath(dst))
    fd, tmp = tempfile.mkstemp(prefix="~jpa_", suffix=".tmp", dir=folder)
    os.close(fd)
    try:
        with zipfile.ZipFile(src) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename in removals:
                    continue
                data = replacements.get(item.filename)
                if data is None:
                    data = zin.read(item.filename)
                zi = zipfile.ZipInfo(item.filename, date_time=item.date_time)
                zi.compress_type = item.compress_type
                zi.external_attr = item.external_attr
                zout.writestr(zi, data)
        os.replace(tmp, dst)
    except BaseException:
        if os.path.exists(tmp):
            os.remove(tmp)
        raise


def hyperlink_target(model_path, out_path):
    """Path to the audited model as seen from the report's folder: relative where
    possible (so the pair can be moved together), absolute otherwise."""
    try:
        rel = os.path.relpath(os.path.abspath(model_path), os.path.dirname(os.path.abspath(out_path)))
        return rel.replace("\\", "/")
    except ValueError:
        return os.path.abspath(model_path)


def cell_location(sheet_name, cell):
    """Excel sub-address such as 'My Sheet'!B12 (apostrophes doubled)."""
    return "'" + sheet_name.replace("'", "''") + "'!" + cell
