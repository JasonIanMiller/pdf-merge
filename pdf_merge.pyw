r"""Merge selected documents into a single ordered PDF.

Installed as a Windows "Send To" target: select the documents in Explorer,
right-click > Send to > "Merge to One PDF". The shortcut runs
launcher.js (windowless), which finds a Python interpreter AT CLICK TIME;
this script then installs its own dependencies for whatever Python is running
(see _ensure_dependencies). No file in the chain names a Python version, so
Python upgrades cannot silently break the tool.

- Order: Cover Letter first, Resume second, everything else after
  (alphabetical) -- the conventional order for a packet a person reads.
  Priority is matched by keyword against the filename, NOT by argument order --
  Explorer's arg order isn't guaranteed to match visual selection order.
- Inputs: .docx (converted via Word COM through docx2pdf) and .pdf (used as-is).
- Your name comes from config.ini next to this script (copy
  config.example.ini).
- Output: [Name]_Application_[Company]_[Role].pdf in the first input's folder.
  Company/Role are parsed from the [Name]_[Type]_[Company]_[Role] naming
  convention; if no selected file matches, a dialog prompts for them.
- Any conversion or merge failure aborts the whole run with an error box.
  No partial output is ever left behind.

Command line (launcher.js builds it; the flags are not for users):
  --args-file FILE   the selected files, one per line (UTF-16)
  --defer-ok         if the dependencies cannot be made to work in THIS
                     interpreter, write the reason to %MERGE_PDF_DEFER_OUT%
                     and exit EXIT_TRY_NEXT so the launcher can try another
  --health [--health-out FILE]   one-line fitness report, exit 0 = healthy
  --canary FILE      internal: dependency check in a throwaway process
  --no-ui            print instead of showing dialogs (tests)

Exit codes: 0 done or cancelled; EXIT_REPORTED the user was shown why it
stopped; EXIT_TRY_NEXT see --defer-ok; anything else means it died before it
could show anything, and launcher.js shows a message instead (the one this
script left in %MERGE_PDF_MSG_OUT%, if any).
"""

import configparser
import contextlib
import json
import os
import re
import sys
import tempfile
import time
import traceback

if os.environ.get("MERGE_PDF_TEST_CRASH"):  # test hook: die before any UI
    sys.exit(1)


def _ensure_std_streams():
    # Under pythonw.exe there is no console, so sys.stdout/stderr are None and
    # tqdm (imported by docx2pdf) crashes writing progress to a missing stream.
    for name in ("stdout", "stderr"):
        if getattr(sys, name) is None:
            setattr(sys, name, open(os.devnull, "w", encoding="utf-8"))


_ensure_std_streams()

import tkinter as tk
from tkinter import messagebox, simpledialog

APP_TITLE = "Merge to One PDF"
CONVERTIBLE = {".docx"}
MERGEABLE = {".pdf"}
# Shared with launcher.js. Python never exits with these on its own.
EXIT_REPORTED = 19792
EXIT_TRY_NEXT = 19793

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_FILE = os.path.join(SCRIPT_DIR, "config.ini")
BOOT_LOG = os.path.join(tempfile.gettempdir(), "pdf-merge.log")
PIP_LOG = os.path.join(tempfile.gettempdir(), "pdf-merge.pip.log")
MSG_OUT = os.environ.get("MERGE_PDF_MSG_OUT") or None
DEFER_OUT = os.environ.get("MERGE_PDF_DEFER_OUT") or None

# VERSION-AGNOSTIC on purpose. The dependencies live in a vendor folder KEYED
# BY THE RUNNING PYTHON (version, bitness, free-threading): pywin32 ships
# version-specific DLLs -- a 3.14 pythoncom DLL cannot load under 3.15. The
# interpreter that is running installs its own folder on first use, so a
# Python upgrade self-heals instead of breaking the tool.
# MERGE_PDF_* environment variables are test hooks used only by
# tests\test_pdf_merge.py (and the channel to launcher.js).
LOCALAPPDATA = os.environ.get("LOCALAPPDATA",
                              os.path.expanduser(r"~\AppData\Local"))
VENDOR_ROOT = (os.environ.get("MERGE_PDF_VENDOR_ROOT")
               or os.path.join(LOCALAPPDATA, "pdf-merge"))


def _py_tag():
    import sysconfig
    free_threaded = bool(sysconfig.get_config_var("Py_GIL_DISABLED"))
    return "%d.%d-%d%s" % (sys.version_info[0], sys.version_info[1],
                           64 if sys.maxsize > 2 ** 32 else 32,
                           "t" if free_threaded else "")


PY_VER = "%d.%d" % sys.version_info[:2]
PY_TAG = _py_tag()
VENDOR_LIB = os.path.join(VENDOR_ROOT, "lib-" + PY_TAG)
OVERRIDE_FILE = os.path.join(VENDOR_ROOT, "python_override.txt")
FAIL_CACHE = os.path.join(VENDOR_ROOT, "install-failure-%s.json" % PY_TAG)
# Dependencies are installed only when a Python has none that work (first
# use after an upgrade, or a repair) -- never updated behind the user's back.
# Known-good versions first; the newest are tried only if those cannot be
# made to work on this Python. Either way an install must pass the API check
# in _deps_error before it replaces anything.
# tqdm and colorama are listed because docx2pdf imports tqdm at import time:
# an unpinned indirect dependency could break both sets at once.
# pywin32 has no upper bound on purpose: only its newest builds support a new
# Python.
PACKAGE_SETS = (
    ("known-good", ("docx2pdf==0.1.8", "pypdf>=6,<8", "pywin32>=306",
                    "tqdm>=4.41,<5", "colorama>=0.4,<0.5")),
    ("newest", ("docx2pdf", "pypdf", "pywin32", "tqdm", "colorama")),
)
# Failures that newer package versions cannot fix.
_NOT_FIXED_BY_NEWER = ("network", "ssl", "proxy", "disk", "nopip", "hash",
                       "nowheel", "env", "noindex", "timeout")
MIN_PY = (3, 9)
PIP_TIMEOUT_S = 900
CANARY_TIMEOUT_S = 120
# Longest a merge waits for ANOTHER merge's install: every package set may
# run pip to its timeout, each followed by a check, plus the checks around.
LOCK_WAIT_S = (len(PACKAGE_SETS) * (PIP_TIMEOUT_S + CANARY_TIMEOUT_S)
               + 4 * CANARY_TIMEOUT_S + 60)
# How long a failed install is remembered before pip is tried again on a
# normal click. Remembering lets the launcher move on to a working Python at
# once; the launcher still retries afresh when no other Python works.
FAIL_CACHE_S = {"nowheel": 12 * 3600, "check": 12 * 3600}
FAIL_CACHE_DEFAULT_S = 15 * 60
# A replaced vendor folder is deleted only after this long: a merge started
# before the swap may still be importing modules from it.
OLD_GRACE_S = 3600
_PURGE_PREFIXES = ("pythoncom", "pywintypes", "win32", "pywin32",
                   "docx2pdf", "pypdf", "tqdm", "colorama")


class ConfigError(Exception):
    """config.ini is missing or unusable; the message says what to do."""


def load_name(path=CONFIG_FILE):
    """The name that starts your file names, from config.ini."""
    example = os.path.join(os.path.dirname(path), "config.example.ini")
    if not os.path.isfile(path):
        raise ConfigError(
            "config.ini is missing. Fix: copy this file to config.ini in the "
            "same folder, then put your own name in it:\n%s" % example)
    try:
        with open(path, "rb") as fh:
            raw = fh.read()
        if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
            text = raw.decode("utf-16")
        else:
            try:
                text = raw.decode("utf-8-sig")
            except UnicodeDecodeError:
                text = raw.decode("mbcs")  # an editor that saves as "ANSI"
        parser = configparser.ConfigParser(interpolation=None)
        parser.read_string(text)
        name = parser.get("naming", "name")
    except (OSError, UnicodeError, configparser.Error) as exc:
        raise ConfigError(
            "config.ini could not be read (%s). Fix: compare it with "
            "config.example.ini. File: %s" % (_exc_text(exc), path))
    name = name.strip(" \t_")
    if not name:
        raise ConfigError("The name in config.ini is empty. Fix: set "
                          "\"name = ...\" in %s" % path)
    if re.search(r'[<>:"/\\|?*\x00-\x1f]', name):
        raise ConfigError(
            "The name in config.ini holds a character Windows does not allow "
            "in a file name (< > : \" / \\ | ? * or a line break). Fix: change "
            "\"name = ...\" in %s" % path)
    return name


def filename_re(name):
    """[Name]_[Type]_[Company]_[Role] -- fields are underscore-delimited and
    may contain spaces. Known two-word types with an internal underscore are
    matched explicitly so they don't eat the Company field."""
    return re.compile(
        "^" + re.escape(name) + "_"
        r"(?:Cover_Letter|Writing_Sample|[^_]+)_"
        r"(?P<company>[^_]+)_(?P<role>[^_]+)$",
        re.IGNORECASE,
    )


NO_UI = False     # --no-ui: print instead of dialogs (tests)
DEFER_OK = False  # --defer-ok (and the launcher gave us a file to write to)

_tk_root = None


def _root():
    global _tk_root
    if _tk_root is None:
        if os.environ.get("MERGE_PDF_TEST_TK_BROKEN"):  # test hook
            raise tk.TclError("simulated: Tk cannot start")
        _tk_root = tk.Tk()
        _tk_root.withdraw()
        # Dialogs are parented to this root; topmost keeps them from opening
        # behind the Explorer window the user just clicked in.
        _tk_root.attributes("-topmost", True)
    return _tk_root


def _one_line(text):
    return " ".join(str(text).split())


def _exc_text(exc):
    """'Type: message' without the doubled backslashes of OSError.__str__."""
    if isinstance(exc, OSError) and exc.strerror:
        text = exc.strerror
        if exc.filename:
            text += ": " + str(exc.filename)
        if getattr(exc, "winerror", None):
            text = "[WinError %d] %s" % (exc.winerror, text)
        return "%s: %s" % (type(exc).__name__, text)
    return _one_line("%s: %s" % (type(exc).__name__, exc))


def _log_append(text):
    with contextlib.suppress(OSError):
        with open(BOOT_LOG, "a", encoding="utf-8") as fh:
            fh.write("\n" + text)


def _exit(code):
    """End the process WITHOUT running atexit hooks or joining threads: an
    add-on (e.g. a sitecustomize) that hangs at interpreter exit, or a stuck
    Word COM thread, must never keep the launcher -- which waits for us --
    from acting on our result. Callers have already done their cleanup."""
    for stream in (sys.stdout, sys.stderr):
        with contextlib.suppress(Exception):
            stream.flush()
    os._exit(code)


def fail(msg, hard=False):
    """Tell the user and stop. EXIT_REPORTED only if they really were told:
    if the error window cannot open (Tk broken), exit 1 so the launcher shows
    the message left in MSG_OUT instead."""
    if MSG_OUT:
        with contextlib.suppress(OSError):
            with open(MSG_OUT, "w", encoding="utf-8") as fh:
                fh.write(msg)
    shown = False
    if NO_UI:
        print("ERROR: " + msg)
        shown = True
    else:
        try:
            messagebox.showerror(APP_TITLE, msg, parent=_root())
            shown = True
        except Exception as exc:  # noqa: BLE001 -- any failure = not shown
            _log_append("could not show the error window: " + _exc_text(exc))
    code = EXIT_REPORTED if shown else 1
    if hard:
        _exit(code)  # don't wait on a stuck COM thread at shutdown
    sys.exit(code)   # unwinds through cleanup; __main__ then calls _exit


def _defer(msg, cached):
    """Hand over to the launcher's next interpreter (see --defer-ok). Returns
    only if that is impossible; the caller then reports the failure itself."""
    if not (DEFER_OK and DEFER_OUT):
        return
    try:
        with open(DEFER_OUT, "w", encoding="utf-8") as fh:
            fh.write(("cached" if cached else "fresh") + "\n" + msg)
    except OSError:
        return
    sys.exit(EXIT_TRY_NEXT)


def confirm(msg):
    if NO_UI:
        print("CONFIRM (auto-yes): " + msg)
        return True
    return messagebox.askyesno(APP_TITLE, msg, parent=_root())


def priority(path, name=""):
    base = os.path.basename(path).lower()
    # Your own name is not a keyword, whatever letters it holds.
    if name and base.startswith(name.lower() + "_"):
        base = base[len(name) + 1:]
    squashed = re.sub(r"[^a-z0-9]", "", base)
    # Cover letter is tested first, so a name containing both words
    # ("Resume_Cover_Letter.docx") counts as the cover letter.
    if "coverletter" in squashed:
        return 1
    if "resume" in squashed:
        return 2
    return 3


def parse_company_role(path, name):
    stem = os.path.splitext(os.path.basename(path))[0]
    m = filename_re(name).fullmatch(stem)
    if not m:
        return None
    return m.group("company").strip(), m.group("role").strip()


def sanitize_field(value):
    value = re.sub(r'[<>:"/\\|?*]', "", value)
    return re.sub(r"\s+", " ", value).strip()


def prompt_company_role():
    company = simpledialog.askstring(
        APP_TITLE, "No filename matched the naming convention.\n\nCompany name:",
        parent=_root())
    if company is None:
        sys.exit(0)  # user cancelled
    role = simpledialog.askstring(APP_TITLE, "Role / position title:", parent=_root())
    if role is None:
        sys.exit(0)
    return company, role


def resolve_company_role(files, name):
    parsed = [p for p in (parse_company_role(f, name) for f in files) if p]
    if not parsed:
        if NO_UI:
            fail("No filename matched %s_[Type]_[Company]_[Role] "
                 "and prompts are disabled." % name)
        company, role = prompt_company_role()
    else:
        distinct = list(dict.fromkeys(parsed))
        if len(distinct) > 1 and not confirm(
                "The selected files reference different companies/roles:\n\n"
                + "\n".join(f"  {c} / {r}" for c, r in distinct)
                + f"\n\nContinue using \"{distinct[0][0]} / {distinct[0][1]}\"?"):
            sys.exit(0)
        company, role = distinct[0]
    company, role = sanitize_field(company), sanitize_field(role)
    if not company or not role:
        fail("Company and role can't be empty.")
    return company, role


# --------------------------------------------------------------------------
# Dependency bootstrap (version-agnostic, self-repairing)
# --------------------------------------------------------------------------

def _console_python():
    """python.exe next to pythonw.exe: a command the user pastes into a
    terminal must show its output and make the terminal wait."""
    exe = sys.executable
    if os.path.basename(exe).lower() == "pythonw.exe":
        sibling = os.path.join(os.path.dirname(exe), "python.exe")
        if os.path.isfile(sibling):
            return sibling
    return exe


def _manual_fix_cmd():
    """The known-good versions, installed by hand into the live folder, as a
    command for PowerShell (the default Windows terminal): '&' to run a
    quoted path, and the same pip overrides the automatic install uses."""
    specs = " ".join('"%s"' % s for s in PACKAGE_SETS[0][1])
    return ('run this in PowerShell:  $env:PIP_REQUIRE_VIRTUALENV=0; '
            '$env:PIP_USER=0; & "%s" -m pip install --target "%s" --upgrade '
            '--force-reinstall --no-input %s'
            % (_console_python(), VENDOR_LIB, specs))


def _word_style_pdf(marker):
    """A one-page PDF using the compressed structures Word's output relies on
    (page objects inside a Flate object stream, a Flate content stream, and a
    cross-reference STREAM), available before Word was ever used. Real Word
    output -- hybrid xref, structure tree, link annotations -- is covered by
    the saved WORD_SAMPLE (see _word_sample)."""
    import struct
    import zlib
    content = zlib.compress(("BT /F1 12 Tf 10 40 Td (%s) Tj ET" % marker)
                            .encode("latin-1"))
    packed = [
        (1, b"<< /Type /Catalog /Pages 2 0 R >>"),
        (2, b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>"),
        (3, b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 80] "
            b"/Resources << /Font << /F1 6 0 R >> >> /Contents 5 0 R >>"),
        (6, b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"),
    ]
    header, body = b"", b""
    for num, obj in packed:
        header += b"%d %d " % (num, len(body))
        body += obj + b"\n"
    objstm = zlib.compress(header + body)
    out = bytearray(b"%PDF-1.7\n%\xe2\xe3\xcf\xd3\n")
    offsets = {4: len(out)}
    out += (b"4 0 obj\n<< /Type /ObjStm /N 4 /First %d /Filter /FlateDecode "
            b"/Length %d >>\nstream\n" % (len(header), len(objstm))
            + objstm + b"\nendstream\nendobj\n")
    offsets[5] = len(out)
    out += (b"5 0 obj\n<< /Filter /FlateDecode /Length %d >>\nstream\n"
            % len(content) + content + b"\nendstream\nendobj\n")
    offsets[7] = len(out)
    in_stream = {1: 0, 2: 1, 3: 2, 6: 3}
    rows = [struct.pack(">BIH", 0, 0, 65535)]
    for n in range(1, 8):
        rows.append(struct.pack(">BIH", 2, 4, in_stream[n]) if n in in_stream
                    else struct.pack(">BIH", 1, offsets[n], 0))
    xref = zlib.compress(b"".join(rows))
    out += (b"7 0 obj\n<< /Type /XRef /Size 8 /W [1 4 2] /Root 1 0 R "
            b"/Filter /FlateDecode /Length %d >>\nstream\n" % len(xref)
            + xref + b"\nendstream\nendobj\n")
    out += b"startxref\n%d\n%%%%EOF\n" % offsets[7]
    return bytes(out)


def _pypdf_version():
    try:
        import pypdf
        return getattr(pypdf, "__version__", "?")
    except Exception:  # noqa: BLE001
        return "?"


# A real PDF from Word on this computer, saved by the health check's test
# merge (a document with a hyperlink, so it has link annotations too). Kept
# with a SHA-256 next to it: a damaged or half-written copy is ignored, never
# allowed to make the check fail. Not personal data: the test document only.
WORD_SAMPLE = os.path.join(VENDOR_ROOT, "word_sample.pdf")
WORD_SAMPLE_TEXT = "MERGE PDF SELF TEST"


def _word_sample():
    """The saved Word PDF's bytes if present and intact, else None."""
    import hashlib
    try:
        with open(WORD_SAMPLE, "rb") as fh:
            data = fh.read()
        with open(WORD_SAMPLE + ".sha256", encoding="ascii") as fh:
            want = fh.read().strip()
    except (OSError, ValueError):
        return None
    return data if hashlib.sha256(data).hexdigest() == want else None


def _save_word_sample(pdf_path):
    import hashlib
    tmp = "%s.tmp-%d" % (WORD_SAMPLE, os.getpid())
    try:
        with open(pdf_path, "rb") as fh:
            data = fh.read()
        os.makedirs(VENDOR_ROOT, exist_ok=True)
        with open(tmp, "wb") as fh:
            fh.write(data)
        with open(tmp + ".sha256", "w", encoding="ascii") as fh:
            fh.write(hashlib.sha256(data).hexdigest())
        # A crash between these two leaves a mismatch -> sample ignored.
        os.replace(tmp, WORD_SAMPLE)
        os.replace(tmp + ".sha256", WORD_SAMPLE + ".sha256")
    except OSError:
        pass
    finally:
        for leftover in (tmp, tmp + ".sha256"):
            with contextlib.suppress(OSError):
                os.remove(leftover)


def _deps_error():
    """None when every dependency imports AND does exactly what this tool
    does with it, else (kind, one-line reason). kind "env": the check could
    not even run (temp folder unusable) -- reinstalling cannot help; kind
    "broken": the components are missing or misbehave.

    Imports are real (a folder that merely exists proves nothing: docx2pdf
    without tqdm is present but unusable), and pypdf performs a merge the way
    main() does -- append() from a file PATH, write() to a file HANDLE -- of
    the built-in object-stream PDF and, once the health check has saved one,
    a real Word PDF from this computer. So a release that changes that API or
    that parsing is caught here, before it can replace a working install."""
    import shutil
    try:
        import pythoncom  # noqa: F401
        import win32com.client
        import docx2pdf
        from pypdf import PdfReader, PdfWriter
    except BaseException as exc:  # ImportError, a stale-DLL OSError, ...
        if isinstance(exc, (KeyboardInterrupt, SystemExit)):
            raise
        return "broken", _exc_text(exc)
    if not callable(getattr(win32com.client, "Dispatch", None)):
        return "broken", "pywin32 has no win32com.client.Dispatch"
    if not callable(getattr(docx2pdf, "convert", None)):
        return "broken", "docx2pdf %s has no convert()" % getattr(
            docx2pdf, "__version__", "?")
    work = None
    try:
        work = tempfile.mkdtemp(prefix="pdf_merge_check_")
        src = os.path.join(work, "word_style.pdf")
        with open(src, "wb") as fh:
            fh.write(_word_style_pdf("CHECK"))
        sample_bytes = _word_sample()
        sample = None
        if sample_bytes:
            # Merge exactly the bytes whose checksum was verified, from a
            # private copy: nothing can change or lock it in between.
            sample = os.path.join(work, "word_sample.pdf")
            with open(sample, "wb") as fh:
                fh.write(sample_bytes)
    except OSError as exc:
        if work:
            shutil.rmtree(work, ignore_errors=True)
        return "env", ("could not write a scratch file in the temp folder %s "
                       "(%s). Fix: free some disk space, or make sure the "
                       "temp folder exists and is writable"
                       % (tempfile.gettempdir(), _exc_text(exc)))

    def squeezed(page):
        return "".join((page.extract_text() or "").split())

    try:
        writer = PdfWriter()
        writer.append(src)
        writer.append(src)
        if sample:
            writer.append(sample)
        out = os.path.join(work, "merged.pdf")
        with open(out, "wb") as fh:
            writer.write(fh)
        writer.close()
        pages = PdfReader(out).pages
        want = 2 + (len(PdfReader(sample).pages) if sample else 0)
        if len(pages) != want or "CHECK" not in squeezed(pages[1]):
            return "broken", ("pypdf %s merged the test PDFs into %d page(s) "
                              "instead of %d, or with the wrong content"
                              % (_pypdf_version(), len(pages), want))
        if sample and "".join(WORD_SAMPLE_TEXT.split()) not in squeezed(pages[2]):
            return "broken", ("pypdf %s merged this computer's Word sample "
                              "PDF with the wrong content" % _pypdf_version())
    except OSError as exc:
        return "env", ("could not write the check's scratch files (%s). Fix: "
                       "free some disk space, or make sure the temp folder "
                       "exists and is writable" % _exc_text(exc))
    except Exception as exc:  # noqa: BLE001
        return "broken", ("pypdf %s cannot merge PDFs the way this tool does "
                          "(%s%s)" % (_pypdf_version(), _exc_text(exc),
                                      "; Word's sample PDF was included"
                                      if sample else ""))
    finally:
        shutil.rmtree(work, ignore_errors=True)
    return None


def _dep_source():
    try:
        import pythoncom
        return os.path.dirname(os.path.abspath(pythoncom.__file__))
    except Exception:
        return "sys.path"


def _add_vendor_first(lib=None):
    """Put the vendor lib (and the sub-folders its .pth files add) at the
    FRONT of sys.path, so the copy this script maintains always wins over
    any other (e.g. a half-installed pywin32 in the user site)."""
    import site
    lib = lib or VENDOR_LIB
    site.addsitedir(lib)
    root = os.path.normcase(os.path.abspath(lib))

    def is_mine(p):
        q = os.path.normcase(os.path.abspath(p))
        return q == root or q.startswith(root + os.sep)

    mine = [p for p in sys.path if is_mine(p)]
    sys.path[:] = mine + [p for p in sys.path if not is_mine(p)]


def _refresh_imports():
    """Drop any half-imported dependency modules and stale finder caches so
    an import after a repair sees the new files, not an earlier failure."""
    import importlib
    for name in list(sys.modules):
        if name.split(".")[0].startswith(_PURGE_PREFIXES):
            del sys.modules[name]
    importlib.invalidate_caches()


def _child_flags():
    # -E: a stale PYTHONHOME/PYTHONPATH from an old install must not reach
    # child interpreters. -s is inherited so tests can exclude the user site.
    flags = ["-E"]
    if sys.flags.no_user_site:
        flags.append("-s")
    return flags


def _canary(lib=None):
    """Check the dependencies in a THROWAWAY child process -- those in the
    live vendor lib, or in <lib> (a fresh install, before it goes live).
    None = healthy, else (kind, reason) as for _deps_error. A child, because
    a process that has loaded pywin32's DLLs holds them open: if this process
    imported a broken or incomplete vendor lib itself, it could no longer
    replace it."""
    import subprocess
    out = os.path.join(tempfile.gettempdir(),
                       "pdf_merge_canary_%d.txt" % os.getpid())
    with contextlib.suppress(OSError):
        os.remove(out)
    child_env = dict(os.environ)
    child_env["MERGE_PDF_CANARY_LIB"] = lib or VENDOR_LIB
    try:
        rc = subprocess.call(
            [sys.executable] + _child_flags()
            + [os.path.abspath(__file__), "--canary", out],
            stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL, timeout=CANARY_TIMEOUT_S, env=child_env,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except subprocess.TimeoutExpired:
        return "timeout", ("the component check did not finish within %ds"
                           % CANARY_TIMEOUT_S)
    except OSError as exc:
        return "env", ("could not start a Python process for the component "
                       "check (%s). Fix: retry; if it keeps happening, "
                       "reinstall Python %s" % (_exc_text(exc), PY_VER))
    text = ""
    with contextlib.suppress(OSError):
        with open(out, encoding="utf-8", errors="replace") as fh:
            text = fh.read().strip()
    with contextlib.suppress(OSError):
        os.remove(out)
    if text.startswith("OK"):
        return None
    parts = text.split("|", 2)
    if len(parts) == 3 and parts[0] == "FAIL" and parts[1] in ("env", "broken"):
        return parts[1], parts[2]
    try:  # no report: was there anywhere to write it?
        with open(out, "w", encoding="utf-8") as fh:
            fh.write("x")
        os.remove(out)
    except OSError as exc:
        return "env", ("the temp folder %s cannot be written to (%s). Fix: "
                       "free some disk space, or make sure the temp folder "
                       "exists and is writable"
                       % (os.path.dirname(out), _exc_text(exc)))
    # The child crashed before reporting (e.g. a DLL that kills the process).
    return "broken", "the component check crashed (exit %s)" % rc


def _canary_main(out_path):
    """Body of the --canary child: import everything for real and report."""
    lib = os.environ.get("MERGE_PDF_CANARY_LIB") or VENDOR_LIB
    if os.path.isdir(lib):
        _add_vendor_first(lib)
    err = _deps_error()
    with contextlib.suppress(OSError):
        with open(out_path, "w", encoding="utf-8") as fh:
            fh.write("OK|" + _dep_source() if err is None
                     else "FAIL|%s|%s" % err)
    _exit(0 if err is None else 1)


class _Notice:
    """'Please wait' window, opened only once there is something to wait for
    (an install, or another merge's install). Never fatal: if Tk cannot
    start, the work simply proceeds without it."""

    def __init__(self, text):
        self.text = text
        self.win = None
        self.unavailable = NO_UI

    def pump(self):
        if self.win is None and not self.unavailable:
            try:
                self.win = tk.Toplevel(_root())
                self.win.title(APP_TITLE)
                tk.Label(self.win, padx=24, pady=18, justify="left",
                         text=self.text).pack()
                self.win.attributes("-topmost", True)
                # Closing it must not abort (or orphan) a running install.
                self.win.protocol("WM_DELETE_WINDOW", lambda: None)
            except Exception:  # noqa: BLE001
                self.win = None
                self.unavailable = True
        if self.win is not None:
            with contextlib.suppress(tk.TclError):
                self.win.update()

    def close(self):
        if self.win is not None:
            with contextlib.suppress(tk.TclError):
                self.win.destroy()
            self.win = None


class _LockTimeout(Exception):
    """Another merge held the install lock longer than any install can take."""


@contextlib.contextmanager
def _repair_lock(notes, pump):
    """One install at a time across concurrent merges. An OS byte-range lock:
    Windows releases it when the holder exits or is killed, so a crashed
    install can never leave a lock that blocks later clicks."""
    import msvcrt
    os.makedirs(VENDOR_ROOT, exist_ok=True)
    fh = open(os.path.join(VENDOR_ROOT, ".repair.lock"), "a+b")
    try:
        waited = 0.0
        while True:
            try:
                fh.seek(0)
                msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, 1)
                break
            except OSError:
                if waited == 0:
                    notes.append("waiting: another merge is installing")
                if waited > LOCK_WAIT_S:
                    raise _LockTimeout()
                pump()
                time.sleep(0.25)
                waited += 0.25
        try:
            yield
        finally:
            with contextlib.suppress(OSError):
                fh.seek(0)
                msvcrt.locking(fh.fileno(), msvcrt.LK_UNLCK, 1)
    finally:
        fh.close()


# --- remembered install failures -------------------------------------------

def _cached_failure():
    try:
        with open(FAIL_CACHE, encoding="utf-8") as fh:
            data = json.load(fh)
        age = time.time() - float(data["time"])
        limit = FAIL_CACHE_S.get(data["kind"], FAIL_CACHE_DEFAULT_S)
        if 0 <= age < limit:
            return data
    except (OSError, ValueError, KeyError, TypeError):
        pass
    return None


def _store_failure(kind, message):
    with contextlib.suppress(OSError):
        with open(FAIL_CACHE, "w", encoding="utf-8") as fh:
            json.dump({"time": time.time(), "kind": kind, "message": message}, fh)


def _clear_failure():
    with contextlib.suppress(OSError):
        os.remove(FAIL_CACHE)


# --- pip ---------------------------------------------------------------------

_NETWORK_MARKERS = (
    "newconnectionerror", "nameresolutionerror", "connection broken",
    "could not fetch url", "getaddrinfo failed", "max retries exceeded",
    "connectionreseterror", "connectionrefusederror", "readtimeout",
    "connecttimeout", "name resolution", "winerror 10060", "winerror 10061",
    "winerror 10065", "winerror 11001", "network is unreachable",
    "temporary failure in name resolution",
)


# Any TLS-level failure. pip labels them all alike ("ssl-verification-
# failed", "problem confirming the ssl certificate") even when the cause is a
# dropped or filtered connection, so these alone mean "network"...
_SSL_MARKERS = ("sslerror", "ssleoferror", "[ssl:", "ssl-verification-failed",
                "problem confirming the ssl certificate", "unexpected_eof",
                "eof occurred", "wrong_version_number")
# ...and only wording that names the certificate itself means "certificate".
# pip 24.2+ verifies through Windows (truststore), so the wording is usually
# Windows' ("...not trusted by the trust provider", "...validity period").
_CERT_MARKERS = ("certificate_verify_failed", "certificate verify failed",
                 "sslcertverificationerror", "not trusted by the trust provider",
                 "certificate chain", "validity period",
                 "certificate has expired", "hostname mismatch")
_PROXY_MARKERS = ("proxyerror", "unable to connect to proxy",
                  "tunnel connection failed")
_REQUIREMENT_RE = re.compile(r"satisfies the requirement ([A-Za-z0-9_.\-]+)"
                             r"[^(\n]*\(from versions: ([^)]*)\)", re.IGNORECASE)
# pip 26 reports some failures as a block: "error: <reference>" (lower case,
# hyphenated), then its explanation -- "× ..." / "╰─> ..." in UTF-8 output,
# without those marks in ASCII-only output -- and a "hint:" line.
_PIP_REF_RE = re.compile(r"^error: ([a-z0-9]+(?:-[a-z0-9]+)+)$")
_BOX_CHARS = "×╰─> "


def _no_index_configured():
    """pip logs "Ignoring indexes" only at debug level, so a no-index setting
    must be looked up: the environment, then pip's own configuration."""
    import subprocess
    if os.environ.get("PIP_NO_INDEX", "").strip().lower() in ("1", "true", "yes", "on"):
        return True
    try:
        out = subprocess.run(
            [sys.executable] + _child_flags() + ["-m", "pip", "config", "list"],
            capture_output=True, text=True, timeout=30,
            stdin=subprocess.DEVNULL,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)).stdout
    except Exception:  # noqa: BLE001
        return False
    return bool(re.search(r"no[-_]index\s*=\s*'?(1|true|yes|on)'?", out or "", re.I))


def _cause_only(message):
    """A pip failure message without its fix and log path, for embedding."""
    for cut in (" Fix:", " Manual fix:", " (pip log:"):
        message = message.split(cut)[0]
    return message.rstrip(". ")


def _explain_pip_failure(returncode, log_path):
    """(kind, message): pip's log turned into one cause and a fix that can
    work for that cause, decided from what actually stopped pip -- its ERROR
    lines, pip 26's "error: <reference>" blocks with their detail lines, and
    the last line (where a crash ends). WARNING lines (e.g. one retried
    timeout) may only explain WHY an index or file could not be fetched,
    never replace the error itself. The formats were taken from real pip
    25/26 runs (offline, dead and hanging downloads, untrusted certificates,
    proxies, Requires-Python exclusions)."""
    text = ""
    with contextlib.suppress(OSError):
        with open(log_path, encoding="utf-8", errors="replace") as fh:
            text = fh.read()
    low = text.lower()
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    errors = [ln for ln in lines if ln.lower().startswith("error")]
    refs, details, current = [], [], None
    for ln in lines:  # pip 26 blocks: reference, then explanation to "hint:"
        m = _PIP_REF_RE.match(ln)
        if m:
            refs.append(m.group(1))
            current = []
            details.append(current)
        elif current is not None:
            if ln.lower().startswith(("hint:", "note:", "error")):
                current = None
            else:
                current.append(ln.lstrip(_BOX_CHARS).strip())
    details = [" ".join(d) for d in details]
    scope = ("\n".join(errors + details) + "\n"
             + (lines[-1] if lines else "")).lower()
    indexes = ""
    for ln in lines:
        if ln.lower().startswith("looking in indexes:"):
            indexes = ln.split(":", 1)[1].strip()
            break
    # With PIP_EXTRA_INDEX_URL, PyPI is still searched: not a custom-only setup.
    custom = bool(indexes) and "pypi.org" not in indexes.lower()
    # pip names, per requirement it could not satisfy, the versions it DID
    # find: "none" = nothing usable (index unreachable, or no build for this
    # Python); a list = the index answered.
    offered = {}
    for ln in errors:
        m = _REQUIREMENT_RE.search(ln)
        if m:
            offered[m.group(1).lower()] = m.group(2).strip()
    # "Ignored the following versions that require a different python
    # version" / "...yanked versions" also prove the index answered.
    ignored = [ln for ln in errors if "ignored the following" in ln.lower()]

    def missing(pkg):
        return ("no matching distribution found for " + pkg) in scope

    def found_nothing(pkg):
        return missing(pkg) and offered.get(pkg, "none").lower() == "none"

    log_hint = " (pip log: %s)" % log_path
    custom_index = indexes if custom else None

    def by_markers(blob):
        if any(m in blob for m in _CERT_MARKERS):
            return "ssl", _cert_message(log_hint)
        if any(m in blob for m in _PROXY_MARKERS):
            return "proxy", _proxy_message(log_hint)
        if any(m in blob for m in _NETWORK_MARKERS + _SSL_MARKERS):
            return "network", _network_message(log_hint, custom_index)
        return None

    def gave_up_on(path):
        """pip's retry warnings for <path>, but only if it used up its
        retries there (the last warning says total=0): one recovered retry
        does not explain a later failure."""
        hits = [ln.lower() for ln in lines
                if "retrying" in ln.lower() and path in ln.lower()]
        return " ".join(hits) if any("total=0" in h for h in hits) else ""

    if "no module named pip" in low:
        return "nopip", (
            'this Python has no pip, so the Word/PDF components cannot be '
            'installed. Fix: run this in PowerShell:  & "%s" -m ensurepip '
            '--upgrade  and then retry the merge.' % _console_python())
    if ("errno 28" in scope or "no space left on device" in scope
            or "not enough space on the disk" in scope or "winerror 112" in scope):
        return "disk", (
            "the disk is full (pip could not write the components, about "
            "60 MB, to %s). Fix: free some disk space and retry the merge."
            % VENDOR_ROOT)
    if "do not match the hashes" in scope or "hash mismatch" in scope:
        return "hash", (
            "a downloaded file was corrupted or altered in transit (hash "
            "mismatch). Fix: retry; if it keeps happening, antivirus or a "
            "proxy is modifying downloads." + log_hint)
    nothing = sorted(p for p in offered if found_nothing(p))
    if nothing and _no_index_configured():
        return "noindex", (
            "pip is set not to use any package index (PIP_NO_INDEX, or "
            "no-index in pip.ini), so it cannot download the components. Fix: "
            "remove that setting, then retry." + log_hint)
    for ref, detail in zip(refs, details):  # pip 26: reference + explanation
        blob = detail.lower() or low
        if ref.startswith("proxy"):
            return "proxy", _proxy_message(log_hint)
        if ref.startswith("ssl"):
            if any(m in blob for m in _CERT_MARKERS):
                return "ssl", _cert_message(log_hint)
            return "network", _network_message(log_hint, custom_index)
        if ref.startswith(("connection", "network", "read-timeout", "timeout",
                           "incomplete-download")):
            return "network", _network_message(log_hint, custom_index)

    def listed(p):
        v = offered[p]
        return v if len(v) <= 120 else v[:117].rsplit(",", 1)[0] + ", ..."

    pinned_out = sorted(p for p, v in offered.items()
                        if missing(p) and v.lower() != "none")
    if pinned_out:
        # The index answered, but none of its versions is in the requested
        # range for this Python. The newest-versions attempt follows.
        return "pin", (
            "the package index offers %s only in versions outside the range "
            "requested for Python %s (it has: %s). Fix: keep or install an "
            "older Python 3 alongside it -- the tool finds and uses it "
            "automatically -- or retry later."
            % (", ".join(pinned_out), PY_VER,
               "; ".join(listed(p) for p in pinned_out)) + log_hint)
    for p in nothing:  # a package page pip gave up fetching names the cause
        cause = by_markers(gave_up_on("/simple/%s/" % p))
        if cause:
            return cause
    if ignored and nothing and nothing != ["pywin32"]:
        return "pin", (
            "the package index has no version of %s that can be installed "
            "for Python %s (%s). Fix: keep or install an older Python 3 "
            "alongside it -- the tool finds and uses it automatically -- or "
            "retry later." % (", ".join(nothing), PY_VER,
                              ignored[0].split(":", 1)[1].strip()[:200])
            + log_hint)
    if found_nothing("pywin32") and not missing("docx2pdf") and not missing("pypdf"):
        if custom:
            return "nowheel", (
                "the package index pip is set to use (%s) has no pywin32 "
                "build for Python %s. Fix: remove the custom index setting "
                "(PIP_INDEX_URL or pip.ini) or add pywin32 to that index, "
                "then retry." % (indexes, PY_VER))
        return "nowheel", (
            "pywin32 (the Word automation component) has not published a "
            "build for Python %s yet (or its download page was briefly "
            "unavailable). Fix: keep or install an older Python 3 alongside "
            "it -- the tool finds and uses it automatically -- or name one "
            "explicitly by saving its pythonw.exe path as the only line of "
            "%s. Retried automatically every 12 hours."
            % (PY_VER, OVERRIDE_FILE))
    cause = by_markers(scope)
    if cause:
        return cause
    if nothing:
        # The index gave nothing: let the warnings say why.
        cause = by_markers(low)
        if cause:
            return cause
        if not custom:
            return "network", _network_message(log_hint)
        # Custom index, and pip printed no connection error: from the log it
        # cannot be told whether the index was unreachable or lacks them.
        return "other", (
            "the package index pip is set to use (%s) could not be reached, "
            "or does not offer the required packages. Fix: check the internet "
            "connection (and VPN, if that index needs one); if that is fine, "
            "remove the custom index setting (PIP_INDEX_URL or pip.ini), then "
            "retry." % indexes + log_hint)
    if refs:
        pick = "error: %s%s" % (refs[0], (" -- " + details[0][:200])
                                if details and details[0] else "")
    else:
        pick = errors[-1] if errors else (lines[-1] if lines else "no output")
        if lines and pick.lower().rstrip(": ") in ("error", "error: exception"):
            pick = lines[-1]  # pip crashed: the traceback's last line says why
    return "other", ("pip exited %s: %s. Manual fix: %s%s"
                     % (returncode, pick[:300].rstrip(". "), _manual_fix_cmd(),
                        log_hint))


def _network_message(log_hint, custom_index=None):
    if custom_index:
        return ("pip could not reach the package index it is set to use (%s) "
                "to get the Word/PDF components -- no connection, or not on "
                "the network (e.g. VPN) that index needs. Fix: connect and "
                "retry the merge, or remove the custom index setting "
                "(PIP_INDEX_URL or pip.ini)." % custom_index + log_hint)
    return ("pip could not reach the Python package index, or download from "
            "it, to get the Word/PDF components (no internet connection, an "
            "unstable one, or a firewall or proxy blocking it). Fix: connect "
            "to the internet and retry the merge -- setup resumes by itself."
            + log_hint)


def _cert_message(log_hint):
    return ("pip reached the internet but could not make a secure connection "
            "to the package index (certificate check failed). This is usually "
            "a wrong system clock, or antivirus/firewall 'HTTPS scanning'. "
            "Fix: check the date and time, or exempt python.exe from HTTPS "
            "scanning, then retry." + log_hint)


def _proxy_message(log_hint):
    return ("pip could not get through the configured proxy server. Fix: "
            "check the proxy settings (Windows proxy settings, HTTPS_PROXY, or "
            "pip.ini), then retry." + log_hint)


def _run_pip(target, notes, pump, packages, log_path=PIP_LOG):
    """pip-install <packages> into <target> with the RUNNING interpreter.
    Returns None on success, else (kind, message). Output goes to log_path
    (a file, not pipes, so a chatty pip can never deadlock us); stdin is
    closed so pip can never sit waiting for input."""
    import subprocess
    override = os.environ.get("MERGE_PDF_PIP_CMD")
    base = (override.split("|") if override
            else [sys.executable] + _child_flags() + ["-m", "pip"])
    cmd = base + ["install", "--target", target, "--upgrade",
                  "--force-reinstall", "--no-input",
                  "--disable-pip-version-check"] + list(packages)
    notes.append("pip cmd: " + subprocess.list2cmdline(cmd))
    # Developer pip settings that make pip refuse --target (require-virtualenv,
    # user installs) would fail every install, by hand too. Environment
    # variables override pip.ini, so switch just those two off for this run.
    pip_env = dict(os.environ, PIP_REQUIRE_VIRTUALENV="0", PIP_USER="0")
    pump()
    with open(log_path, "w", encoding="utf-8", errors="replace") as out:
        try:
            proc = subprocess.Popen(
                cmd, stdin=subprocess.DEVNULL, stdout=out,
                stderr=subprocess.STDOUT, env=pip_env,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        except OSError as exc:
            return "other", "could not start pip (%s). Manual fix: %s" % (
                _exc_text(exc), _manual_fix_cmd())
        start = time.time()
        while proc.poll() is None:
            if time.time() - start > PIP_TIMEOUT_S:
                proc.kill()
                return "network", (
                    "pip did not finish within %d minutes -- usually a "
                    "stalled network connection. Fix: check the connection "
                    "and retry the merge. (pip log: %s)"
                    % (PIP_TIMEOUT_S // 60, log_path))
            pump()
            time.sleep(0.2)
    if proc.returncode != 0:
        return _explain_pip_failure(proc.returncode, log_path)
    return None


# --- installing and swapping the vendor folder -------------------------------

def _stamp(prefix):
    """prefix + "<epoch>-<pid>", bumped until no such folder exists (two
    installs in one process within a second must not share a name)."""
    t = int(time.time())
    while os.path.exists("%s%d-%d" % (prefix, t, os.getpid())):
        t += 1
    return "%s%d-%d" % (prefix, t, os.getpid())


def _swap_entries():
    """(new, old) sibling folder names of VENDOR_LIB, oldest first."""
    base = os.path.basename(VENDOR_LIB)
    try:
        names = os.listdir(VENDOR_ROOT)
    except OSError:
        return [], []

    def key(n):
        m = re.search(r"-(\d+)-\d+$", n)
        return int(m.group(1)) if m else 0

    news = sorted((n for n in names if n.startswith(base + ".new")), key=key)
    olds = sorted((n for n in names if n.startswith(base + ".old")), key=key)
    return news, olds


def _is_complete(name):
    return os.path.isfile(os.path.join(VENDOR_ROOT, name, ".complete"))


def _swap_in(new_dir, notes):
    """Make new_dir the live vendor folder. On failure, put the previous one
    back and return the reason; return None on success."""
    old = _stamp(VENDOR_LIB + ".old-")
    moved = False
    try:
        if os.path.isdir(VENDOR_LIB):
            os.rename(VENDOR_LIB, old)
            moved = True
        if os.environ.get("MERGE_PDF_TEST_SWAP_FAIL"):  # test hook
            raise PermissionError(13, "simulated: access is denied", new_dir)
        os.rename(new_dir, VENDOR_LIB)
    except OSError as exc:
        reason = _exc_text(exc)
        if moved and not os.path.isdir(VENDOR_LIB):
            try:
                os.rename(old, VENDOR_LIB)
            except OSError as exc2:
                reason += ("; putting the previous folder back also failed (%s)"
                           % _exc_text(exc2))
        return reason
    notes.append("swapped in " + os.path.basename(new_dir))
    return None


def _housekeep(notes):
    """With the repair lock held: if the live vendor folder is missing,
    restore it from a finished install (or the folder it replaced); remove
    abandoned unfinished installs at once (only the lock holder installs);
    remove replaced folders once OLD_GRACE_S has passed."""
    import shutil
    news, olds = _swap_entries()
    if not os.path.isdir(VENDOR_LIB):
        done_news = [n for n in news if _is_complete(n)]
        source = done_news[-1] if done_news else (olds[-1] if olds else None)
        if source:
            try:
                os.rename(os.path.join(VENDOR_ROOT, source), VENDOR_LIB)
                notes.append("restored the vendor folder from " + source)
            except OSError as exc:
                notes.append("could not restore %s: %s" % (source, _exc_text(exc)))
    news, olds = _swap_entries()
    now = time.time()
    for n in news:
        if not _is_complete(n):
            shutil.rmtree(os.path.join(VENDOR_ROOT, n), ignore_errors=True)
    for n in olds:
        m = re.search(r"\.old-(\d+)-\d+$", n)
        if m is None or now - int(m.group(1)) > OLD_GRACE_S:
            shutil.rmtree(os.path.join(VENDOR_ROOT, n), ignore_errors=True)


def _install_vendor(notes, pump):
    """pip into a fresh folder, VERIFY it (the same API check a merge relies
    on), mark it complete, then swap it in. Never pip on top of the live
    folder, and never swap in an install that fails the check: a broken new
    release can therefore never replace a working one. Known-good versions
    are tried first, the newest only if those cannot work on this Python.
    Returns None on success, else (kind, message)."""
    import shutil
    failures = []
    for n, (label, packages) in enumerate(PACKAGE_SETS):
        new = _stamp(VENDOR_LIB + ".new-")
        # One log per set, so a message about the first set never points at
        # a log the second set has overwritten.
        log_path = PIP_LOG if n == 0 else PIP_LOG[:-len(".pip.log")] + \
            ".pip-%s.log" % label
        failure = _run_pip(new, notes, pump, packages, log_path)
        if failure is None:
            err = _canary(new)
            if err is None:
                with contextlib.suppress(OSError):
                    open(os.path.join(new, ".complete"), "w").close()
                reason = _swap_in(new, notes)
                if reason:
                    return "swap", (
                        "the components were downloaded but could not be "
                        "moved into place (%s) -- usually antivirus software "
                        "still scanning the new files. Nothing is lost: the "
                        "next merge finishes this step by itself, so just "
                        "retry in a minute." % reason)
                notes.append("installed the %s package versions" % label)
                return None
            if err[0] == "env":
                failure = ("env", "the new components could not be checked: %s"
                           % err[1])
            elif err[0] == "timeout":
                failure = ("timeout", "the check of the new components did "
                           "not finish within %ds -- the computer may be very "
                           "busy. Fix: retry the merge in a few minutes."
                           % CANARY_TIMEOUT_S)
            else:
                failure = ("check", err[1])
        shutil.rmtree(new, ignore_errors=True)
        notes.append("%s package versions failed: %s" % (label, failure[1]))
        if failure[0] in _NOT_FIXED_BY_NEWER:
            return failure
        failures.append((label, failure))
    first_kind = failures[0][1][0]
    if (any(kind == "check" for _label, (kind, _msg) in failures)
            and first_kind in ("check", "pin")):
        # The known-good versions cannot work here, and what does install
        # misbehaves: a compatibility break in a release, which no pip
        # command can fix. Say what each set did (causes only, no fixes).
        parts = []
        for label, (kind, msg) in failures:
            if kind == "check":
                parts.append("the %s versions install but fail the check this "
                             "tool relies on (%s)" % (label, msg))
            elif kind == "pin":
                parts.append("the %s versions are not available (%s)"
                             % (label, _cause_only(msg)))
            else:
                parts.append("the %s versions could not be installed (%s)"
                             % (label, _cause_only(msg)))
        return "check", (
            "for Python %s, %s. A release has broken compatibility, which no "
            "pip command can fix. If another Python 3 on this computer "
            "already works with this tool, it is used automatically; "
            "otherwise this needs a fixed release of the component named "
            "above. Retried automatically every 12 hours."
            % (PY_VER, "; ".join(parts)))
    if first_kind not in ("check", "pin"):
        # The known-good versions failed for a reason of their own (a
        # corrupt download, a crash): that is the one worth reporting.
        return failures[0][1]
    return failures[-1][1]


def _ensure_dependencies(original_args, use_cache=False):
    """Make pywin32/docx2pdf/pypdf importable in the CURRENT interpreter --
    whichever one launcher.js chose. A child process checks them; if they
    are missing or broken for this Python, they are installed into the
    version-keyed vendor folder and checked again; only then are they
    imported here. Returns (ok, one-line detail, from_cache). Every step is
    logged to BOOT_LOG (overwritten per run) so windowless runs leave a
    trace."""
    notes = ["exe=%s" % sys.executable,
             "version=%s" % sys.version.split()[0],
             "args=%r" % (original_args,),
             "vendor=%s" % VENDOR_LIB,
             "flags: no_user_site=%s isolated=%s ignore_environment=%s" % (
                 sys.flags.no_user_site, sys.flags.isolated,
                 sys.flags.ignore_environment)]

    def write_log():
        with contextlib.suppress(OSError):
            with open(BOOT_LOG, "w", encoding="utf-8") as fh:
                fh.write("\n".join(notes))

    def done(ok, detail, cached=False):
        notes.append(("OK: " if ok else "FAIL: ") + detail)
        write_log()
        return ok, detail, cached

    def load_here(how):
        # The child proved the dependencies load; now load them here.
        if os.path.isdir(VENDOR_LIB):
            _add_vendor_first()
        _refresh_imports()
        err = _deps_error()
        if err is not None and err[0] == "env":
            return done(False, "the Word/PDF components could not be checked: "
                        "%s." % err[1])
        if err is not None:
            return done(False, "the Word/PDF components load in a fresh "
                        "process but not in this one (%s). Manual fix: %s"
                        % (err[1], _manual_fix_cmd()))
        return done(True, "%s (%s)" % (how, _dep_source()))

    if sys.version_info < MIN_PY:
        return done(False, "Python %s is too old for this tool (needs "
                    "%d.%d+). Fix: install a current Python 3 and retry." % (
                        sys.version.split()[0], MIN_PY[0], MIN_PY[1]))
    hook = os.environ.get("MERGE_PDF_TEST_DEFER_MATCH")  # test hook
    if hook and hook.lower() in sys.executable.lower():
        return done(False, "simulated: no pywin32 build for this Python "
                    "(test hook)")

    err = _canary()
    if err is None:
        _clear_failure()  # whatever failed before has been fixed since
        return load_here("deps OK")
    err_kind, err = err
    notes.append("canary failed (%s): %s" % (err_kind, err))
    if err_kind == "env":
        # The check itself could not run; reinstalling would not help. (A
        # "timeout" is treated as broken instead: a repair is safe, because
        # a new install is verified before it replaces anything.)
        return done(False, "the Word/PDF components could not be checked: %s."
                    % err)

    # A finished but not yet swapped-in install outranks any remembered
    # failure: the repair below adopts it without pip.
    news, _olds = _swap_entries()
    if use_cache and not any(_is_complete(n) for n in news):
        cached = _cached_failure()
        if cached:
            when = time.strftime("%H:%M", time.localtime(cached["time"]))
            return done(False, "The Word/PDF components for Python %s are "
                        "missing and the last automatic install (at %s) "
                        "failed: %s" % (PY_VER, when, cached["message"]),
                        cached=True)

    notes.append("self-repair for Python %s" % PY_VER)
    notice = _Notice("Setting up the Word/PDF components for Python %s\n"
                     "(first use of this Python, or a repair)...\n\n"
                     "This can take a minute or two; the merge then "
                     "continues by itself." % PY_VER)
    failure = None
    how = "deps installed during this run"
    try:
        with _repair_lock(notes, notice.pump):
            _housekeep(notes)
            if _canary() is None:
                how = "deps OK, restored or installed by another run"
            else:
                adopted = False
                news, _olds = _swap_entries()
                done_news = [n for n in news if _is_complete(n)]
                if done_news:  # an install that downloaded but never swapped
                    if (_swap_in(os.path.join(VENDOR_ROOT, done_news[-1]),
                                 notes) is None and _canary() is None):
                        how = "deps OK, finished an interrupted install"
                        adopted = True
                if not adopted:
                    failure = _install_vendor(notes, notice.pump)
    except _LockTimeout:
        failure = ("busy", "another merge has been installing them for over "
                   "%d minutes and has not finished. Fix: wait until it shows "
                   "its result, then retry." % (LOCK_WAIT_S // 60))
    except Exception as exc:  # noqa: BLE001
        failure = ("other", "the automatic install failed (%s). Manual fix: %s"
                   % (_exc_text(exc), _manual_fix_cmd()))
    finally:
        notice.close()
    if failure:
        kind, message = failure
        if kind in ("swap", "busy", "env", "timeout"):
            # Not a verdict on this Python: the next run must try again, and
            # an older remembered failure is out of date.
            _clear_failure()
        else:
            _store_failure(kind, message)
        return done(False, "The Word/PDF components for Python %s are missing "
                    "(%s) and could not be installed automatically: %s"
                    % (PY_VER, err, message))
    _clear_failure()
    err = _canary()
    if err is not None and err[0] in ("env", "timeout"):
        return done(False, "the Word/PDF components were installed, but the "
                    "final check could not run: %s." % err[1])
    if err is not None:
        return done(False, "the Word/PDF components were installed but still "
                    "do not load (%s). Manual fix: %s"
                    % (err[1], _manual_fix_cmd()))
    return load_here(how)


def _word_registered():
    try:
        import winreg
        winreg.CloseKey(
            winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application"))
        return True
    except OSError:
        return False


def _folder_protection_on():
    """Is Windows's ransomware protection (Controlled folder access) set to
    block? Its other settings only log, or guard the disk's boot area."""
    import winreg
    for vendor in (r"SOFTWARE\Policies\Microsoft", r"SOFTWARE\Microsoft"):
        try:
            with winreg.OpenKey(
                    winreg.HKEY_LOCAL_MACHINE,
                    vendor + r"\Windows Defender\Windows Defender Exploit Guard"
                             r"\Controlled Folder Access",
                    0, winreg.KEY_READ | winreg.KEY_WOW64_64KEY) as key:
                return winreg.QueryValueEx(
                    key, "EnableControlledFolderAccess")[0] == 1
        except OSError:
            continue
    return False


def _blocked_save(exc, path):
    """The cause and fix if Windows's ransomware protection is what stopped
    `path` from being created, else None. Windows reports that block as "No
    such file", which makes no sense for a new file in a folder that exists.
    (A path of 260+ characters can fail the same way for its length.)"""
    if not (isinstance(exc, FileNotFoundError) and exc.filename == path
            and os.path.isdir(os.path.dirname(path)) and len(path) < 260
            and _folder_protection_on()):
        return None
    return ("Windows's ransomware protection (Controlled folder access) blocked "
            "this tool from saving in:\n%s\n\nFix: open Windows Security > Virus "
            "& threat protection > Manage ransomware protection > Allow an app "
            "through Controlled folder access > Add an allowed app > Recently "
            "blocked apps, and pick:\n%s\n\nThen retry. (A Python upgrade can "
            "bring this back: Windows allows each Python separately.)"
            % (os.path.dirname(path), sys.executable))


def _documents_folder():
    """Your Documents folder, wherever Windows or OneDrive has put it."""
    if os.environ.get("MERGE_PDF_DOCUMENTS"):  # test hook
        return os.environ["MERGE_PDF_DOCUMENTS"]
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r"Software\Microsoft\Windows\CurrentVersion"
                            r"\Explorer\User Shell Folders") as key:
            return os.path.expandvars(winreg.QueryValueEx(key, "Personal")[0])
    except OSError:
        return ""


def _documents_check():
    """Create and remove a small file in Documents. Returns (problem, note):
    the problem or None, and what to say about it in an OK line."""
    folder = _documents_folder()
    if not os.path.isdir(folder):
        return None, "no Documents folder found, so saving there was not checked"
    path = os.path.join(folder, "~pdf_merge_save_test_%d.tmp" % os.getpid())
    try:
        with open(path, "wb") as fh:
            fh.write(b"test")
    except OSError as exc:
        return (_blocked_save(exc, path)
                or "a test file could not be saved in %s (%s). Fix: make sure "
                   "the disk has free space and OneDrive is running, then retry."
                   % (folder, _exc_text(exc))), ""
    finally:
        with contextlib.suppress(OSError):
            os.remove(path)
    return None, "saving to Documents works"


def _self_test():
    """A real miniature merge: a generated .docx (a line of text and a
    hyperlink, like a resume) goes through Word (convert_docx_batch, exactly
    as a click does) and is merged with pypdf. On success, Word's PDF is
    saved as WORD_SAMPLE for the component check. Returns None, or
    (part, reason) with part "Word", "pypdf" or "env" -- each needs a
    different fix."""
    import shutil
    import zipfile
    w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    work = None
    try:
        work = tempfile.mkdtemp(prefix="pdf_merge_selftest_")
        docx = os.path.join(work, "selftest.docx")
        with zipfile.ZipFile(docx, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("[Content_Types].xml",
                       '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                       '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                       '<Default Extension="xml" ContentType="application/xml"/>'
                       '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
            z.writestr("_rels/.rels",
                       '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                       '<Relationship Id="rId1" Type="%s/officeDocument" Target="word/document.xml"/></Relationships>' % r)
            z.writestr("word/_rels/document.xml.rels",
                       '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                       '<Relationship Id="rIdLink" Type="%s/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>' % r)
            z.writestr("word/document.xml",
                       '<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="%s" xmlns:r="%s"><w:body><w:p>'
                       '<w:r><w:t xml:space="preserve">%s </w:t></w:r>'
                       '<w:hyperlink r:id="rIdLink"><w:r><w:t>example.com</w:t></w:r></w:hyperlink>'
                       '</w:p></w:body></w:document>' % (w, r, WORD_SAMPLE_TEXT))
        conv = os.path.join(work, "conv", "00.pdf")
        os.makedirs(os.path.dirname(conv))
    except OSError as exc:
        if work:
            shutil.rmtree(work, ignore_errors=True)
        return "env", ("could not create test files in the temp folder %s (%s)"
                       % (tempfile.gettempdir(), _exc_text(exc)))
    try:
        try:
            convert_docx_batch([(docx, conv)], timeout=120)
        except Exception as exc:  # noqa: BLE001
            return "Word", _exc_text(exc)
        try:
            from pypdf import PdfReader, PdfWriter
            writer = PdfWriter()
            writer.append(conv)
            out = os.path.join(work, "merged.pdf")
            with open(out, "wb") as fh:
                writer.write(fh)
            writer.close()
            pages = PdfReader(out).pages
            if (len(pages) != 1
                    or WORD_SAMPLE_TEXT not in (pages[0].extract_text() or "")):
                return "pypdf", "the merged test page came out wrong"
        except OSError as exc:
            return "env", "could not write the test merge (%s)" % _exc_text(exc)
        except Exception as exc:  # noqa: BLE001
            return "pypdf", _exc_text(exc)
        _save_word_sample(conv)
        return None
    finally:
        shutil.rmtree(work, ignore_errors=True)


def _health_verdict():
    try:
        load_name()  # a click would stop here, so the verdict must too
    except ConfigError as exc:
        return False, "FAIL: %s" % _one_line(exc)
    ok, detail, _cached = _ensure_dependencies(sys.argv[1:], use_cache=False)
    pyline = "Python %s at %s" % (sys.version.split()[0], sys.executable)
    if not ok:
        _defer("%s: %s" % (pyline, detail), False)
        return False, "FAIL: %s; %s" % (pyline, detail)
    if not _word_registered():
        return False, ("FAIL: %s; %s; but Microsoft Word is not COM-registered "
                       "-- repair Office to convert .docx." % (pyline, detail))
    problem, saving = _documents_check()
    if problem:
        return False, "FAIL: %s; %s; but %s" % (pyline, detail, _one_line(problem))
    detail += "; " + saving
    if os.environ.get("MERGE_PDF_HEALTH_QUICK") == "1":
        return True, ("OK: %s; %s; Word COM registered (quick check, no test "
                      "merge)." % (pyline, detail))
    problem = _self_test()
    if problem is None:
        return True, ("OK: %s; %s; a test document went through Word and pypdf "
                      "correctly. A merge would work." % (pyline, detail))
    part, reason = problem
    if part == "Word":
        return False, ("FAIL: %s; %s; but Word could not convert a test "
                       "document (%s). Close any open Word dialog and retry; if "
                       "it persists, repair Office." % (pyline, detail, reason))
    if part == "env":
        return False, ("FAIL: %s; %s; but the test merge could not run: %s. "
                       "Fix: free some disk space, or make sure the temp "
                       "folder exists and is writable, then retry."
                       % (pyline, detail, reason))
    return False, ("FAIL: %s; %s; Word converted a test document, but pypdf %s "
                   "could not merge Word's PDF (%s). This is a pypdf "
                   "compatibility problem, not Word: if another Python 3 on "
                   "this computer already works with this tool it is used "
                   "automatically; otherwise this needs a fixed pypdf release."
                   % (pyline, detail, _pypdf_version(), reason))


def _health(out_path):
    """One line: would a merge work right now? Runs the SAME bootstrap a real
    merge runs (installing if needed, which can take a minute) but never
    trusts a remembered failure, then tries saving in Documents, then -- unless
    MERGE_PDF_HEALTH_QUICK=1 (tests) -- a real miniature merge through Word.
    Exit 0 = healthy. Never ends without a verdict line: an unexpected error
    becomes a FAIL line."""
    try:
        ok, line = _health_verdict()
    except Exception as exc:  # noqa: BLE001
        ok, line = False, ("FAIL: the health check itself failed: %s. Startup "
                           "log: %s" % (_exc_text(exc), BOOT_LOG))
    if out_path:
        with contextlib.suppress(OSError):
            with open(out_path, "w", encoding="utf-8") as fh:
                fh.write(line + "\n")
    print(line)
    _exit(0 if ok else 1)


# --------------------------------------------------------------------------
# Conversion and merge
# --------------------------------------------------------------------------

def _winword_pids():
    """The ids of the running WINWORD.EXE processes. None, not an empty set,
    if Windows could not say."""
    import subprocess
    try:
        listed = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"],
            capture_output=True, text=True, timeout=15,
            creationflags=subprocess.CREATE_NO_WINDOW)
    except Exception:
        return None
    if listed.returncode != 0:
        return None
    pids = set()
    for line in listed.stdout.splitlines():
        parts = line.split('","')
        if len(parts) > 1 and parts[0].strip('"').upper() == "WINWORD.EXE":
            try:
                pids.add(int(parts[1]))
            except ValueError:
                pass
    return pids


def _pids_showing_word():
    """The ids of the processes with a Word window on screen or minimized.
    None, not an empty set, if Windows could not say."""
    import ctypes
    from ctypes import wintypes
    pids = set()
    try:
        user32 = ctypes.WinDLL("user32")
        callback = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        user32.EnumWindows.argtypes = [callback, wintypes.LPARAM]
        user32.IsWindowVisible.argtypes = [wintypes.HWND]
        user32.GetClassNameW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
        user32.GetWindowThreadProcessId.argtypes = [
            wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]

        def look(window, _):
            name = ctypes.create_unicode_buffer(64)
            user32.GetClassNameW(window, name, 64)
            if name.value == "OpusApp" and user32.IsWindowVisible(window):
                pid = wintypes.DWORD()
                user32.GetWindowThreadProcessId(window, ctypes.byref(pid))
                pids.add(pid.value)
            return True

        if not user32.EnumWindows(callback(look), 0):
            return None
    except Exception:
        return None
    return pids


def _kill_pids(pids):
    import subprocess
    for pid in pids:
        try:
            subprocess.run(["taskkill", "/F", "/PID", str(pid)],
                           capture_output=True, timeout=15,
                           creationflags=subprocess.CREATE_NO_WINDOW)
        except Exception:
            pass


def convert_docx_batch(pairs, timeout):
    """Convert [(src_docx, dst_pdf), ...] in ONE Word session via docx2pdf's
    folder mode. Calling docx2pdf.convert() once per file starts and quits Word
    each time, and a Word automation launch that overlaps the previous
    instance's shutdown can deadlock -- invisibly, since automation Word has no
    window. One session avoids that; the watchdog thread catches a genuinely
    hung Word (modal dialog, lock) instead of hanging this process forever.
    """
    import shutil
    import threading

    src_dir = os.path.dirname(pairs[0][1])
    for src, dst in pairs:
        # Word's batch output name mirrors the input stem, so copy the source
        # to <dst stem>.docx and the converted PDF lands exactly at dst.
        shutil.copy2(src, os.path.splitext(dst)[0] + ".docx")

    words_before = _winword_pids()
    state = {}

    def worker():
        try:
            import pythoncom
            pythoncom.CoInitialize()  # COM init is per-thread
            from docx2pdf import convert
            # docx2pdf connects to a Word that is already running, if Windows
            # offers one, and quits it when done. So first look for that Word,
            # without starting one, and leave it open if it has a window or a
            # document of its own.
            import win32com.client
            try:
                word = win32com.client.GetActiveObject("Word.Application")
            except pythoncom.com_error:
                word = None  # nothing to connect to: docx2pdf starts its own
            in_use = False
            if word is not None:
                try:
                    in_use = bool(word.Visible) or word.Documents.Count > 0
                except Exception:  # noqa: BLE001
                    in_use = True  # busy or can't tell: leave it open
                word = None
            convert(src_dir, src_dir, keep_active=in_use)
            state["ok"] = True
        except BaseException as exc:  # noqa: BLE001 -- reported by main thread
            state["error"] = exc

    t = threading.Thread(target=worker, daemon=True)
    t.start()
    t.join(timeout)

    def culprit():
        for i, (src, dst) in enumerate(pairs):
            if not os.path.isfile(dst) or os.path.getsize(dst) == 0:
                return os.path.basename(src)
        return "unknown file"

    ended = set()
    left_open = set()
    if t.is_alive() or "error" in state:
        # docx2pdf has no finally around its Word session, so a failed or hung
        # conversion leaks an invisible WINWORD.EXE. Kill only instances that
        # appeared during our conversion -- never a Word the user already had.
        # That is not enough: a document the user opens meanwhile lands in the
        # Word we started, so its process id and command line are ours. Never
        # kill a Word that shows a window. One of ours stuck on a password
        # prompt shows one too, and is left for the user to close.
        # If any of this can't be told, kill none: a hidden Word left behind
        # costs less than someone's unsaved work.
        words_now = _winword_pids()
        showing = _pids_showing_word()
        if None not in (words_before, words_now, showing):
            left_open = (words_now - words_before) & showing
            ended = words_now - words_before - showing
            _kill_pids(ended)
    if t.is_alive():
        # os._exit on this path avoids waiting on the stuck COM call
        # during interpreter shutdown.
        raise TimeoutError((
            f"Word did not respond within {timeout}s while converting "
            f"{culprit()}. "
            + ("The stuck Word instance was terminated. " if ended else
               "" if left_open else
               "No Word was closed. If a hidden WINWORD.EXE is left in Task "
               "Manager, save your work in Word, then end it.")
            + ("A Word window was left open in case it holds your work. If "
               "it shows a prompt, answer it, then save your work and close "
               "Word before you retry." if left_open else "")).strip())
    if "error" in state:
        raise RuntimeError(f"Converting {culprit()} failed: "
                           f"{_exc_text(state['error'])}")
    for src, dst in pairs:
        if not os.path.isfile(dst) or os.path.getsize(dst) == 0:
            raise RuntimeError(f"Word reported success but produced no PDF for "
                               f"{os.path.basename(src)}.")


def _unreadable_pdf_message(path, exc):
    """A selected PDF that pypdf cannot read: name the file and give the fix
    that works for any such PDF -- re-printing it as a plain PDF."""
    text = _exc_text(exc)
    low = (type(exc).__name__ + " " + text).lower()
    if "dependencyerror" in low or "cryptography" in low or "aes" in low:
        # AES-restricted (common for certificates and transcripts): it may
        # open without any password in a viewer, but this tool cannot read it.
        why = ("it uses AES encryption (\"restricted\" PDF), which this tool "
               "cannot read -- even if it opens normally in a PDF viewer")
    elif any(k in low for k in ("decrypt", "password", "encrypt")):
        why = "it is password-protected"
    else:
        why = "it is damaged or not a standard PDF"
    return ("Could not read %s -- %s.\n\n(%s)\n\nFix: open it, choose Print, "
            "pick \"Microsoft Print to PDF\", save the copy, and select that "
            "copy instead. If printing is disabled in that PDF, ask whoever "
            "sent it for an unrestricted copy. Nothing was merged."
            % (os.path.basename(path), why, text))


def main(argv, name):
    import shutil
    files = [os.path.abspath(a) for a in argv]
    if not files:
        fail("No files were passed.\n\nSelect the documents in Explorer, then "
             "right-click > Send to > Merge to One PDF.")

    missing = [f for f in files if not os.path.isfile(f)]
    if missing:
        fail("Not found:\n\n" + "\n".join(missing))

    unsupported = [f for f in files
                   if os.path.splitext(f)[1].lower() not in CONVERTIBLE | MERGEABLE]
    if unsupported:
        fail("Unsupported file type (only .docx and .pdf can be merged):\n\n"
             + "\n".join(os.path.basename(f) for f in unsupported)
             + "\n\nSave other formats as .docx or .pdf first.")

    files.sort(key=lambda p: (priority(p, name), os.path.basename(p).lower()))

    company, role = resolve_company_role(files, name)
    out_dir = os.path.dirname(files[0])
    out_path = os.path.join(out_dir, f"{name}_Application_{company}_{role}.pdf")

    clashes = [f for f in files if os.path.normcase(f) == os.path.normcase(out_path)]
    if clashes:
        fail("The selection includes the output file itself:\n\n" + out_path
             + "\n\nDeselect the previously merged PDF and try again.")

    tmp_dir = tempfile.mkdtemp(prefix="pdf_merge_")
    part_path = out_path + ".part"
    try:
        # Convert every .docx up front so a failure aborts before anything is
        # written. A merged PDF missing a document is worse than no PDF.
        merge_list = []   # (pdf to append, the user's file, made by Word?)
        pairs = []
        for i, f in enumerate(files):
            if os.path.splitext(f)[1].lower() in CONVERTIBLE:
                converted = os.path.join(tmp_dir, f"{i:02d}.pdf")
                pairs.append((f, converted))
                merge_list.append((converted, f, True))
            else:
                merge_list.append((f, f, False))
        if pairs:
            try:
                convert_docx_batch(pairs, timeout=60 + 30 * len(pairs))
            except Exception as exc:
                hard = isinstance(exc, TimeoutError)
                if hard:  # os._exit skips the finally below
                    shutil.rmtree(tmp_dir, ignore_errors=True)
                fail(f"Could not convert to PDF.\n\n{exc}\n\n"
                     "Is the file open with unsaved changes, locked, or is "
                     "Word showing a dialog? Nothing was merged.", hard=hard)

        from pypdf import PdfWriter
        writer = PdfWriter()
        try:
            for src, original, from_word in merge_list:
                before = len(writer.pages)
                try:
                    writer.append(src)
                    if len(writer.pages) == before:
                        # pypdf's lenient mode can "repair" a damaged file
                        # into nothing; a document must never vanish quietly.
                        raise ValueError("no pages could be read from it")
                except OSError as exc:
                    if from_word:
                        raise  # our own temp file: reported below
                    fail("Could not open %s (%s).\n\nFix: close it in any "
                         "program that has it open. If it is in OneDrive, make "
                         "sure OneDrive is running, or right-click the file > "
                         "\"Always keep on this device\". Then retry. Nothing "
                         "was merged." % (os.path.basename(original),
                                          _exc_text(exc)))
                except Exception as exc:  # noqa: BLE001
                    if from_word:
                        raise  # Word's own output: a library problem
                    fail(_unreadable_pdf_message(original, exc))
            with open(part_path, "wb") as fh:
                writer.write(fh)
        finally:
            writer.close()
        os.replace(part_path, out_path)
    except SystemExit:
        raise
    except Exception as exc:
        blocked = _blocked_save(exc, part_path)
        if blocked:
            fail("Merge failed -- no output was written.\n\n" + blocked)
        if isinstance(exc, OSError):
            hint = ("If %s is open in a PDF viewer, close it and retry; if "
                    "the disk is full, free some space."
                    % os.path.basename(out_path))
        else:
            hint = (f"Your documents read fine, so this points to the PDF "
                    f"library (pypdf {_pypdf_version()}). Run "
                    "check_merge_health.ps1 to confirm and get the fix.")
        fail(f"Merge failed -- no output was written.\n\n"
             f"{_exc_text(exc)}\n\n{hint}")
    finally:
        with contextlib.suppress(OSError):
            if os.path.exists(part_path):
                os.remove(part_path)
        shutil.rmtree(tmp_dir, ignore_errors=True)

    if NO_UI:
        print("OK: " + out_path)
    elif os.environ.get("MERGE_PDF_NO_OPEN"):  # test hook: don't pop a viewer
        pass
    else:
        try:
            os.startfile(out_path)  # open the result so the order can be eyeballed
        except OSError:
            with contextlib.suppress(Exception):
                messagebox.showinfo(APP_TITLE, "Created:\n\n" + out_path,
                                    parent=_root())


def _run():
    global NO_UI, DEFER_OK
    raw = sys.argv[1:]
    files = []
    health = False
    health_out = None
    args_file = None
    i = 0
    while i < len(raw):
        a = raw[i]
        if a == "--canary":
            _canary_main(raw[i + 1])  # exits
        elif a == "--no-ui":
            NO_UI = True
        elif a == "--defer-ok":
            DEFER_OK = bool(DEFER_OUT)
        elif a == "--health":
            health = True
        elif a == "--health-out" and i + 1 < len(raw):
            health_out = raw[i + 1]
            i += 1
        elif a == "--args-file" and i + 1 < len(raw):
            args_file = raw[i + 1]
            i += 1
        else:
            files.append(a)
        i += 1

    if health:
        NO_UI = True  # health never shows dialogs; it reports a line instead
        _health(health_out)  # exits

    try:
        if args_file:
            # Explorer's selection: never parsed as flags.
            try:
                with open(args_file, encoding="utf-16") as fh:
                    files += [ln.rstrip("\r\n") for ln in fh if ln.strip()]
            except (OSError, UnicodeError) as exc:
                fail("Could not read the list of selected files from the "
                     "launcher (%s). Please try the merge again." % _exc_text(exc))
        try:
            name = load_name()  # before any install: fail fast
        except ConfigError as exc:
            fail(str(exc))
        use_cache = os.environ.get("MERGE_PDF_USE_FAIL_CACHE") == "1"
        ok, detail, cached = _ensure_dependencies(files, use_cache=use_cache)
        if not ok:
            msg = detail + "\n\nStartup log: " + BOOT_LOG
            _defer("Python %s at %s:\n%s" % (PY_VER, sys.executable, msg), cached)
            fail(msg)
        main(files, name)
    except SystemExit:
        raise
    except Exception:
        fail("Unexpected error:\n\n" + traceback.format_exc())


if __name__ == "__main__":
    # sys.exit() calls unwind normally through every cleanup block; only the
    # final exit skips atexit hooks (see _exit), so nothing can hang it.
    try:
        _run()
        exit_code = 0
    except SystemExit as stop:
        exit_code = (stop.code if isinstance(stop.code, int)
                     else 0 if stop.code is None else 1)
    _exit(exit_code)
