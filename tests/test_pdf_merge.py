"""Tests for Merge to One PDF.

Run:  python -B tests\\test_pdf_merge.py

Needs: Windows, Python 3.9+ that doesn't already have docx2pdf installed,
Microsoft Word, and internet (the tool installs its components into a
temporary folder, and some checks run real pip). Takes several minutes.

Everything happens in a temporary folder, on a copy of the tool with a made-up
name in its config.ini. No shortcut is made, nothing is installed, and your own
config.ini is not read. The checks that convert Word files are skipped if Word
is already running.

Python upgrades are simulated WITHOUT touching the real installs, through
the MERGE_PDF_* test hooks; extra "installs" are directory junctions to the
live Python. The launcher always runs as its real bytes under Windows Script
Host -- the same code a Send To click runs. Repairs use tests\\fake_pip.py
(copy mode: fast, offline) except where a check needs real pip.

  Finding interpreters (launcher.js)
   1  none anywhere -> loud, actionable
   2  impostor pythonw.exe on PATH skipped; override naming a .bat ignored
   3  C:\\Python<NN> scan: numeric order; junk names / empty folders harmless
   4  install-manager layout, Python 4 folder, Program Files "-32" names
   5  python_override.txt: plain, UTF-16, UTF-8+BOM, %VARS%, dead entry
   6  stale PYTHONHOME/PYTHONPATH
  Never silent
   7  script dies before any dialog / script file locked (Python's own exit
      code 2) / project path containing %VAR% / error window cannot open
   8  Windows temp folder missing -> own temp folder; both unusable -> told
   9  health script without a shortcut; every PowerShell script parses
  Upgrade scenarios
  10  newest Python cannot load the components -> next one used; none can
      -> every reason shown
  11  remembered install failure: skipped fast, but retried afresh when it is
      the last resort
  Self-repair (pdf_merge.pyw)
  12  stale wrong-version vendor folder -> real pip repair -> real merge
  13  incomplete folder, two merges at once -> one repair, both healthy
  14  orphaned lock file never blocks
  15  swap failure rolls back, keeps the download, next run finishes it;
      missing live folder restored; old leftovers cleaned
  16  pip failures (real and from transcripts) -> the true cause and a fix that
      can work, naming python.exe, never pythonw.exe
  Dependency releases
  20  a pypdf whose API changed is detected; known-good versions are tried
      first and the newest only if needed; an install that fails the check
      never replaces anything
  21  warnings never replace pip's real error; a reachable index without the
      known-good versions falls through to the newest; pip's
      require-virtualenv / user settings cannot block the install; a finished
      install outranks a remembered failure; working components clear it;
      the launcher runs whatever the .js association; a Python slow to exit
      is still accepted, and one whose exit hangs cannot stall a merge
  22  pip 26 output captured verbatim: download-stage "error: connection-failed
      / connection-timeout / ssl-verification-failed", Windows-trust
      certificate rejections, pywin32's page dropped, Requires-Python
      exclusions, PyPI plus an extra index
  25  causes named precisely
  Inputs and output
  23  selected PDFs that cannot be read (password, damaged, no pages) are
      named with the Print-to-PDF fix -- never silently dropped
  24  a real test merge through Word; the component check merges Word's own
      PDF; a damaged copy of it is ignored
  26  ordering rules
  17  file names with % & ( ) and spaces     18  wscript launcher.js
  27  Word files and PDFs in one merge       28  a Word already running is
      left open
  30  the name setting in config.ini
  31  no partial output; an earlier merged file survives a failed run
  32  after a failed conversion, only a Word that appeared during it and shows
      no window is ended, and none if Windows could not list them
  33  a save blocked by Windows's ransomware protection (simulated): the merge
      and the health check name it and the fix; other save errors keep their
      own message
"""
import atexit
import contextlib
import glob
import hashlib
import json
import os
import runpy
import shutil
import site
import subprocess
import sys
import sysconfig
import tempfile
import time
import winreg
import zipfile
import importlib.util
import _winapi

PROJECT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FAKE_PIP = os.path.join(PROJECT, "tests", "fake_pip.py")
SYS32 = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32")
CSCRIPT = os.path.join(SYS32, "cscript.exe")
WSCRIPT = os.path.join(SYS32, "wscript.exe")
PYDIR = os.path.dirname(os.path.abspath(sys.executable))
PY_VER = "%d.%d" % sys.version_info[:2]
LIB_NAME = "lib-%s-%d%s" % (
    PY_VER, 64 if sys.maxsize > 2 ** 32 else 32,
    "t" if sysconfig.get_config_var("Py_GIL_DISABLED") else "")
NAME = "Sample_Alex"      # made up
ROLE = "Line Cook"        # made up
EXIT_REPORTED = 19792
FAKE = sys.executable + "|" + FAKE_PIP


def cannot_run(why):
    print("Cannot run: " + why)
    sys.exit(2)


def winword_pids():
    out = subprocess.run(
        ["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"],
        capture_output=True, text=True, timeout=30).stdout
    return {line.split('","')[1] for line in out.splitlines()
            if line.upper().startswith('"WINWORD.EXE"')}


if os.name != "nt":
    cannot_run("this tool is for Windows.")
if importlib.util.find_spec("docx2pdf") is not None:
    cannot_run("this Python already has docx2pdf installed, which would hide "
               "the faults these tests plant. Use a Python without it.")
try:
    winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Word.Application"))
except OSError:
    cannot_run("Microsoft Word is not installed.")

TMP = tempfile.mkdtemp(prefix="pdf_merge_test_")
failures = []
skipped = []
passed = []
junctions = []


def cleanup():
    # Unlink junctions first so nothing real is ever traversed.
    for link in junctions:
        with contextlib.suppress(OSError):
            os.rmdir(link)
    shutil.rmtree(TMP, ignore_errors=True)


atexit.register(cleanup)


def check(name, cond, detail=""):
    print("[%s] %s%s" % ("PASS" if cond else "FAIL", name,
                         ("  -- " + " ".join(str(detail).split())[:600])
                         if detail and not cond else ""), flush=True)
    (passed if cond else failures).append(name)


def skip(name, why):
    print("[SKIP] %s  -- %s" % (name, why), flush=True)
    skipped.append(name)


def newdir(*parts):
    path = os.path.join(TMP, *parts)
    os.makedirs(path, exist_ok=True)
    return path


def junction(target, *parts):
    link = os.path.join(TMP, *parts)
    os.makedirs(os.path.dirname(link), exist_ok=True)
    _winapi.CreateJunction(target, link)
    junctions.append(link)
    return link


def write_config(folder, name, encoding="utf-8"):
    with open(os.path.join(folder, "config.ini"), "w", encoding=encoding) as fh:
        fh.write("[naming]\nname = %s\n" % name)


def copy_project(dirname, name=NAME):
    """A copy of the tool with its own config.ini (none if name is None)."""
    d = newdir(dirname)
    for f in ("launcher.js", "pdf_merge.pyw", "check_merge_health.ps1",
              "config.example.ini"):
        shutil.copy2(os.path.join(PROJECT, f), d)
    if name is not None:
        write_config(d, name)
    return d


APP = copy_project("app")
LAUNCHER = os.path.join(APP, "launcher.js")
SCRIPT = os.path.join(APP, "pdf_merge.pyw")
HEALTH_PS1 = os.path.join(APP, "check_merge_health.ps1")
SHARED = newdir("shared_vendor")
BASE = {"MERGE_PDF_VENDOR_ROOT": SHARED}
DEPS = os.path.join(SHARED, LIB_NAME)
# pip settings the person running the tests may want to keep.
KEPT_PIP = ("PIP_CACHE_DIR", "PIP_ONLY_BINARY")


def clean_env(extra=None):
    env = {k: v for k, v in os.environ.items()
           if not k.startswith("MERGE_PDF_")
           and not (k.upper().startswith("PIP_") and k.upper() not in KEPT_PIP)
           and k not in ("FAKE_PIP_MODE", "FAKE_PIP_SOURCE", "FAKE_PIP_CALLS",
                         "PYTHONHOME", "PYTHONPATH")}
    # Health checks skip the real Word test merge unless a check asks for it
    # (24a does): the suite runs dozens of them.
    env["MERGE_PDF_HEALTH_QUICK"] = "1"
    # ...and try saving here, never in your own Documents folder.
    env["MERGE_PDF_DOCUMENTS"] = TMP
    # Never the real %LOCALAPPDATA% folder, even where a check names none.
    env["MERGE_PDF_VENDOR_ROOT"] = SHARED
    if extra:
        env.update(extra)
    return env


def run(cmd, extra=None, timeout=300):
    try:
        p = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout,
                           encoding="utf-8", errors="replace",
                           env=clean_env(extra))
    except subprocess.TimeoutExpired as exc:
        return -999, "TIMEOUT after %ss: %s" % (timeout, exc)
    return p.returncode, (p.stdout or "") + (p.stderr or "")


def tool(files, extra=None, app=None, timeout=600):
    """The script as a click runs it, printing instead of showing dialogs."""
    script = os.path.join(app, "pdf_merge.pyw") if app else SCRIPT
    return run([sys.executable, "-s", script, "--no-ui"] + list(files),
               extra, timeout)


def health(extra, launcher=LAUNCHER, timeout=900):
    return run([CSCRIPT, "//nologo", "//E:jscript", launcher, "--health"], extra, timeout)


def has_ok(out):
    return any(ln.startswith("OK:") for ln in out.splitlines())


# A one-page PDF holding one line of marker text (needs no packages).
def make_pdf(path, marker):
    stream = ("BT /F1 14 Tf 20 70 Td (%s) Tj ET" % marker).encode("latin-1")
    objs = [b"<< /Type /Catalog /Pages 2 0 R >>",
            b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 144] "
            b"/Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>",
            b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            b"<< /Length %d >>\nstream\n" % len(stream) + stream + b"\nendstream"]
    out = bytearray(b"%PDF-1.4\n")
    offsets = []
    for number, body in enumerate(objs, 1):
        offsets.append(len(out))
        out += b"%d 0 obj\n" % number + body + b"\nendobj\n"
    xref = len(out)
    out += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objs) + 1)
    for offset in offsets:
        out += b"%010d 00000 n \n" % offset
    out += (b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n"
            % (len(objs) + 1, xref))
    with open(path, "wb") as fh:
        fh.write(out)


# Minimal but valid .docx, one paragraph of marker text (needs no packages).
def make_docx(path, marker):
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
          '</Types>')
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            '</Relationships>')
    doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
           '<w:body><w:p><w:r><w:t>%s</w:t></w:r></w:p></w:body></w:document>' % marker)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", rels)
        z.writestr("word/document.xml", doc)


def fixtures(dirname, company, name=NAME, ext=".pdf"):
    """(resume, cover letter, the merged file they should produce)."""
    d = newdir(dirname)

    def path(kind):
        return os.path.join(d, "%s_%s_%s_%s%s" % (name, kind, company, ROLE, ext))

    maker = make_docx if ext == ".docx" else make_pdf
    maker(path("Resume"), "RESUME MARKER")
    maker(path("Cover_Letter"), "COVER MARKER")
    return (path("Resume"), path("Cover_Letter"),
            os.path.join(d, "%s_Application_%s_%s.pdf" % (name, company, ROLE)))


def pages_are(pdf, *markers):
    """(True if the PDF's pages hold these markers in this order, page texts)"""
    if not os.path.isfile(pdf):
        return False, "no file"
    sys.path.insert(0, DEPS)
    try:
        from pypdf import PdfReader
        texts = [p.extract_text() or "" for p in PdfReader(pdf).pages]
    finally:
        sys.path.remove(DEPS)
    return (len(texts) == len(markers)
            and all(m in t for m, t in zip(markers, texts))), texts


def read_bytes(path):
    with open(path, "rb") as fh:
        return fh.read()


# ---- 0. the components, installed into an empty folder the way the tool does it --
print("Installing the tool's components into a temporary folder...", flush=True)
rc, out = run([sys.executable, "-s", "-c",
               "import runpy, sys; g = runpy.run_path(sys.argv[1], run_name='tool'); "
               "r = g['_install_vendor']([], lambda: None); "
               "print(r or 'installed'); g['_exit'](1 if r else 0)", SCRIPT],
              timeout=1500)
check("0. the known-good components install into an empty folder", rc == 0, out)
if not os.path.isfile(os.path.join(DEPS, "pywin32.pth")):
    cannot_run("the components could not be installed: " + out)

EMPTY = newdir("empty")
GOOD_EXE = os.path.join(PYDIR, "pythonw.exe").lower()
COPY_PIP = {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "copy",
            "FAKE_PIP_SOURCE": DEPS}

# ---- 1. no usable interpreter ------------------------------------------------
rc, out = health(dict(BASE, MERGE_PDF_PATH_OVERRIDE=EMPTY,
                      MERGE_PDF_PYROOT_OVERRIDE=EMPTY), timeout=120)
check("1. no Python anywhere -> loud failure naming the fix",
      rc == 9009 and "No usable Python" in out and "install Python" in out, out)

# ---- 2. impostors -------------------------------------------------------------
shim = newdir("shim")
flag = os.path.join(shim, "bat_ran.flag")
with open(os.path.join(shim, "pythonw.bat"), "w") as fh:
    fh.write('@echo off\r\necho SHIM > "%s"\r\n' % flag)
with open(os.path.join(shim, "pythonw.exe"), "w") as fh:
    fh.write("not actually an executable")
rc, out = health(dict(BASE, MERGE_PDF_PATH_OVERRIDE=shim + ";" + PYDIR,
                      MERGE_PDF_PYROOT_OVERRIDE=EMPTY))
check("2a. impostor pythonw.exe skipped; healthy one later on PATH wins",
      rc == 0 and has_ok(out) and GOOD_EXE in out.lower(), out)
OVR = newdir("vendor_override")
junction(DEPS, "vendor_override", LIB_NAME)
with open(os.path.join(OVR, "python_override.txt"), "w") as fh:
    fh.write(os.path.join(shim, "pythonw.bat") + "\n")
rc, out = health({"MERGE_PDF_VENDOR_ROOT": OVR, "MERGE_PDF_PATH_OVERRIDE": PYDIR,
                  "MERGE_PDF_PYROOT_OVERRIDE": EMPTY})
check("2b. override naming a .bat is refused (noted) and never run",
      rc == 0 and "not an .exe" in out and not os.path.exists(flag), out)

# ---- 3. classic folder scan ------------------------------------------------------
for name in ("Python39", "Python314", "Python315"):
    junction(PYDIR, "pyroot", name)
for junk in ("pythoncore-3.16-64", "pythoncore-", "Python3141592653589", "Python3"):
    newdir("pyroot", junk)
rc, out = health(dict(BASE, MERGE_PDF_PATH_OVERRIDE=EMPTY,
                      MERGE_PDF_PYROOT_OVERRIDE=os.path.join(TMP, "pyroot")))
check("3. scan picks Python315 over 314/39; junk and empty folders harmless",
      rc == 0 and has_ok(out) and "\\pyroot\\python315\\" in out.lower(), out)

# ---- 4. other layouts -------------------------------------------------------------
junction(PYDIR, "pymgr", "pythoncore-3.9-64")
junction(PYDIR, "pymgr", "pythoncore-3.15-64")
rc, out = health(dict(BASE, MERGE_PDF_PATH_OVERRIDE=EMPTY,
                      MERGE_PDF_PYROOT_OVERRIDE=os.path.join(TMP, "pymgr")))
check("4a. install-manager scan picks pythoncore-3.15 over 3.9",
      rc == 0 and "\\pymgr\\pythoncore-3.15-64\\" in out.lower(), out)
junction(PYDIR, "py4", "Python40")
rc, out = health(dict(BASE, MERGE_PDF_PATH_OVERRIDE=EMPTY,
                      MERGE_PDF_PYROOT_OVERRIDE=os.path.join(TMP, "py4")))
check("4b. a Python 4 folder is found", rc == 0 and "\\py4\\python40\\" in out.lower(), out)
junction(PYDIR, "pf", "Python315")
junction(PYDIR, "pf", "Python316-32")
rc, out = health(dict(BASE, MERGE_PDF_PATH_OVERRIDE=EMPTY,
                      MERGE_PDF_PYROOT_OVERRIDE=os.path.join(TMP, "pf")))
check("4c. python.org '-32' folder names are found (newest first)",
      rc == 0 and "\\pf\\python316-32\\" in out.lower(), out)

# ---- 5. python_override.txt ----------------------------------------------------------
ovr_py = junction(PYDIR, "ovr_python")
ovr_exe = os.path.join(ovr_py, "pythonw.exe")
variants = (("5a. override, plain text", ovr_exe, "utf-8", {}),
            ("5b. override saved as UTF-16 (PowerShell 5.1 '>')", ovr_exe, "utf-16", {}),
            ("5c. override saved as UTF-8 with BOM", ovr_exe, "utf-8-sig", {}),
            ("5d. override with a %VAR%", "%MPDF_OVR_DIR%\\pythonw.exe", "utf-8",
             {"MPDF_OVR_DIR": ovr_py}))
for name, line, enc, extra in variants:
    with open(os.path.join(OVR, "python_override.txt"), "w", encoding=enc) as fh:
        fh.write(line + "\n")
    rc, out = health(dict(extra, MERGE_PDF_VENDOR_ROOT=OVR,
                          MERGE_PDF_PATH_OVERRIDE=EMPTY,
                          MERGE_PDF_PYROOT_OVERRIDE=EMPTY))
    check(name, rc == 0 and "\\ovr_python\\pythonw.exe" in out.lower(), out)
with open(os.path.join(OVR, "python_override.txt"), "w") as fh:
    fh.write(os.path.join(TMP, "removed_python", "pythonw.exe") + "\n")
rc, out = health({"MERGE_PDF_VENDOR_ROOT": OVR, "MERGE_PDF_PATH_OVERRIDE": PYDIR,
                  "MERGE_PDF_PYROOT_OVERRIDE": EMPTY})
check("5e. dead override is ignored with a note; resolution falls through",
      rc == 0 and GOOD_EXE in out.lower() and "override.txt ignored" in out, out)

# ---- 6. stale PYTHONHOME --------------------------------------------------------------
gone_py = os.path.join(TMP, "removed_python")
rc, out = health(dict(BASE, PYTHONHOME=gone_py, PYTHONPATH=os.path.join(gone_py, "Lib")))
check("6. stale PYTHONHOME/PYTHONPATH -> still healthy", rc == 0 and has_ok(out), out)

# ---- 7. never silent ---------------------------------------------------------------------
rc, out = run([CSCRIPT, "//nologo", "//E:jscript", LAUNCHER, r"C:\nonexistent\a.docx"],
              dict(BASE, MERGE_PDF_TEST_CRASH="1"), timeout=120)
check("7a. script dies before any dialog -> launcher says so",
      rc == 1 and "stopped unexpectedly" in out, out)
rc, out = health(dict(BASE, MERGE_PDF_TEST_CRASH="1"), timeout=120)
check("7b. same in health mode -> FAIL, non-zero",
      rc != 0 and "FAIL:" in out and "before it could" in out, out)
locked = copy_project("locked project")
handle = _winapi.CreateFile(os.path.join(locked, "pdf_merge.pyw"),
                            0x80000000, 0, 0, 3, 0x80, 0)   # read, NO sharing
try:
    rc, out = run([CSCRIPT, "//nologo", "//E:jscript", os.path.join(locked, "launcher.js"),
                   r"C:\nonexistent\a.docx"], BASE, timeout=120)
finally:
    _winapi.CloseHandle(handle)
check("7c. script file locked (Python's own exit code 2) -> told, not silent",
      rc == 2 and "exit code 2" in out and "could not read the script" in out, out)
pct = copy_project("pct%USERNAME%dir")
rc, out = health(BASE, launcher=os.path.join(pct, "launcher.js"))
check("7d. project folder named with %USERNAME% -> still healthy",
      rc == 0 and has_ok(out), out)
rc, out = run([CSCRIPT, "//nologo", "//E:jscript", LAUNCHER, r"C:\nonexistent\a.docx"],
              dict(BASE, MERGE_PDF_TEST_TK_BROKEN="1"), timeout=120)
check("7e. error window cannot open -> launcher shows the script's message",
      rc == 1 and "Not found" in out and "could not open its own window" in out, out)

# ---- 8. temp folder ----------------------------------------------------------------------
gone = os.path.join(TMP, "no_such_temp")
rc, out = health(dict(BASE, TEMP=gone, TMP=gone))
check("8a. Windows temp folder missing -> own temp folder, still healthy",
      rc == 0 and has_ok(out) and "temp folder" in out, out)
blocker = os.path.join(TMP, "a_file")
open(blocker, "w").close()
rc, out = health({"MERGE_PDF_VENDOR_ROOT": os.path.join(blocker, "sub"),
                  "TEMP": gone, "TMP": gone}, timeout=120)
check("8b. no usable temp folder at all -> says so (not 'no Python')",
      rc == 9011 and "temporary folder" in out and "No usable Python" not in out, out)

# ---- 9. the PowerShell scripts ---------------------------------------------------------------
# APPDATA points at an empty folder, so there is no shortcut to find.
rc, out = run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
               HEALTH_PS1], {"APPDATA": newdir("no_appdata")}, timeout=300)
check("9a. health script without a shortcut -> exit 1, says what to run",
      rc == 1 and "shortcut is missing" in out and "install_sendto_shortcut.ps1" in out, out)
scripts = ("install_sendto_shortcut.ps1", "check_merge_health.ps1")
parse = ("$bad = 0; foreach ($f in @(%s)) { $e = $null; "
         "[void][System.Management.Automation.Language.Parser]::ParseFile($f, [ref]$null, [ref]$e); "
         "if ($e) { $e | Out-Host; $bad = 1 } }; exit $bad"
         % ",".join("'%s'" % os.path.join(PROJECT, s).replace("'", "''")
                    for s in scripts))
rc, out = run(["powershell", "-NoProfile", "-Command", parse], timeout=120)
check("9b. every PowerShell script parses (the installer is not run)", rc == 0, out)

# ---- 10. newest Python cannot load the components -> fall back -------------------------------
junction(PYDIR, "pyroot2", "Python399")
junction(PYDIR, "pyroot2", "Python315")
FB = dict(BASE, MERGE_PDF_PATH_OVERRIDE=EMPTY,
          MERGE_PDF_PYROOT_OVERRIDE=os.path.join(TMP, "pyroot2"))
rc, out = health(dict(FB, MERGE_PDF_TEST_DEFER_MATCH="\\python399\\"))
check("10a. health: newest Python skipped with its reason, next one used",
      rc == 0 and has_ok(out) and "skipped Python" in out
      and "\\pyroot2\\python315\\" in out.lower(), out)
r10, c10, out10 = fixtures("fx_fallback", "FallbackCo")
rc, out = run([CSCRIPT, "//nologo", "//E:jscript", LAUNCHER, "--no-ui", c10, r10],
              dict(FB, MERGE_PDF_TEST_DEFER_MATCH="\\python399\\"), timeout=600)
check("10b. merge: falls back to the working Python and completes",
      rc == 0 and os.path.isfile(out10), out)
rc, out = health(dict(FB, MERGE_PDF_TEST_DEFER_MATCH="\\pyroot2\\"))
check("10c. health: no Python can load them -> FAIL listing every reason",
      rc == 1 and "could load its Word/PDF components" in out
      and out.count("simulated: no pywin32 build") >= 2, out)
rc, out = run([CSCRIPT, "//nologo", "//E:jscript", LAUNCHER, r"C:\nonexistent\a.docx"],
              dict(FB, MERGE_PDF_TEST_DEFER_MATCH="\\pyroot2\\"), timeout=300)
check("10d. merge: same, reported by the launcher", rc == 1
      and "could load its Word/PDF components" in out, out)


# ---- 11. remembered install failure ------------------------------------------------------------
def plant_cache(root, kind, message):
    os.makedirs(root, exist_ok=True)
    with open(os.path.join(root, "install-failure-%s.json" % LIB_NAME[4:]), "w") as fh:
        json.dump({"time": time.time(), "kind": kind, "message": message}, fh)


v11 = newdir("vendor_cache")
plant_cache(v11, "nowheel", "CACHED-MSG-7Q")
r11, _c, o11 = fixtures("fx_cache", "CacheCo")
rc, out = tool([r11], {"MERGE_PDF_VENDOR_ROOT": v11, "MERGE_PDF_USE_FAIL_CACHE": "1",
                       "MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "no-pip"}, timeout=120)
check("11a. remembered failure reused without running pip",
      rc == EXIT_REPORTED and "CACHED-MSG-7Q" in out and "has no pip" not in out, out)
rc, out = tool([r11], {"MERGE_PDF_VENDOR_ROOT": v11, "MERGE_PDF_PIP_CMD": FAKE,
                       "FAKE_PIP_MODE": "no-pip"}, timeout=120)
check("11b. without the cache flag pip runs afresh", "has no pip" in out, out)
v11c = newdir("vendor_cache_last_resort")
plant_cache(v11c, "nowheel", "CACHED-MSG-8R")
r11c, c11c, o11c = fixtures("fx_cache_lr", "LastResortCo")
rc, out = run([CSCRIPT, "//nologo", "//E:jscript", LAUNCHER, "--no-ui", c11c, r11c],
              dict(COPY_PIP, MERGE_PDF_VENDOR_ROOT=v11c, MERGE_PDF_PATH_OVERRIDE=PYDIR,
                   MERGE_PDF_PYROOT_OVERRIDE=EMPTY), timeout=900)
check("11c. last resort: remembered failure retried afresh -> repaired, merged",
      rc == 0 and os.path.isfile(o11c)
      and not glob.glob(os.path.join(v11c, "install-failure-*.json")), out)


# ---- 12. stale vendor folder -> REAL pip repair -> real merge -------------------------------
def stale_lib(root):
    lib = os.path.join(root, LIB_NAME)
    os.makedirs(lib, exist_ok=True)
    with open(os.path.join(lib, "pythoncom.py"), "w") as fh:
        fh.write("raise ImportError('simulated stale DLL from the previous Python')\n")
    return lib


v12 = newdir("vendor_stale")
lib12 = stale_lib(v12)
r12, c12, o12 = fixtures("fx_repair", "RepairCo")
rc, out = tool([r12, c12], {"MERGE_PDF_VENDOR_ROOT": v12}, timeout=1500)
check("12a. stale vendor folder self-repairs (real pip) and the merge succeeds",
      rc == 0 and "OK: " in out and os.path.isfile(o12), out)
dlls = glob.glob(os.path.join(lib12, "pywin32_system32", "pythoncom*.dll"))
check("12b. repaired folder holds this version's pythoncom DLL",
      any(PY_VER.replace(".", "") in os.path.basename(d) for d in dlls), dlls)
check("12c. replaced folder kept as .old-* (grace period); no .new-* left",
      glob.glob(lib12 + ".old-*") and not glob.glob(lib12 + ".new-*"),
      os.listdir(v12))
ok, texts = pages_are(o12, "COVER MARKER", "RESUME MARKER")
check("12d. page order cover letter -> resume", ok, texts)

# ---- 13. incomplete folder, two merges at once -------------------------------------------------
v13 = newdir("vendor_partial")
lib13 = os.path.join(v13, LIB_NAME)
shutil.copytree(DEPS, lib13)
shutil.rmtree(os.path.join(lib13, "tqdm"))   # docx2pdf now cannot import
env13 = clean_env(dict(COPY_PIP, MERGE_PDF_VENDOR_ROOT=v13))
outs = [os.path.join(TMP, "h13_%d.txt" % i) for i in (1, 2)]
procs = [subprocess.Popen([sys.executable, "-s", SCRIPT, "--health",
                           "--health-out", o], env=env13,
                          stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
         for o in outs]
codes = [p.wait(timeout=900) for p in procs]
lines = [open(o, encoding="utf-8").read().strip() if os.path.isfile(o) else ""
         for o in outs]
check("13a. both concurrent runs end healthy",
      codes == [0, 0] and all(ln.startswith("OK:") for ln in lines), lines)
check("13b. exactly one of them performed the install",
      sum("installed during this run" in ln for ln in lines) == 1, lines)
check("13c. the missing package is back", os.path.isdir(os.path.join(lib13, "tqdm")))

# ---- 14. orphaned lock file -----------------------------------------------------------------
v14 = newdir("vendor_lock")
with open(os.path.join(v14, ".repair.lock"), "w") as fh:
    fh.write("999999")
r14, _c, _o = fixtures("fx_lock", "LockCo")
start = time.time()
rc, out = tool([r14], {"MERGE_PDF_VENDOR_ROOT": v14, "MERGE_PDF_PIP_CMD": FAKE,
                       "FAKE_PIP_MODE": "no-pip"}, timeout=120)
check("14. leftover lock file from a dead run does not block",
      rc == EXIT_REPORTED and time.time() - start < 60, out)

# ---- 15. the swap ----------------------------------------------------------------------------
v15 = newdir("vendor_swap")
lib15 = stale_lib(v15)
long_ago = int(time.time()) - 7200
newdir("vendor_swap", "%s.old-%d-1" % (LIB_NAME, long_ago))        # expired
newdir("vendor_swap", "%s.old-%d-2" % (LIB_NAME, int(time.time())))  # in grace
newdir("vendor_swap", "%s.new-%d-3" % (LIB_NAME, long_ago))        # abandoned
rc, out = run([sys.executable, "-s", SCRIPT, "--health"],
              dict(COPY_PIP, MERGE_PDF_VENDOR_ROOT=v15, MERGE_PDF_TEST_SWAP_FAIL="1"),
              timeout=600)
names = os.listdir(v15)
check("15a. swap failure is reported with its real cause",
      rc == 1 and "could not be moved into place" in out and "simulated" in out, out)
check("15b. ...the previous folder was put back",
      os.path.isfile(os.path.join(lib15, "pythoncom.py")), names)
check("15c. ...the finished download is kept for the next run",
      any(n.startswith(LIB_NAME + ".new-") and
          os.path.isfile(os.path.join(v15, n, ".complete")) for n in names), names)
check("15d. ...expired .old and abandoned .new removed; recent .old kept",
      "%s.old-%d-1" % (LIB_NAME, long_ago) not in names
      and "%s.new-%d-3" % (LIB_NAME, long_ago) not in names
      and any(n.endswith("-2") and ".old-" in n for n in names), names)
rc, out = run([sys.executable, "-s", SCRIPT, "--health"],
              {"MERGE_PDF_VENDOR_ROOT": v15, "MERGE_PDF_PIP_CMD": FAKE,
               "FAKE_PIP_MODE": "no-pip"}, timeout=600)
check("15e. next run finishes the interrupted install without pip",
      rc == 0 and "finished an interrupted install" in out, out)
v15f = newdir("vendor_restore")
shutil.copytree(DEPS, os.path.join(v15f, "%s.old-%d-4" % (LIB_NAME, int(time.time()))))
rc, out = run([sys.executable, "-s", SCRIPT, "--health"],
              {"MERGE_PDF_VENDOR_ROOT": v15f, "MERGE_PDF_PIP_CMD": FAKE,
               "FAKE_PIP_MODE": "no-pip"}, timeout=600)
check("15f. live folder missing -> restored from the last one, without pip",
      rc == 0 and "restored" in out and os.path.isdir(os.path.join(v15f, LIB_NAME)), out)

# ---- 16. pip failures --------------------------------------------------------------------------
PYTHONW = os.path.join(PYDIR, "pythonw.exe")


def pip_case(name, extra, needles, banned=()):
    """Runs under pythonw.exe, as a real click does; the message the user
    would see is read from the file the script leaves for the launcher."""
    tag = name[:3].strip(". ")
    r, _c, o = fixtures("fx_" + tag, "PipCo")
    msg_file = os.path.join(TMP, "msg_%s.txt" % tag)
    rc, _ = run([PYTHONW, "-s", SCRIPT, "--no-ui", r],
                dict(extra, MERGE_PDF_VENDOR_ROOT=newdir("vendor_" + tag),
                     MERGE_PDF_MSG_OUT=msg_file), timeout=600)
    out = open(msg_file, encoding="utf-8").read() if os.path.isfile(msg_file) else ""
    good = (rc == EXIT_REPORTED and not os.path.exists(o)
            and all(n in out for n in needles) and not any(b in out for b in banned))
    check(name, good, "rc=%s msg=%s" % (rc, out))


NOT_PYTHONW = ('pythonw.exe" -m',)
pip_case("16a. REAL pip, no pywin32 build for this Python",
         {"PIP_PYTHON_VERSION": "3.99", "PIP_ONLY_BINARY": ":all:"},
         ("has not published a build for Python", "older Python 3"),
         ("could not reach",))
# pip prints its connection warning only when it retries (default: 5 times);
# with retries off, the log cannot show why the index gave nothing.
pip_case("16b. REAL pip, configured index unreachable -> names that index",
         {"PIP_INDEX_URL": "https://pypi.invalid/simple", "PIP_RETRIES": "1",
          "PIP_TIMEOUT": "3"},
         ("could not reach the package index it is set to use", "pypi.invalid"),
         ("pywin32",))
pip_case("16i. REAL pip, unreachable index, retries off -> names both causes",
         {"PIP_INDEX_URL": "https://pypi.invalid/simple", "PIP_RETRIES": "0",
          "PIP_TIMEOUT": "3"},
         ("could not be reached", "pypi.invalid", "check the internet"),
         ("does not offer the required packages. Fix: remove",))
pip_case("16c. no pip -> ensurepip with python.exe",
         {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "no-pip"},
         ("has no pip", "-m ensurepip"), NOT_PYTHONW)
pip_case("16d. pip crash -> traceback's last line + manual command for PowerShell",
         {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "exception"},
         ("PermissionError", "-m pip install --target", LIB_NAME, "PowerShell",
          '& "', "PIP_REQUIRE_VIRTUALENV=0"), NOT_PYTHONW + ("..",))
pip_case("16e. certificate failure -> HTTPS interception, not 'offline'",
         {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "ssl"},
         ("secure connection",), ("could not reach",))
pip_case("16f. one retried timeout, then no pywin32 build -> the real cause",
         {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "timeout-then-nowheel"},
         ("has not published a build",), ("could not reach",))
pip_case("16g. disk full -> free space",
         {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "disk-full"},
         ("disk is full",), ("Manual fix",))
pip_case("16h. custom index lacking pywin32 -> names the index",
         {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "custom-index"},
         ("mirror.corp.example", "has no pywin32 build"), ("has not published",))


# ---- 20. dependency releases that change their API ----------------------------------------------
def stub_pypdf(lib):
    with open(os.path.join(lib, "pypdf", "__init__.py"), "w") as fh:
        fh.write("__version__ = '99.0'\nclass PdfWriter:\n    pass\n"
                 "class PdfReader:\n    pass\n")


v20 = newdir("vendor_api")
stub_pypdf(shutil.copytree(DEPS, os.path.join(v20, LIB_NAME)))
rc, out = run([sys.executable, "-s", SCRIPT, "--health"],
              {"MERGE_PDF_VENDOR_ROOT": v20, "MERGE_PDF_PIP_CMD": FAKE,
               "FAKE_PIP_MODE": "no-pip"}, timeout=300)
check("20a. installed pypdf with a changed API is detected (not left to fail mid-merge)",
      rc == 1 and "cannot merge PDFs the way this tool does" in out, out)
calls = os.path.join(TMP, "pip_calls_b.txt")
v20b = newdir("vendor_pinned_broken")
stale_lib(v20b)
rc, out = run([sys.executable, "-s", SCRIPT, "--health"],
              dict(COPY_PIP, MERGE_PDF_VENDOR_ROOT=v20b,
                   FAKE_PIP_MODE="copy-pinned-broken", FAKE_PIP_CALLS=calls), timeout=600)
call_lines = open(calls, encoding="utf-8").read().splitlines() if os.path.isfile(calls) else []
check("20b. known-good versions tried first; if they fail the check, newest used",
      rc == 0 and has_ok(out) and len(call_lines) == 2
      and "pypdf>=6,<8" in call_lines[0] and "pypdf>=6,<8" not in call_lines[1],
      [out] + call_lines)
v20c = newdir("vendor_all_broken")
lib20c = stale_lib(v20c)
rc, out = run([sys.executable, "-s", SCRIPT, "--health"],
              dict(COPY_PIP, MERGE_PDF_VENDOR_ROOT=v20c,
                   FAKE_PIP_MODE="copy-api-broken"), timeout=600)
check("20c. an install that fails the check is never swapped in; told why",
      rc == 1 and "fail the check this tool relies on" in out
      and "already works with this tool" in out and "pip install" not in out
      and os.path.isfile(os.path.join(lib20c, "pythoncom.py"))
      and not glob.glob(lib20c + ".new-*"), [out] + os.listdir(v20c))

# ---- 21. causes, fixes and robustness ----------------------------------------------------------
pip_case("21a. retried TLS/proxy WARNINGs never replace the real error",
         {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "warnings-then-crash"},
         ("PermissionError", "pythoncom315.dll"), ("certificate", "proxy server"))
calls21 = os.path.join(TMP, "pip_calls_21b.txt")
v21b = newdir("vendor_pin")
stale_lib(v21b)
rc, out = run([sys.executable, "-s", SCRIPT, "--health"],
              dict(COPY_PIP, MERGE_PDF_VENDOR_ROOT=v21b, FAKE_PIP_MODE="pin-then-copy",
                   FAKE_PIP_CALLS=calls21), timeout=600)
n_calls = (len(open(calls21, encoding="utf-8").read().splitlines())
           if os.path.isfile(calls21) else 0)
check("21b. known-good versions unavailable on a reachable index -> newest used",
      rc == 0 and has_ok(out) and n_calls == 2, [out, n_calls])
pip_case("21c. REAL pip with require-virtualenv set -> still installs (here: reaches the network)",
         {"PIP_REQUIRE_VIRTUALENV": "1", "PIP_USER": "1",
          "PIP_INDEX_URL": "https://pypi.invalid/simple", "PIP_RETRIES": "1",
          "PIP_TIMEOUT": "3"},
         ("could not reach the package index it is set to use",),
         ("virtualenv", "--user"))
v21d = newdir("vendor_cache_vs_new")
stale_lib(v21d)
plant_cache(v21d, "nowheel", "STALE-CACHE-9X")
done_new = os.path.join(v21d, "%s.new-%d-5" % (LIB_NAME, int(time.time())))
shutil.copytree(DEPS, done_new)
open(os.path.join(done_new, ".complete"), "w").close()
r21d, c21d, o21d = fixtures("fx_cache_vs_new", "ReadyCo")
rc, out = tool([c21d, r21d],
               {"MERGE_PDF_VENDOR_ROOT": v21d, "MERGE_PDF_USE_FAIL_CACHE": "1",
                "MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "no-pip"})
check("21d. a finished install outranks a remembered failure (adopted, merged)",
      rc == 0 and os.path.isfile(o21d) and "STALE-CACHE-9X" not in out
      and not glob.glob(os.path.join(v21d, "install-failure-*.json")), out)
v21e = newdir("vendor_cache_cleared")
junction(DEPS, "vendor_cache_cleared", LIB_NAME)
plant_cache(v21e, "nowheel", "OLD")
rc, out = run([sys.executable, "-s", SCRIPT, "--health"],
              {"MERGE_PDF_VENDOR_ROOT": v21e}, timeout=300)
check("21e. working components clear a remembered failure",
      rc == 0 and not glob.glob(os.path.join(v21e, "install-failure-*.json")), out)
renamed = copy_project("assoc proof")
os.replace(os.path.join(renamed, "launcher.js"), os.path.join(renamed, "launcher.txt"))
rc, out = run([CSCRIPT, "//nologo", "//E:jscript", os.path.join(renamed, "launcher.txt"),
               "--health"], BASE, timeout=300)
check("21f. //E:jscript runs the launcher regardless of the .js file association",
      rc == 0 and has_ok(out), out)
venv = os.path.join(TMP, "venv_slow_exit")
subprocess.run([sys.executable, "-m", "venv", "--without-pip", venv], check=True,
               capture_output=True)
# An add-on that would hang every exit of this Python for 10 minutes.
with open(os.path.join(venv, "Lib", "site-packages", "sitecustomize.py"), "w") as fh:
    fh.write("import atexit, time\natexit.register(time.sleep, 600)\n")
SLOW = dict(BASE, MERGE_PDF_PATH_OVERRIDE=os.path.join(venv, "Scripts"),
            MERGE_PDF_PYROOT_OVERRIDE=EMPTY)
start = time.time()
rc, out = health(SLOW, timeout=300)
check("21g. a Python whose exit hangs is accepted, and health still ends promptly",
      rc == 0 and has_ok(out) and "venv_slow_exit" in out
      and time.time() - start < 150, [out, int(time.time() - start)])
r21h, c21h, o21h = fixtures("fx_slow_exit", "SlowExitCo")
start = time.time()
rc, out = run([CSCRIPT, "//nologo", "//E:jscript", LAUNCHER, "--no-ui", c21h, r21h],
              SLOW, timeout=400)
check("21h. ...and a merge with it completes without waiting on the hung exit",
      rc == 0 and os.path.isfile(o21h) and time.time() - start < 250,
      [out, int(time.time() - start)])

# ---- 22. pip 26 output (captured verbatim) -----------------------------------------------------
pip_case("22a. pip 26 'error: connection-failed' -> network, not 'pip exited 1'",
         {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "pip26-connection-failed"},
         ("could not reach the package index it is set to use",), ("Manual fix",))
pip_case("22b. pip 26 'error: connection-timeout' -> network",
         {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "pip26-connection-timeout"},
         ("could not reach the package index it is set to use",), ("Manual fix",))
pip_case("22c. pip 26 'error: ssl-verification-failed' -> certificate",
         {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "pip26-ssl-files"},
         ("secure connection",), ("could not reach",))
pip_case("22d. Windows-trust certificate rejection of the index -> certificate",
         {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "pip26-ssl-index"},
         ("secure connection",), ("could not reach",))
pip_case("22e. pywin32's page dropped (retry warning) -> network, not 'no build'",
         {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "pip26-pywin32-page-drop"},
         ("could not reach the Python package index",), ("has not published",))
calls22 = os.path.join(TMP, "pip_calls_22f.txt")
pip_case("22f. versions excluded by Requires-Python -> index reachable; newest tried",
         {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "pip26-requires-python",
          "FAKE_PIP_CALLS": calls22},
         ("no version of pypdf that can be installed for Python",),
         ("could not be reached", "connect to the internet"))
check("22f2. ...and both version sets were attempted",
      os.path.isfile(calls22)
      and len(open(calls22, encoding="utf-8").read().splitlines()) == 2)
pip_case("22g. PyPI plus an extra index -> not blamed on a custom index",
         {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "extra-index-nowheel"},
         ("has not published a build",), ("remove the custom index",))

# ---- 25. causes named precisely ----------------------------------------------------------------
pip_case("25a. a TLS connection cut mid-handshake -> network, not 'certificate'",
         {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "pip26-tls-eof"},
         ("could not reach the Python package index",), ("certificate",))
pip_case("25b. pip 26 output without box characters (ASCII console) still parsed",
         {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "pip26-ssl-files-ascii"},
         ("secure connection", "certificate check failed"), ("pip exited",))
pip_case("25c. one recovered retry on pywin32's page does not hide 'no build'",
         {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "recovered-retry-nowheel"},
         ("has not published a build",), ("could not reach",))
pip_case("25d. REAL pip with no-index configured -> says so (not 'connect')",
         {"PIP_NO_INDEX": "1"},
         ("set not to use any package index",), ("connect to the internet",))
pip_case("25e. 'Ignored versions' + a dropped tqdm page -> the dropped page",
         {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "ignored-plus-tqdm-dropped"},
         ("could not reach",), ("no version of",))
pip_case("25f. known-good set crashes, newest fails the check -> the crash, with its fix",
         dict(COPY_PIP, FAKE_PIP_MODE="pinned-crash-newest-broken"),
         ("PermissionError", "Manual fix"), ("no pip command can fix",))
pip_case("25g. known-good not available, newest fails the check -> one coherent verdict",
         dict(COPY_PIP, FAKE_PIP_MODE="pin-then-api-broken"),
         ("are not available", "fail the check this tool relies on",
          "already works with this tool"), ("Manual fix", "pip log"))

# ---- 23. selected PDFs pypdf cannot read --------------------------------------------------------
sys.path.insert(0, DEPS)
from pypdf import PdfWriter
sys.path.remove(DEPS)
fx23 = newdir("fx_bad_inputs")
r23 = os.path.join(fx23, "%s_Resume_BadInCo_%s.pdf" % (NAME, ROLE))
make_pdf(r23, "RESUME MARKER")
out23 = os.path.join(fx23, "%s_Application_BadInCo_%s.pdf" % (NAME, ROLE))
locked_pdf = os.path.join(fx23, "Appendix (locked).pdf")
w = PdfWriter()
w.add_blank_page(width=200, height=200)
w.encrypt(user_password="secret", algorithm="RC4-128")
with open(locked_pdf, "wb") as fh:
    w.write(fh)
broken_pdf = os.path.join(fx23, "Writing Sample (broken).pdf")
with open(broken_pdf, "wb") as fh:
    fh.write(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\nthis file was cut off mid-download\n")
empty_pdf = os.path.join(fx23, "Reference (empty).pdf")
w = PdfWriter()
with open(empty_pdf, "wb") as fh:
    w.write(fh)                      # a valid PDF with no pages at all
for tag, bad, why in (("23a", locked_pdf, "password-protected"),
                      ("23b", broken_pdf, "damaged"),
                      ("23c", empty_pdf, "damaged")):
    rc, out = tool([r23, bad], BASE)
    check("%s. unreadable input (%s) -> names the file and the Print-to-PDF fix" % (tag, why),
          rc == EXIT_REPORTED and os.path.basename(bad) in out and why in out
          and "Microsoft Print to PDF" in out and "PDF library" not in out
          and not os.path.exists(out23), out)

ok_pdf = os.path.join(fx23, "Writing Sample (in use).pdf")
make_pdf(ok_pdf, "SAMPLE MARKER")
held = _winapi.CreateFile(ok_pdf, 0x80000000, 0, 0, 3, 0x80, 0)  # no sharing
try:
    rc, out = tool([r23, ok_pdf], BASE)
finally:
    _winapi.CloseHandle(held)
check("23d. input PDF locked by another program -> names IT, with the OneDrive fix",
      rc == EXIT_REPORTED and "Could not open Writing Sample (in use).pdf" in out
      and "OneDrive" in out and "is open in a PDF viewer" not in out, out)

# ---- 24. Word, and the Word sample used by the component check -----------------------------------
# docx2pdf drives Word. Leave a Word that someone already has open out of it.
WORD_BUSY = winword_pids()
sample = os.path.join(SHARED, "word_sample.pdf")
if WORD_BUSY:
    skip("24a. a real test merge through Word", "Word is already running")
else:
    rc, out = health(dict(BASE, MERGE_PDF_HEALTH_QUICK="0"))
    check("24a. the health check's test merge goes through Word and saves a sample",
          rc == 0 and has_ok(out) and "went through Word and pypdf" in out
          and os.path.isfile(sample) and os.path.isfile(sample + ".sha256"), out)


def plant_sample(root, data, good_sum=True):
    with open(os.path.join(root, "word_sample.pdf"), "wb") as fh:
        fh.write(data)
    with open(os.path.join(root, "word_sample.pdf.sha256"), "w") as fh:
        fh.write(hashlib.sha256(data if good_sum else b"other").hexdigest())


v24 = newdir("vendor_sample")
junction(DEPS, "vendor_sample", LIB_NAME)
plant_sample(v24, b"%PDF-1.7\nnot really a pdf\n")
rc, out = run([sys.executable, "-s", SCRIPT, "--health"],
              {"MERGE_PDF_VENDOR_ROOT": v24, "MERGE_PDF_PIP_CMD": FAKE,
               "FAKE_PIP_MODE": "no-pip"}, timeout=300)
check("24b. the check really merges the saved Word sample (a bad one fails it)",
      rc == 1 and "Word's sample PDF was included" in out, out)
plant_sample(v24, b"%PDF-1.7\nnot really a pdf\n", good_sum=False)
rc, out = run([sys.executable, "-s", SCRIPT, "--health"],
              {"MERGE_PDF_VENDOR_ROOT": v24}, timeout=300)
check("24c. a damaged sample (checksum mismatch) is ignored, never blocks",
      rc == 0 and has_ok(out), out)
if os.path.isfile(sample):
    plant_sample(v24, read_bytes(sample))
    rc, out = run([sys.executable, "-s", SCRIPT, "--health"],
                  {"MERGE_PDF_VENDOR_ROOT": v24}, timeout=300)
    check("24d. a real Word sample (with a hyperlink) passes the check",
          rc == 0 and has_ok(out), out)
else:
    skip("24d. a real Word sample passes the check", "no sample was saved")

# ---- 26. ordering rules ----------------------------------------------------------------------------
rules = runpy.run_path(SCRIPT, run_name="merge_tool")
names = ["Writing Sample - Zeta.pdf", "%s_Resume_Acme Robotics_%s.pdf" % (NAME, ROLE),
         "Appendix - Alpha.pdf", "%s_Cover_Letter_Acme Robotics_%s.pdf" % (NAME, ROLE)]
ordered = sorted(names, key=lambda p: (rules["priority"](p, NAME), p.lower()))
check("26a. order: cover letter, resume, then the rest alphabetically",
      ordered == [names[3], names[1], names[2], names[0]], ordered)
check("26b. a name with both words ('Resume Cover Letter') is the cover letter",
      rules["priority"]("Resume_Cover_Letter.docx") == 1
      and rules["priority"]("CoverLetter.pdf") == 1
      and rules["priority"]("resume.pdf") == 2)

# ---- 17. awkward file names ---------------------------------------------------------------------
r17, c17, out17 = fixtures("fx odd (names)", "A&B %TEMP% 100% Co")
rc, out = run([CSCRIPT, "//nologo", "//E:jscript", LAUNCHER, "--no-ui", c17, r17],
              BASE, timeout=600)
check("17. names with % & ( ) and spaces reach the script intact",
      rc == 0 and os.path.isfile(out17), out)

# ---- 18. the host the shortcut uses: wscript launcher.js ------------------------------------------
r18, c18, out18 = fixtures("fx_launcher", "LaunchCo")
rc, out = run([WSCRIPT, "//E:jscript", "//T:0", LAUNCHER, "--no-ui", r18, c18],
              BASE, timeout=300)
ok, texts = pages_are(out18, "COVER MARKER", "RESUME MARKER")
check("18. wscript launcher.js merges in the right order and exits 0", rc == 0 and ok,
      [out, texts])

# ---- 27, 28. Word files --------------------------------------------------------------------------
if WORD_BUSY:
    skip("27. Word files and PDFs in one merge", "Word is already running")
    skip("28. a Word already running is left open", "Word is already running")
    skip("28b. a Word window with nothing open is left open", "Word is already running")
else:
    r27, c27, o27 = fixtures("fx_word", "WordCo", ext=".docx")
    appendix = os.path.join(os.path.dirname(r27), "Appendix.pdf")
    make_pdf(appendix, "APPENDIX MARKER")
    rc, out = tool([appendix, r27, c27], BASE)
    ok, texts = pages_are(o27, "COVER MARKER", "RESUME MARKER", "APPENDIX MARKER")
    check("27. .docx files go through Word and merge with a .pdf, in order",
          rc == 0 and ok, [out, texts])

    site.addsitedir(DEPS)
    import win32com.client
    holder = win32com.client.DispatchEx("Word.Application")  # "your" Word
    try:
        # Unsaved text in it. (Word itself drops an untouched blank document
        # as soon as another file is opened.)
        holder.Documents.Add().Content.Text = "UNSAVED WORK"
        r28, c28, o28 = fixtures("fx_word_open", "OpenCo", ext=".docx")
        rc, out = tool([r28, c28], BASE)
        try:
            still_open = [d.Content.Text.strip() for d in holder.Documents]
        except Exception as exc:  # noqa: BLE001 -- it was closed
            still_open = "gone: %s" % exc
        check("28. a Word already running is left open, with its unsaved document",
              rc == 0 and os.path.isfile(o28) and still_open == ["UNSAVED WORK"],
              [out, still_open])

        # The same with a window on screen and nothing open in it.
        r28b, c28b, o28b = fixtures("fx_word_window", "WindowCo", ext=".docx")
        try:
            while holder.Documents.Count:
                holder.Documents(1).Close(0)
            holder.Visible = True
            rc, out = tool([r28b, c28b], BASE)
            still_there = bool(holder.Visible)
        except Exception as exc:  # noqa: BLE001 -- it was closed
            still_there = "gone: %s" % exc
        check("28b. a Word window with nothing open in it is left open",
              rc == 0 and os.path.isfile(o28b) and still_there is True,
              [out, still_there])
    finally:
        with contextlib.suppress(Exception):
            holder.Quit(0)          # 0 = do not save
        holder = None
    for _ in range(40):
        if not winword_pids() - WORD_BUSY:
            break
        time.sleep(0.5)
    check("29. no extra Word is left running", not winword_pids() - WORD_BUSY,
          winword_pids())

# ---- 30. the name setting ------------------------------------------------------------------------
NO_PIP = {"MERGE_PDF_PIP_CMD": FAKE, "FAKE_PIP_MODE": "no-pip"}


def naming_case(label, tag, name, encoding="utf-8", file_name=None):
    """A cover letter, a resume and one more file, all starting with <name>."""
    app = copy_project("cfg_" + tag, None)
    write_config(app, name, encoding)
    shown = file_name or name
    resume, cover, _ = fixtures("fx_cfg_" + tag, "Acme Robotics", name=shown)
    more = os.path.join(os.path.dirname(resume),
                        "%s_Appendix_Acme Robotics_%s.pdf" % (shown, ROLE))
    make_pdf(more, "APPENDIX MARKER")
    merged = os.path.join(os.path.dirname(resume),
                          "%s_Application_Acme Robotics_%s.pdf" % (name, ROLE))
    rc, out = tool([more, resume, cover], BASE, app=app)
    ok, texts = pages_are(merged, "COVER MARKER", "RESUME MARKER", "APPENDIX MARKER")
    check(label, rc == 0 and ok and os.path.basename(merged) in os.listdir(
        os.path.dirname(resume)), [out, texts])


naming_case("30a. a name with a space", "a", "Alex Sample")
naming_case("30b. a name with a hyphen, apostrophe, brackets and a dot", "b",
            "O'Neil-Reyes (Jr.)")
naming_case("30c. a name with accented letters", "c", "Zoë_Ünal")
naming_case("30d. a name that contains the word 'resume' is not a keyword", "d",
            "Presume_Jo")
naming_case("30e. a name with %, [ ] and +", "e", "100% [Test] +1")
naming_case("30f. config.ini saved as UTF-16", "f", "Zoë_Ünal", "utf-16")
naming_case("30g. config.ini saved as UTF-8 with BOM", "g", "Zoë_Ünal", "utf-8-sig")
try:
    "Zoë_Ünal".encode("mbcs", "strict")
except UnicodeError:
    skip("30h. config.ini saved as ANSI", "this PC's ANSI page lacks the letters")
else:
    naming_case("30h. config.ini saved as ANSI", "h", "Zoë_Ünal", "mbcs")
naming_case("30i. file names in another letter case still match", "i", NAME,
            file_name=NAME.lower())

app = copy_project("cfg_example", None)
shutil.copy2(os.path.join(app, "config.example.ini"), os.path.join(app, "config.ini"))
r30, c30, o30 = fixtures("fx_cfg_example", "Acme Robotics")
rc, out = tool([r30, c30], BASE, app=app)
check("30j. config.example.ini works as it stands", rc == 0 and os.path.isfile(o30), out)


def config_refused(label, tag, content, needle):
    """A bad config.ini stops the run before anything is installed or written."""
    app = copy_project("bad_" + tag, None)
    if content is not None:
        with open(os.path.join(app, "config.ini"), "w", encoding="utf-8") as fh:
            fh.write(content)
    resume, cover, merged = fixtures("fx_bad_" + tag, "Acme Robotics")
    vendor = os.path.join(TMP, "vendor_bad_" + tag)
    rc, out = tool([resume, cover], dict(NO_PIP, MERGE_PDF_VENDOR_ROOT=vendor), app=app)
    check(label, rc == EXIT_REPORTED and needle in out and not os.path.exists(merged)
          and not os.path.exists(vendor) and "has no pip" not in out, out)


config_refused("30k. no config.ini -> says to copy the example", "k", None,
               "config.ini is missing")
config_refused("30l. an empty name", "l", "[naming]\nname =\n", "is empty")
config_refused("30m. a name Windows cannot use", "m", "[naming]\nname = Alex/Sample\n",
               "does not allow")
config_refused("30n. a file without its section", "n", "name = Alex\n",
               "could not be read")

other = newdir("fx_other_name")
other_file = os.path.join(other, "Robin_Other_Resume_Acme Robotics_%s.pdf" % ROLE)
make_pdf(other_file, "RESUME MARKER")
rc, out = tool([other_file], BASE)
check("30o. another person's name does not match; nothing is written",
      rc == EXIT_REPORTED and "No filename matched %s_[Type]_[Company]_[Role]" % NAME in out
      and len(os.listdir(other)) == 1, out)

app = copy_project("cfg_none", None)
rc, out = health(BASE, launcher=os.path.join(app, "launcher.js"), timeout=300)
check("30p. the health check fails without config.ini",
      rc != 0 and "FAIL: config.ini is missing" in out, out)
rc, out = run([CSCRIPT, "//nologo", "//E:jscript", os.path.join(app, "launcher.js"), r30],
              dict(BASE, MERGE_PDF_TEST_TK_BROKEN="1"), timeout=120)
check("30q. a click without config.ini shows that message",
      rc == 1 and "config.ini is missing" in out, out)

# ---- 31. no partial output ------------------------------------------------------------------------
r31, c31, o31 = fixtures("fx_keep", "KeepCo")
with open(o31, "wb") as fh:
    fh.write(b"EARLIER")
rc, out = tool([c31, r31, broken_pdf], BASE)
check("31a. a failed run leaves an earlier merged file as it was, and no .part file",
      rc == EXIT_REPORTED and read_bytes(o31) == b"EARLIER"
      and not glob.glob(os.path.join(os.path.dirname(o31), "*.part")), out)
rc, out = tool([c31, r31], BASE)
ok, texts = pages_are(o31, "COVER MARKER", "RESUME MARKER")
check("31b. a successful run replaces it", rc == 0 and ok, [out, texts])
rc, out = tool([c31, r31, o31], BASE)
check("31c. selecting the merged file itself is refused",
      rc == EXIT_REPORTED and "includes the output file itself" in out, out)
note = os.path.join(os.path.dirname(o31), "notes.txt")
with open(note, "w") as fh:
    fh.write("x")
rc, out = tool([c31, note], BASE)
check("31d. a file that is not .docx or .pdf is refused",
      rc == EXIT_REPORTED and "Unsupported file type" in out, out)

# ---- 32. ending Word after a failed conversion ---------------------------------------------------
# No Word is started or ended here: docx2pdf, pywin32, tasklist, the window
# lookup and the kill are all stand-ins, inside a throwaway process.
CLEANUP = r'''
import importlib.machinery, importlib.util, json, os, subprocess, sys, threading, types

script, work, mode, first, later, shown = sys.argv[1:7]
loader = importlib.machinery.SourceFileLoader("tool", script)
tool = importlib.util.module_from_spec(importlib.util.spec_from_loader("tool", loader))
loader.exec_module(tool)


def stand_in(name, **members):
    module = sys.modules[name] = types.ModuleType(name)
    module.__dict__.update(members)
    return module


class ComError(Exception):
    pass


def no_word(_name):
    raise ComError()


def convert(*_args, **_kwargs):
    if mode == "hang":
        threading.Event().wait()
    raise RuntimeError("made-up failure")


stand_in("pythoncom", CoInitialize=lambda: None, com_error=ComError)
stand_in("win32com").client = stand_in("win32com.client", GetActiveObject=no_word)
stand_in("docx2pdf", convert=convert)
answers = iter([first, later])


def tasklist(cmd, **_kwargs):
    answer = next(answers)
    if answer == "timeout":
        raise subprocess.TimeoutExpired(cmd, 15)
    if answer == "error":
        return subprocess.CompletedProcess(cmd, 1, "", "ERROR: made up")
    rows = "".join('"WINWORD.EXE","%s","Console","1","1 K"\n' % pid
                   for pid in answer.split("+"))
    return subprocess.CompletedProcess(cmd, 0, rows, "")


subprocess.run = tasklist
killed = []
tool._kill_pids = lambda pids: killed.extend(sorted(pids))
tool._pids_showing_word = lambda: (
    None if shown == "error" else {int(pid) for pid in shown.split("+") if pid})
source = os.path.join(work, "a.docx")
os.makedirs(os.path.join(work, "conv"), exist_ok=True)
open(source, "wb").close()
message = ""
try:
    tool.convert_docx_batch([(source, os.path.join(work, "conv", "00.pdf"))],
                            timeout=2 if mode == "hang" else 60)
except Exception as exc:
    message = str(exc)
print(json.dumps({"killed": killed, "message": message}))
sys.stdout.flush()
os._exit(0)
'''


def cleanup_case(mode, first, later, shown=""):
    """What was ended, and what was said. The process ids are made up: 111 was
    there before the conversion, 222 and 333 appeared during it. <shown> are
    the ones with a Word window on screen."""
    rc, out = run([sys.executable, "-s", "-c", CLEANUP, SCRIPT,
                   newdir("fx_cleanup", "%s_%s_%s_%s" % (mode, first, later, shown)),
                   mode, first, later, shown], timeout=120)
    try:
        return json.loads(out.strip().splitlines()[-1])
    except (ValueError, IndexError):
        return {"killed": None, "message": out}


results = [cleanup_case("fail", "error", "111"), cleanup_case("fail", "timeout", "111")]
check("32a. Word not listed before a conversion -> a failure ends none",
      all(r["killed"] == [] and "made-up failure" in r["message"] for r in results), results)
result = cleanup_case("fail", "111", "error")
check("32b. Word not listed after it -> none is ended",
      result["killed"] == [] and "made-up failure" in result["message"], result)
result = cleanup_case("fail", "111", "111+222")
check("32c. a failed conversion still ends the Word that appeared, and no other",
      result["killed"] == [222], result)
results = [cleanup_case("hang", "error", "111"), cleanup_case("hang", "111", "111+222")]
check("32d. a hung conversion says a Word was ended only when one was",
      results[0]["killed"] == [] and "No Word was closed" in results[0]["message"]
      and results[1]["killed"] == [222] and "was terminated" in results[1]["message"],
      results)
results = [cleanup_case(mode, "111", "111+222", "222") for mode in ("fail", "hang")]
check("32e. a Word showing a window is not ended, and a hung merge says so",
      all(r["killed"] == [] for r in results)
      and "left open" in results[1]["message"]
      and "was terminated" not in results[1]["message"], results)
result = cleanup_case("hang", "111", "111+222+333", "111+333")
check("32f. ...but a hidden one beside it still is",
      result["killed"] == [222] and "was terminated" in result["message"]
      and "left open" in result["message"], result)
results = [cleanup_case(mode, "111", "111+222", "error") for mode in ("fail", "hang")]
check("32g. windows could not be listed -> none is ended",
      all(r["killed"] == [] for r in results)
      and "No Word was closed" in results[1]["message"], results)

# The real window lookup, on a stand-in window of Word's class, off screen.
WINDOW = r'''
import importlib.machinery, importlib.util, os, site, sys

script, lib = sys.argv[1:3]
site.addsitedir(lib)
import win32con, win32gui
loader = importlib.machinery.SourceFileLoader("tool", script)
tool = importlib.util.module_from_spec(importlib.util.spec_from_loader("tool", loader))
loader.exec_module(tool)


def seen(class_name, state):
    window_class = win32gui.WNDCLASS()
    window_class.lpszClassName = class_name
    window_class.lpfnWndProc = {}
    try:
        win32gui.RegisterClass(window_class)
    except win32gui.error:
        pass    # registered by an earlier call
    window = win32gui.CreateWindowEx(
        win32con.WS_EX_TOOLWINDOW | win32con.WS_EX_NOACTIVATE, class_name, "stand-in",
        win32con.WS_POPUP, -32000, -32000, 50, 50, 0, 0, 0, None)
    win32gui.ShowWindow(window, state)
    found = os.getpid() in tool._pids_showing_word()
    win32gui.DestroyWindow(window)
    return found


print([seen("OpusApp", win32con.SW_SHOWNOACTIVATE),
       seen("OpusApp", win32con.SW_SHOWMINNOACTIVE),
       seen("OpusApp", win32con.SW_HIDE),
       seen("NotWord", win32con.SW_SHOWNOACTIVATE)])
'''
rc, out = run([sys.executable, "-s", "-c", WINDOW, SCRIPT, DEPS], timeout=60)
check("32h. a Word window counts if shown or minimized, not if hidden or not Word's",
      rc == 0 and "[True, True, False, False]" in out, [rc, out])

# ---- 33. saving blocked by Windows's ransomware protection ----------------------------------------
# No Word, and Windows's own setting is neither read nor changed: in a
# throwaway process, creating a file in <folder> fails the way the real block
# does ("No such file", though the folder exists).
SAVE_BLOCK = r'''
import errno, importlib.machinery, importlib.util, os, site, sys

script, lib, mode, protection, folder, name = sys.argv[1:7]
site.addsitedir(lib)
loader = importlib.machinery.SourceFileLoader("tool", script)
tool = importlib.util.module_from_spec(importlib.util.spec_from_loader("tool", loader))
loader.exec_module(tool)


def blocked_open(path, how="r", *args, **kwargs):
    if "w" in how and os.path.dirname(str(path)) == folder:
        raise FileNotFoundError(errno.ENOENT, os.strerror(errno.ENOENT), path)
    return open(path, how, *args, **kwargs)


tool.open = blocked_open
tool.NO_UI = True
tool._folder_protection_on = lambda: protection == "on"
if mode == "merge":
    tool.main(sys.argv[7:], name)
elif mode == "health":
    tool._ensure_dependencies = lambda *a, **k: (True, "deps OK", False)
    tool._word_registered = lambda: True
    print(tool._health_verdict())
else:   # which errors are blamed on the protection
    new = os.path.join(folder, "new.pdf")
    missing = os.path.join(folder, "no such folder", "new.pdf")
    long = os.path.join(folder, "x" * 260 + ".pdf")
    gone = FileNotFoundError(errno.ENOENT, "made up", new)
    print([tool._blocked_save(exc, path) is not None for exc, path in (
        (gone, new),
        (PermissionError(errno.EACCES, "made up", new), new),
        (gone, os.path.join(folder, "another.pdf")),
        (FileNotFoundError(errno.ENOENT, "made up", missing), missing),
        (FileNotFoundError(errno.ENOENT, "made up", long), long))])
'''
fx33 = newdir("fx_save_block")
in33 = os.path.join(fx33, "%s_Resume_BlockCo_%s.pdf" % (NAME, ROLE))
make_pdf(in33, "RESUME MARKER")


def save_case(mode, protection):
    return run([sys.executable, "-s", "-c", SAVE_BLOCK, SCRIPT, DEPS, mode, protection,
                fx33, NAME, in33], {"MERGE_PDF_DOCUMENTS": fx33}, timeout=120)


def names_block(out):
    return ("Controlled folder access" in out and "Recently blocked apps" in out
            and "No such file" not in out and "PDF viewer" not in out)


rc, out = save_case("merge", "on")
check("33a. merge: a blocked save names the Windows block and the fix",
      rc == EXIT_REPORTED and names_block(out) and sys.executable in out
      and os.listdir(fx33) == [os.path.basename(in33)], [rc, out])
rc, out = save_case("merge", "off")
check("33b. merge: with that protection off, it is not blamed",
      rc == EXIT_REPORTED and "Controlled folder access" not in out
      and "No such file" in out, [rc, out])
rc, out = save_case("health", "on")
check("33c. health: a blocked save in Documents is a FAIL naming the block",
      "(False," in out and "FAIL:" in out and names_block(out), [rc, out])
rc, out = save_case("health", "off")
check("33d. health: another save error there is a FAIL with its own reason",
      "(False," in out and "could not be saved" in out and "No such file" in out
      and "Controlled folder access" not in out, [rc, out])
docs33 = newdir("fx_documents")
rc, out = health(dict(BASE, MERGE_PDF_DOCUMENTS=docs33))
check("33e. health: a save that works is reported, and leaves no file behind",
      rc == 0 and has_ok(out) and "saving to Documents works" in out
      and os.listdir(docs33) == [], [out, os.listdir(docs33)])
rc, out = health(dict(BASE, MERGE_PDF_DOCUMENTS=os.path.join(TMP, "no_documents")))
check("33f. health: no Documents folder -> says it was not checked, and passes",
      rc == 0 and has_ok(out) and "saving there was not checked" in out
      and not os.path.exists(os.path.join(TMP, "no_documents")), out)
# Blaming the protection wrongly would send someone to loosen it for nothing.
rc, out = save_case("blame", "on")
check("33g. only a new file refused in a folder that exists is blamed on it",
      rc == 0 and "[True, False, False, False, False]" in out, [rc, out])

# The one use of the real Documents folder: is it looked up correctly? Nothing
# is saved there.
DOCUMENTS = r'''
import ctypes, importlib.machinery, importlib.util, os, sys, uuid

loader = importlib.machinery.SourceFileLoader("tool", sys.argv[1])
tool = importlib.util.module_from_spec(importlib.util.spec_from_loader("tool", loader))
loader.exec_module(tool)
documents = (ctypes.c_byte * 16).from_buffer_copy(
    uuid.UUID("FDD39AD0-238F-46AF-ADB4-6C85480369C7").bytes_le)
answer = ctypes.c_wchar_p()
ctypes.windll.shell32.SHGetKnownFolderPath(documents, 0, None, ctypes.byref(answer))
print("same" if answer.value and os.path.normcase(tool._documents_folder())
      == os.path.normcase(answer.value) else "different")
'''
rc, out = run([sys.executable, "-s", "-c", DOCUMENTS, SCRIPT],
              {"MERGE_PDF_DOCUMENTS": ""}, timeout=60)
check("33h. the Documents folder it finds is the one Windows names",
      rc == 0 and out.split() == ["same"], [rc, out])

print()
print("%d passed, %d failed, %d skipped" % (len(passed), len(failures), len(skipped)))
if failures:
    print("FAILED: %s" % ", ".join(failures))
    sys.exit(1)
print("ALL TESTS PASSED" if not skipped else "All tests that ran passed")
