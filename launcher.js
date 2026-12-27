// Merge to One PDF -- version-agnostic, windowless launcher (JScript).
//
// The Send To shortcut targets:  wscript.exe //E:jscript //T:0 "<this file>"
// and Explorer appends the selected files. (//E:jscript so a changed .js
// file association cannot break it.) Nothing in this chain names a Python version:
// interpreters are found at every click, in this order:
//   0. optional: first line of %LOCALAPPDATA%\pdf-merge\
//      python_override.txt (path to a pythonw.exe; %VARS% allowed; any of
//      ANSI / UTF-8 / UTF-16). Ignored, with a note, if it does not work.
//   1. pyw.exe -3, then plain pyw.exe (py launcher) on PATH
//   2. pythonw.exe on PATH (every PATH entry, in order)
//   3. Python<NN>[-32|-64] folders under C:\, Program Files (both) and
//      %LOCALAPPDATA%\Programs\Python, plus the Python install manager's
//      %LOCALAPPDATA%\Python\pythoncore-X.Y*; newest version first
// Only real .exe files are accepted (no .bat/.cmd shim can take over) and
// each is PROBED: it must start, load Tcl, and report Python 3.9+. The probe
// reports the interpreter's real executable, which is what then runs.
//
// The script is run and WAITED on, and its exit code decides what happens:
//   0             done (or the user cancelled)
//   EXIT_REPORTED the script showed the user why it stopped
//   EXIT_TRY_NEXT this interpreter cannot load the Word/PDF components (e.g.
//                 a brand-new Python with no pywin32 build yet): try the
//                 next interpreter; only if none works, show every reason
//   anything else the script died before it could explain: the launcher
//                 shows the script's message if it left one, else its own
// Never a silent no-op.
//
// Paths reach command lines only as %MERGE_PDF_*% references: Windows
// expands those exactly once, so a path containing % or & cannot be mangled.
//
// JScript, not VBScript (Microsoft is retiring VBScript); ES3 only.
//
// Health mode: cscript //nologo //E:jscript launcher.js --health
// (last line = verdict)
// Test hooks, used only by tests\test_pdf_merge.py:
//   MERGE_PDF_PATH_OVERRIDE    replaces PATH for steps 1-2
//   MERGE_PDF_PYROOT_OVERRIDE  replaces every folder scanned in step 3
//   MERGE_PDF_VENDOR_ROOT      replaces %LOCALAPPDATA%\pdf-merge
//   first argument --no-ui     passed through to the script

var MIN_MAJOR = 3, MIN_MINOR = 9;
var PROBE_TIMEOUT_MS = 20000;
var APP = "Merge to One PDF";
// Shared with pdf_merge.pyw. Python never exits with these
// on its own (it uses 0, 1, 2, 120 and Windows crash codes).
var EXIT_REPORTED = 19792;
var EXIT_TRY_NEXT = 19793;
var EXIT_NO_PYTHON = 9009;
var EXIT_LAUNCHER_BUG = 9010;
var EXIT_NO_TEMP = 9011;

var fso = new ActiveXObject("Scripting.FileSystemObject");
var shell = new ActiveXObject("WScript.Shell");
var env = shell.Environment("Process");
var scriptDir = fso.GetParentFolderName(WScript.ScriptFullName);
var pyScript = scriptDir + "\\pdf_merge.pyw";
var notes = [];
var workDir = "";
var tempFiles = [];

function isCScript() { return /cscript/i.test(String(WScript.FullName)); }
function quote(s) { return '"' + s + '"'; }
function trim(s) { return String(s).replace(/^\s+|\s+$/g, ""); }
function oneLine(s) { return trim(String(s).replace(/\s*\r?\n\s*/g, " ").replace(/ {2,}/g, " ")); }
function errText(e) { return (e && e.message) ? e.message : String(e); }
function getEnv(name) { var v = env(name); return v ? String(v) : ""; }
function setEnv(name, value) { env(name) = value; }

// Loud in both hosts: a console line under cscript, a topmost dialog under
// wscript (4096 = system-modal, so it cannot open behind Explorer).
function report(msg) {
  if (isCScript()) {
    WScript.Echo("FAIL: " + oneLine(msg));
  } else {
    shell.Popup(msg, 0, APP, 16 + 4096);
  }
}

// Whole file as text: UTF-16 (any BOM), UTF-8 (with or without BOM) or ANSI.
function readTextFile(path) {
  var text = null;
  try {
    if (!fso.FileExists(path)) return "";
  } catch (e0) { return ""; }
  try {
    var st = new ActiveXObject("ADODB.Stream");
    st.Type = 2; st.Charset = "utf-8"; st.Open(); st.LoadFromFile(path);
    text = String(st.ReadText()); st.Close();
    if (text.indexOf("\u0000") >= 0 || text.charCodeAt(0) == 0xFFFD) {
      st = new ActiveXObject("ADODB.Stream");
      st.Type = 2; st.Charset = "unicode"; st.Open(); st.LoadFromFile(path);
      text = String(st.ReadText()); st.Close();
    }
  } catch (e) { text = null; }
  if (text === null) {
    try {
      var ts = fso.OpenTextFile(path, 1, false, -2);
      text = ts.AtEndOfStream ? "" : String(ts.ReadAll());
      ts.Close();
    } catch (e2) { text = ""; }
  }
  return text.replace(/^\uFEFF/, "");
}

function firstLine(text) { return trim(String(text).split(/\r?\n/)[0]); }

function deleteQuietly(path) {
  try { if (fso.FileExists(path)) fso.DeleteFile(path, true); } catch (e) {}
}

function newTemp() {
  var p = workDir + "\\" + fso.GetTempName();
  tempFiles.push(p);
  return p;
}

function vendorRoot() {
  return getEnv("MERGE_PDF_VENDOR_ROOT") ||
         (getEnv("LOCALAPPDATA") + "\\pdf-merge");
}

function canWrite(dir) {
  try {
    if (!dir || !fso.FolderExists(dir)) return false;
    var p = dir + "\\" + fso.GetTempName();
    var ts = fso.CreateTextFile(p, true);
    ts.Write("x");
    ts.Close();
    fso.DeleteFile(p, true);
    return true;
  } catch (e) { return false; }
}

function makeFolders(path) {
  try {
    if (fso.FolderExists(path)) return;
    var parent = fso.GetParentFolderName(path);
    if (parent && parent != path) makeFolders(parent);
    fso.CreateFolder(path);
  } catch (e) {}
}

// Windows' temp folder if usable, else our own; children inherit the choice.
function pickWorkDir() {
  var sysTemp = "";
  try { sysTemp = String(fso.GetSpecialFolder(2)); } catch (e) {}
  if (canWrite(sysTemp)) return sysTemp;
  var own = vendorRoot() + "\\tmp";
  makeFolders(own);
  if (canWrite(own)) {
    notes.push("note: the Windows temp folder (" +
               (sysTemp || getEnv("TEMP") || "not set") +
               ") is missing or not writable; using " + own);
    setEnv("TEMP", own);
    setEnv("TMP", own);
    return own;
  }
  return "";
}

// ---------------------------------------------------------------------------
// Finding interpreters
// ---------------------------------------------------------------------------

function addOnPath(name, args, list) {
  var pathStr = getEnv("MERGE_PDF_PATH_OVERRIDE") || getEnv("PATH");
  var dirs = pathStr.split(";");
  for (var i = 0; i < dirs.length; i++) {
    var d = trim(dirs[i].replace(/"/g, ""));
    if (!d) continue;
    if (d.charAt(d.length - 1) != "\\") d += "\\";
    var p = d + name;
    var exists = false;
    try { exists = fso.FileExists(p); } catch (e) {}
    if (exists) list.push({ path: p, args: args, isOverride: false });
  }
}

// pythonw.exe in versioned folders under each root. Unparseable names are
// skipped, never fatal.
function addVersioned(roots, style, found) {
  var seenRoot = {};
  for (var r = 0; r < roots.length; r++) {
    var root = roots[r];
    if (!root || root.charAt(0) == "\\") continue;
    var rkey = root.toLowerCase();
    if (seenRoot[rkey]) continue;
    seenRoot[rkey] = true;
    try {
      if (!fso.FolderExists(root)) continue;
      var e = new Enumerator(fso.GetFolder(root).SubFolders);
      for (; !e.atEnd(); e.moveNext()) {
        var f = e.item();
        var name = String(f.Name).toLowerCase();
        var m = (style == "classic")
          ? /^python(\d)(\d{1,3})(?:-(?:32|64|arm64))?$/.exec(name)
          : /^pythoncore-(\d{1,2})\.(\d{1,3})(?:\D|$)/.exec(name);
        if (!m) continue;
        var exe = f.Path + "\\pythonw.exe";
        if (fso.FileExists(exe)) {
          found.push({ key: parseInt(m[1], 10) * 1000 + parseInt(m[2], 10),
                       path: exe });
        }
      }
    } catch (err) {}
  }
}

function candidates() {
  var list = [];

  var ovFile = vendorRoot() + "\\python_override.txt";
  var ov = "";
  try {
    if (fso.FileExists(ovFile)) {
      ov = trim(shell.ExpandEnvironmentStrings(
             firstLine(readTextFile(ovFile))).replace(/"/g, ""));
    }
  } catch (e) {
    notes.push("note: python_override.txt could not be read (" + errText(e) + ")");
  }
  if (ov) {
    if (/\\python\.exe$/i.test(ov)) {          // avoid a console window
      var w = ov.replace(/python\.exe$/i, "pythonw.exe");
      if (fso.FileExists(w)) ov = w;
    }
    list.push({ path: ov, args: "", isOverride: true });
  }

  addOnPath("pyw.exe", " -3", list);
  addOnPath("pyw.exe", "", list);
  addOnPath("pythonw.exe", "", list);

  var classicRoots, pymgrRoots;
  var rootOverride = getEnv("MERGE_PDF_PYROOT_OVERRIDE");
  var lad = getEnv("LOCALAPPDATA");
  if (rootOverride) {
    classicRoots = [rootOverride];
    pymgrRoots = [rootOverride];
  } else {
    classicRoots = ["C:\\", getEnv("ProgramFiles"), getEnv("ProgramW6432"),
                    getEnv("ProgramFiles(x86)"),
                    lad ? lad + "\\Programs\\Python" : ""];
    pymgrRoots = [lad ? lad + "\\Python" : ""];
  }
  var found = [];
  addVersioned(classicRoots, "classic", found);
  addVersioned(pymgrRoots, "pymgr", found);
  found.sort(function (a, b) { return b.key - a.key; });
  for (var i = 0; i < found.length; i++) {
    list.push({ path: found[i].path, args: "", isOverride: false });
  }
  return list;
}

function describe(c) {
  return (c.isOverride ? "python_override.txt -> " : "") + c.path + c.args;
}

// Cheap checks before running anything: only an existing .exe qualifies.
function precheck(c) {
  if (!/\.exe$/i.test(c.path)) return describe(c) + ": not an .exe";
  var exists = false;
  try { exists = fso.FileExists(c.path); } catch (e) {}
  return exists ? "" : describe(c) + ": does not exist";
}

// Start the candidate with -I and a one-line program that loads Tcl and
// writes "PYOK maj.min|sys.executable" to a file named in an environment
// variable. Returns {ok, why} or {ok, ver, exe, runExe, runArgs, via}.
function probe(c) {
  var out = newTemp();
  setEnv("MERGE_PDF_PROBE_OUT", out);
  setEnv("MERGE_PDF_PROBE_EXE", c.path);
  var code = "import os,sys,tkinter;tkinter.Tcl();v=sys.version_info;" +
             "open(os.environ['MERGE_PDF_PROBE_OUT'],'w',encoding='utf-8')" +
             ".write('PYOK '+str(v[0])+'.'+str(v[1])+'|'+sys.executable)";
  var ex;
  try {
    ex = shell.Exec('"%MERGE_PDF_PROBE_EXE%"' + c.args + " -I -c " + quote(code));
  } catch (e) {
    return { ok: false, why: "could not be started (" + errText(e) + ")" };
  }
  var waited = 0;
  while (ex.Status == 0 && waited < PROBE_TIMEOUT_MS) {
    WScript.Sleep(50);
    waited += 50;
  }
  var hung = (ex.Status == 0);
  if (hung) { try { ex.Terminate(); } catch (e2) {} }
  // A Python that answered but then hung on its way out (e.g. an atexit
  // hook in a sitecustomize) still answered: judge the answer, not the exit.
  // Safe to accept: the merge script always ends via os._exit, which skips
  // such hooks, so it cannot hang the same way.
  var m = /^PYOK (\d+)\.(\d+)\|(.+)$/.exec(firstLine(readTextFile(out)));
  if (!m) {
    if (hung) {
      return { ok: false, why: "did not answer within " + (PROBE_TIMEOUT_MS / 1000) + " s" };
    }
    return { ok: false, why: "exited (code " + ex.ExitCode + ") without " +
             "answering -- that Python, or its Tcl/Tk (tkinter), is broken or missing" };
  }
  var mj = parseInt(m[1], 10), mn = parseInt(m[2], 10);
  var ver = mj + "." + mn;
  if (!(mj > MIN_MAJOR || (mj == MIN_MAJOR && mn >= MIN_MINOR))) {
    return { ok: false, why: "is Python " + ver + "; " + MIN_MAJOR + "." + MIN_MINOR + "+ is needed" };
  }
  var exe = trim(m[3]);
  var runExe = c.path, runArgs = c.args;
  var w = exe.replace(/python\.exe$/i, "pythonw.exe");
  if (/pythonw\.exe$/i.test(w) && fso.FileExists(w)) {
    runExe = w;           // the real interpreter, not an alias or launcher
    runArgs = "";
    exe = w;
  }
  return { ok: true, ver: ver, exe: exe, runExe: runExe, runArgs: runArgs,
           via: describe(c) };
}

// ---------------------------------------------------------------------------
// Running the script
// ---------------------------------------------------------------------------

function runScript(p, mode, useCache, extraFlags) {
  var deferOut = newTemp(), msgOut = newTemp(), healthOut = newTemp();
  setEnv("MERGE_PDF_PYEXE", p.runExe);
  setEnv("MERGE_PDF_SCRIPT", pyScript);
  setEnv("MERGE_PDF_DEFER_OUT", deferOut);
  setEnv("MERGE_PDF_MSG_OUT", msgOut);
  setEnv("MERGE_PDF_HEALTH_OUT", healthOut);
  setEnv("MERGE_PDF_USE_FAIL_CACHE", useCache ? "1" : "0");
  var cmd = '"%MERGE_PDF_PYEXE%"' + p.runArgs +
            ' -E "%MERGE_PDF_SCRIPT%" --defer-ok' + extraFlags;
  cmd += (mode == "health")
    ? ' --health --health-out "%MERGE_PDF_HEALTH_OUT%"'
    : ' --args-file "%MERGE_PDF_ARGS%"';
  var r = { code: 0, deferred: false, cached: false, reason: "", msg: "",
            health: "", started: true };
  try {
    r.code = shell.Run(cmd, 0, true);
  } catch (e) {
    r.code = -1;
    r.started = false;
    r.msg = "Windows could not start " + p.runExe + " (" + errText(e) + "), " +
            "although it answered a moment ago. Retry; if this repeats, " +
            "reinstall that Python (or remove it, so another one is used).";
    return r;
  }
  if (r.code == EXIT_TRY_NEXT) {
    var t = readTextFile(deferOut);
    var nl = t.indexOf("\n");
    r.deferred = true;
    r.cached = nl >= 0 && trim(t.substring(0, nl)) == "cached";
    r.reason = trim(nl >= 0 ? t.substring(nl + 1) : t) ||
      ("Python " + p.ver + " at " + p.exe + " could not load the Word/PDF components.");
  }
  r.msg = trim(readTextFile(msgOut));
  r.health = firstLine(readTextFile(healthOut));
  return r;
}

function crashHint(code) {
  if (code == 2) {
    return "Exit code 2 usually means Python could not read the script file " +
           "(pdf_merge.pyw): it may be locked by an antivirus " +
           "scan or OneDrive sync. Wait a moment and retry.";
  }
  return "The Python installation may be damaged.";
}

function finish(r, p, mode) {
  if (mode == "health") {
    WScript.Echo("interpreter: " + p.exe + "  (found via " + p.via + ")");
    for (var i = 0; i < notes.length; i++) WScript.Echo(notes[i]);
    var line = r.health;
    if (!line && !r.started) {
      line = "FAIL: " + oneLine(r.msg);
    } else if (!line) {
      line = "FAIL: the script exited (code " + r.code + ") before it could " +
             "report" + (r.msg ? ": " + oneLine(r.msg) : ". " + crashHint(r.code));
    }
    WScript.Echo(line);
    return (r.code == 0 && /^OK:/.test(line)) ? 0 : 1;
  }
  if (r.code == 0 || r.code == EXIT_REPORTED) return r.code;
  if (r.msg && !r.started) {
    report(r.msg);
  } else if (r.msg) {
    report(r.msg + "\n\n(The merge tool could not open its own window, " +
           "so the launcher is showing its message.)");
  } else {
    report("The merge tool stopped unexpectedly (exit code " + r.code + ") " +
           "before it could explain why.\n\n" + crashHint(r.code) +
           "\n\nInterpreter: " + p.exe + "\n\nTo diagnose, run " +
           "check_merge_health.ps1 in:\n" + scriptDir);
  }
  return r.code == 0 ? 1 : r.code;
}

function listLines(items) {
  var s = "";
  for (var i = 0; i < items.length && i < 8; i++) s += "\n- " + items[i];
  if (items.length > 8) s += "\n- (and " + (items.length - 8) + " more)";
  return s;
}

function main() {
  var args = [];
  for (var a = 0; a < WScript.Arguments.length; a++) args.push(String(WScript.Arguments(a)));
  var isHealth = args.length > 0 && args[0].toLowerCase() == "--health";
  var extraFlags = "";
  if (args.length > 0 && args[0].toLowerCase() == "--no-ui") {
    extraFlags = " --no-ui";
    args.shift();
  }
  var mode = isHealth ? "health" : "merge";

  if (!fso.FileExists(pyScript)) {
    report("The merge script is missing:\n" + pyScript + "\n\nRestore it " +
           "(for example, download it again), then run install_sendto_shortcut.ps1.");
    return EXIT_NO_PYTHON;
  }

  workDir = pickWorkDir();
  if (!workDir) {
    var sysTemp = getEnv("TEMP") || "not set";
    report("Windows' temporary folder (" + sysTemp + ") is missing or cannot " +
           "be written to, and neither can " + vendorRoot() + "\\tmp. This " +
           "usually means the disk is full.\n\nFix: free some disk space (or " +
           "make sure the TEMP setting points to an existing folder), then " +
           "retry the merge.");
    return EXIT_NO_TEMP;
  }

  if (!isHealth) {
    var argsFile = newTemp();
    var ts = fso.OpenTextFile(argsFile, 2, true, -1);   // UTF-16
    for (var i = 0; i < args.length; i++) ts.WriteLine(args[i]);
    ts.Close();
    setEnv("MERGE_PDF_ARGS", argsFile);
  }

  var cands = candidates();
  var rejected = [];      // candidates that failed the probe
  var deferrals = [];     // {p, reason, cached}: started, but no components
  var seen = {};
  for (var c = 0; c < cands.length; c++) {
    var cand = cands[c];
    var bad = precheck(cand);
    if (bad) {
      rejected.push(bad);
      if (cand.isOverride) notes.push("note: python_override.txt ignored -- " + bad);
      continue;
    }
    var p = probe(cand);
    if (!p.ok) {
      var why = describe(cand) + ": " + p.why;
      rejected.push(why);
      if (cand.isOverride) notes.push("note: python_override.txt ignored -- " + why);
      continue;
    }
    var key = p.exe.toLowerCase();
    if (seen[key]) continue;
    seen[key] = true;
    var r = runScript(p, mode, !isHealth, extraFlags);
    if (r.deferred) {
      deferrals.push({ p: p, reason: r.reason, cached: r.cached });
      notes.push("skipped Python " + p.ver + " at " + p.exe + ": " + oneLine(r.reason));
      continue;
    }
    return finish(r, p, mode);
  }

  // Nothing worked. A deferral that only repeated a remembered failure gets
  // one fresh attempt now -- it is the last resort, so the user must see a
  // current verdict, not a cached one.
  for (var d = 0; d < deferrals.length; d++) {
    if (!deferrals[d].cached) continue;
    var r2 = runScript(deferrals[d].p, mode, false, extraFlags);
    if (!r2.deferred) return finish(r2, deferrals[d].p, mode);
    deferrals[d].reason = r2.reason;
  }

  var msg;
  if (deferrals.length) {
    var reasons = [];
    for (var k = 0; k < deferrals.length; k++) reasons.push(deferrals[k].reason);
    msg = "The merge cannot run: no Python on this computer could load its " +
          "Word/PDF components.\n\n" + reasons.join("\n\n") +
          (rejected.length ? "\n\nOther Python candidates were unusable:" + listLines(rejected) : "");
  } else {
    msg = "No usable Python " + MIN_MAJOR + "." + MIN_MINOR + "+ was found on " +
          "this computer.\n\n" +
          (rejected.length
            ? "Checked:" + listLines(rejected)
            : "Nothing was found via the py launcher (pyw.exe), pythonw.exe " +
              "on PATH, or the usual install folders (C:\\PythonNN, Program " +
              "Files, AppData\\Local\\Programs\\Python, the Python install manager).") +
          "\n\nFix: install Python 3 from python.org (or 'winget install " +
          "Python.PythonManager'), then simply retry the merge -- nothing " +
          "else needs reconfiguring.";
  }
  if (isHealth) {
    for (var n = 0; n < notes.length; n++) WScript.Echo(notes[n]);
    WScript.Echo("FAIL: " + oneLine(msg));
    return deferrals.length ? 1 : EXIT_NO_PYTHON;
  }
  report(msg);
  return deferrals.length ? 1 : EXIT_NO_PYTHON;
}

var exitCode;
try {
  exitCode = main();
} catch (e) {
  report("The launcher itself failed: " + errText(e) +
         "\n\nRun check_merge_health.ps1 in:\n" + scriptDir);
  exitCode = EXIT_LAUNCHER_BUG;
}
for (var t = 0; t < tempFiles.length; t++) deleteQuietly(tempFiles[t]);
WScript.Quit(exitCode);
