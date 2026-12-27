"""Stand-in for pip, used by test_pdf_merge.py via MERGE_PDF_PIP_CMD.

FAKE_PIP_MODE selects the behaviour. Failure transcripts reproduce real pip
output: the formats of lines captured from real pip 25 runs (offline index,
refused proxy, no pywin32 wheel) and pip's documented messages for the rest --
so the classifier is tested against what pip prints, not against text written
to match it.

  copy            "installs" by copying FAKE_PIP_SOURCE into --target (fast,
                  offline); exits 0
  copy-pinned-broken  as copy, but when asked for pinned versions it delivers
                  a pypdf whose API changed (the unpinned call gets a good one)
  copy-api-broken as copy, but always with the API-changed pypdf
  pin-then-copy   pinned request: a reachable index that only lists versions
                  outside the pins; unpinned request: as copy
  warnings-then-crash  retried TLS-EOF and proxy WARNINGs, then the real
                  error: a locked file
  (FAKE_PIP_CALLS, if set, names a file that records each call's arguments)
  no-pip          the interpreter has no pip module
  exception       pip crashed; only the traceback's last line says why
  ssl             HTTPS interception / clock skew: certificate check fails
  timeout-then-nowheel  one transient read timeout, then the real failure:
                  no pywin32 build for this Python
  disk-full       the disk filled up while installing
  custom-index    a configured mirror that lacks pywin32
"""
import os
import shutil
import sys

mode = os.environ.get("FAKE_PIP_MODE", "no-pip")
args = sys.argv[1:]
if os.environ.get("FAKE_PIP_CALLS"):        # record each call's arguments
    with open(os.environ["FAKE_PIP_CALLS"], "a", encoding="utf-8") as fh:
        fh.write(" ".join(args) + "\n")

# A future pypdf whose API changed: imports fine, lacks what the tool calls.
BROKEN_PYPDF = ("__version__ = '99.0'\n"
                "class PdfWriter:\n    pass\n"
                "class PdfReader:\n    pass\n")

pinned = any("==" in a or "<" in a for a in args)
# Two-set scenarios: the known-good (pinned) call fails one way, the newest
# (unpinned) call another.
if mode == "pinned-crash-newest-broken":
    mode = "exception" if pinned else "copy-api-broken"
elif mode == "pin-then-api-broken":
    mode = "pin-then-copy" if pinned else "copy-api-broken"
if mode == "pin-then-copy":
    # A reachable index that lists versions, none of them in the pinned range.
    if pinned:
        sys.stderr.write(
            "Collecting docx2pdf==0.1.8\n"
            "  Using cached docx2pdf-0.1.8-py3-none-any.whl.metadata (3.3 kB)\n"
            "ERROR: Could not find a version that satisfies the requirement "
            "pypdf<8,>=6 (from versions: 1.26.0, 3.17.4, 8.0.0, 8.1.0)\n"
            "ERROR: No matching distribution found for pypdf<8,>=6\n")
        sys.exit(1)
    mode = "copy"

if mode in ("copy", "copy-pinned-broken", "copy-api-broken"):
    target = args[args.index("--target") + 1]
    shutil.copytree(os.environ["FAKE_PIP_SOURCE"], target, dirs_exist_ok=True)
    marker = os.path.join(target, ".complete")
    if os.path.exists(marker):  # the copied live folder carries one; the
        os.remove(marker)       # tool must write its own
    if mode == "copy-api-broken" or (mode == "copy-pinned-broken" and pinned):
        with open(os.path.join(target, "pypdf", "__init__.py"), "w") as fh:
            fh.write(BROKEN_PYPDF)
    print("Successfully installed colorama docx2pdf pypdf pywin32 tqdm")
    sys.exit(0)

RETRY = ("WARNING: Retrying (Retry(total=4, connect=None, read=None, "
         "redirect=None, status=None)) after connection broken by ")

transcripts = {
    "no-pip": (1, "%s: No module named pip\n" % sys.executable),
    "exception": (2, (
        "Collecting docx2pdf\n"
        "  Using cached docx2pdf-0.1.8-py3-none-any.whl.metadata (3.3 kB)\n"
        "ERROR: Exception:\n"
        "Traceback (most recent call last):\n"
        '  File "pip\\_internal\\cli\\base_command.py", line 105, in _run_wrapper\n'
        '  File "pip\\_internal\\utils\\filesystem.py", line 71, in replace\n'
        "PermissionError: [WinError 5] Access is denied: "
        "'C:\\\\scan\\\\locked.dll'\n")),
    "ssl": (1, (
        RETRY + "'SSLError(SSLCertVerificationError(1, '[SSL: "
        "CERTIFICATE_VERIFY_FAILED] certificate verify failed: unable to get "
        "local issuer certificate (_ssl.c:1028)'))': /simple/docx2pdf/\n"
        "Could not fetch URL https://pypi.org/simple/docx2pdf/: There was a "
        "problem confirming the ssl certificate: HTTPSConnectionPool(host="
        "'pypi.org', port=443): Max retries exceeded with url: /simple/"
        "docx2pdf/ (Caused by SSLError(SSLCertVerificationError(1, '[SSL: "
        "CERTIFICATE_VERIFY_FAILED] certificate verify failed'))) - skipping\n"
        "ERROR: Could not find a version that satisfies the requirement "
        "docx2pdf (from versions: none)\n"
        "ERROR: No matching distribution found for docx2pdf\n")),
    "timeout-then-nowheel": (1, (
        "Collecting docx2pdf\n"
        "  Using cached docx2pdf-0.1.8-py3-none-any.whl.metadata (3.3 kB)\n"
        + RETRY + "'ReadTimeoutError(\"HTTPSConnectionPool(host='pypi.org', "
        "port=443): Read timed out. (read timeout=15)\")': /simple/pypdf/\n"
        "Collecting pypdf\n"
        "  Using cached pypdf-7.1.0-py3-none-any.whl.metadata (7.6 kB)\n"
        "ERROR: Could not find a version that satisfies the requirement "
        "pywin32 (from versions: none)\n"
        "ERROR: No matching distribution found for pywin32\n")),
    "warnings-then-crash": (2, (
        RETRY + "'SSLError(SSLEOFError(8, '[SSL: UNEXPECTED_EOF_WHILE_READING] "
        "EOF occurred in violation of protocol (_ssl.c:1028)'))': /simple/pypdf/\n"
        + RETRY + "'ProxyError('Unable to connect to proxy', "
        "RemoteDisconnected('Remote end closed connection without "
        "response'))': /simple/pywin32/\n"
        "Collecting docx2pdf\nCollecting pypdf\nCollecting pywin32\n"
        "Installing collected packages: pywin32, pypdf, docx2pdf\n"
        "ERROR: Exception:\n"
        "Traceback (most recent call last):\n"
        '  File "pip\\_internal\\cli\\base_command.py", line 105, in _run_wrapper\n'
        "PermissionError: [WinError 5] Access is denied: "
        "'C:\\\\scan\\\\pythoncom315.dll'\n")),
    # --- pip 26.2.2, captured verbatim against a local test index ---
    "pip26-connection-failed": (1, (
        "Looking in indexes: http://127.0.0.1:65092/simple\n"
        "Collecting docx2pdf==0.1.8\n"
        "  WARNING: Retrying (Retry(total=0, connect=None, read=None, redirect=None, status=None)) after connection broken by 'NewConnectionError(\"HTTPConnection(host='127.0.0.1', port=9): Failed to establish a new connection: [WinError 10061] No connection could be made because the target machine actively refused it\")': /files/docx2pdf-0.1.8-py3-none-any.whl\n"
        "error: connection-failed\n\n"
        "× Failed to connect to 127.0.0.1 while fetching http://127.0.0.1:9/files/docx2pdf-0.1.8-py3-none-any.whl\n"
        "╰─> [WinError 10061] No connection could be made because the target machine actively refused it\n\n"
        "hint: Are you connected to the Internet? If so, check whether your system can connect to 127.0.0.1 before trying again. There may be a firewall or proxy that's preventing the connection.\n")),
    "pip26-connection-timeout": (1, (
        "Looking in indexes: http://127.0.0.1:65111/simple\n"
        "Collecting docx2pdf==0.1.8\n"
        "  WARNING: Retrying (Retry(total=0, connect=None, read=None, redirect=None, status=None)) after connection broken by 'ReadTimeoutError(\"HTTPConnectionPool(host='127.0.0.1', port=65110): Read timed out. (read timeout=3.0)\")': /files/docx2pdf-0.1.8-py3-none-any.whl\n"
        "error: connection-timeout\n\n"
        "× Unable to fetch http://127.0.0.1:65110/files/docx2pdf-0.1.8-py3-none-any.whl\n"
        "╰─> 127.0.0.1 didn't respond within 3.0 seconds\n\n"
        "hint: This is probably a temporary issue with the remote server or the network connection. If this error persists, check the network configuration. There may be a firewall or proxy that's preventing the connection.\n")),
    "pip26-ssl-files": (1, (
        "Looking in indexes: http://127.0.0.1:65124/simple\n"
        "Collecting docx2pdf==0.1.8\n"
        "  WARNING: Retrying (Retry(total=0, connect=None, read=None, redirect=None, status=None)) after connection broken by 'SSLError(SSLCertVerificationError('A certificate chain processed, but terminated in a root certificate which is not trusted by the trust provider.'))': /files/docx2pdf-0.1.8-py3-none-any.whl\n"
        "error: ssl-verification-failed\n\n"
        "× Failed to establish a secure connection to 127.0.0.1 while fetching https://127.0.0.1:65121/files/docx2pdf-0.1.8-py3-none-any.whl\n"
        "╰─> ('A certificate chain processed, but terminated in a root certificate which is not trusted by the trust provider.',)\n\n"
        "hint: You may need to use --cert or check your proxy/firewall configuration\n")),
    "pip26-ssl-index": (1, (
        "Looking in indexes: https://127.0.0.1:65134/simple\n"
        "WARNING: Retrying (Retry(total=0, connect=None, read=None, redirect=None, status=None)) after connection broken by 'SSLError(SSLCertVerificationError('A certificate chain processed, but terminated in a root certificate which is not trusted by the trust provider.'))': /simple/docx2pdf/\n"
        "Could not fetch URL https://127.0.0.1:65134/simple/docx2pdf/: There was a problem confirming the ssl certificate: ('A certificate chain processed, but terminated in a root certificate which is not trusted by the trust provider.',) - skipping\n"
        "ERROR: Could not find a version that satisfies the requirement docx2pdf==0.1.8 (from versions: none)\n"
        "ERROR: No matching distribution found for docx2pdf==0.1.8\n")),
    "pip26-pywin32-page-drop": (1, (
        "Collecting docx2pdf==0.1.8\n"
        "  Downloading docx2pdf-0.1.8-py3-none-any.whl (1.1 kB)\n"
        "Collecting pypdf<8,>=6\n"
        "  Downloading pypdf-7.0.1-py3-none-any.whl (946 bytes)\n"
        "WARNING: Retrying (Retry(total=0, connect=None, read=None, redirect=None, status=None)) after connection broken by 'ConnectionResetError(10054, 'An existing connection was forcibly closed by the remote host', None, 10054, None)': /simple/pywin32/\n"
        "ERROR: Could not find a version that satisfies the requirement pywin32>=306 (from versions: none)\n"
        "ERROR: No matching distribution found for pywin32>=306\n")),
    "pip26-requires-python": (1, (
        "Collecting docx2pdf==0.1.8\n"
        "  Downloading docx2pdf-0.1.8-py3-none-any.whl (1.1 kB)\n"
        "ERROR: Ignored the following versions that require a different python version: 6.1.0 Requires-Python <3.15; 7.0.1 Requires-Python <3.15\n"
        "ERROR: Could not find a version that satisfies the requirement pypdf<8,>=6 (from versions: none)\n"
        "ERROR: No matching distribution found for pypdf<8,>=6\n")),
    # pip 26 labels a TLS connection cut mid-handshake "ssl-verification-
    # failed" too; the explanation shows it is not about the certificate.
    "pip26-tls-eof": (1, (
        "Collecting pywin32>=306\n"
        "  WARNING: Retrying (Retry(total=0, connect=None, read=None, redirect=None, status=None)) after connection broken by 'SSLError(SSLEOFError(8, '[SSL: UNEXPECTED_EOF_WHILE_READING] EOF occurred in violation of protocol (_ssl.c:1028)'))': /packages/pywin32-312-cp315-cp315-win_amd64.whl\n"
        "error: ssl-verification-failed\n\n"
        "× Failed to establish a secure connection to files.pythonhosted.org while fetching https://files.pythonhosted.org/packages/pywin32-312-cp315-cp315-win_amd64.whl\n"
        "╰─> [SSL: UNEXPECTED_EOF_WHILE_READING] EOF occurred in violation of protocol (_ssl.c:1028)\n\n"
        "hint: You may need to use --cert or check your proxy/firewall configuration\n")),
    # pip 26 under an ASCII-only console encoding: no "×"/"╰─>" marks.
    "pip26-ssl-files-ascii": (1, (
        "Collecting docx2pdf==0.1.8\n"
        "error: ssl-verification-failed\n\n"
        "Failed to establish a secure connection to 127.0.0.1 while fetching https://127.0.0.1:65121/files/docx2pdf-0.1.8-py3-none-any.whl\n"
        "('A certificate chain processed, but terminated in a root certificate which is not trusted by the trust provider.',)\n\n"
        "hint: You may need to use --cert or check your proxy/firewall configuration\n")),
    # One dropped request on pywin32's page, recovered on retry -- and still
    # no build: the verdict must stay "no build", not "network".
    "recovered-retry-nowheel": (1, (
        "Collecting docx2pdf==0.1.8\nCollecting pypdf<8,>=6\n"
        "WARNING: Retrying (Retry(total=4, connect=None, read=None, redirect=None, status=None)) after connection broken by 'ConnectionResetError(10054, 'An existing connection was forcibly closed by the remote host', None, 10054, None)': /simple/pywin32/\n"
        "ERROR: Could not find a version that satisfies the requirement pywin32>=306 (from versions: none)\n"
        "ERROR: No matching distribution found for pywin32>=306\n")),
    # pypdf versions excluded by Requires-Python AND tqdm's page given up on.
    "ignored-plus-tqdm-dropped": (1, (
        "Collecting docx2pdf==0.1.8\n"
        "WARNING: Retrying (Retry(total=0, connect=None, read=None, redirect=None, status=None)) after connection broken by 'ConnectionResetError(10054, 'An existing connection was forcibly closed by the remote host', None, 10054, None)': /simple/tqdm/\n"
        "ERROR: Ignored the following versions that require a different python version: 6.1.0 Requires-Python <3.15\n"
        "ERROR: Could not find a version that satisfies the requirement tqdm<5,>=4.41 (from versions: none)\n"
        "ERROR: No matching distribution found for tqdm<5,>=4.41\n")),
    "extra-index-nowheel": (1, (
        "Looking in indexes: https://pypi.org/simple, https://extra.example/simple\n"
        "Collecting docx2pdf==0.1.8\nCollecting pypdf<8,>=6\n"
        "ERROR: Could not find a version that satisfies the requirement "
        "pywin32>=306 (from versions: none)\n"
        "ERROR: No matching distribution found for pywin32>=306\n")),
    "disk-full": (1, (
        "Collecting docx2pdf\nCollecting pypdf\nCollecting pywin32\n"
        "Installing collected packages: pywin32, pypdf, docx2pdf\n"
        "ERROR: Could not install packages due to an OSError: [WinError 112] "
        "There is not enough space on the disk\n")),
    "custom-index": (1, (
        "Looking in indexes: https://mirror.corp.example/simple\n"
        "Collecting docx2pdf\nCollecting pypdf\n"
        "ERROR: Could not find a version that satisfies the requirement "
        "pywin32 (from versions: none)\n"
        "ERROR: No matching distribution found for pywin32\n")),
}
code, text = transcripts[mode]
sys.stderr.reconfigure(encoding="utf-8")  # as pip 26 writes its "×"/"╰─>"
sys.stderr.write(text)
sys.exit(code)
