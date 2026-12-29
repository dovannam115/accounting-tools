# Paths and update settings shared by server.py (the window) and worker.py (one run of a tool).
import os, sys

APP     = os.path.dirname(os.path.abspath(__file__))
ROOT    = os.path.dirname(APP)
ENGINES = os.path.join(APP, "engines")
DUMP    = os.path.join(APP, "dump")           # token, log, uploads
OUTPUT  = os.path.join(ROOT, "output")        # one folder per run: output\<Tool>\<date time>\
BACKUPS = os.path.join(ROOT, "backups")       # old settings files, each time one is replaced

if APP not in sys.path: sys.path.insert(0, APP)
VENDOR  = os.path.join(APP, "vendor")         # truststore (MIT)
if VENDOR not in sys.path: sys.path.append(VENDOR)

# folder name of each tool under output\
TOOLS = {"debt": "Debt_Report", "pias": "PIAS_Fix", "offset": "Offset_5111", "update": "_update"}

# Settings files the user edits on this PC. Update replaces one only while it is still the shipped copy
# (its hash is the one recorded at the last install / update), so a file edited here is never overwritten.
SETTINGS = {
    "config":  os.path.join(ENGINES, "debt", "Config", "config.xlsx"),
    "units":   os.path.join(ENGINES, "pias", "Unit_Codes.xlsx"),
    "rates":   os.path.join(ENGINES, "offset", "Offset_Rates.xlsx"),
}

# Where "Update" looks for new versions. app\update.json wins when it names a repo.
REPO = {"repo": "dovannam115/accounting-tools", "branch": "main", "token": ""}


def update_cfg():
    import json
    out = dict(REPO)
    try:
        j = json.load(open(os.path.join(APP, "update.json"), encoding="utf-8"))
        if j.get("repo"): out.update({k: v for k, v in j.items() if v or k == "token"})
    except Exception:
        pass
    return out


# The office LAN opens HTTPS and signs it again with the company certificate. Windows trusts it, Python's own
# list does not (CERTIFICATE_VERIFY_FAILED), so truststore lets Windows verify, and curl.exe is the fallback.
_CTX = []


def _ctx():
    import ssl
    if not _CTX:
        try:
            import truststore
            _CTX.append(truststore.SSLContext(ssl.PROTOCOL_TLS_CLIENT))
        except Exception:
            _CTX.append(ssl.create_default_context())
    return _CTX[0]


def _curl(url, headers, timeout):
    import subprocess, urllib.request
    exe = os.path.join(os.environ.get("SystemRoot") or r"C:\Windows", "System32", "curl.exe")
    if not os.path.exists(exe): raise OSError("no curl.exe on this PC")
    cmd = [exe, "-sS", "-f", "-L", "--ssl-no-revoke", "--max-time", str(int(timeout))]
    proxy = urllib.request.getproxies().get("https")
    if proxy: cmd += ["--proxy", proxy]
    for k, v in headers.items(): cmd += ["-H", "%s: %s" % (k, v)]
    p = subprocess.run(cmd + [url], stdin=subprocess.DEVNULL, capture_output=True, timeout=timeout + 15,
                       creationflags=0x08000000 if os.name == "nt" else 0)
    if p.returncode:
        raise OSError("curl.exe exit %d: %s" % (p.returncode, p.stderr.decode("utf-8", "replace").strip()[:200]))
    return p.stdout


def http_get(url, token="", timeout=25):
    """Every download of the tool goes through here. HTTP errors (404...) raise HTTPError as usual."""
    import ssl, urllib.request, urllib.error
    h = {"User-Agent": "AccountingTools", "Cache-Control": "no-cache"}
    if token: h["Authorization"] = "Bearer " + token
    try:
        with urllib.request.urlopen(urllib.request.Request(url, headers=h), timeout=timeout, context=_ctx()) as r:
            return r.read()
    except urllib.error.HTTPError:
        raise
    except urllib.error.URLError as ex:
        if not isinstance(ex.reason, ssl.SSLError): raise
        first = ex.reason
    try:
        return _curl(url, h, timeout)
    except Exception as ex:
        raise urllib.error.URLError("%s; %s" % (first, ex))


def writable(path):
    """Clear the Read-only mark of one file: with it no update could write the file."""
    import stat
    try:
        if os.path.isfile(path) and not os.access(path, os.W_OK): os.chmod(path, stat.S_IREAD | stat.S_IWRITE)
    except OSError:
        pass
