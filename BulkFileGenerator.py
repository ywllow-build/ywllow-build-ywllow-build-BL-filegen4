r"""
BulkFileGenerator.py: starts the Bulk File Generator.

Double-click the .exe (or run `python BulkFileGenerator.py`): the app opens in its own
window (Microsoft Edge WebView2, part of Windows 10 and 11). The page calls this program
directly through the window: no web server is started and no network port is opened.
Closing the window stops the app; if a batch is still running, it asks first.
Nothing leaves this computer.

The project list (config.json) and the page (ui.html) are built INTO the .exe by
build_exe.bat (see make_bundle.py), so people using the .exe see no .py, .json or
.html files. To change the projects: edit config.json in the build folder and build again.

Where projects are kept: Projects\<project>\ next to the .exe (or in
Documents\BulkFileGenerator when that folder can't be written to), or in the shared
folder from config.json. Each project has its Tracker\ (numbers used), Output\ (default
place for generated files) and its saved settings.
"""
import json
import multiprocessing
import os
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import uuid
import zipfile
import base64
import io
import logging
from logging.handlers import RotatingFileHandler
from urllib.parse import parse_qs, urlparse

import bulk_engine as be

try:
    # _bundled.py only exists while build_exe.bat runs (make_bundle.py writes it, then it is packed into
    # the .exe and deleted), so code editors can't find it. That's expected: the line below tells them so.
    import _bundled  # type: ignore  # noqa: F401  (project list + page, compiled into the .exe)
except ImportError:      # running from source: read config.json and ui.html from this folder
    _bundled = None

APP_NAME = "Bulk File Generator"
REQUIRED_ENGINE_VERSION = 20


def engine_mismatch():
    """bulk_engine.py, BulkFileGenerator.py and ui.html must come from the same version."""
    found = getattr(be, "ENGINE_VERSION", None)
    if found != REQUIRED_ENGINE_VERSION:
        return (f"The app's files don't match: bulk_engine.py is version {found or 'old'}, "
                f"BulkFileGenerator.py needs version {REQUIRED_ENGINE_VERSION}. Replace bulk_engine.py, "
                f"BulkFileGenerator.py and ui.html with the same latest copies, then run build_exe.bat again.")
    return None
MAX_UPLOAD_BYTES = 100 * 1024 * 1024


# ----------------------------------------------------------------- paths
def app_dir():
    """Folder of the .exe when frozen, else folder of this script."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def resource_path(name):
    """Bundled read-only files (ui.html) live in _MEIPASS when frozen."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)


def _is_temporary(path):
    """Windows runs an .exe opened from inside a zip (or a download preview) from a temp folder
    that is deleted afterwards; projects saved there would be lost."""
    if os.name != "nt":
        return False
    p = os.path.normcase(os.path.abspath(path))
    tmp = os.path.normcase(os.path.abspath(tempfile.gettempdir()))
    return (p == tmp or p.startswith(tmp + os.sep)
            or any(m in p for m in ("\\temp\\", "\\rar$", "\\7zo", "\\inetcache\\", "\\temporary internet files\\")))


def _writable(folder):
    try:
        os.makedirs(folder, exist_ok=True)
        probe = os.path.join(folder, f".write_test_{os.getpid()}")
        with open(probe, "w") as f:
            f.write("ok")
        os.remove(probe)
        return True
    except OSError:
        return False


def data_dir():
    """Where Projects\\ lives: next to the .exe, unless that folder is temporary or read-only;
    then Documents\\BulkFileGenerator, so projects and counters are never lost."""
    base = app_dir()
    if not _is_temporary(base) and _writable(os.path.join(base, "Projects")):
        return base
    alt = os.path.join(os.path.expanduser("~"), "Documents", "BulkFileGenerator")
    os.makedirs(alt, exist_ok=True)
    return alt


BASE_DIR = app_dir()
DATA_DIR = data_dir()
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")
OLD_TRACKER_ROOT = os.path.join(BASE_DIR, "Tracker")          # before engine 18: Tracker\\<project>
PROJECTS_ROOT = os.path.join(DATA_DIR, "Projects")
KNOWN_TYPES = (".xlsx", ".xls", ".txt", ".csv", ".dat", ".in")
USED_TEXTS_FILE = "used_names_and_txnids.json"
RESET_LOG = "reset_log.txt"
PROJECT_FILE = "project.json"
DEFAULT_PROJECT_START = 99999999
UPLOAD_DIR = tempfile.mkdtemp(prefix="bulkgen_uploads_")

UPDATE_TASK = "Update file names / column data"
CREATE_TASK = "Create new bulk files"
BUILT_IN_TASKS = {
    "Create new bulk files": {"extensions": [".xlsx", ".xls", ".txt", ".csv"], "kind": "create"},
    UPDATE_TASK: {"extensions": [".xlsx", ".xls", ".txt", ".csv"], "kind": "update"},
}
DEFAULT_SHARED = {"use": False, "path": "\\\\fileserver\\Teams\\BulkFileGenerator"}
DEFAULT_CONFIG = {
    "projects": ["Project Alpha", "Project Beta", "Project Gamma"],
    "tasks": BUILT_IN_TASKS,
}


def _complete_config(cfg):
    """Fills in defaults and any built-in task the config doesn't list yet.
    Returns (cfg, whether a built-in task had to be added)."""
    cfg.setdefault("projects", DEFAULT_CONFIG["projects"])
    shared = cfg.setdefault("shared_folder", dict(DEFAULT_SHARED))
    if not isinstance(shared, dict):
        cfg["shared_folder"] = shared = dict(DEFAULT_SHARED)
    for k, v in DEFAULT_SHARED.items():
        shared.setdefault(k, v)
    free = cfg.setdefault("free_projects", {})
    if not isinstance(free, dict):
        cfg["free_projects"] = free = {}
    for name in free:
        if name not in cfg["projects"]:
            cfg["projects"].append(name)
    tasks = cfg.setdefault("tasks", {})
    added = False
    for name, spec in BUILT_IN_TASKS.items():
        if name not in tasks:
            tasks[name] = dict(spec)
            added = True
    for name, spec in tasks.items():
        spec.setdefault("kind", "update" if name == UPDATE_TASK else "create")
        spec.setdefault("extensions", [".xlsx"])
        # the built-in tasks also handle .xls (since engine 8) and .txt (since engine 9)
        if name in BUILT_IN_TASKS:
            for x in (".xls", ".txt", ".csv"):
                if x not in spec["extensions"]:
                    spec["extensions"].append(x)
    return cfg, added


def load_config():
    """Projects and tasks for the dropdowns. In the .exe they come from inside the .exe
    (nothing to see or edit next to it); from source, config.json in this folder is used."""
    if _bundled is not None:
        return _complete_config(json.loads(json.dumps(_bundled.CONFIG)))[0]
    if not os.path.exists(CONFIG_PATH):
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(DEFAULT_CONFIG, f, indent=2)
        return json.loads(json.dumps(DEFAULT_CONFIG))
    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            cfg = json.load(f)
    except Exception:
        return json.loads(json.dumps(DEFAULT_CONFIG))
    cfg, added = _complete_config(cfg)
    if added:
        try:
            with open(CONFIG_PATH, "w", encoding="utf-8") as f:
                json.dump(cfg, f, indent=2)
        except OSError:
            pass
    return cfg


SHARED = {"folder": "", "root": None, "ok": None, "error": "", "last": "", "pending": set(), "busy": False}
SHARED_LOCK = threading.Lock()
MIRROR_SKIP_DIRS = {"Output"}            # generated files stay on this computer only


def use_shared_folder(cfg):
    r"""With "shared_folder": {"use": true, "path": ...} in the config, the app keeps working in
    its local Projects folder as always, and also keeps a copy of every project's trackers,
    saved settings and project details in the shared folder, under this computer's name:
    <path>\<computer>\Projects\<project>. The copy is made in the background after each
    change; if the folder can't be reached, the app carries on locally and copies later."""
    shared = cfg.get("shared_folder") or {}
    path = os.path.expandvars(str(shared.get("path") or "").strip())
    if not shared.get("use") or not path:
        SHARED.update(folder="", root=None)
        return
    SHARED.update(folder=path, root=os.path.join(path, socket.gethostname(), "Projects"))
    mirror_later()


def mirror_later():
    """Marks every project to be copied to the shared folder and starts the copy if it isn't
    already running. Only files that changed are copied."""
    if not SHARED["root"]:
        return
    try:
        names = [n for n in os.listdir(PROJECTS_ROOT) if os.path.isdir(os.path.join(PROJECTS_ROOT, n))]
    except OSError:
        names = []
    with SHARED_LOCK:
        SHARED["pending"].update(names)
        if SHARED["busy"]:
            return
        SHARED["busy"] = True
    threading.Thread(target=_mirror, daemon=True).start()


def _copy_project(src, dst):
    for root, dirs, files in os.walk(src):
        rel = os.path.relpath(root, src)
        if rel == ".":
            dirs[:] = [d for d in dirs if d not in MIRROR_SKIP_DIRS]
        target = dst if rel == "." else os.path.join(dst, rel)
        os.makedirs(target, exist_ok=True)
        for name in files:
            if name == LOCK_NAME or name.endswith(".lock"):
                continue
            a, b = os.path.join(root, name), os.path.join(target, name)
            st = os.stat(a)
            try:
                bt = os.stat(b)
                if bt.st_size == st.st_size and int(bt.st_mtime) == int(st.st_mtime):
                    continue
            except OSError:
                pass
            shutil.copy2(a, b)


def _mirror():
    while True:
        with SHARED_LOCK:
            if not SHARED["pending"] or not SHARED["root"]:
                SHARED["busy"] = False
                return
            todo = sorted(SHARED["pending"])
            SHARED["pending"].clear()
        try:
            if not os.path.isdir(SHARED["folder"]):
                raise OSError(f"{SHARED['folder']} can't be reached")
            for project in todo:
                src = os.path.join(PROJECTS_ROOT, project)
                if os.path.isdir(src):
                    _copy_project(src, os.path.join(SHARED["root"], project))
            SHARED.update(ok=True, error="", last=time.strftime("%d/%m/%Y %H:%M"))
        except OSError as e:
            LOG.warning("copy to the shared folder failed: %s", e)
            with SHARED_LOCK:
                SHARED["pending"].update(todo)
                SHARED["busy"] = False
            SHARED.update(ok=False, error=str(e))
            return


def shared_status():
    if not SHARED["root"]:
        return {"on": False}
    return {"on": True, "folder": SHARED["root"], "ok": SHARED["ok"], "error": SHARED["error"], "last": SHARED["last"]}


def who():
    """The Windows user and computer, written into each tracker line."""
    user = os.environ.get("USERNAME") or os.environ.get("USER") or ""
    return f"{user} on {socket.gethostname()}" if user else socket.gethostname()


def slug(text):
    return re.sub(r"[^A-Za-z0-9_]+", "_", str(text)).strip("_") or "default"


def custom_projects():
    """Projects made with 'Create a project': folders in Projects\\ that hold a project.json."""
    try:
        names = [n for n in os.listdir(PROJECTS_ROOT)
                 if os.path.isfile(os.path.join(PROJECTS_ROOT, n, PROJECT_FILE))]
    except OSError:
        return []
    builtin = {b.lower() for b in load_config()["projects"]}
    return sorted((n for n in names if n.lower() not in builtin), key=str.lower)


OWN_PROJECT_EXTRA = (be.ANY_FILE,)


def free_builtin():
    """Built-in projects without fixed rules (BPH): {name: [file types]}."""
    return {k: [str(x).lower() for x in v] for k, v in (load_config().get("free_projects") or {}).items()}


def is_custom(project):
    """True for projects without fixed rules: the ones made with Create a project, and BPH."""
    return project in free_builtin() or project in custom_projects()


def allowed_types(project, task):
    """The file types step 3 offers for this project and task."""
    free = free_builtin()
    if project in free:
        return list(free[project])
    base = list((load_config()["tasks"].get(task) or {}).get("extensions") or [])
    return base + (list(OWN_PROJECT_EXTRA) if project in custom_projects() else [])


def all_projects():
    built_in = load_config()["projects"]
    return built_in + [p for p in custom_projects() if p.lower() not in {b.lower() for b in built_in}]


def project_dir(project):
    return os.path.join(PROJECTS_ROOT, project if is_custom(project) else be.safe_name(project))


def type_key(extension):
    """The file type a tracker folder is for: xlsx, xls, txt, csv, dat, in, or other."""
    x = str(extension or "").lower()
    if x == be.ANY_FILE:
        return "other"
    if not x.startswith(".") or os.sep in x or "/" in x:
        x = os.path.splitext(x)[1]
    return x.lstrip(".") if x in KNOWN_TYPES else "other"


def selected_type(data, fallback_path):
    """The extension chosen in step 3 (sent by the page), else the file's own."""
    x = str(data.get("extension") or "").lower()
    if x == be.ANY_FILE or x in KNOWN_TYPES:
        return x
    x = os.path.splitext(str(fallback_path))[1].lower()
    return x if x in KNOWN_TYPES else be.ANY_FILE


def tracker_dir_for(project, extension):
    return os.path.join(project_dir(project), "Tracker", "Tracker_" + type_key(extension))


def _project_meta(project):
    try:
        with open(os.path.join(PROJECTS_ROOT, project, PROJECT_FILE), encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def start_values(project, extension):
    """The numbers a new tracker folder starts from (and the reset setting suggests)."""
    if is_custom(project):
        meta = _project_meta(project)
        return {"fn": int(meta.get("file_start") or DEFAULT_PROJECT_START),
                "txn": int(meta.get("txn_start") or DEFAULT_PROJECT_START),
                "pfn": int(meta.get("prefix_file_start") or meta.get("file_start") or DEFAULT_PROJECT_START),
                "ptxn": int(meta.get("prefix_txn_start") or meta.get("txn_start") or DEFAULT_PROJECT_START)}
    seed = be.TXT_COUNTER_SEED if be.tracker_kind(extension) in ("txt", "csv") else be.DEFAULT_COUNTER_SEED
    return {"fn": seed, "txn": seed, "pfn": None, "ptxn": None}


def _counter_files(project, extension):
    """[(file name, key in start_values)] of a tracker folder."""
    if is_custom(project):
        return [("filename_Numbercounter.txt", "fn"), ("TxnID_columnNumberCounter.txt", "txn"),
                (be.PREFIX_FILENAME_TRACKER, "pfn"), (be.PREFIX_TXNID_TRACKER, "ptxn")]
    kind = be.tracker_kind(extension)
    if kind == "txt":
        return [(be.TXT_FILENAME_TRACKER, "fn"), (be.TXT_TXNID_TRACKER, "txn")]
    if kind == "csv":
        return [(be.CSV_FILENAME_TRACKER, "fn"), (be.CSV_TXNID_TRACKER, "txn")]
    return [("filename_Numbercounter.txt", "fn"), ("TxnID_columnNumberCounter.txt", "txn")]


def ensure_tracker(project, extension):
    """Projects\\<project>\\Tracker\\Tracker_<type>, made on first use. Counters already in use
    carry on from where they are: Netpay's from Tracker\\Netpay (before engine 18), your own
    projects' from their shared Tracker\\ files (engines 12-17), else the starting numbers."""
    tdir = tracker_dir_for(project, extension)
    if os.path.isdir(tdir) and os.listdir(tdir):
        return tdir
    os.makedirs(tdir, exist_ok=True)
    custom = is_custom(project)
    old_dir = os.path.join(PROJECTS_ROOT, project, "Tracker") if custom else os.path.join(OLD_TRACKER_ROOT, slug(project))
    starts = start_values(project, extension)
    for fname, key in _counter_files(project, extension):
        old = os.path.join(old_dir, fname)
        value = starts[key]
        if os.path.isfile(old):
            try:
                value = be.Tracker._read(old)
            except be.TrackerError:
                pass
        be.Tracker._write(os.path.join(tdir, fname), value)
    if custom:
        with open(os.path.join(tdir, be.ONE_TRACKER_MARK), "w", encoding="utf-8") as f:
            f.write("Counters of your own project for this file type. Numbers at the start of a value or "
                    "file name come from the prefix counters.\n")
    return tdir


def tracker_for(project, extension):
    tdir = ensure_tracker(project, extension)
    return be.Tracker(tdir, kind="excel" if is_custom(project) else be.tracker_kind(extension))


def default_output_for(project):
    return os.path.join(project_dir(project), "Output")


def load_used(project):
    try:
        with open(os.path.join(project_dir(project), "Tracker", USED_TEXTS_FILE), encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def remember_used(project, extension, naming, updates):
    """Keeps the file names and TxnID texts used for each file type, so the page can warn when
    one is reused for another type (Netpay doesn't allow repeated TxnIDs across types)."""
    spec = be.naming_spec(naming)
    names = [spec["name"]] if spec["name"].strip("_ ") else []
    txns = []
    for u in updates or []:
        logic = u.get("logic") or {}
        if logic.get("mode") == be.MODE_TXN and str(logic.get("txn_prefix") or "").strip():
            txns.append(str(logic["txn_prefix"]))
        if u.get("txt") and u.get("type") == "txn" and str(u.get("prefix") or "").strip():
            txns.append(str(u["prefix"]))
    if not names and not txns:
        return
    data = load_used(project)
    entry = data.setdefault(type_key(extension), {"names": [], "txnids": []})
    for key, items in (("names", names), ("txnids", txns)):
        for it in items:
            if it in entry[key]:
                entry[key].remove(it)
            entry[key].insert(0, it)
        del entry[key][20:]
    path = os.path.join(project_dir(project), "Tracker", USED_TEXTS_FILE)
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path + ".tmp", "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
        os.replace(path + ".tmp", path)
    except OSError:
        pass


def reset_counters(project, extension, everything, values):
    """Sets the counters of one file type (or every file type of the project) to new numbers,
    and writes what changed to Tracker\\reset_log.txt."""
    clean = {}
    for key in ("fn", "txn", "pfn", "ptxn"):
        if values.get(key) in (None, ""):
            continue
        try:
            v = int(values[key])
        except (TypeError, ValueError):
            raise ValueError("The new numbers must be whole numbers.")
        if v < be.LOWEST_ALLOWED_NUMBER:
            raise ValueError(f"The new numbers must be {be.LOWEST_ALLOWED_NUMBER} or more.")
        clean[key] = v
    if not clean:
        raise ValueError("Type at least one new number.")
    root = os.path.join(project_dir(project), "Tracker")
    if everything:
        exts = [n[len("Tracker_"):] for n in sorted(os.listdir(root)) if n.startswith("Tracker_")] if os.path.isdir(root) else []
        exts = [("." + e) if e != "other" else be.ANY_FILE for e in exts] or [extension]
    else:
        exts = [extension]
    lines = []
    for ext in exts:
        tdir = ensure_tracker(project, ext)
        with be._FileLock(os.path.join(tdir, ".tracker.lock")):
            for fname, key in _counter_files(project, ext):
                if key not in clean:
                    continue
                path = os.path.join(tdir, fname)
                try:
                    old = be.Tracker._read(path)
                except be.TrackerError:
                    old = "?"
                be.Tracker._write(path, clean[key])
                lines.append(f"{time.strftime('%Y-%m-%d %H:%M:%S')}  Tracker_{type_key(ext)}\\{fname}: {old} -> {clean[key]}")
    if everything and is_custom(project):
        meta_path = os.path.join(PROJECTS_ROOT, project, PROJECT_FILE)
        meta = _project_meta(project)
        for key, mk in (("fn", "file_start"), ("txn", "txn_start"), ("pfn", "prefix_file_start"), ("ptxn", "prefix_txn_start")):
            if key in clean:
                meta[mk] = clean[key]
        with open(meta_path, "w", encoding="utf-8") as f:
            json.dump(meta, f, indent=2, ensure_ascii=False)
    os.makedirs(root, exist_ok=True)
    with open(os.path.join(root, RESET_LOG), "a", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    return len(exts)


def create_project(name, file_start, txn_start, p_file_start=None, p_txn_start=None):
    if not name.strip():
        raise ValueError("Type a name for the project.")
    name = be.safe_name(name)
    folder = os.path.join(PROJECTS_ROOT, name)
    if (name.lower() not in {p.lower() for p in all_projects()} and os.path.isfile(os.path.join(folder, REMOVED_FILE))
            and not os.path.exists(os.path.join(folder, PROJECT_FILE))):
        os.replace(os.path.join(folder, REMOVED_FILE), os.path.join(folder, PROJECT_FILE))
        return folder
    if name.lower() in {p.lower() for p in all_projects()} or os.path.exists(os.path.join(PROJECTS_ROOT, name)):
        raise ValueError(f"A project called {name} already exists.")
    p_file_start = file_start if p_file_start is None else p_file_start
    p_txn_start = txn_start if p_txn_start is None else p_txn_start
    for label, v in (("First file number", file_start), ("First TxnID number", txn_start),
                     ("First prefix file number", p_file_start), ("First prefix number", p_txn_start)):
        if not isinstance(v, int) or v < be.LOWEST_ALLOWED_NUMBER:
            raise ValueError(f"{label} must be a whole number from {be.LOWEST_ALLOWED_NUMBER}.")
    folder = os.path.join(PROJECTS_ROOT, name)
    os.makedirs(os.path.join(folder, "Tracker"))
    os.makedirs(os.path.join(folder, "Output"), exist_ok=True)
    with open(os.path.join(folder, PROJECT_FILE), "w", encoding="utf-8") as f:
        json.dump({"name": name, "created": time.strftime("%Y-%m-%d %H:%M:%S"),
                   "file_start": file_start, "txn_start": txn_start,
                   "prefix_file_start": p_file_start, "prefix_txn_start": p_txn_start}, f, indent=2,
                  ensure_ascii=False)
    return folder


REMOVED_FILE = "project.removed.json"


def removed_projects():
    """Projects taken out of the list whose folders are still there."""
    try:
        names = [n for n in os.listdir(PROJECTS_ROOT)
                 if os.path.isfile(os.path.join(PROJECTS_ROOT, n, REMOVED_FILE))
                 and not os.path.isfile(os.path.join(PROJECTS_ROOT, n, PROJECT_FILE))]
    except OSError:
        return []
    return sorted(names, key=str.lower)


def restore_project(name):
    folder = os.path.join(PROJECTS_ROOT, name)
    if name not in removed_projects():
        raise ValueError("That project can't be restored: its folder is gone.")
    if name.lower() in {p.lower() for p in all_projects()}:
        raise ValueError(f"A project called {name} already exists.")
    os.replace(os.path.join(folder, REMOVED_FILE), os.path.join(folder, PROJECT_FILE))
    return folder


def recycle_bin_ok(path):
    """True when Windows can put this folder in the Recycle Bin (not on a network drive)."""
    if os.name != "nt":
        return True
    full = os.path.abspath(path)
    if full.startswith("\\\\"):
        return False
    try:
        import ctypes
        return ctypes.windll.kernel32.GetDriveTypeW(os.path.splitdrive(full)[0] + "\\") == 3
    except Exception:
        return False


def open_files(folder, limit=5):
    """Files in the folder that another program has open (Windows), so nothing is deleted halfway."""
    if os.name != "nt":
        return []
    import ctypes
    from ctypes import wintypes
    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.CreateFileW.restype = wintypes.HANDLE
    k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID,
                                wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
    k32.CloseHandle.argtypes = [wintypes.HANDLE]
    bad = wintypes.HANDLE(-1).value
    found = []
    for root, _dirs, files in os.walk(folder):
        for fn in files:
            path = os.path.join(root, fn)
            h = k32.CreateFileW(path, 0x80000000, 0, None, 3, 0x80, None)
            if h == bad:
                if ctypes.get_last_error() in (32, 33):
                    found.append(os.path.relpath(path, folder))
                    if len(found) >= limit:
                        return found
            else:
                k32.CloseHandle(h)
    return found


def to_recycle_bin(folder):
    """Moves the folder to the Recycle Bin. Elsewhere than Windows it goes to a Recycle Bin folder
    next to Projects."""
    if os.name != "nt":
        bin_dir = os.path.join(os.path.dirname(PROJECTS_ROOT), "Recycle Bin")
        os.makedirs(bin_dir, exist_ok=True)
        shutil.move(folder, os.path.join(bin_dir, f"{os.path.basename(folder)} {time.strftime('%Y%m%d-%H%M%S')}"))
        return
    import ctypes
    from ctypes import wintypes

    class SHFILEOPSTRUCTW(ctypes.Structure):
        _fields_ = [("hwnd", wintypes.HWND), ("wFunc", wintypes.UINT), ("pFrom", wintypes.LPCWSTR),
                    ("pTo", wintypes.LPCWSTR), ("fFlags", ctypes.c_ushort), ("fAnyOperationsAborted", wintypes.BOOL),
                    ("hNameMappings", wintypes.LPVOID), ("lpszProgressTitle", wintypes.LPCWSTR)]
    op = SHFILEOPSTRUCTW(None, 3, os.path.abspath(folder) + "\0", None, 0x0040 | 0x0010 | 0x0004 | 0x0400, False, None, None)
    rc = ctypes.windll.shell32.SHFileOperationW(ctypes.byref(op))
    if rc or op.fAnyOperationsAborted or os.path.exists(folder):
        raise OSError(f"Windows couldn't move the folder to the Recycle Bin (code {rc}). Close any program or File Explorer window using it and try again.")


def delete_project(project, delete_folder):
    """Takes one of your own projects out of the app. With delete_folder its whole folder
    (trackers, setups and its Output folder) goes to the Recycle Bin; without, the folder stays
    and the project is listed under Removed projects."""
    if project in free_builtin() or not is_custom(project):
        raise ValueError("Only projects you created can be deleted.")
    folder = os.path.realpath(project_dir(project))
    root = os.path.realpath(PROJECTS_ROOT)
    if os.path.dirname(folder) != root:
        raise ValueError("This project's folder isn't inside the Projects folder, so it isn't deleted.")
    lock = os.path.join(folder, "Tracker", LOCK_NAME)
    if os.path.exists(lock) and time.time() - os.path.getmtime(lock) < LOCK_STALE:
        raise ValueError("A batch for this project is running. Wait for it to finish, then delete the project.")
    if delete_folder:
        busy = open_files(folder)
        if busy:
            names = ", ".join(busy[:-1]) + (" and " if len(busy) > 1 else "") + busy[-1]
            raise ValueError(f"{names} {'is' if len(busy) == 1 else 'are'} open in another program. Close "
                             f"{'it' if len(busy) == 1 else 'them'} and try again. Nothing was deleted.")
        to_recycle_bin(folder)
    else:
        os.replace(os.path.join(folder, PROJECT_FILE), os.path.join(folder, REMOVED_FILE))
    return folder


def setups_path(project):
    return os.path.join(PROJECTS_ROOT, project, "setups.json")


def load_setups(project):
    try:
        with open(setups_path(project), encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_setups(project, data):
    tmp = setups_path(project) + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)
    os.replace(tmp, setups_path(project))


def preview_tracker(project, extension):
    """A throwaway copy of the project's tracker, so a preview uses the next numbers without
    taking them."""
    trk = tracker_for(project, extension)
    fn_next, txn_next = trk.peek()
    pfn_next, ptxn_next = trk.peek_prefix()
    tdir = tempfile.mkdtemp(prefix="bulkgen_preview_trk_")
    be.Tracker._write(os.path.join(tdir, "filename_Numbercounter.txt"), fn_next)
    be.Tracker._write(os.path.join(tdir, "TxnID_columnNumberCounter.txt"), txn_next)
    be.Tracker._write(os.path.join(tdir, be.PREFIX_FILENAME_TRACKER), pfn_next)
    be.Tracker._write(os.path.join(tdir, be.PREFIX_TXNID_TRACKER), ptxn_next)
    with open(os.path.join(tdir, be.ONE_TRACKER_MARK), "w") as f:
        f.write("preview")
    return tdir


def run_preview(kind, payload):
    out_dir = tempfile.mkdtemp(prefix="bulkgen_preview_out_")
    tdir = preview_tracker(payload["project"], payload["extension"])
    try:
        if kind == "update":
            src = os.path.join(payload["folder"], payload["names"][0])
            summary = be.run_update(folder=payload["folder"], file_names=payload["names"][:1], what=payload["what"],
                                    naming_prefix=payload["naming_prefix"], updates=payload["updates"],
                                    tracker_dir=tdir, save_mode=be.SAVE_COPIES, output_dir=out_dir, parallel=False)
            if summary["failed"]:
                raise be.TemplateError(summary["failed"][0]["error"])
        else:
            src = payload["template_path"]
            summary = be.run_batch(template_path=src, n_files=1, naming_prefix=payload["naming_prefix"],
                                   updates=payload["updates"], output_dir=out_dir, tracker_dir=tdir, parallel=False)
        out = summary["files"][0]
        changing = kind != "update" or payload["what"] in (be.WHAT_DATA, be.WHAT_BOTH)
        return {"name": os.path.relpath(out, out_dir), "size_before": os.path.getsize(src),
                "size_after": os.path.getsize(out),
                "changes": be.preview_changes(src, out, payload["updates"]) if changing else []}
    finally:
        shutil.rmtree(out_dir, ignore_errors=True)
        shutil.rmtree(tdir, ignore_errors=True)


def resolve_sources(updates):
    """Your own projects: a rule set to "Same numbers as" another rule gets that rule's Start/End
    numbers and a link to it, so it writes the same number row by row."""
    out = [dict(u, logic=dict(u["logic"])) if isinstance(u.get("logic"), dict) else dict(u) for u in updates or []]

    def where(u):
        return u if u.get("txt") else u.setdefault("logic", {})

    for u in out:
        src = str(where(u).get("source") or "new")
        if not src.startswith("rule:"):
            continue
        seen, j = set(), None
        while src.startswith("rule:"):
            try:
                j = int(src[5:])
            except ValueError:
                j = None
                break
            if j in seen or not 0 <= j < len(out):
                j = None
                break
            seen.add(j)
            src = str(where(out[j]).get("source") or "new")
        if j is None or src != "new" or not where(out[j]).get("range"):
            where(u)["source"] = "new"
            continue
        where(u)["range"] = dict(where(out[j])["range"])
        where(u)["link"] = j
        if not str(where(u).get("pad") or "").strip():
            where(u)["pad"] = where(out[j]).get("pad") or ""
    return out


def free_updates(updates, custom):
    """Your own projects have no fixed rules; Netpay keeps its rules. Decided here, not by the page."""
    out = []
    if custom:
        updates = resolve_sources(updates)
    for u in updates or []:
        u = dict(u)
        if u.get("txt"):
            u["free"] = bool(custom)
        elif isinstance(u.get("logic"), dict):
            u["logic"] = {**u["logic"], "free": bool(custom)}
        if not custom:
            u.pop("range", None)
            if isinstance(u.get("logic"), dict):
                u["logic"].pop("range", None)
        out.append(be.number_position(u) if custom else u)
    return out


RANGES_FILE = "number_ranges.json"
DAY_PREFIX = "Tracker_"
NUM_MARK = "#"
_NUM_RE = re.compile(r"(?<!\{)\{[np](?::\d+)?\}(?!\})")
_FILE_RE = re.compile(r"(?<!\{)\{file(?::\d+)?\}(?!\})")


def range_key(u, extension):
    """Where a rule writes, for the log."""
    if u.get("txt"):
        like = u.get("like")
        if isinstance(like, dict):
            return f"Lines like {str(like.get('before') or '').strip()}…{str(like.get('after') or '').strip()}"
        if str(extension).lower() == ".csv":
            return f"Column {u.get('col_from')}, rows {u.get('line_from')}-{u.get('line_to')}"
        return f"Lines {u.get('line_from')}-{u.get('line_to')}, columns {u.get('col_from')}-{u.get('col_to')}"
    return f"Column {str(u.get('col') or '').strip().upper()}, rows {u.get('start')}-{u.get('end')}"


def _unbrace(text):
    return str(text).replace("{{", "{").replace("}}", "}")


def _shape(pattern, file_mark=False):
    """A pattern as its values look on the day: # for the number, today's date filled in."""
    try:
        parts = be.pat.parse(pattern)
    except Exception:
        return _unbrace(_NUM_RE.sub(NUM_MARK, str(pattern))), False
    out, has_file = [], False
    for kind, arg in parts:
        if kind == "lit":
            out.append(arg)
        elif kind in ("n", "p"):
            out.append(NUM_MARK)
        elif kind == "date":
            out.append(be.pat.format_date(arg))
        elif kind == "file" and file_mark:
            out.append(NUM_MARK)
            has_file = True
        else:
            out.append("{" + kind + "}")
    return "".join(out), has_file


def _pad_int(v):
    try:
        return max(0, min(30, int(str(v or "0").strip() or 0)))
    except ValueError:
        return 0


def value_key(u):
    """Numbers inside the files are one series when the text, where the number goes, the padding
    and the separator are all the same: "data:REF-#|6" (# = the number, 6 = padded to 6 digits)."""
    where = u if u.get("txt") else (u.get("logic") or {})
    sep, pad = str(where.get("sep") or ""), _pad_int(where.get("pad"))
    if u.get("txt"):
        if u.get("type") == "txn":
            text = str(u.get("prefix") or "")
            shape = NUM_MARK + sep + text if u.get("number_at") == "start" else text + sep + NUM_MARK
        else:
            shape = _shape(str(u.get("value") or ""))[0]
    elif where.get("mode") == be.MODE_TXN:
        text = str(where.get("txn_prefix") or "")
        shape = NUM_MARK + sep + text if where.get("number_at") == "start" else text + sep + NUM_MARK
    else:
        shape = _shape(str(where.get("pattern") or ""))[0]
    return f"data:{shape}|{pad}"


def name_key(naming):
    """File names are one series when the name, where the number goes, the padding and the
    separator are all the same: "name:Pay_#|3"."""
    name, sep, pad = str(naming.get("name") or ""), str(naming.get("sep") or ""), _pad_int(naming.get("pad"))
    if naming.get("number") == "format":
        body, has_file = _shape(name, file_mark=True)
        shape = body if has_file else body + NUM_MARK
    else:
        text = _unbrace(name)
        shape = NUM_MARK + sep + text if naming.get("number") == "prefix" else text + sep + NUM_MARK
    return f"name:{shape}|{pad}"


def range_info(payload_updates, naming, extension, renaming=True):
    """What the tracker line says about each numbered rule and the file names."""
    def between(sep):
        return "nothing" if not sep else "space" if sep == " " else f'"{sep}"'
    out = {}
    if isinstance(naming, dict) and naming.get("range") and renaming and naming.get("mode") != "same":
        num = naming.get("number")
        out["name"] = {"label": "File name", "text": str(naming.get("name") or ""),
                       "position": "own format" if num == "format" else "before the name" if num == "prefix" else "after the name",
                       "pad": _pad_int(naming.get("pad")), "between": "nothing" if num == "format" else between(str(naming.get("sep") or ""))}
    for i, u in enumerate(payload_updates or []):
        where = u if u.get("txt") else (u.get("logic") or {})
        src = str(where.get("source") or "new")
        if not ((where.get("range") and src == "new") or src.startswith("rule:")):
            continue
        affix = u.get("type") == "txn" if u.get("txt") else where.get("mode") == be.MODE_TXN
        at_start = (u.get("number_at") if u.get("txt") else where.get("number_at")) == "start"
        text = (u.get("prefix") if u.get("txt") else where.get("txn_prefix")) if affix else (u.get("value") if u.get("txt") else where.get("pattern"))
        out[str(i)] = {"label": "In", "where": range_key(u, extension), "text": str(text or ""),
                       "position": ("before the text" if at_start else "after the text") if affix else "own format",
                       "pad": _pad_int(where.get("pad")), "between": between(str(where.get("sep") or "")) if affix else "nothing"}
    return out


def _day_dirs(tdir):
    try:
        names = sorted(os.listdir(tdir))
    except OSError:
        return []
    return [os.path.join(tdir, n) for n in names
            if n.startswith(DAY_PREFIX) and os.path.isdir(os.path.join(tdir, n))]


_LINE_RE = re.compile(r"^From (\d+) to (\d+) \| ([0-9-]+ [0-9:]+)(?: \| (.*?))?(?: \| for: (.*))?$")
_COL_RE = re.compile(r"^Column ([A-Za-z]+|\d+),")
_TXTCOL_RE = re.compile(r"^Lines \d+-\d+, columns (\d+-\d+)$")


def column_id(where):
    """The column a log line's numbers were written to (xlsx/xls letter, csv number, text columns);
    None for file names."""
    m = _COL_RE.match(where or "")
    if m:
        return "col:" + m.group(1).upper()
    m = _TXTCOL_RE.match(where or "")
    if m:
        return "cols:" + m.group(1)
    return "like:" + where[len("Lines like "):] if (where or "").startswith("Lines like ") else None


TRACKER_TXT = "tracker.txt"
_NEW_RE = re.compile(r"Numbers: (\d+) to (\d+) \| Date: (\d\d)/(\d\d)/(\d{4}) \| Time: (\d\d:\d\d:\d\d)([^|]*)")


def _field(line, name):
    m = re.search(rf"(?:^|\| ){re.escape(name)}: (.*?)(?= \| [A-Z][A-Za-z ]*: |$)", line)
    return m.group(1).strip() if m else ""


def _read_logs(tdir):
    """Every line of the dated tracker folders: [{key, first, last, stamp, where, info}].
    Reads tracker.txt (one line per batch) and the older one-file-per-value logs."""
    out = []
    for d in _day_dirs(tdir):
        try:
            files = sorted(os.listdir(d))
        except OSError:
            continue
        for fn in files:
            if not fn.lower().endswith(".txt"):
                continue
            try:
                with open(os.path.join(d, fn), encoding="utf-8") as f:
                    lines = f.read().splitlines()
            except (OSError, UnicodeDecodeError):
                continue
            if fn == TRACKER_TXT:
                for line in lines:
                    m = _NEW_RE.search(line)
                    if not m or " | Key: " not in line:
                        continue
                    key = line.rsplit(" | Key: ", 1)[1].strip()
                    dd, mm, yyyy = m.group(3), m.group(4), m.group(5)
                    info = {"project": _field(line, "Project"), "type": _field(line, "Type"), "files": _field(line, "Files"),
                            "date": f"{dd}/{mm}/{yyyy}", "time": (m.group(6) + m.group(7)).strip(), "by": _field(line, "By")}
                    out.append({"key": key, "first": int(m.group(1)), "last": int(m.group(2)),
                                "stamp": f"{yyyy}-{mm}-{dd} {m.group(6)}", "where": _field(line, "In") or "File names", "info": info})
                continue
            if not lines or not lines[0].startswith("Numbers for: "):
                continue
            head = lines[0][len("Numbers for: "):]
            for line in lines[1:]:
                m = _LINE_RE.match(line.strip())
                if m:
                    old = m.group(5) or head
                    key = ("name:" + old[len("File name: "):] if old.startswith("File name: ") else "data:" + old) + "|0"
                    out.append({"key": key, "first": int(m.group(1)), "last": int(m.group(2)), "stamp": m.group(3),
                                "where": m.group(4) or "", "info": {"date": m.group(3)[8:10] + "/" + m.group(3)[5:7] + "/" + m.group(3)[:4],
                                                                     "time": m.group(3)[11:], "project": "", "type": "", "files": ""}})
    out.sort(key=lambda e: e["stamp"])
    return out


def load_ranges_all(tdir):
    """The number series the page checks against, one per key. File names count within this file
    type; numbers inside the files count across all the project's file types."""
    try:
        with open(os.path.join(tdir, RANGES_FILE), encoding="utf-8") as f:
            saved = json.load(f)
        saved = saved if isinstance(saved, dict) else {}
    except (OSError, ValueError):
        saved = {}
    parent, own = os.path.dirname(tdir), os.path.basename(tdir)
    try:
        types = sorted(n for n in os.listdir(parent) if n.startswith(DAY_PREFIX) and os.path.isdir(os.path.join(parent, n)))
    except OSError:
        types = [own]
    series = {}
    for name in types:
        mine = name == own
        for e in _read_logs(os.path.join(parent, name)):
            if not mine and not e["key"].startswith("data:"):
                continue
            series.setdefault(e["key"], []).append(e)
    out = []
    for key, g in series.items():
        g.sort(key=lambda e: e["stamp"])
        last = g[-1]
        info = saved.get(key)
        step = -1 if (info and int(info.get("end", 0)) < int(info.get("start", 0))) or last["last"] < last["first"] else 1
        lo, hi = min(min(e["first"], e["last"]) for e in g), max(max(e["first"], e["last"]) for e in g)
        nxt = hi + 1 if step > 0 else lo - 1
        end = int(info["end"]) if info and "end" in info else None
        if end is not None and ((step > 0 and nxt > end) or (step < 0 and nxt < end)):
            nxt = None
        if nxt is not None and nxt < 0:
            nxt = None
        out.append({"keys": [key], "cols": [], "next": nxt, "end": end, "step": step,
                    "history": [[min(e["first"], e["last"]), max(e["first"], e["last"]), e["stamp"], e["where"], key, e["info"]]
                                for e in g][-200:]})
    return out


def _now_stamp():
    """Date and time from this computer's clock, with its time zone (e.g. IST, UTC+05:30)."""
    now = time.localtime()
    zone = time.tzname[now.tm_isdst > 0] if time.tzname else ""
    if " " in zone:
        zone = "".join(w[0] for w in zone.split() if w[:1].isalpha()).upper()
    off = time.strftime("%z", now)
    off = f"UTC{off[:3]}:{off[3:]}" if re.match(r"^[+-]\d{4}$", off or "") else ""
    return time.strftime("%Y-%m-%d %H:%M:%S", now), time.strftime("%d/%m/%Y", now), time.strftime("%H:%M:%S", now), \
        " ".join(x for x in (zone, f"({off})" if off else "") if x)


def _log_line(tdir, payload, key, first, last, info):
    """Adds one line for this batch to today's tracker file, Tracker_<type>\\Tracker_<date>\\tracker.txt."""
    stamp, date, clock, zone = _now_stamp()
    day = os.path.join(tdir, DAY_PREFIX + stamp[:10])
    os.makedirs(day, exist_ok=True)
    pad = str(info.get("pad") or 0) if info.get("pad") else "none"
    fields = [f"Project: {payload.get('project') or ''}", f"Type: {payload.get('extension') or ''}",
              f"Files: {payload.get('file_count') or ''}"]
    if info.get("label") == "File name":
        fields.append(f"File name: {info.get('text', '')}")
    else:
        fields += [f"In: {info.get('where', '')}", f"Text: {info.get('text', '')}"]
    fields += [f"Number: {info.get('position', '')}", f"Pad: {pad}", f"Between: {info.get('between', 'nothing')}",
               f"Numbers: {first} to {last}", f"Date: {date}", f"Time: {clock}{(' ' + zone) if zone else ''}", f"By: {who()}", f"Key: {key}"]
    with open(os.path.join(day, TRACKER_TXT), "a", encoding="utf-8", newline="\r\n") as f:
        f.write(" | ".join(x.replace("\r", " ").replace("\n", " ") for x in fields) + "\n")


def save_ranges(payload, summary):
    """After a batch: the numbers each range used are added to today's log
    (Tracker_<type>\\Tracker_<date>\\<what the values look like>.txt), and number_ranges.json keeps
    where each range got to (the file-name numbers also in filename_Numbercounter.txt)."""
    tdir = payload.get("tracker_dir")
    keys = payload.get("range_keys") or {}
    if not tdir or not keys:
        return
    try:
        with open(os.path.join(tdir, RANGES_FILE), encoding="utf-8") as f:
            data = json.load(f)
        data = data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        data = {}
    stamp = time.strftime("%Y-%m-%d %H:%M:%S")
    infos = payload.get("range_info") or {}

    def note(key, rg, used, info):
        start, end = int(rg["start"]), int(rg["end"])
        step = be.pat.range_step(start, end)
        nxt = used[1] + step
        done = (step > 0 and nxt > end) or (step < 0 and nxt < end)
        data[key] = {"start": start, "end": end, "last_used": used, "next": None if done else nxt, "updated": stamp}
        try:
            _log_line(tdir, payload, key, used[0], used[1], info)
        except OSError:
            pass
        return None if done else nxt

    naming = payload.get("naming_prefix")
    if isinstance(naming, dict) and naming.get("range") and summary.get("fn_range") and "name" in keys:
        nxt = note(keys["name"], naming["range"], summary["fn_range"], infos.get("name") or {"label": "File name"})
        if nxt is not None:
            be.Tracker._write(os.path.join(tdir, "filename_Numbercounter.txt"), nxt)
    for r, used in (summary.get("rule_ranges") or {}).items():
        key = keys.get(str(r))
        u = payload["updates"][int(r)]
        rg = u.get("range") if u.get("txt") else (u.get("logic") or {}).get("range")
        if key and rg:
            note(key, rg, used, infos.get(str(r)) or {"label": "In"})
    try:
        with open(os.path.join(tdir, RANGES_FILE) + ".tmp", "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
        os.replace(os.path.join(tdir, RANGES_FILE) + ".tmp", os.path.join(tdir, RANGES_FILE))
    except OSError:
        pass


def ranges_for(payload_updates, naming, extension, renaming=True):
    keys = {}
    if isinstance(naming, dict) and naming.get("range") and renaming and naming.get("mode") != "same":
        keys["name"] = name_key(naming)
    for i, u in enumerate(payload_updates or []):
        where = u if u.get("txt") else (u.get("logic") or {})
        src = str(where.get("source") or "new")
        if (where.get("range") and src == "new") or src.startswith("rule:"):
            keys[str(i)] = value_key(u)
    return keys


def range_errors(updates, naming, renaming=True):
    """Start/End numbers of the file name and of every rule that uses a number."""
    errors = []
    spec = naming if isinstance(naming, dict) else None
    if spec and renaming and spec.get("mode") != "same":
        err = be.range_error(spec.get("range"), "File name numbers")
        if err:
            errors.append(err)
    for i, u in enumerate(updates or []):
        logic = u.get("logic") or {}
        numbered = (u.get("type") == "txn" or (u.get("type") == "pattern" and any(be.pat.n_roles(str(u.get("value") or ""))))
                    if u.get("txt") else
                    logic.get("mode") == be.MODE_TXN or (logic.get("mode") == be.MODE_PATTERN
                                                         and any(be.pat.n_roles(str(logic.get("pattern") or "")))))
        if not numbered:
            continue
        src = str((u if u.get("txt") else logic).get("source") or "new")
        if src == "file" or src.startswith("rule:"):
            continue
        rg = u.get("range") if u.get("txt") else logic.get("range")
        err = be.range_error(rg, f"Rule {i + 1} numbers")
        if err:
            errors.append(err)
    return errors


# ----------------------------------------------------------------- state
UPLOADS = {}   # token -> {"path", "name"}
SCANS = {}     # token -> {"folder", "names"}  (folders searched for the update task)
JOBS = {}      # job id -> dict
TRACKER_LOCK = threading.Lock()   # one batch at a time touches the counters


def open_folder(path):
    if sys.platform.startswith("win"):
        os.startfile(path)  # noqa: S606 (Windows only)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


LOCK_NAME = "batch_running.lock"
LOCK_STALE = 12 * 3600


def take_lock(project):
    """One batch at a time per project, also across app windows and computers sharing the folder.
    Returns the lock file's path, or raises ValueError with who is running one."""
    path = os.path.join(project_dir(project), "Tracker", LOCK_NAME)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    me = socket.gethostname()
    for _ in range(2):
        try:
            fd = os.open(path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                f.write(f"{me}\n{os.getpid()}\n{time.strftime('%Y-%m-%d %H:%M:%S')}\n")
            return path
        except FileExistsError:
            try:
                with open(path, encoding="utf-8") as f:
                    host, pid, when = (f.read().splitlines() + ["", "", ""])[:3]
                age = time.time() - os.path.getmtime(path)
            except OSError:
                continue
            stale = age > LOCK_STALE or (host == me and pid.isdigit() and not _alive(int(pid)))
            if not stale:
                raise ValueError(f"A batch for this project is already running (started {when} on {host or 'another computer'}). "
                                 "Wait for it to finish, then try again, so both batches don't use the same numbers.")
            try:
                os.remove(path)
            except OSError:
                pass
    raise ValueError("Couldn't start the batch: the project's lock file can't be written.")


def _alive(pid):
    if pid == os.getpid():
        return True
    try:
        if os.name == "nt":
            import ctypes
            h = ctypes.windll.kernel32.OpenProcess(0x1000, False, pid)
            if not h:
                return False
            code = ctypes.c_ulong()
            ctypes.windll.kernel32.GetExitCodeProcess(h, ctypes.byref(code))
            ctypes.windll.kernel32.CloseHandle(h)
            return code.value == 259
        os.kill(pid, 0)
        return True
    except OSError:
        return False


def free_lock(path):
    if path:
        try:
            os.remove(path)
        except OSError:
            pass


def run_job(job_id, payload):
    job = JOBS[job_id]

    def on_progress(done, total):
        job["done"], job["total"] = done, total

    def on_stage(text):
        job["stage"] = text

    try:
        with TRACKER_LOCK:
            job["status"] = "running"
            if payload.get("kind") == "update":
                summary = be.run_update(
                    folder=payload["folder"],
                    file_names=payload["names"],
                    what=payload["what"],
                    naming_prefix=payload["naming_prefix"],
                    updates=payload["updates"],
                    tracker_dir=payload["tracker_dir"],
                    save_mode=payload["save_mode"],
                    output_dir=payload["output_dir"],
                    parallel=payload["parallel"],
                    progress_cb=on_progress,
                    stage_cb=on_stage,
                )
            else:
                summary = be.run_batch(
                    template_path=payload["template_path"],
                    n_files=payload["n_files"],
                    naming_prefix=payload["naming_prefix"],
                    updates=payload["updates"],
                    output_dir=payload["output_dir"],
                    tracker_dir=payload["tracker_dir"],
                    parallel=payload["parallel"],
                    progress_cb=on_progress,
                    stage_cb=on_stage,
                )
        job["files"] = summary.pop("files")
        save_ranges(payload, summary)
        job["summary"] = summary
        job["status"] = "done"
        job["stage"] = "Done"
    except Exception as e:  # report everything back to the page
        job["status"] = "error"
        if isinstance(e, (be.TrackerError, be.TemplateError)):
            job["error"] = str(e)          # plain-language message, shown as-is
        else:
            job["error"] = f"{type(e).__name__}: {e}"
        job["trace"] = traceback.format_exc()
        LOG.error("batch %s failed: %s", job_id, job["trace"])
    finally:
        free_lock(payload.get("lock"))
        mirror_later()


# ----------------------------------------------------------------- HTTP
MISMATCH_TEXT = ("This screen and the app are from different versions. Close the app and start it again; "
                 "if it keeps happening, build the .exe again from one complete copy of the project.")


def page_html():
    if _bundled is not None:
        return _bundled.UI_HTML
    with open(resource_path("ui.html"), encoding="utf-8") as f:
        return f.read()


def job_zip(job):
    """The finished batch as one .zip (made once, then reused)."""
    zip_path = os.path.join(UPLOAD_DIR, f"{job['id']}.zip")
    if not os.path.exists(zip_path):
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for fp in job["files"]:
                zf.write(fp, arcname=os.path.relpath(fp, job["summary"]["output_dir"]))
    return zip_path


class _Headers(dict):
    """Request headers sent by the page (looked up in any case)."""
    def get(self, key, default=None):
        return super().get(str(key).lower(), default)


class Request:
    """One request from the page, answered in memory. The page calls the app through its
    window (WindowApi.request); nothing listens on a network port."""

    def __init__(self, method, path, headers, body):
        self.command, self.path = method, path
        self.headers = _Headers({str(k).lower(): str(v) for k, v in (headers or {}).items()})
        self.rfile = body
        self.status, self.body = 200, b"{}"

    def _json(self, obj, status=200):
        self.status, self.body = status, json.dumps(obj).encode("utf-8")

    def _read_json(self):
        length = int(self.headers.get("Content-Length") or 0)
        return json.loads(self.rfile.read(length) or b"{}")

    def _safely(self, route):
        """Runs a request; any unexpected error is logged and reported to the page as a
        message, instead of the connection just dropping ("Failed to fetch")."""
        try:
            route()
            if self.command == "POST":
                mirror_later()                    # copy any change to the shared folder too
        except Exception as e:
            LOG.error("request %s %s failed: %s", self.command, self.path, traceback.format_exc())
            try:
                self._json({"error": f"Something went wrong in the app ({type(e).__name__}: {e}). "
                                     f"Details are in {LOG_PATH}"}, 500)
            except Exception:
                pass

    # routes
    def _get(self):
        url = urlparse(self.path)
        q = parse_qs(url.query)
        p = url.path

        if p == "/api/config":
            cfg = load_config()
            return self._json({
                "projects": all_projects(),
                "custom_projects": custom_projects(), "removed_projects": removed_projects(),
                "custom_extensions": list(OWN_PROJECT_EXTRA),
                "free_projects": free_builtin(),
                "projects_root": PROJECTS_ROOT,
                "shared_folder": shared_status(),
                "tasks": cfg["tasks"],
                "limits": {
                    "prefix_max": be.MAX_PREFIX_LENGTH,
                    "txn_min": be.TXN_PREFIX_MIN,
                    "txn_max": be.TXN_PREFIX_MAX,
                    "lowest": be.LOWEST_ALLOWED_NUMBER,
                },
                "config_path": None if _bundled is not None else CONFIG_PATH,
            })

        if p == "/api/tracker":
            project = (q.get("project") or [""])[0]
            ext = (q.get("ext") or [""])[0]
            if not project:
                return self._json({"error": "project required"}, 400)
            if project not in all_projects():
                return self._json({"error": "Select a valid project."}, 400)
            if not ext:                        # no file type chosen yet: no tracker folder is made
                return self._json({"fn_next": None, "txn_next": None, "pfn_next": None, "ptxn_next": None,
                                   "tracker_dir": None, "type": None, "starts": start_values(project, ".xlsx"),
                                   "used_elsewhere": {}, "project_dir": project_dir(project),
                                   "recycle_ok": recycle_bin_ok(project_dir(project)) if is_custom(project) else False,
                                   "default_output": default_output_for(project), "custom": is_custom(project)})
            try:
                trk = tracker_for(project, ext)
                fn_next, txn_next = trk.peek()
                pfn_next, ptxn_next = trk.peek_prefix() if is_custom(project) else (None, None)
            except (be.TrackerError, OSError) as e:
                return self._json({"error": str(e)}, 500)
            used = load_used(project)
            return self._json({
                "fn_next": fn_next, "txn_next": txn_next, "pfn_next": pfn_next, "ptxn_next": ptxn_next,
                "tracker_dir": trk.tracker_dir, "type": type_key(ext), "starts": start_values(project, ext),
                "used_elsewhere": {k: v for k, v in used.items() if k != type_key(ext)},
                "ranges": load_ranges_all(trk.tracker_dir) if is_custom(project) else [],
                "project_dir": project_dir(project),
                "recycle_ok": recycle_bin_ok(project_dir(project)) if is_custom(project) else False,
                "default_output": default_output_for(project),
                "custom": is_custom(project),
            })

        if p == "/api/setups":
            project = (q.get("project") or [""])[0]
            if not is_custom(project):
                return self._json({"setups": {}})
            return self._json({"setups": load_setups(project)})

        if p == "/api/txt-match":
            token = (q.get("token") or [""])[0]
            src = UPLOADS.get(token) or SCANS.get(token)
            if not src:
                return self._json({"error": "Upload or find the files again."}, 404)
            path = src["path"] if "path" in src else os.path.join(src["folder"], src["names"][0])
            try:
                rule = {"free": True, "like": {"before": (q.get("before") or [""])[0], "after": (q.get("after") or [""])[0]}}
                lf, lt = int((q.get("from") or ["1"])[0]), int((q.get("to") or ["1"])[0])
                lines = be.txt.split_lines(be.txt.read_text(path))
                like = be.txt.like_of(rule)
                hits = [li + 1 for li in range(max(0, lf - 1), min(lt, len(lines)))
                        if be.txt.span(lines[li][0], rule, 1, 1, like) is not None]
            except (ValueError, OSError, be.txt.TxtError) as e:
                return self._json({"error": str(e)}, 400)
            return self._json({"count": len(hits), "lines": hits[:8]})

        if p == "/api/txt-lines":
            token = (q.get("token") or [""])[0]
            src = UPLOADS.get(token) or SCANS.get(token)
            if not src:
                return self._json({"error": "Upload or find the files again."}, 404)
            path = src["path"] if "path" in src else os.path.join(src["folder"], src["names"][0])
            try:
                start = int((q.get("from") or ["1"])[0])
                count = min(500, int((q.get("count") or ["200"])[0]))
                mod = be.text_module(path)
                info = mod.view(mod.read_text(path), start, count)
            except (ValueError, OSError, be.txt.TxtError, be.csvf.CsvError) as e:
                return self._json({"error": str(e)}, 400)
            info.pop("lengths", None)
            info.pop("field_counts", None)
            return self._json(info)

        if p.startswith("/api/job/"):
            job = JOBS.get(p.rsplit("/", 1)[-1])
            if not job:
                return self._json({"error": "unknown job"}, 404)
            public = {k: v for k, v in job.items() if k not in ("files", "trace")}
            public["file_count"] = len(job.get("files") or [])
            return self._json(public)

        self._json({"error": MISMATCH_TEXT}, 404)

    def _post(self):
        p = urlparse(self.path).path

        if p == "/api/upload":
            mismatch = engine_mismatch()
            if mismatch:
                return self._json({"error": mismatch}, 500)
            length = int(self.headers.get("Content-Length") or 0)
            name = os.path.basename(self.headers.get("X-Filename", "template.xlsx"))
            if length <= 0:
                return self._json({"error": "Empty file."}, 400)
            if length > MAX_UPLOAD_BYTES:
                return self._json({"error": "File is larger than 100 MB."}, 400)
            token = uuid.uuid4().hex
            folder = os.path.join(UPLOAD_DIR, token)
            os.makedirs(folder)
            path = os.path.join(folder, name)
            with open(path, "wb") as f:
                remaining = length
                while remaining:
                    chunk = self.rfile.read(min(1 << 20, remaining))
                    if not chunk:
                        break
                    f.write(chunk)
                    remaining -= len(chunk)
            want = str(self.headers.get("X-Extension") or "").lower()
            have = os.path.splitext(name)[1].lower()
            if want == be.ANY_FILE:
                why = be.other_file_error(name) or ("Images, video and audio files can't be used as templates."
                                                    if be.is_media_file(path) else None)
                if why:
                    return self._json({"error": why}, 400)
            elif want and have != want:
                return self._json({"error": f"This is a {have or 'file without an extension'} file, but "
                                            f"{want} is selected in step 3. Choose a {want} file, or change "
                                            f"the file extension in step 3."}, 400)
            if be.is_text_path(name):
                mod = be.text_module(name)
                try:
                    info = mod.view(mod.read_text(path))
                except (be.txt.TxtError, be.csvf.CsvError) as e:
                    return self._json({"error": str(e)}, 400)
                UPLOADS[token] = {"path": path, "name": name}
                extra = {} if be.is_csv_path(name) else {"rows": []}
                return self._json({"token": token, "name": name, "kind": "csv" if be.is_csv_path(name) else "txt", **info,
                                   **extra, "sheet": None, "max_row": info["line_count"], "max_col": 0})
            try:
                rows, dims, sheet_name = be.preview_template(path)
                be.check_template(path)          # make sure the exact-copy engine can use it
            except be.TemplateError as e:
                return self._json({"error": str(e)}, 400)
            except Exception as e:
                return self._json({"error": f"Could not read this file as Excel: {e}"}, 400)
            UPLOADS[token] = {"path": path, "name": name}
            return self._json({"token": token, "name": name, "rows": rows, "sheet": sheet_name,
                               "max_row": dims[0], "max_col": dims[1]})

        if p == "/api/tracker/reset":
            data = self._read_json()
            project = str(data.get("project") or "")
            if project not in all_projects():
                return self._json({"error": "Select a valid project."}, 400)
            if any(j.get("status") in ("queued", "running") for j in JOBS.values()):
                return self._json({"error": "Wait until the files being made now are finished."}, 400)
            try:
                n = reset_counters(project, str(data.get("extension") or ".xlsx"), bool(data.get("all")),
                                   data.get("values") or {})
            except (ValueError, OSError, be.TrackerError) as e:
                return self._json({"error": str(e)}, 400)
            return self._json({"ok": True, "folders": n})

        if p in ("/api/setups/save", "/api/setups/delete"):
            data = self._read_json()
            project, name = str(data.get("project") or ""), str(data.get("name") or "").strip()
            if not is_custom(project):
                return self._json({"error": "Saved setups are for your own projects."}, 400)
            if not name:
                return self._json({"error": "Give the setup a name."}, 400)
            setups = load_setups(project)
            if p.endswith("save"):
                setups[name] = {**(data.get("setup") or {}), "saved": time.strftime("%Y-%m-%d %H:%M")}
            else:
                setups.pop(name, None)
            try:
                save_setups(project, setups)
            except OSError as e:
                return self._json({"error": f"Couldn't save: {e}"}, 500)
            return self._json({"setups": setups})

        if p == "/api/projects/delete":
            data = self._read_json()
            try:
                folder = delete_project(str(data.get("name") or ""), bool(data.get("delete_folder")))
            except (ValueError, OSError) as e:
                return self._json({"error": f"Couldn't delete the project: {e}" if isinstance(e, OSError) else str(e)}, 400)
            return self._json({"folder": folder, "deleted_folder": bool(data.get("delete_folder")),
                               "projects": all_projects(), "custom_projects": custom_projects(),
                               "removed_projects": removed_projects()})

        if p == "/api/projects/restore":
            data = self._read_json()
            try:
                folder = restore_project(str(data.get("name") or ""))
            except (ValueError, OSError) as e:
                return self._json({"error": str(e)}, 400)
            return self._json({"name": os.path.basename(folder), "projects": all_projects(),
                               "custom_projects": custom_projects(), "removed_projects": removed_projects()})

        if p == "/api/projects/create":
            data = self._read_json()
            name = str(data.get("name") or "")
            try:
                file_start = int(data.get("file_start") or DEFAULT_PROJECT_START)
                txn_start = int(data.get("txn_start") or DEFAULT_PROJECT_START)
                p_file_start = int(data.get("prefix_file_start") or DEFAULT_PROJECT_START)
                p_txn_start = int(data.get("prefix_txn_start") or DEFAULT_PROJECT_START)
            except (TypeError, ValueError):
                return self._json({"error": "Starting numbers must be whole numbers."}, 400)
            try:
                folder = create_project(name, file_start, txn_start, p_file_start, p_txn_start)
            except (ValueError, OSError) as e:
                return self._json({"error": str(e)}, 400)
            return self._json({"name": os.path.basename(folder), "folder": folder, "projects": all_projects(),
                               "custom_projects": custom_projects(), "removed_projects": removed_projects()})

        if p == "/api/generate":
            data = self._read_json()
            errors = []
            upload = UPLOADS.get(data.get("token"))
            if not upload:
                errors.append("Upload the template again (session expired).")
            project = data.get("project") or ""
            if project not in all_projects():
                errors.append("Select a valid project.")
            custom = is_custom(project)
            try:
                n_files = int(data.get("n_files"))
                if n_files < 1:
                    raise ValueError
            except (TypeError, ValueError):
                errors.append("Total files must be a positive whole number.")
                n_files = 0
            if custom:
                prefix = data.get("naming") or {}
                range_errs = range_errors(data.get("updates"), prefix)
                errors += range_errs
                err = None if range_errs else be.validate_naming(prefix)
            else:
                prefix = str(data.get("naming_prefix") or "").strip()
                err = be.validate_name(prefix)
            if err:
                errors.append(f"File name: {err}" if custom else f"Naming prefix: {err}")
            updates = free_updates(data.get("updates") or [], custom)
            is_txt = bool(upload) and be.is_text_path(upload["path"])
            errors += (be.validate_txt(updates, None, upload["path"]) if is_txt
                       else be.validate_updates(updates, free=custom))
            output_dir = str(data.get("output_dir") or "").strip()
            if not output_dir:
                errors.append("Output folder is required.")
            sel = selected_type(data, upload["path"] if upload else "")
            if project in all_projects() and sel not in allowed_types(project, data.get("task") or CREATE_TASK):
                errors.append(f"{'Other files' if sel == be.ANY_FILE else sel + ' files'} can't be made in {project}.")
            if not errors:
                # no negative numbers: check there is room left in the counters
                try:
                    trk = tracker_for(project, sel)
                    fn_next, txn_next = trk.peek()
                    if custom:
                        fn_next = be.file_numbers_next(trk, prefix)
                    if is_txt:
                        errors += be.validate_txt(updates, txn_next, upload["path"])
                        per_file = be.txt_slots(upload["path"], updates) if not errors else 0
                        p_per = be.txt_slots(upload["path"], updates, True) if custom and not errors else 0
                    else:
                        per_file = be.txn_ids_per_file(updates)
                        p_per = be.txn_ids_per_file(updates, True) if custom else 0
                    errors += be.check_capacity(fn_next, txn_next, n_files, per_file)
                    if custom:
                        errors += be.prefix_capacity(trk, n_files * p_per)
                except be.TrackerError as e:
                    errors.append(str(e))
            if errors:
                return self._json({"errors": errors}, 400)

            job_id = uuid.uuid4().hex[:12]
            JOBS[job_id] = {
                "id": job_id, "status": "queued", "stage": "Waiting...",
                "done": 0, "total": n_files,
                "zip_name": f"{slug(project)}_{slug(be.naming_spec(prefix)['name'])}_bulk_files.zip",
            }
            if data.get("preview"):
                if not custom:
                    return self._json({"error": "Preview is for your own projects."}, 400)
                try:
                    return self._json(run_preview("create", {
                        "project": project, "extension": sel, "template_path": upload["path"],
                        "naming_prefix": prefix, "updates": updates}))
                except (be.TemplateError, be.TrackerError, ValueError) as e:
                    return self._json({"errors": [str(e)]}, 400)
            payload = {
                "template_path": upload["path"], "n_files": n_files, "project": project,
                "naming_prefix": prefix, "updates": updates,
                "output_dir": os.path.abspath(os.path.expanduser(output_dir)),
                "tracker_dir": ensure_tracker(project, sel),
                "range_keys": ranges_for(data.get("updates"), prefix, sel) if custom else {}, "extension": sel,
                "range_info": range_info(data.get("updates"), prefix, sel) if custom else {}, "file_count": n_files,
                "parallel": bool(data.get("parallel", True)),
            }
            if custom:
                try:
                    payload["lock"] = take_lock(project)
                except (ValueError, OSError) as e:
                    JOBS.pop(job_id, None)
                    return self._json({"errors": [str(e)]}, 409)
            remember_used(project, sel, prefix, updates)
            threading.Thread(target=run_job, args=(job_id, payload), daemon=True).start()
            return self._json({"job": job_id})

        if p == "/api/scan-folder":
            mismatch = engine_mismatch()
            if mismatch:
                return self._json({"error": mismatch}, 500)
            data = self._read_json()
            ext = str(data.get("extension") or ".xlsx")
            try:
                scan = be.scan_folder(str(data.get("folder") or ""), ext)
            except be.TemplateError as e:
                return self._json({"error": str(e)}, 400)
            except OSError as e:
                return self._json({"error": f"Can't read that folder: {e}"}, 400)
            files = scan["files"]
            good = [f for f in files if not f.get("error")]
            bad = [f for f in files if f.get("error")]
            preview = None
            if good and be.is_text_path(ext):
                try:
                    first = os.path.join(scan["folder"], good[0]["name"])
                    mod = be.text_module(first)
                    info = mod.view(mod.read_text(first))
                    preview = {"name": good[0]["name"], "kind": "csv" if be.is_csv_path(first) else "txt",
                               **info, **({} if be.is_csv_path(first) else {"rows": []})}
                except Exception:
                    preview = None
            elif good:
                try:
                    rows, dims, sheet = be.preview_template(os.path.join(scan["folder"], good[0]["name"]))
                    preview = {"name": good[0]["name"], "rows": rows, "sheet": sheet,
                               "max_row": dims[0], "max_col": dims[1]}
                except Exception:
                    preview = None
            token = uuid.uuid4().hex
            SCANS[token] = {"folder": scan["folder"], "names": [f["name"] for f in good]}
            row_counts = [f["rows"] for f in good if f.get("rows")]
            return self._json({
                "token": token, "folder": scan["folder"], "count": len(good),
                "total_size": sum(f["size"] for f in good),
                "first": [f["name"] for f in good[:3]], "last": good[-1]["name"] if good else None,
                "rows_min": min(row_counts) if row_counts else None,
                "rows_max": max(row_counts) if row_counts else None,
                "sheets": sorted({f.get("sheet") for f in good if f.get("sheet")}),
                "skipped": [f["name"] for f in bad][:5], "skipped_count": len(bad),
                "preview": preview,
            })

        if p == "/api/update":
            data = self._read_json()
            errors = []
            scan = SCANS.get(data.get("token"))
            if not scan:
                errors.append("Search the folder again (the list of files has expired).")
            project = data.get("project") or ""
            if project not in all_projects():
                errors.append("Select a valid project.")
            custom = is_custom(project)
            if scan and not custom and any(not nm.lower().endswith(be.STANDARD_EXTENSIONS) for nm in scan["names"]):
                errors.append(f"{project} works with {', '.join(allowed_types(project, UPDATE_TASK))} files only.")
            what = data.get("what")
            if what not in (be.WHAT_NAMES, be.WHAT_DATA, be.WHAT_BOTH):
                errors.append("Choose what to update: file names, data, or both.")
            renaming = what in (be.WHAT_NAMES, be.WHAT_BOTH)
            changing_data = what in (be.WHAT_DATA, be.WHAT_BOTH)
            prefix = (data.get("naming") or {}) if custom else str(data.get("naming_prefix") or "").strip()
            range_errs = range_errors((data.get("updates") or []) if changing_data else [], prefix, renaming) if custom else []
            errors += range_errs
            if renaming and not range_errs:
                err = be.validate_naming(prefix) if custom else be.validate_name(prefix)
                if err:
                    errors.append(f"File name: {err}" if custom else f"Naming prefix: {err}")
            updates = free_updates((data.get("updates") or []) if changing_data else [], custom)
            is_txt = bool(scan) and bool(scan["names"]) and be.is_text_path(scan["names"][0])
            if changing_data and is_txt:
                errors += be.validate_txt(updates, None, scan["names"][0])
            elif changing_data:
                if not updates:
                    errors.append("Add at least one column to update.")
                errors += be.validate_updates(updates, free=custom)
            save_mode = data.get("save_mode")
            if save_mode not in (be.SAVE_IN_PLACE, be.SAVE_COPIES):
                errors.append("Choose where to save the updated files.")
            output_dir = str(data.get("output_dir") or "").strip()
            if save_mode == be.SAVE_COPIES and not output_dir:
                errors.append("Choose the folder for the updated copies.")
            n = len(scan["names"]) if scan else 0
            if scan and not n:
                errors.append("That folder has no files to update.")
            if (custom and renaming and be.naming_spec(prefix)["mode"] == "same" and save_mode == be.SAVE_IN_PLACE
                    and n > 1 and not be.validate_naming(prefix)
                    and any(os.sep in x for x in be.planned_names(prefix, n, [""] * n, [1] * n))):
                errors.append("Giving every file the same name needs 'Save copies in another folder' "
                              "(each file goes in its own subfolder).")
            sel = selected_type(data, scan["names"][0] if scan and scan["names"] else "")
            if project in all_projects() and sel not in allowed_types(project, UPDATE_TASK):
                errors.append(f"{'Other files' if sel == be.ANY_FILE else sel + ' files'} can't be updated in {project}.")
            if not errors:
                try:
                    trk = tracker_for(project, sel)
                    fn_next, txn_next = trk.peek()
                    if custom and renaming:
                        fn_next = be.file_numbers_next(trk, prefix)
                    if is_txt and changing_data:
                        errors += be.validate_txt(updates, txn_next, scan["names"][0])
                        need = 0 if errors else sum(be.txt_slots(os.path.join(scan["folder"], nm), updates)
                                                    for nm in scan["names"])
                        if custom and not errors:
                            errors += be.prefix_capacity(trk, sum(be.txt_slots(os.path.join(scan["folder"], nm), updates, True)
                                                                  for nm in scan["names"]))
                        errors += be.check_capacity(fn_next if renaming else 10 ** 12, txn_next, 1, need)
                        if renaming:
                            errors += be.check_capacity(fn_next, txn_next, n, 0)
                    else:
                        per_file = be.txn_ids_per_file(updates) if changing_data else 0
                        errors += be.check_capacity(fn_next if renaming else 10 ** 12, txn_next, n, per_file)
                        if custom and changing_data:
                            errors += be.prefix_capacity(trk, n * be.txn_ids_per_file(updates, True))
                except be.TrackerError as e:
                    errors.append(str(e))
            if errors:
                return self._json({"errors": errors}, 400)

            if data.get("preview"):
                if not custom:
                    return self._json({"error": "Preview is for your own projects."}, 400)
                try:
                    return self._json(run_preview("update", {
                        "project": project, "extension": sel, "folder": scan["folder"], "names": list(scan["names"]), "what": what,
                        "naming_prefix": prefix, "updates": updates}))
                except (be.TemplateError, be.TrackerError, ValueError) as e:
                    return self._json({"errors": [str(e)]}, 400)
            job_id = uuid.uuid4().hex[:12]
            JOBS[job_id] = {
                "id": job_id, "status": "queued", "stage": "Waiting...", "done": 0, "total": n,
                "zip_name": f"{slug(project)}_updated_files.zip",
            }
            payload = {
                "kind": "update", "folder": scan["folder"], "names": list(scan["names"]),
                "what": what, "naming_prefix": prefix, "updates": updates,
                "tracker_dir": ensure_tracker(project, sel), "save_mode": save_mode,
                "range_keys": ranges_for((data.get("updates") or []) if changing_data else [], prefix, sel, renaming) if custom else {}, "extension": sel,
                "range_info": range_info((data.get("updates") or []) if changing_data else [], prefix, sel, renaming) if custom else {},
                "file_count": len(scan["names"]), "project": project,
                "output_dir": os.path.abspath(os.path.expanduser(output_dir)) if output_dir else None,
                "parallel": bool(data.get("parallel", True)),
            }
            if custom:
                try:
                    payload["lock"] = take_lock(project)
                except (ValueError, OSError) as e:
                    JOBS.pop(job_id, None)
                    return self._json({"errors": [str(e)]}, 409)
            if renaming or changing_data:
                remember_used(project, sel, prefix if renaming else "", updates if changing_data else [])
            threading.Thread(target=run_job, args=(job_id, payload), daemon=True).start()
            return self._json({"job": job_id})

        if p == "/api/open-folder":
            data = self._read_json()
            job = JOBS.get(data.get("job"))
            if not job or job.get("status") != "done":
                return self._json({"error": "unknown job"}, 404)
            try:
                open_folder(job["summary"]["output_dir"])
                return self._json({"ok": True})
            except Exception as e:
                return self._json({"error": str(e)}, 500)

        self._json({"error": MISMATCH_TEXT}, 404)


def _setup_log():
    """A small log in the user's app-data folder (no window shows errors in the .exe)."""
    base = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), ".local", "share")
    folder = os.path.join(base, "BulkFileGenerator")
    log = logging.getLogger("bulkgen")
    log.setLevel(logging.INFO)
    try:
        os.makedirs(folder, exist_ok=True)
        h = RotatingFileHandler(os.path.join(folder, "app.log"), maxBytes=500_000, backupCount=1, encoding="utf-8")
        h.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
        log.addHandler(h)
    except OSError:
        log.addHandler(logging.NullHandler())
    return log, os.path.join(folder, "app.log")


LOG, LOG_PATH = _setup_log()


def batch_running():
    return any(j.get("status") in ("queued", "running") for j in JOBS.values())


# ---------------------------------------------------------------- the app window
class WindowApi:
    """What the page can call inside the app window (window.pywebview.api.*)."""

    def __init__(self):
        self._window = None
        self._quitting = False
        self._parts = os.path.join(UPLOAD_DIR, "_parts")

    def request(self, method, path, headers=None, body=None, part=None):
        headers = dict(headers or {})
        if part:                                            # a template sent in pieces
            src = os.path.join(self._parts, os.path.basename(str(part)))
            headers["Content-Length"] = str(os.path.getsize(src))
            stream = open(src, "rb")
        else:
            data = (body or "").encode("utf-8")
            headers["Content-Length"] = str(len(data))
            stream = io.BytesIO(data)
        try:
            req = Request(str(method).upper(), str(path), headers, stream)
            if req.command == "GET":
                req._safely(req._get)
            else:
                req._safely(req._post)
        finally:
            stream.close()
            if part:
                try:
                    os.remove(os.path.join(self._parts, os.path.basename(str(part))))
                except OSError:
                    pass
        return {"status": req.status, "body": req.body.decode("utf-8", "replace")}

    def upload_part(self, part, data, first=False):
        """Receives the chosen template in pieces (base64), so a large file never has to
        travel to Python in one go."""
        os.makedirs(self._parts, exist_ok=True)
        path = os.path.join(self._parts, os.path.basename(str(part)))
        with open(path, "wb" if first else "ab") as f:
            f.write(base64.b64decode(data))
        size = os.path.getsize(path)
        if size > MAX_UPLOAD_BYTES:
            os.remove(path)
            return {"error": "File is larger than 100 MB."}
        return {"size": size}

    def save_zip(self, job_id):
        """Asks where to save the batch as a .zip, then saves it there."""
        job = JOBS.get(str(job_id))
        if not job or job.get("status") != "done":
            return {"error": "Nothing to save yet."}
        try:
            import webview
            picked = self._window.create_file_dialog(webview.SAVE_DIALOG, save_filename=job["zip_name"],
                                                     file_types=("ZIP files (*.zip)",))
        except Exception as e:
            return {"error": f"Couldn't open the Save dialog: {e}"}
        if not picked:
            return {"cancelled": True}
        target = picked if isinstance(picked, str) else picked[0]
        if not target.lower().endswith(".zip"):
            target += ".zip"
        try:
            shutil.copyfile(job_zip(job), target)
        except OSError as e:
            return {"error": f"Couldn't save the .zip: {e}"}
        return {"saved": target}

    def quit(self):
        self._quitting = True                  # the page already asked about a running batch
        if self._window is not None:
            threading.Timer(0.3, self._window.destroy).start()
        return {"ok": True}


def _message_box(title, text):
    if sys.platform.startswith("win"):
        try:
            import ctypes
            ctypes.windll.user32.MessageBoxW(None, text, title, 0x10)
            return
        except Exception:
            pass
    print(f"{title}: {text}")


def webview2_installed():
    """True when Windows has Microsoft Edge WebView2 Runtime, False when it doesn't, None when it
    can't be told (not Windows)."""
    if not sys.platform.startswith("win"):
        return None
    try:
        import winreg
    except ImportError:
        return None
    key = r"Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
    for hive, path in ((winreg.HKEY_LOCAL_MACHINE, "SOFTWARE\\WOW6432Node\\" + key),
                       (winreg.HKEY_LOCAL_MACHINE, "SOFTWARE\\" + key),
                       (winreg.HKEY_CURRENT_USER, "Software\\" + key)):
        try:
            with winreg.OpenKey(hive, path) as k:
                version = str(winreg.QueryValueEx(k, "pv")[0] or "")
                if version and version != "0.0.0.0":
                    return True
        except OSError:
            continue
    return False


def run_in_window():
    """Shows the page in the app's own window (Microsoft Edge WebView2 inside the app).
    The page talks to Python directly; no web server is started and no port is opened."""
    import webview
    api = WindowApi()
    window = webview.create_window(APP_NAME, html=page_html(), js_api=api, width=1180, height=920,
                                   min_size=(720, 600), text_select=True)
    api._window = window

    def closing():
        if api._quitting or not batch_running():
            return True
        try:
            return bool(window.create_confirmation_dialog(
                "Quit the app?", "A batch is still running. If you close the app now, it stops part way. Close anyway?"))
        except Exception:
            return True

    window.events.closing += closing
    LOG.info("started %s in its own window (engine %s)", APP_NAME, getattr(be, "ENGINE_VERSION", "?"))
    storage = os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "BulkFileGenerator", "window")
    os.makedirs(storage, exist_ok=True)
    webview.start(gui="edgechromium" if sys.platform.startswith("win") else None,
                  private_mode=False, storage_path=storage)


def self_check(report_path):
    """Used by the automatic build check: answers one request from the page the same way the
    window does, loads the window component (on Windows also its .NET and WebView2 parts),
    writes the result to report_path and quits. No window opens."""
    result = {"ok": False}
    try:
        answer = WindowApi().request("GET", "/api/config")
        result["config"] = answer["status"] == 200 and "projects" in json.loads(answer["body"])
        import webview  # noqa: F401
        if sys.platform.startswith("win"):
            result["webview2"] = webview2_installed()
            import importlib
            importlib.import_module("webview.platforms.winforms")   # loads the .NET bridge and WebView2 parts
        result["window"] = True
        result["ok"] = bool(result["config"])
    except Exception as e:
        result["error"] = f"{type(e).__name__}: {e}"
    with open(report_path, "w", encoding="utf-8") as f:
        json.dump(result, f)
    if not result["ok"]:
        sys.exit(1)


def main():
    use_shared_folder(load_config())
    mismatch = engine_mismatch()
    if mismatch:
        print("WARNING: " + mismatch)
    try:
        if os.environ.get("BULKGEN_SELF_CHECK"):
            self_check(os.environ["BULKGEN_SELF_CHECK"])
            return
        try:
            import webview  # noqa: F401
        except ImportError:
            _message_box(APP_NAME, "The app's window component (pywebview) is missing. "
                                   "Run build_exe.bat again, or from source: pip install -r requirements.txt")
            return
        try:
            run_in_window()
        except Exception as e:
            LOG.error("the app window could not start: %s", traceback.format_exc())
            reason = f"{type(e).__name__}: {e}".strip()
            if len(reason) > 400:
                reason = reason[:400] + "…"
            if webview2_installed() is False:
                text = ("The app window could not start: Microsoft Edge WebView2 Runtime isn't installed on this "
                        "computer. Ask IT to install it (Microsoft's free Evergreen WebView2 Runtime).")
            else:
                text = ("The app window could not start.\n\n" + reason +
                        "\n\nWebView2 is installed, so the .exe may be missing part of its window component: "
                        "build it again with build_exe.bat.")
            _message_box(APP_NAME, f"{text}\n\nDetails are in {LOG_PATH}")
    finally:
        LOG.info("stopped")
        shutil.rmtree(UPLOAD_DIR, ignore_errors=True)


if __name__ == "__main__":
    multiprocessing.freeze_support()   # required for multiprocessing inside a .exe
    main()
