#!/usr/bin/env python3
"""
OneDrive Duplicate Finder
=========================

Searches a folder (by default your personal OneDrive) for:
  1. Exact duplicates     - files with exactly the same content, even if the name differs.
  2. Visually similar photos - photos that look the same, even if resized,
                               re-saved or rotated.

A page then opens in your browser where you see the groups side by side
(with thumbnails), choose what can go, and move the chosen files to the
Recycle Bin. Nothing is EVER deleted permanently, and never without you
pressing the button and confirming. At least one file per group always stays.

Usage:
    py onedrive_duplicates.py                  (local: finds your OneDrive folder)
    py onedrive_duplicates.py "D:\\Photos"      (local: another folder)
    py onedrive_duplicates.py --pick           (online: pick OneDrive folders in a window)
    py onedrive_duplicates.py --help           (all options)

Requires: Python 3.9+ and:  py -m pip install pillow pillow-heif send2trash
"""

import argparse
import datetime
import glob
import hashlib
import io
import json
import os
import re
import secrets
import shutil
import sqlite3
import subprocess
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import webbrowser
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

try:
    sys.stdout.reconfigure(errors="replace")
except Exception:
    pass

try:
    from PIL import Image, ImageOps
    Image.MAX_IMAGE_PIXELS = None  # don't reject large panoramas
except ImportError:
    print("Pillow is missing. Install with:  py -m pip install pillow pillow-heif send2trash")
    sys.exit(1)

try:
    from pillow_heif import register_heif_opener
    register_heif_opener()
    HEIF = True
except Exception:
    HEIF = False

try:
    from send2trash import send2trash
except ImportError:
    send2trash = None

IMAGE_EXT = {".jpg", ".jpeg", ".jpe", ".png", ".gif", ".bmp", ".tif", ".tiff", ".webp"}
if HEIF:
    IMAGE_EXT |= {".heic", ".heif"}
SKIP_NAMES = {"desktop.ini", "thumbs.db", ".ds_store"}

# Windows attributes of OneDrive "online-only" files (Files On-Demand)
FILE_ATTRIBUTE_OFFLINE = 0x00001000
FILE_ATTRIBUTE_RECALL_ON_OPEN = 0x00040000
FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS = 0x00400000
CLOUD_ATTRS = FILE_ATTRIBUTE_OFFLINE | FILE_ATTRIBUTE_RECALL_ON_OPEN | FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS

CHUNK = 1024 * 1024
QUICK = 64 * 1024


# --------------------------------------------------------------------------- helpers

def human(n):
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if n < 1024 or unit == "TB":
            return f"{n:.0f} {unit}" if unit == "B" else f"{n:.1f} {unit}"
        n /= 1024


class Progress:
    def __init__(self, label, total):
        self.label, self.total, self.n, self.last = label, total, 0, 0

    def step(self, k=1):
        self.n += k
        now = time.time()
        if now - self.last > 0.3 or self.n >= self.total:
            self.last = now
            pct = (self.n / self.total * 100) if self.total else 100
            print(f"\r  {self.label}: {self.n}/{self.total} ({pct:.0f}%)   ", end="", flush=True)

    def done(self):
        if self.total:
            print()


def default_root():
    for var in ("OneDriveConsumer", "OneDrive"):
        p = os.environ.get(var)
        if p and os.path.isdir(p):
            return p
    p = os.path.join(os.path.expanduser("~"), "OneDrive")
    return p if os.path.isdir(p) else None


def ask_folder(initial):
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        p = filedialog.askdirectory(title="Choose the folder to scan", initialdir=initial or os.path.expanduser("~"))
        root.destroy()
        return p or None
    except Exception:
        p = input("Which folder do you want to scan? Paste the path: ").strip().strip('"')
        return p or None


def cache_path():
    base = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), ".cache")
    d = os.path.join(base, "OneDriveDuplicates")
    os.makedirs(d, exist_ok=True)
    return os.path.join(d, "cache.sqlite")


class Cache:
    """Remembers hashes so a second scan is much faster."""

    def __init__(self, path):
        self.db = sqlite3.connect(path, check_same_thread=False)
        self.db.execute("""CREATE TABLE IF NOT EXISTS f (
            path TEXT PRIMARY KEY, size INTEGER, mtime REAL,
            quick TEXT, full TEXT, dhash TEXT, w INTEGER, h INTEGER)""")
        self.lock = threading.Lock()

    def get(self, path, size, mtime):
        with self.lock:
            r = self.db.execute("SELECT size, mtime, quick, full, dhash, w, h FROM f WHERE path=?", (path,)).fetchone()
        if r and r[0] == size and abs(r[1] - mtime) < 0.001:
            return {"quick": r[2], "full": r[3], "dhash": r[4], "w": r[5], "h": r[6]}
        return {}

    def put(self, path, size, mtime, **vals):
        old = self.get(path, size, mtime)
        old.update({k: v for k, v in vals.items() if v is not None})
        with self.lock:
            self.db.execute("INSERT OR REPLACE INTO f VALUES (?,?,?,?,?,?,?,?)",
                            (path, size, mtime, old.get("quick"), old.get("full"), old.get("dhash"), old.get("w"), old.get("h")))

    def commit(self):
        with self.lock:
            self.db.commit()


# --------------------------------------------------------------------------- scanning

TOOL_DIR = os.path.normcase(os.path.dirname(os.path.abspath(__file__)))


def list_files(root, include_cloud, min_size):
    files, cloud_skipped = [], 0
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if d.lower() not in (".git", "$recycle.bin")
                       and os.path.normcase(os.path.abspath(os.path.join(dirpath, d))) != TOOL_DIR]
        if os.path.normcase(os.path.abspath(dirpath)) == TOOL_DIR:
            continue
        for fn in filenames:
            if fn.lower() in SKIP_NAMES or fn.startswith("~$"):
                continue
            p = os.path.join(dirpath, fn)
            try:
                st = os.stat(p)  # stat reads no content, so downloads nothing
            except OSError:
                continue
            attrs = getattr(st, "st_file_attributes", 0)
            is_cloud = bool(attrs & CLOUD_ATTRS)
            if is_cloud and not include_cloud:
                cloud_skipped += 1
                continue
            if st.st_size < max(1, min_size):
                continue
            ext = os.path.splitext(fn)[1].lower()
            files.append({"path": p, "size": st.st_size, "mtime": st.st_mtime,
                          "ext": ext, "is_image": ext in IMAGE_EXT, "cloud": is_cloud})
    return files, cloud_skipped


def file_hash(path, quick):
    h = hashlib.blake2b(digest_size=20)
    with open(path, "rb") as f:
        if quick:
            h.update(f.read(QUICK))
            try:
                f.seek(-QUICK, os.SEEK_END)
                h.update(f.read(QUICK))
            except OSError:
                pass
        else:
            while True:
                b = f.read(CHUNK)
                if not b:
                    break
                h.update(b)
    return h.hexdigest()


def find_exact(files, cache):
    by_size = defaultdict(list)
    for i, f in enumerate(files):
        by_size[f["size"]].append(i)
    cands = [ix for ix in by_size.values() if len(ix) > 1]

    def stage(groups, key, quick, label):
        todo = [i for g in groups for i in g]
        prog = Progress(label, len(todo))

        def work(i):
            f = files[i]
            c = cache.get(f["path"], f["size"], f["mtime"])
            if c.get(key):
                return i, c[key]
            try:
                v = file_hash(f["path"], quick)
            except OSError:
                return i, None
            cache.put(f["path"], f["size"], f["mtime"], **{key: v})
            return i, v

        out = defaultdict(list)
        with ThreadPoolExecutor(4) as ex:
            for i, v in ex.map(work, todo):
                prog.step()
                if v:
                    files[i][key] = v
                    out[(files[i]["size"], v)].append(i)
        prog.done()
        cache.commit()
        return [g for g in out.values() if len(g) > 1]

    cands = stage(cands, "quick", True, "Quick comparison")
    groups = stage(cands, "full", False, "Full comparison")
    return groups


def image_info(path):
    with Image.open(path) as img:
        w, h = img.size
        try:
            orient = img.getexif().get(0x0112, 1)
        except Exception:
            orient = 1
        if orient in (5, 6, 7, 8):
            w, h = h, w
        try:
            img.draft("RGB", (160, 160))  # much faster for JPEG
        except Exception:
            pass
        img = ImageOps.exif_transpose(img)
        if getattr(img, "n_frames", 1) > 1:
            img.seek(0)
        g = img.convert("L").resize((9, 8), Image.LANCZOS)
        px = g.tobytes()
    bits = 0
    for r in range(8):
        for c in range(8):
            bits = (bits << 1) | (1 if px[r * 9 + c] > px[r * 9 + c + 1] else 0)
    return bits, w, h


def popcount(x):
    return bin(x).count("1")


class BKTree:
    def __init__(self):
        self.root = None

    def add(self, h):
        if self.root is None:
            self.root = [h, {}]
            return
        node = self.root
        while True:
            d = popcount(node[0] ^ h)
            if d == 0:
                return
            nxt = node[1].get(d)
            if nxt is None:
                node[1][d] = [h, {}]
                return
            node = nxt

    def query(self, h, t):
        res, stack = [], ([self.root] if self.root else [])
        while stack:
            n = stack.pop()
            d = popcount(n[0] ^ h)
            if d <= t:
                res.append(n[0])
            for k, c in n[1].items():
                if d - t <= k <= d + t:
                    stack.append(c)
        return res


def find_visual(files, cache, threshold):
    imgs = [i for i, f in enumerate(files) if f["is_image"]]
    prog = Progress("Analysing photos", len(imgs))

    def work(i):
        f = files[i]
        c = cache.get(f["path"], f["size"], f["mtime"])
        if c.get("dhash"):
            return i, int(c["dhash"], 16), c["w"], c["h"]
        try:
            d, w, h = image_info(f["path"])
        except Exception:
            return i, None, None, None
        cache.put(f["path"], f["size"], f["mtime"], dhash=f"{d:016x}", w=w, h=h)
        return i, d, w, h

    by_hash = defaultdict(list)
    with ThreadPoolExecutor(max(2, min(8, (os.cpu_count() or 4)))) as ex:
        for i, d, w, h in ex.map(work, imgs):
            prog.step()
            if d is None:
                continue
            files[i].update(dhash=d, w=w, h=h)
            by_hash[d].append(i)
    prog.done()
    cache.commit()
    return group_visual(files, by_hash, threshold)


def group_visual(files, by_hash, threshold):
    tree = BKTree()
    for hv in by_hash:
        tree.add(hv)

    parent = {}

    def find(x):
        while parent.setdefault(x, x) != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def ar(i):
        f = files[i]
        if f.get("ar"):
            return f["ar"]
        return f["w"] / f["h"] if f.get("h") else 0

    for hv, members in by_hash.items():
        near = tree.query(hv, threshold)
        for i in members:
            for hv2 in near:
                for j in by_hash[hv2]:
                    if j <= i:
                        continue
                    a1, a2 = ar(i), ar(j)
                    if a1 and a2 and abs(a1 - a2) / max(a1, a2) > 0.04:
                        continue  # different aspect ratio: probably a crop, not the same photo
                    parent[find(i)] = find(j)

    groups = defaultdict(list)
    for i in parent:
        groups[find(i)].append(i)
    return [g for g in groups.values() if len(g) > 1]


# --------------------------------------------------------------------------- online mode (OneDrive via Microsoft Graph)
#
# In online mode nothing is downloaded except small thumbnails. OneDrive itself provides
# a fingerprint (QuickXorHash) of every file, so exact duplicates can be found without
# fetching the files. Sign-in goes through rclone (free, open source): it handles the
# Microsoft login, this tool only borrows the access token.

GRAPH = "https://graph.microsoft.com/v1.0"


def find_rclone():
    p = shutil.which("rclone")
    if p:
        return p
    here = os.path.dirname(sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__))
    if os.path.isfile(os.path.join(here, "rclone.exe")):  # rclone.exe next to the tool also works
        return os.path.join(here, "rclone.exe")
    base = os.environ.get("LOCALAPPDATA", "")
    pats = [os.path.join(base, "Microsoft", "WinGet", "Links", "rclone.exe"),
            os.path.join(base, "Microsoft", "WinGet", "Packages", "Rclone.Rclone*", "rclone-*", "rclone.exe"),
            r"C:\Program Files\rclone\rclone.exe"]
    for pat in pats:
        hits = glob.glob(pat)
        if hits:
            return hits[0]
    return None


def parse_time(s):
    """RFC3339 (also with nanoseconds, as rclone writes it) -> epoch seconds."""
    m = re.match(r"(\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d)(\.\d+)?(Z|[+-]\d\d:?\d\d)?", s or "")
    if not m:
        return 0.0
    dt = datetime.datetime.strptime(m.group(1), "%Y-%m-%dT%H:%M:%S")
    tz = m.group(3) or "Z"
    off = 0
    if tz != "Z":
        sign = -1 if tz[0] == "-" else 1
        hh, mm = int(tz[1:3]), int(tz[-2:])
        off = sign * (hh * 3600 + mm * 60)
    return dt.replace(tzinfo=datetime.timezone.utc).timestamp() - off + float(m.group(2) or 0)


class LoginExpired(RuntimeError):
    pass


class Graph:
    def __init__(self, rclone, remote):
        self.rclone, self.remote = rclone, remote
        self.lock = threading.Lock()
        self.access, self.exp, self.drive_id = None, 0, None
        self._load()

    def _run(self, *args, check=True):
        flags = 0x08000000 if os.name == "nt" else 0  # no extra console window
        r = subprocess.run([self.rclone, *args], capture_output=True, text=True, creationflags=flags)
        if check and r.returncode != 0:
            raise RuntimeError((r.stderr or r.stdout).strip()[-500:])
        return r.stdout

    def _load(self):
        cfg = json.loads(self._run("config", "dump")).get(self.remote) or {}
        tok = json.loads(cfg.get("token") or "{}")
        self.access = tok.get("access_token")
        self.exp = parse_time(tok.get("expiry"))
        self.drive_id = cfg.get("drive_id")

    def token(self, force=False):
        with self.lock:
            if force or not self.access or time.time() > self.exp - 300:
                # rclone refreshes the token itself and saves it
                self.last_error = ""
                for args in (("about", self.remote + ":"), ("lsf", self.remote + ":", "--max-depth", "1", "--dirs-only")):
                    try:
                        self._run(*args)
                    except RuntimeError as e:
                        self.last_error = str(e)
                    self._load()
                    if self.access and time.time() < self.exp - 60:
                        break
                if not self.access or time.time() > self.exp - 60:
                    raise LoginExpired(self.last_error)
            return self.access

    @property
    def base(self):
        # Always the account's default OneDrive; rclone sometimes picks a wrong 'b!...' drive
        return f"{GRAPH}/me/drive"

    def repair_drive_id(self):
        """Store the correct drive id in rclone, so rclone itself (and login refresh) keeps working."""
        try:
            real = self.request("GET", "/me/drive").get("id")
        except Exception:
            return
        if real and real != self.drive_id:
            self._run("config", "update", self.remote, "drive_id", real, "drive_type", "personal",
                      "config_refresh_token", "false", "--non-interactive", check=False)
            self.drive_id = real

    def request(self, method, url, auth=True, raw=False, tries=5):
        if not url.startswith("http"):
            url = self.base + url
        forced = False
        for attempt in range(tries):
            headers = {"User-Agent": "onedrive-duplicate-finder"}
            if auth:
                headers["Authorization"] = "Bearer " + self.token()
            req = urllib.request.Request(url, method=method, headers=headers)
            try:
                with urllib.request.urlopen(req, timeout=60) as r:
                    data = r.read()
                return data if raw else (json.loads(data) if data else {})
            except urllib.error.HTTPError as e:
                if e.code == 401 and auth and not forced:
                    forced = True
                    self.token(force=True)
                    continue
                if e.code in (429, 500, 502, 503, 504) and attempt < tries - 1:
                    time.sleep(float(e.headers.get("Retry-After") or 2 ** attempt))
                    continue
                raise
            except (urllib.error.URLError, TimeoutError, ConnectionError):
                if attempt < tries - 1:
                    time.sleep(2 ** attempt)
                    continue
                raise


def setup_rclone():
    rclone = find_rclone()
    if not rclone:
        print("\nOnline mode needs rclone (free). Install it once with:\n"
              "    winget install Rclone.Rclone\n"
              "Then close this window and start again.")
        sys.exit(1)

    def od_remotes():
        r = subprocess.run([rclone, "config", "dump"], capture_output=True, text=True)
        try:
            d = json.loads(r.stdout or "{}")
        except ValueError:
            d = {}
        return [k for k, v in d.items() if v.get("type") == "onedrive" and v.get("token")]

    rem = od_remotes()
    if not rem:
        print("\nOne-time sign-in to OneDrive. A browser window will open: sign in with your\n"
              "Microsoft account and click 'Yes/Accept'. Then come back to this window.\n")
        rclone_create(rclone, "onedrive")
        rem = od_remotes()
        if not rem:
            print("\nSign-in failed. Try it manually with:  rclone config\n"
                  "  n (new) > name: onedrive > type: onedrive > press Enter everywhere until the browser opens > sign in\n"
                  "  At 'Type of connection' choose 1 (OneDrive Personal or Business).\n"
                  "  In the list of drives, choose the drive whose ID does NOT start with b!.")
            sys.exit(1)
    return rclone, rem


def rclone_create(rclone, name):
    """Creates the rclone remote step by step (rclone's own question-and-answer protocol),
    choosing the correct personal drive instead of a 'b!...' drive that does not work."""
    subprocess.run([rclone, "config", "delete", name], capture_output=True)
    cmd = [rclone, "config", "create", name, "onedrive", "--non-interactive"]
    for _ in range(40):
        r = subprocess.run(cmd, stdout=subprocess.PIPE, text=True)  # errors/login link stay visible
        try:
            out = json.loads(r.stdout or "{}")
        except ValueError:
            print(r.stdout)
            return False
        if out.get("Error"):
            print("  rclone:", out["Error"])
        state = out.get("State")
        if not state:
            return r.returncode == 0
        opt = out.get("Option") or {}
        vals = [str(e.get("Value", "")) for e in (opt.get("Examples") or [])]
        if any(v.startswith("b!") for v in vals) or opt.get("Name") == "config_driveid":
            good = [v for v in vals if v and not v.startswith("b!")]
            ans = (good or vals or [""])[0]
            print(f"  Drive selected: {ans}")
        elif opt.get("Name") == "config_type":
            ans = "onedrive"
        else:
            ans = opt.get("DefaultStr")
            if ans is None:
                d = opt.get("Default")
                ans = ("true" if d else "false") if isinstance(d, bool) else ("" if d is None else str(d))
        cmd = [rclone, "config", "update", name, "--continue", "--state", state, "--result", ans, "--non-interactive"]
    return False


def resolve_folder(g, path):
    path = (path or "").replace("\\", "/").strip("/")
    if not path:
        return g.request("GET", "/root"), "/"
    try:
        return g.request("GET", "/root:/" + urllib.parse.quote(path) + ":"), "/" + path
    except urllib.error.HTTPError as e:
        if e.code != 404:
            raise
    # The localized 'Pictures' folder (e.g. Dutch 'Afbeeldingen') is the special photos folder
    if path.split("/")[-1].lower() in ("afbeeldingen", "mijn afbeeldingen", "pictures", "foto's", "fotos"):
        try:
            it = g.request("GET", "/special/photos")
            return it, "/" + it.get("name", path)
        except urllib.error.HTTPError:
            pass
    names = [c["name"] for c in g.request("GET", "/root/children?$top=200").get("value", []) if "folder" in c]
    print(f"\nThe folder '{path}' does not exist in OneDrive. Top-level folders: " + ", ".join(names))
    sys.exit(1)


def choose_folders(g):
    """Window listing the folders in your online OneDrive; tick the ones to scan.
    Returns a list of (id, path), or [] on Cancel."""
    import tkinter as tk
    from tkinter import ttk, messagebox
    OFF, ON = "\u2610 ", "\u2611 "
    win = tk.Tk()
    win.title("Choose the OneDrive folders to check")
    win.geometry("620x520")
    tk.Label(win, anchor="w", justify="left",
             text="Click a folder to tick or untick it. Click the arrow to show subfolders.\n"
                  "A ticked folder is scanned including all its subfolders.").pack(fill="x", padx=10, pady=(10, 4))
    frame = tk.Frame(win)
    frame.pack(fill="both", expand=True, padx=10)
    tree = ttk.Treeview(frame, columns=("n",), selectmode="none")
    tree.heading("#0", text="Folder")
    tree.heading("n", text="Items")
    tree.column("n", width=80, anchor="e", stretch=False)
    sb = ttk.Scrollbar(frame, command=tree.yview)
    tree.configure(yscrollcommand=sb.set)
    tree.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")
    info, checked, loaded = {}, set(), set()

    def add_children(parent_iid, item_id, parent_path):
        url = f"/items/{item_id}/children?$top=200&$select=id,name,folder"
        rows = []
        while url:
            d = g.request("GET", url)
            rows += [c for c in d.get("value", []) if "folder" in c]
            url = d.get("@odata.nextLink")
        for c in sorted(rows, key=lambda c: c["name"].lower()):
            path = parent_path.rstrip("/") + "/" + c["name"]
            on = parent_iid in checked
            iid = tree.insert(parent_iid, "end", text=(ON if on else OFF) + c["name"],
                              values=(c["folder"].get("childCount", ""),))
            info[iid] = (c["id"], path, c["name"])
            if on:
                checked.add(iid)
            if c["folder"].get("childCount"):
                tree.insert(iid, "end", text="loading...")  # placeholder so the arrow appears

    def set_check(iid, on):
        (checked.add if on else checked.discard)(iid)
        if iid in info:
            tree.item(iid, text=(ON if on else OFF) + info[iid][2])
        for ch in tree.get_children(iid):
            if ch in info:
                set_check(ch, on)

    def on_open(_e):
        iid = tree.focus()
        if iid in info and iid not in loaded:
            loaded.add(iid)
            tree.delete(*tree.get_children(iid))
            win.config(cursor="watch"); win.update()
            try:
                add_children(iid, info[iid][0], info[iid][1])
            except Exception as e:
                messagebox.showerror("Error", f"Could not load subfolders:\n{e}")
            win.config(cursor="")

    def on_click(e):
        if tree.identify_region(e.x, e.y) == "tree" and tree.identify_element(e.x, e.y).endswith("indicator"):
            return  # arrow: only expand/collapse
        iid = tree.identify_row(e.y)
        if iid in info:
            set_check(iid, iid not in checked)

    tree.bind("<<TreeviewOpen>>", on_open)
    tree.bind("<Button-1>", on_click, add="+")

    result = []

    def go():
        # only the topmost ticked folders; subfolders are already included
        for iid in checked:
            p = tree.parent(iid)
            if p in checked:
                continue
            result.append(info[iid][:2])
        if not result:
            messagebox.showinfo("No folder chosen", "Tick at least one folder.")
            return
        win.destroy()

    def all_(on):
        for iid in tree.get_children(""):
            set_check(iid, on)

    bar = tk.Frame(win)
    bar.pack(fill="x", padx=10, pady=10)
    ttk.Button(bar, text="Select all", command=lambda: all_(True)).pack(side="left")
    ttk.Button(bar, text="Select none", command=lambda: all_(False)).pack(side="left", padx=6)
    ttk.Button(bar, text="Cancel", command=win.destroy).pack(side="right")
    ttk.Button(bar, text="Find duplicates", command=go).pack(side="right", padx=6)

    root = g.request("GET", "/root?$select=id")
    add_children("", root["id"], "/")
    win.lift(); win.attributes("-topmost", True); win.after(500, lambda: win.attributes("-topmost", False))
    win.mainloop()
    return sorted(result, key=lambda r: r[1])


def list_online(g, folder, folder_path, min_size):
    files, todo, n_folders = [], [folder["id"]], 0
    lock = threading.Lock()
    prefix = folder_path.rstrip("/")
    expand = ["&$expand=thumbnails"]

    def children(item_id):
        out, url = [], f"/items/{item_id}/children?$top=200" + expand[0]
        while url:
            try:
                d = g.request("GET", url)
            except urllib.error.HTTPError as e:
                if e.code == 400 and expand[0]:
                    expand[0] = ""  # some accounts don't support expand; retry without
                    url = f"/items/{item_id}/children?$top=200"
                    continue
                raise
            out.extend(d.get("value", []))
            url = d.get("@odata.nextLink")
        return out

    with ThreadPoolExecutor(6) as ex:
        while todo:
            batch, todo = todo, []
            for items in ex.map(children, batch):
                for it in items:
                    if "folder" in it:
                        todo.append(it["id"])
                        n_folders += 1
                        continue
                    if "file" not in it or it.get("size", 0) < max(1, min_size):
                        continue
                    if it["name"].lower() in SKIP_NAMES:
                        continue
                    pr = (it.get("parentReference") or {}).get("path", "")
                    parent = urllib.parse.unquote(pr.split(":", 1)[1]) if ":" in pr else ""
                    full = (parent.rstrip("/") + "/" + it["name"])
                    rel = full[len(prefix):].lstrip("/") if full.startswith(prefix) else full.lstrip("/")
                    img = it.get("image") or {}
                    mime = (it["file"].get("mimeType") or "")
                    ext = os.path.splitext(it["name"])[1].lower()
                    thumbs = it.get("thumbnails") or []
                    with lock:
                        files.append({
                            "path": "od:" + it["id"], "rel": rel, "od_id": it["id"],
                            "size": it.get("size", 0), "mtime": parse_time(it.get("lastModifiedDateTime")),
                            "ext": ext, "qx": (it["file"].get("hashes") or {}).get("quickXorHash"),
                            "is_image": bool(img) or mime.startswith("image/") or ext in IMAGE_EXT | {".heic", ".heif"},
                            "w": img.get("width"), "h": img.get("height"), "web": it.get("webUrl"),
                            "thumb_url": (thumbs[0].get("medium") or {}).get("url") if thumbs else None,
                            "cloud": True,
                        })
            print(f"\r  Listing: {len(files)} files in {n_folders + 1} folders   ", end="", flush=True)
    print()
    return files


def find_exact_online(files):
    out = defaultdict(list)
    for i, f in enumerate(files):
        if f.get("qx"):
            out[(f["size"], f["qx"])].append(i)
            f["full"] = f["qx"]
    return [g for g in out.values() if len(g) > 1]


def dhash_bytes(data):
    with Image.open(io.BytesIO(data)) as img:
        tw, th = img.size
        g = img.convert("L").resize((9, 8), Image.LANCZOS)
        px = g.tobytes()
    bits = 0
    for r in range(8):
        for c in range(8):
            bits = (bits << 1) | (1 if px[r * 9 + c] > px[r * 9 + c + 1] else 0)
    return bits, tw, th


def find_visual_online(g, files, cache, threshold):
    imgs = [i for i, f in enumerate(files) if f["is_image"]]
    prog = Progress("Comparing thumbnails", len(imgs))

    def work(i):
        f = files[i]
        c = cache.get(f["path"], f["size"], f["mtime"])
        if c.get("dhash"):
            return i, int(c["dhash"], 16), c["w"], c["h"]
        data = None
        if f.get("thumb_url"):
            try:  # this link is pre-authenticated; don't send the token
                data = g.request("GET", f["thumb_url"], auth=False, raw=True, tries=2)
            except Exception:
                data = None
        if data is None:
            try:
                data = g.request("GET", f"/items/{f['od_id']}/thumbnails/0/medium/content", raw=True, tries=3)
            except Exception:
                return i, None, None, None
        try:
            d, tw, th = dhash_bytes(data)
        except Exception:
            return i, None, None, None
        cache.put(f["path"], f["size"], f["mtime"], dhash=f"{d:016x}", w=tw, h=th)
        return i, d, tw, th

    by_hash = defaultdict(list)
    n = 0
    with ThreadPoolExecutor(8) as ex:
        for i, d, tw, th in ex.map(work, imgs):
            prog.step()
            n += 1
            if n % 500 == 0:
                cache.commit()
            if d is None:
                continue
            files[i]["dhash"] = d
            files[i]["ar"] = tw / th if th else 0
            by_hash[d].append(i)
    prog.done()
    cache.commit()
    return group_visual(files, by_hash, threshold)


def online_thumb(g, f, size):
    url = f"/items/{f['od_id']}/thumbnails/0/large/content"
    try:
        data = g.request("GET", url, raw=True, tries=3)
    except Exception:
        return g.request("GET", url.replace("/large/", "/medium/"), raw=True, tries=3)
    if size <= 300:  # shrink for the cards
        try:
            with Image.open(io.BytesIO(data)) as img:
                img = img.convert("RGB")
                img.thumbnail((size, size), Image.LANCZOS)
                buf = io.BytesIO()
                img.save(buf, "JPEG", quality=85)
                data = buf.getvalue()
        except Exception:
            pass
    return data


# --------------------------------------------------------------------------- state & web UI

class State:
    def __init__(self, root, files, groups, cloud_skipped, graph=None):
        self.root = root
        self.graph = graph
        self.files = files
        self.groups = groups
        self.cloud_skipped = cloud_skipped
        self.deleted = set()
        self.thumbs = {}
        self.lock = threading.Lock()
        self.token = secrets.token_urlsafe(24)


def build_groups(files, exact, visual):
    exact_id = {}
    for gi, g in enumerate(exact):
        for i in g:
            exact_id[i] = gi
    out = []
    for gi, g in enumerate(exact):
        out.append({"type": "exact", "files": sorted(g, key=lambda i: (files[i].get("rel") or files[i]["path"]).lower())})
    for g in visual:
        # Skip the group if all photos are byte-identical (already listed under 'exact')
        ids = {exact_id.get(i, ("solo", i)) for i in g}
        if len(ids) == 1:
            continue
        out.append({"type": "visual", "files": sorted(g, key=lambda i: -((files[i].get("w") or 0) * (files[i].get("h") or 0)))})
    for n, grp in enumerate(out):
        grp["id"] = n
        sizes = [files[i]["size"] for i in grp["files"]]
        grp["waste"] = sum(sizes) - max(sizes)
    out.sort(key=lambda g: -g["waste"])
    return out


def make_thumb(path, size):
    with Image.open(path) as img:
        try:
            img.draft("RGB", (size * 2, size * 2))
        except Exception:
            pass
        img = ImageOps.exif_transpose(img)
        img = img.convert("RGB")
        img.thumbnail((size, size), Image.LANCZOS)
        buf = io.BytesIO()
        img.save(buf, "JPEG", quality=85)
        return buf.getvalue()


def open_in_explorer(path):
    if os.name == "nt":
        subprocess.Popen(f'explorer /select,"{path}"')
    elif sys.platform == "darwin":
        subprocess.Popen(["open", "-R", path])
    else:
        subprocess.Popen(["xdg-open", os.path.dirname(path)])


def make_handler(state):
    class H(BaseHTTPRequestHandler):
        def log_message(self, *a):
            pass

        def send(self, code, body, ctype="application/json; charset=utf-8", cache=False):
            if isinstance(body, str):
                body = body.encode("utf-8")
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "max-age=3600" if cache else "no-store")
            self.end_headers()
            self.wfile.write(body)

        def do_GET(self):
            p = self.path.split("?")[0]
            if p == "/":
                return self.send(200, PAGE.replace("__TOKEN__", state.token), "text/html; charset=utf-8")
            if p == "/api/data":
                files = []
                for i, f in enumerate(state.files):
                    files.append({
                        "path": f["path"], "rel": f.get("rel") or os.path.relpath(f["path"], state.root),
                        "size": f["size"], "mtime": f["mtime"], "img": f["is_image"],
                        "w": f.get("w"), "h": f.get("h"), "del": i in state.deleted, "web": f.get("web"),
                    })
                return self.send(200, json.dumps({
                    "root": state.root, "files": files, "groups": state.groups,
                    "cloud_skipped": state.cloud_skipped, "trash": bool(state.graph) or send2trash is not None,
                    "online": bool(state.graph),
                }))
            for prefix, size in (("/thumb/", 300), ("/view/", 1800)):
                if p.startswith(prefix):
                    try:
                        i = int(p[len(prefix):])
                        f = state.files[i]
                    except (ValueError, IndexError):
                        return self.send(404, "{}")
                    if not f["is_image"] or i in state.deleted:
                        return self.send(404, "{}")
                    key = (i, size)
                    data = state.thumbs.get(key)
                    if data is None:
                        try:
                            if state.graph:
                                data = online_thumb(state.graph, f, size)
                            else:
                                data = make_thumb(f["path"], size)
                        except Exception:
                            return self.send(404, "{}")
                        if size <= 300:
                            state.thumbs[key] = data
                    return self.send(200, data, "image/jpeg", cache=True)
            self.send(404, "{}")

        def do_POST(self):
            if self.headers.get("X-Token") != state.token:
                return self.send(403, json.dumps({"error": "invalid token"}))
            try:
                n = int(self.headers.get("Content-Length", "0"))
                body = json.loads(self.rfile.read(n) or b"{}")
            except Exception:
                return self.send(400, json.dumps({"error": "invalid request"}))

            if self.path == "/api/open":
                try:
                    f = state.files[int(body["id"])]
                    if state.graph:
                        webbrowser.open(f["web"])
                    else:
                        open_in_explorer(f["path"])
                except Exception as e:
                    return self.send(500, json.dumps({"error": str(e)}))
                return self.send(200, "{}")

            if self.path == "/api/delete":
                if send2trash is None and not state.graph:
                    return self.send(500, json.dumps({"error": "send2trash is missing: py -m pip install send2trash"}))
                with state.lock:
                    try:
                        ids = {int(x) for x in body.get("ids", [])}
                    except (TypeError, ValueError):
                        return self.send(400, json.dumps({"error": "invalid list"}))
                    if any(i < 0 or i >= len(state.files) for i in ids):
                        return self.send(400, json.dumps({"error": "unknown file"}))
                    after = state.deleted | ids
                    for g in state.groups:
                        if set(g["files"]) & ids and all(i in after for i in g["files"]):
                            return self.send(400, json.dumps({
                                "error": "You selected every file in a group. "
                                         "At least one file per group must stay. Nothing was deleted."}))
                    done, failed = [], []
                    for i in sorted(ids - state.deleted):
                        f = state.files[i]
                        path = f.get("rel") or f["path"]
                        try:
                            if state.graph:  # goes to the OneDrive recycle bin
                                state.graph.request("DELETE", f"/items/{f['od_id']}", raw=True)
                            else:
                                send2trash(f["path"])
                            state.deleted.add(i)
                            done.append(i)
                        except Exception as e:
                            msg = str(e)
                            if isinstance(e, urllib.error.HTTPError):
                                try:
                                    msg += " " + e.read().decode("utf-8", "replace")[:300]
                                except Exception:
                                    pass
                            print(f"  Delete failed for {path}: {msg}")
                            failed.append({"id": i, "path": path, "error": msg})
                    freed = sum(state.files[i]["size"] for i in done)
                    print(f"  {len(done)} file(s) moved to the Recycle Bin ({human(freed)}).")
                return self.send(200, json.dumps({"done": done, "failed": failed, "freed": freed}))

            self.send(404, "{}")

    return H


PAGE = r"""<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Clean up duplicates</title>
<style>
:root{--bg:#f6f7f9;--card:#fff;--ink:#1d2330;--muted:#667085;--line:#e3e6ea;--accent:#2563eb;--bad:#c2410c;--good:#15803d;--sel:#fff1ec}
@media (prefers-color-scheme:dark){:root{--bg:#14161a;--card:#1d2026;--ink:#e7e9ee;--muted:#9aa3b2;--line:#2d313a;--accent:#6ea0ff;--bad:#ff8a5c;--good:#4ade80;--sel:#3a2620}}
*{box-sizing:border-box}body{margin:0;font:14px/1.45 "Segoe UI",system-ui,sans-serif;background:var(--bg);color:var(--ink)}
header{position:sticky;top:0;z-index:5;background:var(--card);border-bottom:1px solid var(--line);padding:12px 20px}
h1{font-size:18px;margin:0 0 4px}.muted{color:var(--muted)}
.bar{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin-top:8px}
button{font:inherit;border:1px solid var(--line);background:var(--card);color:var(--ink);border-radius:6px;padding:6px 12px;cursor:pointer}
button:hover{border-color:var(--accent)}button.primary{background:var(--bad);border-color:var(--bad);color:#fff}
button.primary:disabled{opacity:.45;cursor:default}
.tab.on{background:var(--accent);border-color:var(--accent);color:#fff}
main{padding:16px 20px;max-width:1500px;margin:0 auto}
.warn{background:#fff7e6;border:1px solid #f5c26b;color:#5c3b00;padding:10px 14px;border-radius:8px;margin-bottom:12px}
@media (prefers-color-scheme:dark){.warn{background:#2e2410;border-color:#7a5a17;color:#f5d48f}}
.group{background:var(--card);border:1px solid var(--line);border-radius:10px;margin-bottom:14px;padding:12px}
.ghead{display:flex;justify-content:space-between;gap:8px;flex-wrap:wrap;margin-bottom:8px}
.badge{font-size:12px;border-radius:99px;padding:2px 8px;border:1px solid var(--line)}
.badge.exact{color:var(--good);border-color:var(--good)}.badge.visual{color:var(--accent);border-color:var(--accent)}
.files{display:grid;grid-template-columns:repeat(auto-fill,minmax(220px,1fr));gap:10px}
.file{border:2px solid var(--line);border-radius:8px;padding:8px;display:flex;flex-direction:column;gap:6px}
.file.marked{border-color:var(--bad);background:var(--sel)}.file.gone{opacity:.35}
.thumb{height:200px;display:flex;align-items:center;justify-content:center;background:var(--bg);border-radius:6px;overflow:hidden;cursor:zoom-in}
.thumb img{max-width:100%;max-height:100%}.thumb .ext{font-size:28px;color:var(--muted);cursor:default}
.path{font-size:12px;word-break:break-all}.meta{font-size:12px;color:var(--muted)}
.row{display:flex;gap:6px;flex-wrap:wrap;align-items:center}.row button{padding:3px 8px;font-size:12px}
label.chk{display:flex;gap:6px;align-items:center;font-weight:600;cursor:pointer}
#zoom{position:fixed;inset:0;background:rgba(0,0,0,.85);display:none;align-items:center;justify-content:center;z-index:10;cursor:zoom-out}
#zoom img{max-width:96vw;max-height:94vh}
#toast{position:fixed;bottom:20px;left:50%;transform:translateX(-50%);background:var(--ink);color:var(--bg);padding:10px 16px;border-radius:8px;display:none;z-index:11;max-width:90vw}
.empty{padding:40px;text-align:center;color:var(--muted)}
</style></head><body>
<header>
  <h1>Clean up duplicates</h1>
  <div class="muted" id="summary">Loading…</div>
  <div class="bar">
    <button class="tab on" data-t="exact">Exact duplicates</button>
    <button class="tab" data-t="visual">Visually similar photos</button>
    <span style="flex:1"></span>
    <button id="auto" title="Selects everything in each group except the best copy">Auto-select</button>
    <button id="clear">Clear selection</button>
    <button id="del" class="primary" disabled>Move to Recycle Bin (0)</button>
  </div>
</header>
<main>
  <div id="notes"></div>
  <div id="list"></div>
  <div style="text-align:center"><button id="more" style="display:none">Load more groups</button></div>
</main>
<div id="zoom"><img alt=""></div><div id="toast"></div>
<script>
const TOKEN="__TOKEN__";let D,tab="exact",shown=0;const marked=new Set();const PAGE=60;
const $=s=>document.querySelector(s);
const hs=n=>{const u=["B","KB","MB","GB","TB"];let i=0;while(n>=1024&&i<4){n/=1024;i++}return (i?n.toFixed(1):n)+" "+u[i]};
const dt=t=>new Date(t*1000).toLocaleString(undefined,{dateStyle:"medium",timeStyle:"short"});
const esc=s=>s.replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
function toast(m,ms=4000){const t=$("#toast");t.textContent=m;t.style.display="block";clearTimeout(t._h);t._h=setTimeout(()=>t.style.display="none",ms)}
async function post(url,body){const r=await fetch(url,{method:"POST",headers:{"Content-Type":"application/json","X-Token":TOKEN},body:JSON.stringify(body)});return [r.ok,await r.json()]}
function groups(){return D.groups.filter(g=>g.type===tab&&g.files.filter(i=>!D.files[i].del).length>1)}
function best(g){ // the copy we suggest keeping
  const f=g.files.filter(i=>!D.files[i].del);
  return f.slice().sort((a,b)=>{const A=D.files[a],B=D.files[b];
    const pa=(A.w||0)*(A.h||0),pb=(B.w||0)*(B.h||0);if(pb!==pa)return pb-pa;
    if(B.size!==A.size)return B.size-A.size; if(A.mtime!==B.mtime)return A.mtime-B.mtime; return A.rel.length-B.rel.length})[0]}
function summary(){
  const ex=D.groups.filter(g=>g.type==="exact"),vi=D.groups.filter(g=>g.type==="visual");
  const waste=ex.reduce((s,g)=>s+g.waste,0);
  $("#summary").textContent=`Folder: ${D.root} · ${ex.length} groups of exact duplicates (± ${hs(waste)} duplicated) · ${vi.length} groups of visually similar photos`;
  document.querySelectorAll(".tab").forEach(b=>b.classList.toggle("on",b.dataset.t===tab));
  let n="";
  if(D.online) n+=`<div class="warn">Online mode: nothing was downloaded. Deleting moves files to the <b>OneDrive recycle bin</b> (restorable online). Thumbnails may take a moment to load.</div>`;
  if(D.cloud_skipped) n+=`<div class="warn"><b>${D.cloud_skipped} files were skipped</b> because they are online-only in OneDrive (cloud icon). To include them, choose <i>Always keep on this device</i> on the OneDrive folder in Explorer, start with <code>--include-cloud</code> (they will be downloaded), or use online mode.</div>`;
  if(!D.trash) n+=`<div class="warn">Deleting is disabled: <code>send2trash</code> is missing. Install with <code>py -m pip install send2trash</code>.</div>`;
  $("#notes").innerHTML=n;
}
function card(g,i){
  const f=D.files[i];const m=marked.has(i);
  const th=f.img?`<div class="thumb" data-z="${i}"><img loading="lazy" src="/thumb/${i}" alt=""></div>`:`<div class="thumb"><span class="ext">${esc((f.rel.split(".").pop()||"").toUpperCase())}</span></div>`;
  const res=f.w?` · ${f.w}×${f.h}`:"";
  return `<div class="file ${m?"marked":""} ${f.del?"gone":""}" id="f${g.id}_${i}">${th}
   <div class="path">${esc(f.rel)}</div><div class="meta">${hs(f.size)}${res} · ${dt(f.mtime)}</div>
   <div class="row">${f.del?"<b>Deleted</b>":`<label class="chk"><input type="checkbox" data-i="${i}" ${m?"checked":""}> Delete</label>
   <button data-keep="${i}" data-g="${g.id}">Keep only this one</button><button data-open="${i}">${D.online?"Open in OneDrive":"Show in folder"}</button>`}</div></div>`}
function gHTML(g){
  const b=g.type==="exact"?`<span class="badge exact">Identical content</span>`:`<span class="badge visual">Looks the same</span>`;
  return `<div class="group" id="g${g.id}"><div class="ghead"><div>${b} <span class="muted">${g.files.length} files · ${hs(g.waste)} to free</span></div></div>
  <div class="files">${g.files.map(i=>card(g,i)).join("")}</div></div>`}
function render(reset=true){
  const gs=groups();if(reset){$("#list").innerHTML="";shown=0}
  if(!gs.length){$("#list").innerHTML=`<div class="empty">No ${tab==="exact"?"exact duplicates":"visually similar photos"} found.</div>`;$("#more").style.display="none";return}
  $("#list").insertAdjacentHTML("beforeend",gs.slice(shown,shown+PAGE).map(gHTML).join(""));shown+=PAGE;
  $("#more").style.display=shown<gs.length?"inline-block":"none";upd()}
function upd(){const n=marked.size;$("#del").textContent=`Move to Recycle Bin (${n}${n?" · "+hs([...marked].reduce((s,i)=>s+D.files[i].size,0)):""})`;$("#del").disabled=!n||!D.trash}
function setMark(i,on){on?marked.add(i):marked.delete(i);
  document.querySelectorAll(`[id$="_${i}"]`).forEach(el=>{el.classList.toggle("marked",on);const c=el.querySelector("input");if(c)c.checked=on});upd()}
document.addEventListener("click",async e=>{const t=e.target;
  if(t.classList.contains("tab")){tab=t.dataset.t;summary();render();return}
  if(t.dataset.z!==undefined||t.parentElement?.dataset.z!==undefined){const i=t.dataset.z??t.parentElement.dataset.z;$("#zoom img").src="/view/"+i;$("#zoom").style.display="flex";return}
  if(t.closest("#zoom")){$("#zoom").style.display="none";$("#zoom img").src="";return}
  if(t.dataset.keep!==undefined){const g=D.groups[D.groups.findIndex(x=>x.id==t.dataset.g)];const k=+t.dataset.keep;
    g.files.forEach(i=>{if(!D.files[i].del)setMark(i,i!==k)});return}
  if(t.dataset.open!==undefined){post("/api/open",{id:+t.dataset.open});return}
});
document.addEventListener("change",e=>{if(e.target.dataset.i!==undefined)setMark(+e.target.dataset.i,e.target.checked)});
document.addEventListener("keydown",e=>{if(e.key==="Escape")$("#zoom").style.display="none"});
$("#more").onclick=()=>render(false);
$("#clear").onclick=()=>{[...marked].forEach(i=>setMark(i,false))};
$("#auto").onclick=()=>{const gs=groups();if(!confirm(`Auto-select ${gs.length} groups on this tab?\n\nIn each group the best copy is kept (highest resolution, then largest file, then oldest). Nothing is deleted yet: you can review everything first.`))return;
  gs.forEach(g=>{const k=best(g);g.files.forEach(i=>{if(!D.files[i].del)setMark(i,i!==k)})});toast("Selection made. Review the red cards before deleting.")};
$("#del").onclick=async()=>{const ids=[...marked];if(!ids.length)return;
  const size=hs(ids.reduce((s,i)=>s+D.files[i].size,0));
  if(!confirm(`Move ${ids.length} file(s) (${size}) to the Recycle Bin?\n\nNote: OneDrive then removes them online too (they go to the OneDrive recycle bin and can be restored).`))return;
  $("#del").disabled=true;const [ok,r]=await post("/api/delete",{ids});
  if(!ok){toast(r.error||"Something went wrong",7000);upd();return}
  r.done.forEach(i=>{D.files[i].del=true;marked.delete(i)});
  toast(`${r.done.length} moved to the Recycle Bin (${hs(r.freed)})`+(r.failed.length?` · ${r.failed.length} failed: ${r.failed[0].error}`:""),6000);
  render()};
fetch("/api/data").then(r=>r.json()).then(d=>{D=d;if(!groups().length&&D.groups.some(g=>g.type==="visual"))tab="visual";summary();render()});
</script></body></html>
"""


# --------------------------------------------------------------------------- main

def main():
    ap = argparse.ArgumentParser(description="Find duplicate files and photos and clean them up safely.")
    ap.add_argument("folder", nargs="?", help="local folder to scan (default: your OneDrive folder)")
    ap.add_argument("--online", nargs="?", const="", metavar="FOLDER",
                    help="search OneDrive online, without downloading (e.g. --online \"Pictures\")")
    ap.add_argument("--pick", action="store_true",
                    help="online: first show a window where you tick the OneDrive folders to check")
    ap.add_argument("--remote", help="name of the rclone remote (default: automatic)")
    ap.add_argument("--sensitivity", type=int, default=4,
                    help="0-12: how different 'visually similar' photos may be (default 4; higher = more matches, but more false positives)")
    ap.add_argument("--include-cloud", action="store_true",
                    help="local mode: also include online-only files (they will be downloaded!)")
    ap.add_argument("--min-kb", type=int, default=1, help="ignore smaller files (default 1 KB)")
    ap.add_argument("--no-photos", action="store_true", help="only look for exact duplicates")
    ap.add_argument("--port", type=int, default=0, help="port for the results page (default: random)")
    ap.add_argument("--no-browser", action="store_true", help="don't open the browser automatically")
    if FROZEN and len(sys.argv) == 1:
        sys.argv.append("--pick")  # the .exe without arguments: online with folder picker
    a = ap.parse_args()
    threshold = max(0, min(12, a.sensitivity))
    cache = Cache(cache_path())
    graph, cloud_skipped = None, 0
    t0 = time.time()

    if a.pick and a.online is None:
        a.online = ""
    if a.online is not None:
        online_path = a.online
        if not online_path and a.folder:  # convert a local path inside OneDrive to the online path
            od = default_root()
            mp = os.path.abspath(a.folder)
            if od and os.path.normcase(mp).startswith(os.path.normcase(os.path.abspath(od))):
                online_path = os.path.relpath(mp, od)
            else:
                online_path = a.folder
        rclone, remotes = setup_rclone()
        remote = a.remote or remotes[0]
        if len(remotes) > 1 and not a.remote:
            print(f"Several OneDrive remotes found ({', '.join(remotes)}); using '{remote}'. Pick another with --remote.")
        try:
            try:
                graph = Graph(rclone, remote)
                graph.token()
            except LoginExpired as e:
                print(f"\nThe OneDrive login has expired ({str(e)[-200:]}).\nSigning in again: a browser window will open.\n")
                if not rclone_create(rclone, remote):
                    raise RuntimeError("signing in again failed")
                graph = Graph(rclone, remote)
                graph.token()
            graph.repair_drive_id()
            if a.pick:
                print("Choose the folders to check in the window...")
                chosen = choose_folders(graph)
                import gc
                gc.collect()  # clean up the window here, not later in another thread (avoids a Tcl warning)
                if not chosen:
                    print("No folder chosen. Stopped.")
                    sys.exit(0)
            else:
                folder, root_path = resolve_folder(graph, online_path)
                chosen = [(folder["id"], root_path)]
        except SystemExit:
            raise
        except Exception as e:
            print(f"\nCannot connect to OneDrive: {e}")
            sys.exit(1)
        root = "OneDrive: " + ", ".join(p for _, p in chosen)
        print(f"\nSearching online in {root} (nothing is downloaded except thumbnails)")
        files, seen = [], set()
        for fid, fpath in chosen:
            if len(chosen) > 1:
                print(f"  Folder {fpath}")
            prefix = "/" if len(chosen) > 1 else fpath
            for f in list_online(graph, {"id": fid}, prefix, a.min_kb * 1024):
                if f["od_id"] not in seen:
                    seen.add(f["od_id"])
                    files.append(f)
        print(f"  {len(files)} files found")
        exact = find_exact_online(files)
        visual = [] if a.no_photos else find_visual_online(graph, files, cache, threshold)
    else:
        root = a.folder or default_root()
        if not a.folder:
            if root:
                print(f"OneDrive folder found: {root}")
            else:
                root = ask_folder(None)
        if not root or not os.path.isdir(root):
            print("No valid folder chosen. Stopped.")
            sys.exit(1)
        root = os.path.abspath(root)

        print(f"\nScanning folder: {root}")
        if not HEIF:
            print("  (iPhone HEIC photos are skipped; install pillow-heif to include them)")
        files, cloud_skipped = list_files(root, a.include_cloud, a.min_kb * 1024)
        print(f"  {len(files)} files found", end="")
        print(f", {cloud_skipped} online-only files skipped" if cloud_skipped else "")
        if cloud_skipped:
            print("  Tip: with --online or --pick you search OneDrive directly without downloading.")
        if a.include_cloud and any(f["cloud"] for f in files):
            print("  NOTE: online-only files will now be downloaded so they can be compared.")
        exact = find_exact(files, cache)
        visual = [] if a.no_photos else find_visual(files, cache, threshold)

    groups = build_groups(files, exact, visual)
    n_ex = sum(1 for g in groups if g["type"] == "exact")
    waste = sum(g["waste"] for g in groups if g["type"] == "exact")
    print(f"\nDone in {time.time() - t0:.0f} s: {n_ex} groups of exact duplicates ({human(waste)} duplicated), "
          f"{len(groups) - n_ex} groups of visually similar photos.")

    state = State(root, files, groups, cloud_skipped, graph)
    srv = ThreadingHTTPServer(("127.0.0.1", a.port), make_handler(state))
    url = f"http://127.0.0.1:{srv.server_address[1]}/"
    print(f"\nOpen in your browser: {url}\nKeep this window open while you work. Quit with Ctrl+C.\n")
    if not a.no_browser:
        threading.Timer(0.5, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\nStopped.")


FROZEN = getattr(sys, "frozen", False)

if __name__ == "__main__":
    try:
        main()
    finally:
        if FROZEN:  # keep the console window open so messages can be read
            try:
                input("\nPress Enter to close this window.")
            except (EOFError, KeyboardInterrupt):
                pass
