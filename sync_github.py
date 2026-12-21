"""Pakai: py sync_github.py [--once]

Ekstrak sheet DATA dari "MSMT MONITORING.xlsx" -> data.json -> git add/commit/push,
hanya bila mtime Excel berubah. Tanpa password: data.json dibaca langsung oleh index.html.
Yang diekspor hanya kolom tiket (tanpa nama/telepon/alamat pelanggan).
"""
import json, os, shutil, subprocess, sys, tempfile, time, warnings
from datetime import date, datetime, time as dtime
from pathlib import Path

from openpyxl import load_workbook

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

BASE_DIR = Path(__file__).resolve().parent
SOURCE_GLOB = "*MSMT MONITORING*.xlsx"
OUT = BASE_DIR / "data.json"
INTERVAL = 60          # cek Excel lokal (murah, tidak menyentuh GitHub)
PUSH_GAP = 6 * 60 * 60 # jarak minimum antar commit+push ke GitHub (detik) = 6 jam
last_push = 0.0


def resolve_source():
    files = [p for p in BASE_DIR.glob(SOURCE_GLOB) if not p.name.startswith("~$")]
    if not files:
        raise FileNotFoundError("File Excel MSMT MONITORING tidak ditemukan")
    return max(files, key=lambda p: p.stat().st_mtime_ns)


def iso(v):
    return v.isoformat(timespec="minutes") if isinstance(v, datetime) else None


def num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def extract(src):
    try:
        wb = load_workbook(src, read_only=True, data_only=True, keep_links=False)
    except PermissionError:  # Excel sedang membuka file: baca salinan
        tmp = Path(tempfile.mkdtemp()) / src.name
        shutil.copy2(src, tmp)
        wb = load_workbook(tmp, read_only=True, data_only=True, keep_links=False)
    try:
        rows = []
        for r in wb["DATA"].iter_rows(min_row=2, max_col=17, values_only=True):
            if not r[0]:
                continue
            rows.append({
                "id": str(r[0]).strip(), "area": (r[1] or "").strip(), "open": iso(r[2]),
                "pickup": iso(r[3]), "done": iso(r[4]), "st": r[11], "ci": r[6], "kat": r[7],
                "team": r[8], "v": num(r[12]), "o": num(r[13]), "ag": num(r[14]),
                "sla": num(r[15]), "s": num(r[16]),
            })
        # Target KPI dari sheet REFRENSI (kolom J..L, baris 6..12)
        targets = {}
        for r in wb["REFRENSI"].iter_rows(min_row=6, max_row=12, min_col=10, max_col=12, values_only=True):
            if r[0]:
                targets[r[0].strip()] = {"target": r[1], "warn": r[2]}
        sla_jam = 24
        for r in wb["ATURAN"].iter_rows(values_only=True):
            if r[0] and str(r[0]).strip().upper().startswith("BATAS SLA") and num(r[2]):
                sla_jam = r[2]
    finally:
        wb.close()
    return {"meta": {"source": src.name, "updated": datetime.now().isoformat(timespec="seconds"),
                     "sla_jam": sla_jam, "targets": targets}, "rows": rows}


def git(*args):
    kw = {"creationflags": 0x08000000} if os.name == "nt" else {}
    env = {**os.environ, "GIT_TERMINAL_PROMPT": "0"}
    return subprocess.run(["git", *args], cwd=BASE_DIR, capture_output=True, text=True,
                          env=env, encoding="utf-8", errors="replace", **kw)


def stamp():
    return datetime.now().strftime("%H:%M:%S")


pending_push = False


def push():
    global pending_push, last_push
    last_push = time.time()
    r = git("push")
    pending_push = r.returncode != 0
    print(stamp(), "push:", "OK" if not pending_push else r.stderr.strip())


def sync(last_mtime):
    src = resolve_source()
    mtime = src.stat().st_mtime_ns
    wait = time.time() - last_push < PUSH_GAP
    if mtime == last_mtime:
        if pending_push and not wait:
            push()
        return mtime
    if wait:
        return last_mtime  # tunda: perubahan dikumpulkan, dikirim setelah jeda
    payload = extract(src)
    OUT.write_text(json.dumps(payload, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    print(stamp(), f"data.json: {len(payload['rows'])} tiket")
    if not (BASE_DIR / ".git").is_dir():
        return mtime  # belum repo git: cukup tulis data.json
    git("add", OUT.name)
    if git("diff", "--cached", "--quiet").returncode == 0:
        return mtime
    c = git("commit", "-m", f"Update data {datetime.now():%Y-%m-%d %H:%M}")
    if c.returncode != 0:
        raise RuntimeError("commit gagal: " + (c.stderr or c.stdout).strip())
    if git("remote").stdout.strip():
        push()
    return mtime


if __name__ == "__main__":
    if sys.stdout is None:  # lewat pythonw: log ke file
        sys.stdout = open(BASE_DIR / "sync.log", "a", encoding="utf-8", buffering=1)
    last = None
    while True:
        try:
            last = sync(last)
        except Exception as exc:
            print(stamp(), "gagal:", exc)
        if "--once" in sys.argv:
            break
        time.sleep(INTERVAL)
