#!/usr/bin/env python3
# pip install pypdf python-docx pyinstaller
import os, re, shutil, subprocess, sys, tempfile, threading, zipfile
from pathlib import Path
from queue import Empty, Queue
from tkinter import Tk, StringVar, Text, END
from tkinter.filedialog import askdirectory, askopenfilename
from tkinter.messagebox import showerror
from tkinter.ttk import Button, Entry, Frame, Label

PID_RE = re.compile(r"\d+fz\d+", re.I)
WIN_RE = re.compile(
    r"Победителем\s+аукциона\s+признается.{0,400}?"
    r"порядков\w+\s+номер\w*\s+заявки\s*[:№]?\s*(\d+)", re.I | re.S)

def find_tool():
    """Возвращает (путь, тип): 'unrar' или '7z'."""
    here = [Path(getattr(sys, "_MEIPASS", "")), Path(sys.argv[0]).resolve().parent]
    pfs = [os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)")]
    for d in here:
        for n, t in (("UnRAR.exe", "unrar"), ("7z.exe", "7z"), ("7za.exe", "7z")):
            if (d / n).is_file():
                return str(d / n), t
    for pf in filter(None, pfs):
        for sub, n, t in (("WinRAR", "UnRAR.exe", "unrar"),
                          ("WinRAR", "Rar.exe", "unrar"),
                          ("7-Zip", "7z.exe", "7z")):
            if (Path(pf) / sub / n).is_file():
                return str(Path(pf) / sub / n), t
    for n, t in (("UnRAR", "unrar"), ("unrar", "unrar"), ("7z", "7z"),
                 ("7zz", "7z"), ("bsdtar", "bsdtar")):
        if shutil.which(n):
            return shutil.which(n), t
    return None, None


def unpack_rar(rar, dst, log):
    exe, kind = find_tool()
    if not exe:
        raise RuntimeError("Не найден WinRAR / 7-Zip. Положите UnRAR.exe "
                           "рядом с программой.")
    Path(dst).mkdir(parents=True, exist_ok=True)
    if kind == "unrar":
        cmd = [exe, "x", "-y", "-o+", str(rar), f"{dst}{os.sep}"]
    elif kind == "7z":
        cmd = [exe, "x", "-y", f"-o{dst}", str(rar)]
    else:
        cmd = [exe, "-xf", str(rar), "-C", str(dst)]
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    r = subprocess.run(cmd, capture_output=True, creationflags=flags)
    if r.returncode not in (0, 1):
        raise RuntimeError(f"Ошибка распаковки rar (код {r.returncode}): "
                           f"{r.stderr.decode('cp866', 'ignore')[:300]}")

def text_of(p, log):
    try:
        if p.suffix.lower() == ".docx":
            from docx import Document
            s = "\n".join(x.text for x in Document(p).paragraphs)
        else:
            from pypdf import PdfReader
            s = "\n".join(pg.extract_text() or "" for pg in PdfReader(p).pages)
    except Exception as e:
        log(f"  ! не прочитан {p.name}: {e}")
        return ""
    return re.sub(r"\s+", " ", s.replace("\xa0", " "))


def zname(i):
    if i.flag_bits & 0x800:
        return i.filename
    try:
        return i.filename.encode("cp437").decode("cp866")
    except Exception:
        return i.filename


def extract_bidder(zpath, bid, dst_root):
    prefix = re.compile(rf"^Участник\s*{bid}_", re.I)
    with zipfile.ZipFile(zpath) as z:
        items = []
        for i in z.infolist():
            parts = [p for p in zname(i).replace("\\", "/").split("/") if p]
            for k, p in enumerate(parts):
                if prefix.match(p):
                    items.append((i, parts[k:]))
                    break
        if not items:
            return None
        root = dst_root / items[0][1][0]
        for i, parts in items:
            if ".." in parts:
                continue
            target = dst_root.joinpath(*parts)
            if i.is_dir():
                target.mkdir(parents=True, exist_ok=True)
            else:
                target.parent.mkdir(parents=True, exist_ok=True)
                with z.open(i) as s, open(target, "wb") as f:
                    shutil.copyfileobj(s, f)
        root.mkdir(parents=True, exist_ok=True)
        return root


def run_job(rar, prot_dir, out, log):
    rar, prot_dir, out = Path(rar), Path(prot_dir), Path(out)
    out.mkdir(parents=True, exist_ok=True)
    tmp = Path(tempfile.mkdtemp(prefix="auc_"))
    done = 0
    try:
        log("Распаковка rar…")
        unpack_rar(rar, tmp / "src", log)
        zips = list((tmp / "src").rglob("*.zip"))
        rtfs = list((tmp / "src").rglob("*_applications.rtf"))
        log(f"zip: {len(zips)}, rtf: {len(rtfs)}")

        protocols = sorted(p for p in prot_dir.iterdir()
                           if p.suffix.lower() in (".pdf", ".docx")
                           and not p.name.startswith(("~$", ".")))
        log(f"Протоколов: {len(protocols)}")
        used, problems = set(), []

        for p in protocols:
            m = PID_RE.search(p.name)
            pid = m.group(0) if m else None
            bidders = set(WIN_RE.findall(text_of(p, log)))
            if not pid or not bidders:
                problems.append(f"{p.name}: id={pid}, победитель={bidders or None}")
                continue
            p_zips = [z for z in zips if z.name.startswith(pid + "_")]
            p_rtfs = [r for r in rtfs if r.name.startswith(pid + "_")]
            if not p_zips or not p_rtfs:
                problems.append(f"{p.name}: нет zip/rtf для {pid}")
                continue
            for bid in bidders:
                found = False
                for z in p_zips:
                    folder = extract_bidder(z, bid, tmp / "work" / z.stem)
                    if not folder:
                        continue
                    found = True
                    lot = re.search(r"ЛОТ_(\d+)", z.name, re.I)
                    rtf = next((r for r in p_rtfs if lot and
                                r.name.startswith(f"{pid}_{lot.group(1)}_")),
                               p_rtfs[0] if len(p_rtfs) == 1 else None)
                    if rtf is None:
                        problems.append(f"{p.name}: не найден rtf для {z.name}")
                        break
                    name = folder.name + (f"_{pid}" if folder.name in used else "")
                    used.add(folder.name)
                    dst = out / name
                    shutil.copytree(folder, dst, dirs_exist_ok=True)
                    shutil.copy2(rtf, dst / rtf.name)
                    log(f"OK  {p.name} -> {name}")
                    done += 1
                    break
                if not found:
                    problems.append(f"{p.name}: папка участника {bid} не найдена")
            shutil.copy2(p, out / p.name)

        log(f"\nГотово: {done}. Проблем: {len(problems)}")
        for x in problems:
            log(" - " + x)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def gui():
    root = Tk()
    root.title("Сбор документов победителей")
    q = Queue()
    v_rar, v_prot, v_out = StringVar(), StringVar(), StringVar()
    pad = {"padx": 6, "pady": 3}
    f = Frame(root, padding=10)
    f.grid(sticky="nsew")

    def row(r, label, var, cmd):
        Label(f, text=label).grid(row=r, column=0, sticky="w", **pad)
        Entry(f, textvariable=var, width=60).grid(row=r, column=1, **pad)
        Button(f, text="Обзор…", command=cmd).grid(row=r, column=2, **pad)

    def pick_rar():
        p = askopenfilename(title="Архив", filetypes=[("RAR", "*.rar"), ("Все", "*.*")])
        if p: v_rar.set(p)

    def pick_prot():
        p = askdirectory(title="Папка с протоколами")
        if p: v_prot.set(p)

    def pick_out():
        p = askdirectory(title="Папка назначения")
        if p: v_out.set(p)

    row(0, "Архив (rar)", v_rar, pick_rar)
    row(1, "Папка с протоколами", v_prot, pick_prot)
    row(2, "Папка назначения", v_out, pick_out)

    box = Text(f, height=18, width=90, state="disabled")
    box.grid(row=4, column=0, columnspan=3, **pad)
    btn = Button(f, text="Запустить")
    btn.grid(row=3, column=0, sticky="w", **pad)

    def log(msg):
        q.put(msg)

    def poll():
        try:
            while True:
                msg = q.get_nowait()
                if msg is None:
                    btn.state(["!disabled"])
                    continue
                box.config(state="normal")
                box.insert(END, msg + "\n")
                box.see(END)
                box.config(state="disabled")
        except Empty:
            pass
        root.after(100, poll)

    def worker(a, b, c):
        try:
            run_job(a, b, c, log)
        except Exception as e:
            log(f"ОШИБКА: {e}")
        finally:
            q.put(None)

    def go():
        a, b, c = v_rar.get().strip(), v_prot.get().strip(), v_out.get().strip()
        if not (a and b and c):
            showerror("Ошибка", "Укажите архив и обе папки.")
            return
        btn.state(["disabled"])
        threading.Thread(target=worker, args=(a, b, c), daemon=True).start()

    btn.config(command=go)
    poll()
    root.mainloop()


if __name__ == "__main__":
    gui()
