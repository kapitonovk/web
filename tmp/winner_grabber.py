#!/usr/bin/env python3
# pip install pypdf python-docx pyinstaller
import os, re, shutil, subprocess, sys, threading, zipfile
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
BAD = re.compile(r'[<>:"|?*\x00-\x1f]')


def lp(p):
    """Путь без лимита 260 символов (Windows)."""
    s = os.path.abspath(str(p))
    if os.name == "nt" and not s.startswith("\\\\"):
        s = "\\\\?\\" + s
    return Path(s)


def safe(part):
    return (BAD.sub("_", part).rstrip(" .") or "_")


def find_tool():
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


def unpack_selected(rar, dst, pids, log):
    """Один проход по rar: достаём только zip/rtf нужных protocol_id."""
    exe, kind = find_tool()
    if not exe:
        raise RuntimeError("Не найден WinRAR / 7-Zip. Положите UnRAR.exe рядом с программой.")
    dst.mkdir(parents=True, exist_ok=True)
    log(f"Распаковщик: {exe}")
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    pids = sorted(pids)
    for k in range(0, len(pids), 300):          # ограничение длины командной строки
        masks = [f"*{p}_*" for p in pids[k:k + 300]]
        if kind == "unrar":
            cmd = [exe, "x", "-y", "-o+", "-p-", str(rar), *masks, f"{dst}{os.sep}"]
        elif kind == "7z":
            cmd = [exe, "x", "-y", "-p", "-r", f"-o{dst}", str(rar), *masks]
        else:
            cmd = [exe, "-xf", str(rar), "-C", str(dst), *masks]
        p = subprocess.Popen(cmd, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
                             stderr=subprocess.STDOUT, creationflags=flags)
        n, tail = 0, []
        for raw in p.stdout:
            line = raw.decode("cp866", "ignore").strip()
            if not line:
                continue
            tail = (tail + [line])[-5:]
            n += 1
            if n % 20 == 0:
                log(f"  извлечено строк вывода: {n} | {line[:70]}")
        code = p.wait()
        if code not in (0, 1):
            raise RuntimeError(f"Ошибка rar (код {code}): " + " | ".join(tail))
    (dst / ".done").write_text("\n".join(pids), encoding="utf-8")
    log("Выборочная распаковка rar завершена.")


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


def scan_bidder(z, bid):
    prefix = re.compile(rf"^Участник\s*{bid}_", re.I)
    items = []
    for i in z.infolist():
        parts = [p for p in zname(i).replace("\\", "/").split("/") if p]
        for k, p in enumerate(parts):
            if prefix.match(p):
                items.append((i, parts[k:]))
                break
    return items


def extract_items(z, items, out_root, top):
    base = lp(out_root)
    for i, parts in items:
        if ".." in parts:
            continue
        parts = [safe(x) for x in parts]
        parts[0] = top
        target = base.joinpath(*parts)
        if i.is_dir():
            target.mkdir(parents=True, exist_ok=True)
        else:
            target.parent.mkdir(parents=True, exist_ok=True)
            with z.open(i) as s, open(target, "wb") as f:
                shutil.copyfileobj(s, f)
    (base / top).mkdir(parents=True, exist_ok=True)


def run_job(rar, prot_dir, out, log):
    rar, prot_dir, out = Path(rar), Path(prot_dir), Path(out)
    out.mkdir(parents=True, exist_ok=True)

    # 1. протоколы -> (pid, победители)
    protocols = sorted(p for p in prot_dir.iterdir()
                       if p.suffix.lower() in (".pdf", ".docx")
                       and not p.name.startswith(("~$", ".")))
    log(f"Протоколов: {len(protocols)}. Читаю победителей…")
    jobs, problems = [], []
    for n, p in enumerate(protocols, 1):
        m = PID_RE.search(p.name)
        pid = m.group(0) if m else None
        bidders = sorted(set(WIN_RE.findall(text_of(p, log))))
        if not pid or not bidders:
            problems.append(f"{p.name}: id={pid}, победитель={bidders or None}")
        else:
            jobs.append((p, pid, bidders))
        if n % 25 == 0:
            log(f"  прочитано {n}/{len(protocols)}")
    pids = {j[1] for j in jobs}
    log(f"К обработке: {len(jobs)} протоколов, {len(pids)} protocol_id")

    # 2. выборочная распаковка rar (с повторным использованием)
    tmp = out / "_rar_tmp"
    if not (tmp / ".done").is_file() or not pids <= set(
            (tmp / ".done").read_text(encoding="utf-8").split()):
        shutil.rmtree(lp(tmp), ignore_errors=True)
        unpack_selected(rar, tmp, pids, log)
    else:
        log("Нашёл распакованные ранее файлы, использую их.")
    zips = list(lp(tmp).rglob("*.zip"))
    rtfs = list(lp(tmp).rglob("*_applications.rtf"))
    log(f"zip: {len(zips)}, rtf: {len(rtfs)}")

    # 3. по каждому протоколу вытаскиваем только папку победителя
    used, done = set(), 0
    for n, (p, pid, bidders) in enumerate(jobs, 1):
        try:
            p_zips = [z for z in zips if z.name.startswith(pid + "_")]
            p_rtfs = [r for r in rtfs if r.name.startswith(pid + "_")]
            if not p_zips or not p_rtfs:
                problems.append(f"{p.name}: нет zip/rtf для {pid}")
                continue
            for bid in bidders:
                found = False
                for zp in p_zips:
                    with zipfile.ZipFile(zp) as z:
                        items = scan_bidder(z, bid)
                        if not items:
                            continue
                        found = True
                        top = safe(items[0][1][0])
                        if top in used:
                            top += f"_{pid}"
                        used.add(top)
                        lot = re.search(r"ЛОТ_(\d+)", zp.name, re.I)
                        rtf = next((r for r in p_rtfs if lot and
                                    r.name.startswith(f"{pid}_{lot.group(1)}_")),
                                   p_rtfs[0] if len(p_rtfs) == 1 else None)
                        if rtf is None:
                            problems.append(f"{p.name}: не найден rtf для {zp.name}")
                            break
                        dst = lp(out) / top
                        if (dst / rtf.name).is_file():
                            log(f"[{n}/{len(jobs)}] уже есть: {top}")
                        else:
                            extract_items(z, items, out, top)
                            shutil.copy2(rtf, dst / rtf.name)
                            log(f"[{n}/{len(jobs)}] OK {p.name} -> {top}")
                        done += 1
                    break
                if not found:
                    problems.append(f"{p.name}: папка участника {bid} не найдена")
            if not (lp(out) / p.name).is_file():
                shutil.copy2(p, lp(out) / p.name)
        except Exception as e:
            problems.append(f"{p.name}: {type(e).__name__}: {e}")
            log(f"[{n}/{len(jobs)}] ОШИБКА {p.name}: {e}")

    log(f"\nГотово: {done}. Проблем: {len(problems)}")
    for x in problems:
        log(" - " + x)
    if problems:
        log(f"Временная папка сохранена для повторного запуска: {tmp}")
    else:
        shutil.rmtree(lp(tmp), ignore_errors=True)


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
            run_job(a, b, c, q.put)
        except Exception as e:
            q.put(f"ОШИБКА: {e}")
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