#!/usr/bin/env python3
"""
python collect.py archive.rar PROTOCOLS_DIR OUT_DIR [--dry]
Нужно: pip install pypdf python-docx ; и один из 7z / unrar / bsdtar в PATH
"""
import re, shutil, subprocess, sys, tempfile, zipfile
from pathlib import Path

PID_RE = re.compile(r"\d+fz\d+", re.I)
WIN_RE = re.compile(
    r"Победителем\s+аукциона\s+признается.{0,400}?"
    r"порядков\w+\s+номер\w*\s+заявки\s*[:№]?\s*(\d+)", re.I | re.S)


def unpack_rar(rar: Path, dst: Path):
    for cmd in (["7z", "x", "-y", f"-o{dst}", str(rar)],
                ["7zz", "x", "-y", f"-o{dst}", str(rar)],
                ["unrar", "x", "-y", str(rar), f"{dst}/"],
                ["bsdtar", "-xf", str(rar), "-C", str(dst)]):
        if shutil.which(cmd[0]):
            if subprocess.run(cmd, capture_output=True).returncode in (0, 1):
                return
    sys.exit("Не удалось распаковать rar: поставьте 7-Zip / unrar / bsdtar")


def text_of(p: Path) -> str:
    try:
        if p.suffix.lower() == ".docx":
            from docx import Document
            d = Document(p)
            s = "\n".join(x.text for x in d.paragraphs)
        else:
            from pypdf import PdfReader
            s = "\n".join(pg.extract_text() or "" for pg in PdfReader(p).pages)
    except Exception as e:
        print(f"  ! не прочитан {p.name}: {e}")
        return ""
    return re.sub(r"\s+", " ", s.replace("\xa0", " "))


def zname(i: zipfile.ZipInfo) -> str:
    # zip без флага UTF-8: python читает как cp437, а на деле часто cp866
    if i.flag_bits & 0x800:
        return i.filename
    try:
        return i.filename.encode("cp437").decode("cp866")
    except Exception:
        return i.filename


def extract_bidder(zpath: Path, bid: str, dst_root: Path):
    """Достаёт из zip папку Участник{bid}_*; возвращает путь или None."""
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


def main():
    if len(sys.argv) < 4:
        sys.exit(__doc__)
    rar, prot_dir, out = map(Path, sys.argv[1:4])
    dry = "--dry" in sys.argv
    out.mkdir(parents=True, exist_ok=True)

    tmp = Path(tempfile.mkdtemp(prefix="auc_"))
    try:
        print("Распаковка rar…")
        unpack_rar(rar, tmp / "src")
        zips = list((tmp / "src").rglob("*.zip"))
        rtfs = list((tmp / "src").rglob("*_applications.rtf"))
        print(f"zip: {len(zips)}, rtf: {len(rtfs)}")

        protocols = sorted(p for p in prot_dir.iterdir()
                           if p.suffix.lower() in (".pdf", ".docx")
                           and not p.name.startswith(("~$", ".")))
        used, problems = set(), []

        for p in protocols:
            m = PID_RE.search(p.name)
            pid = m.group(0) if m else None
            bidders = set(WIN_RE.findall(text_of(p)))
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
                    work = tmp / "work" / z.stem
                    folder = extract_bidder(z, bid, work)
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
                    print(f"{p.name}: {name} (+{rtf.name})")
                    if not dry:
                        dst = out / name
                        shutil.copytree(folder, dst, dirs_exist_ok=True)
                        shutil.copy2(rtf, dst / rtf.name)
                    break
                if not found:
                    problems.append(f"{p.name}: папка участника {bid} не найдена в zip")
            if not dry:
                shutil.copy2(p, out / p.name)

        print(f"\nПроблем: {len(problems)}")
        for x in problems:
            print(" -", x)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    main()