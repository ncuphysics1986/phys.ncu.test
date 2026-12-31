"""整理附件（由 GitHub Actions「整理附件」執行）。

1. 有 scripts/merge/ 時：把 phys-files 的檔案放回本站各資料夾，並換上已經改好連結的資料檔。只做一次，做完就刪掉 scripts/merge/。
2. 每次執行：壓縮 files/news/attachments/ 裡超過 300 KB 的 PDF 和 JPG。
   PDF 只重壓裡面的大張圖片，文字、字型、連結、版面都不動；JPG 長邊最多 2400 像素。省不到 20% 就保留原檔。

任何檢查不過就停止，網站不會有任何改變。原檔都留在 GitHub 的歷史紀錄裡。"""
import concurrent.futures as cf
import csv, hashlib, io, json, os, shutil, subprocess, sys, tempfile, zipfile
from pathlib import Path

import pikepdf
from pikepdf import Name
from PIL import Image, ImageOps

Image.MAX_IMAGE_PIXELS = None
ROOT = Path(__file__).resolve().parent.parent
MERGE = ROOT / "scripts" / "merge"
NEWS = ROOT / "files" / "news" / "attachments"
MIN_SIZE, KEEP_IF_ABOVE = 300_000, 0.8
PDF_EDGE, JPG_EDGE = 2000, 2400
MAX_SITE = 950_000_000            # GitHub Pages 上限 1 GB，留一點餘裕
KINDS = (".pdf", ".jpg", ".jpeg")


def stop(text):
    say("**已停止，網站沒有任何改變。**\n\n" + text)
    print("::error::" + text.replace("\n", " "))
    sys.exit(1)


def say(text):
    print(text)
    if os.environ.get("GITHUB_STEP_SUMMARY"):
        with open(os.environ["GITHUB_STEP_SUMMARY"], "a", encoding="utf-8") as f:
            f.write(text + "\n\n")


# ── 壓縮 ─────────────────────────────────────────────
def shrink_jpg(src, dst):
    im = Image.open(src)
    icc = im.info.get("icc_profile")
    im = ImageOps.exif_transpose(im)
    im.thumbnail((JPG_EDGE, JPG_EDGE), Image.LANCZOS)
    if im.mode not in ("RGB", "L"):
        im, icc = im.convert("RGB"), None
    im.save(dst, "JPEG", quality=84, optimize=True, progressive=True, **({"icc_profile": icc} if icc else {}))
    Image.open(dst).load()


def base_image(o):
    """取出圖片本身的顏色，不套用透明遮罩（遮罩是另一個物件，留在 PDF 裡不動）。"""
    img = pikepdf.PdfImage(o)
    try:
        return img.as_pil_image(apply_mask=False)
    except TypeError:             # 舊版 pikepdf 本來就不會套用
        return img.as_pil_image()


def shrink_pdf(src, dst):
    with pikepdf.open(src) as pdf:
        if pdf.is_encrypted:
            raise ValueError("加密的 PDF 不處理")
        images = [o for o in pdf.objects if isinstance(o, pikepdf.Stream) and o.get("/Subtype") == Name.Image]
        masks = {o[k].objgen for o in images for k in ("/SMask", "/Mask") if isinstance(o.get(k), pikepdf.Stream)}
        for o in images:
            if o.objgen in masks or o.get("/ImageMask", False) or "/Decode" in o or isinstance(o.get("/Mask"), pikepdf.Array):
                continue
            old = len(o.read_raw_bytes())
            if old < 60_000 or int(o.get("/BitsPerComponent", 8)) != 8:
                continue
            try:
                im = base_image(o)
                im.load()
            except Exception:
                continue          # 少見的編碼，保持原樣
            if im.mode not in ("RGB", "L"):
                continue          # 印刷色、色盤圖不動，避免變色
            space = o.get("/ColorSpace")
            if max(im.size) > PDF_EDGE:
                im = im.copy()
                im.thumbnail((PDF_EDGE, PDF_EDGE), Image.LANCZOS)
            buf = io.BytesIO()
            im.save(buf, "JPEG", quality=82, optimize=True)
            if buf.tell() > old * KEEP_IF_ABOVE:
                continue
            o.write(buf.getvalue(), filter=Name.DCTDecode)
            o.Width, o.Height, o.BitsPerComponent = im.width, im.height, 8
            o.ColorSpace = space if space is not None else (Name.DeviceGray if im.mode == "L" else Name.DeviceRGB)
        pdf.save(dst, object_stream_mode=pikepdf.ObjectStreamMode.generate, compress_streams=True)
    with pikepdf.open(src) as a, pikepdf.open(dst) as b:      # 頁數和每頁內容（文字、版面）必須完全相同
        if len(a.pages) != len(b.pages) or any(page_bytes(p) != page_bytes(q) for p, q in zip(a.pages, b.pages)):
            raise ValueError("壓縮後內容不一致")


def page_bytes(page):
    c = page.obj.get("/Contents")
    parts = [] if c is None else list(c) if isinstance(c, pikepdf.Array) else [c]
    return b"\n".join(x.read_bytes() for x in parts)


def shrink(path):
    """回傳 (原大小, 新大小)。只有明顯變小才會取代原檔。"""
    path = Path(path)
    before, tmp = path.stat().st_size, path.with_name(path.name[:40] + ".tidy-tmp")
    try:
        (shrink_pdf if path.suffix.lower() == ".pdf" else shrink_jpg)(path, tmp)
        after = tmp.stat().st_size
        if after <= before * KEEP_IF_ABOVE:
            os.replace(tmp, path)
            return before, after
    except Exception as e:
        print("保留原檔", path.relative_to(ROOT), repr(e)[:120])
    finally:
        tmp.unlink(missing_ok=True)
    return before, before


# ── 放回檔案（只做一次）──────────────────────────────
def fingerprint(path):
    h = hashlib.sha256()
    if path.suffix == ".xlsx":
        with zipfile.ZipFile(path) as z:
            for n in sorted(z.namelist()):
                h.update(n.encode() + b"\0" + z.read(n))
    else:
        h.update(path.read_bytes())
    return h.hexdigest()


def merge():
    plan = list(csv.DictReader(open(MERGE / "plan.csv", encoding="utf-8-sig")))
    for name, allowed in json.loads((MERGE / "expect.json").read_text(encoding="utf-8")).items():
        if fingerprint(ROOT / name) not in allowed:
            stop(f"{name} 在這包做好之後又被改過。請把這個畫面截圖給 Claude，重做一包。")
    src = Path(os.environ.get("PHYS_FILES") or tempfile.mkdtemp() + "/phys-files")
    if not src.is_dir():
        subprocess.run(["git", "clone", "-q", "--depth", "1", "https://github.com/ncuphysics1986/phys-files", str(src)], check=True)
    out = []
    for r in plan:
        data = (src / r["source"]).read_bytes()
        if hashlib.sha256(data).hexdigest() != r["sha256"]:
            stop(f"檔案和清單不符：{r['source']}")
        dst = ROOT / r["target"]
        if dst.exists() and dst.read_bytes() != data:
            stop(f"位置已經有另一個檔案：{r['target']}")
        dst.parent.mkdir(parents=True, exist_ok=True)
        dst.write_bytes(data)
        out.append(dst)
    for f in sorted((MERGE / "site").iterdir()):
        shutil.copyfile(f, ROOT / f.name)
    shutil.rmtree(MERGE)
    say(f"放回 **{len(out)}** 個檔案，並換上改好連結的資料檔。")
    return out


def main():
    moved = merge() if MERGE.is_dir() else []
    todo = {p for p in [*NEWS.rglob("*"), *moved] if p.is_file() and p.suffix.lower() in KINDS and p.stat().st_size > MIN_SIZE}
    with cf.ProcessPoolExecutor() as pool:
        done = list(pool.map(shrink, sorted(todo), chunksize=4))
    small = [(a, b) for a, b in done if b < a]
    total = sum(p.stat().st_size for p in ROOT.rglob("*") if p.is_file() and ".git" not in p.relative_to(ROOT).parts)
    if total > MAX_SITE:
        stop(f"整理後仍有 {total / 1e6:.0f} MB，太接近 1 GB 上限。")
    say(f"壓縮 **{len(small)}** 個附件，省下 {sum(a - b for a, b in small) / 1e6:.0f} MB。\n\n網站目前 **{total / 1e6:.0f} MB**，上限 1,000 MB。")


if __name__ == "__main__":
    main()
