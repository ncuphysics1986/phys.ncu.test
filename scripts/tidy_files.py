"""整理附件（由 GitHub Actions「整理附件」執行）。

1. 有 scripts/merge/ 時：把 phys-files 的檔案放回本站各資料夾，並換上已經改好連結的資料檔。只做一次，做完就刪掉 scripts/merge/。
2. 有 scripts/fetch.csv 時：從舊系網抓清單上的檔案，放到指定位置（照片轉成 1600 像素以內的 WebP，PDF 超過 300 KB 就壓縮）。
   抓到的從清單劃掉，全部抓完就刪掉清單；沒抓到的（含網站空間不夠）留在清單裡並註明原因，再執行一次會接著抓。
3. 每次執行：壓縮 files/news/attachments/ 裡超過 300 KB 的 PDF 和 JPG。
   PDF 只重壓裡面的大張圖片，文字、字型、連結、版面都不動；JPG 長邊最多 2400 像素。省不到 20% 就保留原檔。

任何檢查不過就停止，網站不會有任何改變。原檔都留在 GitHub 的歷史紀錄裡。"""
import concurrent.futures as cf
import csv, hashlib, io, json, os, shutil, ssl, subprocess, sys, tempfile, threading, time, urllib.error, urllib.parse, urllib.request, zipfile
from pathlib import Path

import pikepdf
from pikepdf import Name
from PIL import Image, ImageCms, ImageOps

Image.MAX_IMAGE_PIXELS = None
ROOT = Path(__file__).resolve().parent.parent
MERGE = ROOT / "scripts" / "merge"
FETCH = ROOT / "scripts" / "fetch.csv"       # 欄位：source（舊站 uploads 之後的路徑）、target（放在本站哪裡）、note
NEWS = ROOT / "files" / "news" / "attachments"
OLD_SITE = os.environ.get("OLD_SITE", "https://www.phy.ncu.edu.tw http://www.phy.ncu.edu.tw").split()
WAIT = float(os.environ.get("RETRY_WAIT", "5"))
PHOTO_EDGE = 1600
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


# ── 從舊系網抓檔案 ───────────────────────────────────
def download(path):
    """回傳 (內容, 問題)。https 憑證有問題就改用 http；被拒絕或找不到不重試。"""
    why = ""
    for base in OLD_SITE:
        for turn in range(3):
            try:
                req = urllib.request.Request(f"{base}/wp-content/uploads/{urllib.parse.quote(path)}", headers={"User-Agent": "NCU-Physics-website-migration"})
                with urllib.request.urlopen(req, timeout=30) as r:
                    size, data = int(r.headers.get("Content-Length") or 0), r.read()
                if size and len(data) != size:
                    raise OSError("下載不完整")
                return data, ""
            except urllib.error.HTTPError as e:
                why = f"舊站回覆 {e.code}"
                if e.code in (401, 403, 404, 410):
                    break
            except Exception as e:
                reason = getattr(e, "reason", e)
                why = f"連不上：{reason}"
                if isinstance(reason, ssl.SSLCertVerificationError):
                    break
            time.sleep(WAIT * (turn + 1))
    return b"", why


def to_webp(data, dst):
    im = Image.open(io.BytesIO(data))
    icc = im.info.get("icc_profile")
    im = ImageOps.exif_transpose(im).convert("RGB")
    if icc:
        try:
            im = ImageCms.profileToProfile(im, ImageCms.ImageCmsProfile(io.BytesIO(icc)), ImageCms.createProfile("sRGB"), outputMode="RGB")
        except ImageCms.PyCMSError:
            pass                  # 色彩描述檔壞掉就照原色存
    im.thumbnail((PHOTO_EDGE, PHOTO_EDGE), Image.LANCZOS)
    im.save(dst, "WEBP", quality=82, method=6)


def site_size():
    return sum(p.stat().st_size for p in ROOT.rglob("*") if p.is_file() and ".git" not in p.relative_to(ROOT).parts)


class Room:
    """記錄網站還剩多少空間（同時抓好幾個檔案也不會算錯）。"""
    def __init__(self):
        self.left, self.lock = MAX_SITE - site_size(), threading.Lock()

    def take(self, n):
        with self.lock:
            if n > self.left:
                return False
            self.left -= n
            return True


def fetch_one(row, room):
    """抓一個檔案。成功回傳 ""，失敗回傳原因；失敗時本站的檔案不會有任何變動。"""
    dst = (ROOT / row["target"]).resolve()
    if ROOT / "files" not in dst.parents:
        return "位置不在 files/ 裡"
    data, why = download(row["source"])
    if why:
        return why
    dst.parent.mkdir(parents=True, exist_ok=True)
    tmp = dst.with_name(hashlib.md5(dst.name.encode()).hexdigest() + dst.suffix)
    try:
        if dst.suffix == ".webp":
            to_webp(data, tmp)
        elif dst.suffix.lower() == ".pdf" and b"%PDF" in data[:1024]:
            tmp.write_bytes(data)
            if len(data) > MIN_SIZE:
                shrink(tmp)
        else:
            return "舊站回的內容不是這種檔案"
        if not room.take(tmp.stat().st_size - (dst.stat().st_size if dst.exists() else 0)):
            return "網站空間不夠"
        os.replace(tmp, dst)
    except Exception as e:
        return f"檔案打不開：{e!r}"[:120]
    finally:
        tmp.unlink(missing_ok=True)
    return ""


def fetch():
    rows, room = list(csv.DictReader(open(FETCH, encoding="utf-8-sig"))), Room()
    first = fetch_one(rows[0], room)      # 先試一個：連不上就停，不要每個都等到逾時
    if first.startswith(("連不上", "舊站回覆 401", "舊站回覆 403")):
        stop(f"連不到舊系網，沒有抓任何檔案。原因：{first}")
    with cf.ThreadPoolExecutor(4) as pool:
        notes = [first, *pool.map(lambda r: fetch_one(r, room), rows[1:])]
    left = [{**r, "note": n} for r, n in zip(rows, notes) if n]
    if left:
        with open(FETCH, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, ["source", "target", "note"])
            w.writeheader()
            w.writerows(left)
    else:
        FETCH.unlink()
    say(f"從舊系網抓回 **{len(rows) - len(left)}** 個檔案。" + (f"\n\n沒抓到 {len(left)} 個：\n\n" + "\n".join(f"- `{r['source']}`：{r['note']}" for r in left) if left else ""))


def main():
    moved = merge() if MERGE.is_dir() else []
    if FETCH.is_file():
        fetch()
    todo = {p for p in [*NEWS.rglob("*"), *moved] if p.is_file() and p.suffix.lower() in KINDS and p.stat().st_size > MIN_SIZE}
    with cf.ProcessPoolExecutor() as pool:
        done = list(pool.map(shrink, sorted(todo), chunksize=4))
    small = [(a, b) for a, b in done if b < a]
    total = site_size()
    if total > MAX_SITE:
        stop(f"整理後仍有 {total / 1e6:.0f} MB，太接近 1 GB 上限。")
    say(f"壓縮 **{len(small)}** 個附件，省下 {sum(a - b for a, b in small) / 1e6:.0f} MB。\n\n網站目前 **{total / 1e6:.0f} MB**，上限 1,000 MB。")


if __name__ == "__main__":
    main()
