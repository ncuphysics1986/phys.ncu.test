"""整理附件（由 GitHub Actions「整理附件」執行）。

1. 有 scripts/merge/ 時：把 phys-files 的檔案放回本站各資料夾，並換上已經改好連結的資料檔。只做一次，做完就刪掉 scripts/merge/。
2. 有 scripts/fetch.csv 時：從舊系網抓清單上的檔案，放到指定位置（照片轉成 1600 像素以內的 WebP，PDF 超過 300 KB 就壓縮）。
   抓到的從清單劃掉，全部抓完就刪掉清單；沒抓到的（含網站空間不夠）留在清單裡並註明原因，再執行一次會接著抓。
   清單可以有好幾份（fetch*.csv）。check 欄填 1 的檔案先檢查內容，有學號、准考證號、手機、身分證字號，或讀不出文字的都不放。
   抓到的檔案如果公告還連到舊站，就把 news.xlsx 裡的連結改成本站位置。
3. 有 scripts/dedupe.csv 時：內容完全相同的附件只留一份（keep），news.xlsx 改連到留下的那份，再刪掉多餘的（drop）。做完就刪掉清單。
4. 有 scripts/archive.csv 時：舊公告的附件改放封存區（phys-files）。逐一確認封存區的網址真的打得開、大小一樣，
   才改 news.xlsx 的連結並刪掉主站這份。還沒放好的會留在清單裡，再執行一次會接著做。
5. 有 scripts/check-emi.txt 時：逐一打開 EMI 專區的外部連結，404 的整列刪掉。逾時、拒絕連線等不能確定的保留並列出來。做完就刪掉 check-emi.txt。
6. 每次執行：壓縮 files/news/attachments/ 裡超過 300 KB 的 PDF 和 JPG。
   PDF 只重壓裡面的大張圖片，文字、字型、連結、版面都不動；JPG 長邊最多 2400 像素。省不到 20% 就保留原檔。

任何檢查不過就停止，網站不會有任何改變。原檔都留在 GitHub 的歷史紀錄裡。"""
import concurrent.futures as cf
import csv, hashlib, html, io, json, os, re, shutil, ssl, subprocess, sys, tempfile, threading, time, urllib.error, urllib.parse, urllib.request, zipfile
from pathlib import Path

import pikepdf
from pikepdf import Name
from PIL import Image, ImageCms, ImageOps

Image.MAX_IMAGE_PIXELS = None
ROOT = Path(__file__).resolve().parent.parent
MERGE = ROOT / "scripts" / "merge"
FETCH = ROOT / "scripts"                     # fetch*.csv 欄位：source（舊站 uploads 之後的路徑）、target（放在本站哪裡）、check（1＝先檢查個資）、note
DEDUPE = ROOT / "scripts" / "dedupe.csv"     # 欄位：drop、keep
ARCHIVE = ROOT / "scripts" / "archive.csv"   # 欄位：path
ARCHIVE_URL = os.environ.get("ARCHIVE_URL", "https://ncuphysics1986.github.io/phys-files/")
NEWS_XLSX = ROOT / "news.xlsx"
EMI_CHECK = ROOT / "scripts" / "check-emi.txt"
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


def read_text(data, suffix):
    """取出文字；讀不出來回傳空字串。"""
    if suffix == ".pdf":
        try:
            import pypdf
        except ImportError:
            subprocess.run([sys.executable, "-m", "pip", "install", "-q", "pypdf==5.4.0"], check=True)
            import pypdf
        pages = [p.extract_text() or "" for p in pypdf.PdfReader(io.BytesIO(data)).pages]
        return "\n".join(pages) if all(len(p.strip()) > 20 for p in pages) else ""      # 有一頁是掃描圖就當作讀不出來
    if suffix == ".xlsx":
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            return "\n".join(re.sub(r"<[^>]+>", " ", z.read(n).decode("utf-8", "ignore")) for n in z.namelist() if n.startswith("xl/") and n.endswith(".xml") and "style" not in n and "theme" not in n)
    return ""


def personal(text):
    """有沒有學號、准考證號、手機、身分證字號（寧可多攔）。"""
    text = re.sub(r"(?<=\b\d) (?=\d\b)", "", text)
    if re.search(r"(?<![A-Za-z])[A-Z][12]\d{8}(?!\d)|(?<!\d)09\d{2}[- ]?\d{3}[- ]?\d{3}(?!\d)|\d{6,}@", text):
        return True
    nums = [n for n in re.findall(r"(?<![\d.,])\d{6,10}(?![\d.,]*\d)", text)
            if not re.fullmatch(r"0?34\d{6}|4\d{6}|20\d{2}(0\d|1[0-2])([0-2]\d|3[01])|(1[01]\d|9\d)(0\d|1[0-2])([0-2]\d|3[01])", n)]
    return any(len(n) in (8, 9) for n in nums) or len(set(nums)) >= 2


def fetch_one(row, room):
    """抓一個檔案。成功回傳 ""，失敗回傳原因；失敗時本站的檔案不會有任何變動。"""
    dst = (ROOT / row["target"]).resolve()
    if ROOT / "files" not in dst.parents:
        return "位置不在 files/ 裡"
    data, why = download(row["source"])
    if why:
        return why
    if dst.exists() and row.get("old_link") and dst.read_bytes() != data:
        return "位置已經有另一個檔案"
    if row.get("check") == "1":
        try:
            text = read_text(data, dst.suffix.lower())
        except Exception:
            text = ""
        if not text.strip() or personal(text):
            return "內容需要人工確認，沒有放"
    dst.parent.mkdir(parents=True, exist_ok=True)
    tmp = dst.with_name(hashlib.md5(dst.name.encode()).hexdigest() + dst.suffix)
    try:
        if dst.suffix == ".webp":
            to_webp(data, tmp)
        elif dst.suffix.lower() == ".pdf" and b"%PDF" in data[:1024]:
            tmp.write_bytes(data)
            if len(data) > MIN_SIZE:
                shrink(tmp)
        elif dst.suffix.lower() in (".doc", ".xls") and data[:4] == b"\xd0\xcf\x11\xe0" or dst.suffix.lower() in (".docx", ".xlsx") and data[:2] == b"PK":
            tmp.write_bytes(data)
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


def fetch(lists):
    rows = [{**r, "_list": p} for p in lists for r in csv.DictReader(open(p, encoding="utf-8-sig"))]
    room = Room()
    first = fetch_one(rows[0], room)      # 先試一個：連不上就停，不要每個都等到逾時
    if first.startswith(("連不上", "舊站回覆 401", "舊站回覆 403")):
        stop(f"連不到舊系網，沒有抓任何檔案。原因：{first}")
    with cf.ThreadPoolExecutor(4) as pool:
        notes = [first, *pool.map(lambda r: fetch_one(r, room), rows[1:])]
    for p in lists:
        left = [{**r, "note": n} for r, n in zip(rows, notes) if n and r["_list"] == p and n != "舊站回覆 404"]      # 舊站已經沒有的不再重試
        if left:
            with open(p, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.DictWriter(f, ["source", "target", "check", "old_link", "note"], extrasaction="ignore")
                w.writeheader()
                w.writerows(left)
        else:
            p.unlink()
    bad = [(r, n) for r, n in zip(rows, notes) if n]
    say(f"從舊系網抓回 **{len(rows) - len(bad)}** 個檔案。" + (f"\n\n沒放 {len(bad)} 個：\n\n" + "\n".join(f"- `{r['source']}`：{n}" for r, n in bad) if bad else ""))
    return {r["source"]: r["target"] for r, n in zip(rows, notes) if not n and r.get("old_link")}


# ── 公告連結 ─────────────────────────────────────────
def relink(moved, same):
    """改 news.xlsx 的連結。moved：舊站路徑 → 本站位置；same：多餘的檔案 → 留下的檔案。"""
    def old(m):
        new = moved.get(urllib.parse.unquote(html.unescape(m[1])))
        return html.escape(new, quote=False) if new else m[0]

    def encoded(m):
        new = same.get(urllib.parse.unquote(html.unescape(m[0])))
        return html.escape(new, quote=False) if new else m[0]

    with zipfile.ZipFile(NEWS_XLSX) as z:
        parts = [(i, z.read(i)) for i in z.infolist()]
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for i, data in parts:
            if i.filename.startswith("xl/") and i.filename.endswith(".xml"):
                x = data.decode("utf-8")
                x = re.sub(r"https?://(?:(?:www\.)?phy\.ncu\.edu\.tw|140\.114\.78\.40)/wp-content/uploads/([^\s\"<>()|｜]+)", old, x)
                x = re.sub(r"files/news/[^\s\"<>|｜]*%[0-9A-Fa-f]{2}[^\s\"<>|｜]*", encoded, x)
                for a in sorted(same, key=len, reverse=True):
                    x = x.replace(html.escape(a, quote=False), html.escape(same[a], quote=False))
                data = x.encode("utf-8")
            z.writestr(i.filename, data)
    NEWS_XLSX.write_bytes(buf.getvalue())


# ── 舊附件移到封存區 ─────────────────────────────────
def archived(path):
    """封存區的網址打得開、大小和主站這份一樣。"""
    for turn in range(3):
        try:
            req = urllib.request.Request(ARCHIVE_URL + urllib.parse.quote(path), method="HEAD", headers={"Accept-Encoding": "identity"})
            with urllib.request.urlopen(req, timeout=30) as r:
                return int(r.headers.get("Content-Length") or -1) == (ROOT / path).stat().st_size
        except urllib.error.HTTPError as e:
            if e.code == 404:
                return False
        except Exception:
            pass
        time.sleep(WAIT * (turn + 1))
    return False


def archive():
    rows = [r["path"] for r in csv.DictReader(open(ARCHIVE, encoding="utf-8-sig"))]
    here = [p for p in rows if p.startswith("files/news/attachments/") and (ROOT / p).is_file()]
    if here and not any(archived(p) for p in here[:5]):
        stop("封存區的網址打不開。請先確認 phys-files 已經執行完，而且 Settings → Pages 已經開啟。")
    with cf.ThreadPoolExecutor(8) as pool:
        ok = [p for p, good in zip(here, pool.map(archived, here)) if good]
    forms = {f: p for p in ok for f in {html.escape(p, quote=False), urllib.parse.quote(p)}}
    far = html.escape(ARCHIVE_URL, quote=False)

    def point(m):
        p = urllib.parse.unquote(html.unescape(m[0]))
        return far + urllib.parse.quote(p)

    names = "|".join(re.escape(f) for f in sorted(forms, key=len, reverse=True))
    exact = re.compile(rf'(?<!{re.escape(far)})(?:{names})(?=[\s<|｜)"]|$)') if forms else None
    with zipfile.ZipFile(NEWS_XLSX) as z:
        parts = [(i.filename, z.read(i)) for i in z.infolist()]
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for name, data in parts:
            if exact and name.startswith("xl/") and name.endswith(".xml") and b"files/news/attachments/" in data:
                data = exact.sub(point, data.decode("utf-8")).encode("utf-8")
            z.writestr(name, data)
    NEWS_XLSX.write_bytes(buf.getvalue())
    text, size, gone = site_text(skip_archive=True), 0, []
    for p in ok:
        if p not in text:
            size += (ROOT / p).stat().st_size
            (ROOT / p).unlink()
            gone.append(p)
    left = [p for p in here if p not in set(gone)]
    if left:
        with open(ARCHIVE, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["path"])
            w.writerows([p] for p in left)
    else:
        ARCHIVE.unlink()
    say(f"移到封存區 **{len(gone)}** 個舊附件，主站省下 {size / 1e6:.0f} MB。" + (f"還有 {len(left)} 個沒移，留在清單裡。" if left else ""))


def site_text(skip_archive=False):
    """網站所有資料檔和網頁的文字（網址已解碼），用來確認檔案還有沒有人連。"""
    out = []
    for p in [*ROOT.glob("*.xlsx"), *ROOT.glob("*.html"), ROOT / "app.js", *ROOT.glob("static/*.html"), *ROOT.glob("files/guide/*.html")]:
        if p.suffix == ".xlsx":
            with zipfile.ZipFile(p) as z:
                t = "\n".join(z.read(n).decode("utf-8", "ignore") for n in z.namelist() if n.endswith(".xml"))
        else:
            t = p.read_text(encoding="utf-8", errors="ignore") if p.exists() else ""
        if skip_archive:
            t = t.replace(html.escape(ARCHIVE_URL, quote=False) + "files/", "")
        out.append(urllib.parse.unquote(html.unescape(t)))
    return "\n".join(out)


def duplicates():
    """讀 dedupe.csv，只留下現在仍然一模一樣的。"""
    out = {}
    for r in csv.DictReader(open(DEDUPE, encoding="utf-8-sig")):
        a, b = ROOT / r["drop"], ROOT / r["keep"]
        if a.is_file() and b.is_file() and a != b and NEWS in a.parents and a.read_bytes() == b.read_bytes():
            out[r["drop"]] = r["keep"]
    return out


def clean(same):
    text, gone, size = site_text(), 0, 0
    for a in same:
        if a in text:
            continue              # 還有地方連到它，不刪
        size += (ROOT / a).stat().st_size
        (ROOT / a).unlink()
        gone += 1
    DEDUPE.unlink()
    say(f"清掉 **{gone}** 個重複的附件，省下 {size / 1e6:.0f} MB。" + (f"另外 {len(same) - gone} 個還有別的頁面在用，保留。" if gone < len(same) else ""))


# ── EMI 專區連結檢查 ─────────────────────────────────
def link_state(url):
    """回傳 "ok"、"gone"（確定 404 或 410）或問題說明。"""
    why = ""
    for turn in range(3):
        try:
            req = urllib.request.Request(urllib.parse.quote(url, safe=":/?#[]@!$&'()*+,;=%"), headers={"User-Agent": "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0 Safari/537.36", "Accept": "text/html,*/*", "Accept-Language": "zh-TW,zh;q=0.9,en;q=0.8"})
            with urllib.request.urlopen(req, timeout=30):
                return "ok"
        except urllib.error.HTTPError as e:
            if e.code in (404, 410):
                return "gone"
            why = f"網站回覆 {e.code}"
        except Exception as e:
            why = f"連不上：{getattr(e, 'reason', e)}"
        time.sleep(WAIT * (turn + 1))
    return why


def check_emi():
    path, part = ROOT / "emi.xlsx", "xl/worksheets/sheet2.xml"
    with zipfile.ZipFile(path) as z:
        parts = [(i.filename, z.read(i)) for i in z.infolist()]
    x = dict(parts)[part].decode("utf-8")
    rows = []
    for m in re.finditer(r'<x:row r="(\d+)"[^>]*>.*?</x:row>', x, re.S):
        cell = dict(re.findall(r'<x:c r="([A-Z]+)\d+"[^>]*>.*?<x:v>(.*?)</x:v>', m[0], re.S))
        if html.unescape(cell.get("D", "")).startswith("http"):
            rows.append((m[0], html.unescape(cell.get("C", "")), html.unescape(cell["D"])))
    if not rows:
        stop("emi.xlsx 的格式和預期不同，沒有檢查連結。")
    with cf.ThreadPoolExecutor(6) as pool:
        states = list(pool.map(link_state, [r[2] for r in rows]))
    gone = [r for r, s in zip(rows, states) if s == "gone"]
    unsure = [(r, s) for r, s in zip(rows, states) if s not in ("ok", "gone")]
    for r in gone:
        x = x.replace(r[0], "")
    if gone:
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
            for name, data in parts:
                z.writestr(name, x.encode("utf-8") if name == part else data)
    EMI_CHECK.unlink()
    say(f"EMI 專區檢查 {len(rows)} 個連結，刪掉 **{len(gone)}** 個 404。" + "".join(f"\n- 已刪：{r[1]}（{r[2]}）" for r in gone)
        + ("\n\n不能確定、先保留：" + "".join(f"\n- {r[1]}（{r[2]}）：{s}" for r, s in unsure) if unsure else ""))


def main():
    moved = merge() if MERGE.is_dir() else []
    lists, same = sorted(FETCH.glob("fetch*.csv")), duplicates() if DEDUPE.is_file() else {}
    links = fetch(lists) if lists else {}
    if links or same:
        relink(links, same)
    if DEDUPE.is_file():
        clean(same)
    if ARCHIVE.is_file():
        archive()
    if EMI_CHECK.is_file():
        check_emi()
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
