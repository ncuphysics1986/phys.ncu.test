#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""物理系公告自動分類與更新工具。"""

from pathlib import Path
from urllib.parse import unquote
from openpyxl import load_workbook
import hashlib
import tempfile
import zipfile
import stat
import os
import re
import shutil
import sys

ROOT = Path(__file__).resolve().parents[1]
INCOMING = ROOT / "incoming"
NEWS = ROOT / "news.xlsx"

ALLOWED = {
    ".pdf", ".doc", ".docx", ".xls", ".xlsx",
    ".ppt", ".pptx", ".zip", ".jpg", ".jpeg",
    ".png", ".txt", ".odt", ".ods", ".csv"
}
MAX_SIZE = 60 * 1024 * 1024


def fail(message):
    raise RuntimeError(message)


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def norm_id(value):
    if isinstance(value, (int, float)):
        if float(value).is_integer():
            return str(int(value))
    return str(value or "").strip()


def rows_of(sheet):
    rows = []
    for row in sheet.iter_rows(values_only=True):
        values = list(row)
        while values and values[-1] is None:
            values.pop()
        rows.append(tuple(values))

    while rows and not any(
        value not in (None, "") for value in rows[-1]
    ):
        rows.pop()

    return rows


def parse_manifest(path):
    text = path.read_text(encoding="utf-8-sig")

    zh = re.search(r"中文公告編號：\s*(\d+)", text)
    en = re.search(r"英文公告：是，編號\s*(\d+)", text)

    if not zh:
        fail("發布審核清單缺少中文公告編號")

    return zh.group(1), en.group(1) if en else None


def verify_excel(source, zh_id, en_id):
    if not NEWS.is_file():
        fail("GitHub 專案根目錄找不到 news.xlsx")

    old = load_workbook(NEWS, read_only=True)
    new = load_workbook(source, read_only=True)

    try:
        if old.sheetnames != new.sheetnames:
            fail("Excel 工作表結構不同")

        if "公告總庫" not in old.sheetnames:
            fail("缺少公告總庫")
        if "英文公告" not in old.sheetnames:
            fail("缺少英文公告")

        additions = {"公告總庫": (3, zh_id)}
        if en_id is not None:
            additions["英文公告"] = (1, en_id)

        links = []
        old_ids = set()

        for sheet in old.worksheets:
            data = rows_of(sheet)
            for row in data[1:]:
                if len(row) > 1 and row[1] is not None:
                    old_ids.add(norm_id(row[1]))

        if zh_id in old_ids or (
            en_id is not None and en_id in old_ids
        ):
            fail("公告編號已存在，請使用最新 Excel 重新產生")

        for name in old.sheetnames:
            previous = rows_of(old[name])
            updated = rows_of(new[name])

            if name not in additions:
                if previous != updated:
                    fail(f"{name} 被意外修改")
                continue

            index, expected_id = additions[name]

            if len(updated) <= index:
                fail(f"{name} 缺少新增公告")

            added = updated[index]

            if len(added) < 15:
                fail(f"{name} 的新增公告欄位不足")

            if norm_id(added[1]) != expected_id:
                fail(f"{name} 公告編號不符合審核清單")

            # 移除新增公告後，其餘資料必須完全一致
            restored = updated[:index] + updated[index + 1:]

            if restored != previous:
                fail(
                    f"{name} 與 GitHub 最新版不一致；"
                    "禁止直接覆蓋，請重新產生更新包"
                )

            for column in (8, 10, 12):
                value = added[column]
                if value:
                    links.append(str(value))

        return links

    finally:
        old.close()
        new.close()


def safe_local_path(url):
    if not url.startswith("files/"):
        if not re.match(r"^https?://", url, re.I):
            fail(f"不支援的附件網址：{url}")
        return None

    decoded = unquote(url).replace("\\", "/")
    parts = decoded.split("/")

    if (
        any(p in ("", ".", "..") for p in parts)
        or "\x00" in decoded
        or parts[0] != "files"
    ):
        fail(f"附件路徑不安全：{url}")

    return Path(*parts)


def collect_attachments(package):
    result = {}

    for path in package.rglob("*"):
        if path.is_symlink():
            fail(f"不允許符號連結：{path}")

        if not path.is_file():
            continue

        relative = path.relative_to(package)

        if relative in (
            Path("news.xlsx"),
            Path("發布審核清單.txt")
        ):
            continue

        if path.name == ".DS_Store":
            continue

        parts = relative.parts

        if (
            len(parts) < 6
            or parts[:3] != ("files", "news", "attachments")
            or not re.fullmatch(r"\d{4}", parts[3])
            or not re.fullmatch(r"0[1-9]|1[0-2]", parts[4])
            or path.suffix.lower() not in ALLOWED
        ):
            fail(f"不支援的更新包檔案：{relative}")

        if path.stat().st_size > MAX_SIZE:
            fail(f"附件超過 60 MB：{relative}")

        result[relative] = path

    return result



def parse_revision(manifest):
    text = manifest.read_text(encoding="utf-8-sig")
    match = re.search(r"操作類型：\s*(EDIT|HIDE|RESTORE)", text)
    if not match:
        return None

    sheet = re.search(r"目標工作表：\s*(公告總庫|英文公告)", text)
    target = re.search(r"目標公告編號：\s*(\d+)", text)

    if not sheet or not target:
        fail("修改更新包缺少目標工作表或公告編號")

    return match.group(1), sheet.group(1), target.group(1)


def verify_revision(source, operation, target_sheet, target_id):
    if not NEWS.is_file():
        fail("找不到 GitHub 最新 news.xlsx")

    old = load_workbook(NEWS, read_only=True)
    new = load_workbook(source, read_only=True)

    try:
        if old.sheetnames != new.sheetnames:
            fail("Excel 工作表結構不一致")

        if target_sheet not in old.sheetnames:
            fail("目標工作表不存在")

        changed_rows = 0
        target_count = 0
        links = []
        unchanged_links = set()

        for name in old.sheetnames:
            previous = rows_of(old[name])
            updated = rows_of(new[name])

            if len(previous) != len(updated):
                fail("修改公告不允許新增或刪除 Excel 列")

            for before, after in zip(previous, updated):
                old_id = norm_id(before[1]) if len(before) > 1 else ""
                new_id = norm_id(after[1]) if len(after) > 1 else ""

                is_target = name == target_sheet and old_id == target_id

                if not is_target:
                    if before != after:
                        fail(
                            f"{name} 的其他公告發生變更；"
                            "更新包可能過期或資料遭意外修改"
                        )
                    continue

                target_count += 1

                if old_id != new_id:
                    fail("不允許修改公告 WP-ID")

                size = max(len(before), len(after), 15)
                left = list(before) + [None] * (size - len(before))
                right = list(after) + [None] * (size - len(after))

                changes = [
                    i for i in range(size)
                    if left[i] != right[i]
                ]

                if not changes:
                    fail("公告內容沒有任何變更")

                if operation == "EDIT":
                    allowed = {2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 14}
                    if any(i not in allowed for i in changes):
                        fail("編輯操作修改了不允許的 Excel 欄位")
                else:
                    if changes != [0]:
                        fail("隱藏或恢復只能修改 A 欄顯示狀態")

                    old_visible = norm_id(left[0])
                    new_visible = norm_id(right[0])
                    expected = (
                        ("1", "0") if operation == "HIDE"
                        else ("0", "1")
                    )

                    if (old_visible, new_visible) != expected:
                        fail("公告顯示狀態與操作類型不一致")

                changed_rows += 1

                for col in (8, 10, 12):
                    if right[col]:
                        link = str(right[col])
                        links.append(link)
                        if right[col] == left[col]:
                            unchanged_links.add(link)

        if target_count != 1 or changed_rows != 1:
            fail("目標公告不存在或公告編號重複")

        return links, unchanged_links

    finally:
        old.close()
        new.close()

def process(package):
    print(f"正在處理：{package.name}", flush=True)

    if package.is_symlink():
        fail("暫存資料夾不允許符號連結")

    source_excel = package / "news.xlsx"
    manifest = package / "發布審核清單.txt"

    if not source_excel.is_file() or not manifest.is_file():
        fail("缺少 news.xlsx 或發布審核清單.txt")

    revision = parse_revision(manifest)
    unchanged_links = set()

    if revision is None:
        zh_id, en_id = parse_manifest(manifest)
        links = verify_excel(source_excel, zh_id, en_id)
    else:
        operation, target_sheet, target_id = revision
        links, unchanged_links = verify_revision(
            source_excel, operation, target_sheet, target_id
        )
        zh_id, en_id = target_id, None

    attachments = collect_attachments(package)

    references = set()

    for link in links:
        # 未修改的歷史網址可能已失效；不應因此阻止修改標題。
        if (
            link in unchanged_links
            and not link.startswith("files/")
            and not re.match(r"^https?://", link, re.I)
        ):
            continue

        relative = safe_local_path(link)
        if relative is None:
            continue

        references.add(relative)

        if (
            relative not in attachments
            and not (ROOT / relative).is_file()
            and link not in unchanged_links
        ):
            fail(f"公告附件不存在：{link}")

    # 限制只能更新新公告引用的附件
    for relative in attachments:
        if relative not in references:
            fail(f"發現未被新公告引用的附件：{relative}")

    # 所有衝突都要先檢查，不能邊檢查邊覆蓋
    copies = []

    for relative, source in attachments.items():
        destination = ROOT / relative

        if destination.is_symlink():
            fail(f"目標為符號連結：{relative}")

        if destination.exists():
            if not destination.is_file():
                fail(f"目標路徑不是檔案：{relative}")

            if sha256(source) != sha256(destination):
                fail(f"附件內容衝突，禁止覆蓋：{relative}")
        else:
            copies.append((source, destination))

    for source, destination in copies:
        destination.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(source, destination)

    temp = ROOT / "news.deploy.tmp"
    shutil.copy2(source_excel, temp)
    os.replace(temp, NEWS)

    if package.parent.resolve() == INCOMING.resolve():
        shutil.rmtree(package)

    print(f"中文公告：{zh_id}")
    if en_id:
        print(f"英文公告：{en_id}")
    print(f"新增附件：{len(copies)} 個")
    print("自動分類與更新成功！", flush=True)



def process_zip(package):
    """安全解壓公告 ZIP，驗證成功後才更新網站。"""
    if package.is_symlink():
        fail("不允許符號連結 ZIP")

    with tempfile.TemporaryDirectory(prefix="news_zip_") as tmp:
        folder = Path(tmp)
        total = 0
        seen = set()

        with zipfile.ZipFile(package) as archive:
            members = archive.infolist()
            if len(members) > 100:
                fail("ZIP 檔案數量過多")

            for member in members:
                name = member.filename
                clean = name.rstrip("/") if member.is_dir() else name
                parts = clean.split("/")

                if (
                    not clean
                    or clean.startswith("/")
                    or "\\" in clean
                    or "\x00" in clean
                    or any(p in ("", ".", "..") for p in parts)
                    or any(":" in p for p in parts)
                ):
                    fail("ZIP 含有不安全路徑：" + name)

                mode = member.external_attr >> 16
                if stat.S_ISLNK(mode):
                    fail("ZIP 不允許符號連結：" + name)

                if member.is_dir():
                    continue

                if member.flag_bits & 1:
                    fail("不支援加密 ZIP")

                relative = Path(*parts)
                if relative in seen:
                    fail("ZIP 有重複檔案：" + name)
                seen.add(relative)

                is_basic = relative in (
                    Path("news.xlsx"),
                    Path("發布審核清單.txt")
                )
                is_attachment = (
                    len(parts) == 6
                    and parts[:3] == [
                        "files", "news", "attachments"
                    ]
                    and re.fullmatch(r"\d{4}", parts[3])
                    and re.fullmatch(r"0[1-9]|1[0-2]", parts[4])
                    and relative.suffix.lower() in ALLOWED
                )

                if not (is_basic or is_attachment):
                    fail("ZIP 含有非預期檔案：" + name)

                if member.file_size > MAX_SIZE:
                    fail("ZIP 內檔案超過 60 MB：" + name)

                total += member.file_size
                if total > 200 * 1024 * 1024:
                    fail("ZIP 解壓總大小超過 200 MB")

                destination = folder / relative
                destination.parent.mkdir(
                    parents=True, exist_ok=True
                )
                with archive.open(member) as src:
                    with destination.open("wb") as dst:
                        shutil.copyfileobj(src, dst)

        # 原有程式會檢查公告編號、舊公告和附件衝突
        process(folder)

    # 全部成功後才刪除 incoming 裡的 ZIP
    package.unlink()


def main():
    if not INCOMING.is_dir():
        print("找不到 incoming 資料夾")
        return

    packages = [
        p for p in INCOMING.iterdir()
        # 頁面資料更新包由 apply_site_update.py 處理，這裡不收
        if p.name != "physics_site_update_package.zip"
        and (p.is_dir() or p.is_symlink() or (p.is_file() and p.suffix.lower() == ".zip"))
    ]

    if not packages:
        print("沒有待處理的公告")
        return

    if len(packages) != 1:
        fail("一次只能上傳一份公告更新包")

    if packages[0].is_file():
        process_zip(packages[0])
    else:
        process(packages[0])


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"::error::{exc}", file=sys.stderr)
        sys.exit(1)
