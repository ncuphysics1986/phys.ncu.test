#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""物理系公告自動分類與更新工具。"""

from pathlib import Path
from urllib.parse import unquote
from openpyxl import load_workbook
import hashlib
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


def process(package):
    print(f"正在處理：{package.name}", flush=True)

    if package.is_symlink():
        fail("暫存資料夾不允許符號連結")

    source_excel = package / "news.xlsx"
    manifest = package / "發布審核清單.txt"

    if not source_excel.is_file() or not manifest.is_file():
        fail("缺少 news.xlsx 或發布審核清單.txt")

    zh_id, en_id = parse_manifest(manifest)
    links = verify_excel(source_excel, zh_id, en_id)
    attachments = collect_attachments(package)

    references = set()

    for link in links:
        relative = safe_local_path(link)
        if relative is None:
            continue

        references.add(relative)

        if (
            relative not in attachments
            and not (ROOT / relative).is_file()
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

    shutil.rmtree(package)

    print(f"中文公告：{zh_id}")
    if en_id:
        print(f"英文公告：{en_id}")
    print(f"新增附件：{len(copies)} 個")
    print("自動分類與更新成功！", flush=True)


def main():
    if not INCOMING.is_dir():
        print("找不到 incoming 資料夾")
        return

    packages = [
        p for p in INCOMING.iterdir()
        if p.is_dir() or p.is_symlink()
    ]

    if not packages:
        print("沒有待處理的公告")
        return

    if len(packages) != 1:
        fail("一次只能上傳一份公告更新包")

    process(packages[0])


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"::error::{exc}", file=sys.stderr)
        sys.exit(1)
