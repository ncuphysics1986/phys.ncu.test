#!/usr/bin/env python3
"""Validate and apply the physics-admin ZIP to a static website checkout."""
import argparse
import io
import os
from pathlib import Path, PurePosixPath
import shutil
import sys
import zipfile
from openpyxl import load_workbook

EXCEL = {"faculty.xlsx", "research.xlsx", "student.xlsx", "highschool.xlsx"}
EXTRA = {"附件清單.json", "既有附件與連結索引.json", "部署說明.txt"}
GROUPS = {"faculty", "research", "student", "highschool"}
MAX_ITEM = 80 * 1024 * 1024
MAX_TOTAL = 200 * 1024 * 1024


def validate_member(entry):
    name = entry.filename
    path = PurePosixPath(name)
    if not name or name.startswith('/') or '\\' in name or '\x00' in name:
        raise ValueError(f"Invalid path: {name!r}")
    if any(part in ('', '.', '..') for part in name.split('/')):
        raise ValueError(f"Invalid path component: {name!r}")
    if entry.is_dir():
        raise ValueError(f"Directory records not allowed: {name!r}")
    if ((entry.external_attr >> 16) & 0o170000) == 0o120000:
        raise ValueError(f"Symlink prohibited: {name!r}")
    allowed = path.name in EXCEL and len(path.parts) == 1
    allowed |= path.name in EXTRA and len(path.parts) == 1
    allowed |= (len(path.parts) >= 5 and path.parts[0] == 'files'
                and path.parts[1] in GROUPS)
    if not allowed:
        raise ValueError(f"Unexpected ZIP item: {name!r}")
    if entry.file_size > MAX_ITEM:
        raise ValueError(f"Oversized file: {name!r}")
    return allowed


def apply(package: Path, site_root: Path):
    if not package.exists():
        raise FileNotFoundError(package)
    if not zipfile.is_zipfile(package):
        raise ValueError('Not a valid ZIP')
    site_root = site_root.resolve()
    with zipfile.ZipFile(package) as z:
        members = z.infolist()
        if not members:
            raise ValueError('Empty ZIP')
        seen = set()
        total = 0
        for m in members:
            validate_member(m)
            if m.filename in seen:
                raise ValueError(f'Duplicate item: {m.filename}')
            seen.add(m.filename)
            total += m.file_size
        if total > MAX_TOTAL:
            raise ValueError('Package too large')
        workbooks = EXCEL.intersection(seen)
        if not workbooks:
            raise ValueError('No recognized workbook')
        # Validate workbook content and known sheet schemas before writing ANY files.
        for name in sorted(workbooks):
            data = z.read(name)
            book = load_workbook(io.BytesIO(data), read_only=True, data_only=False)
            if not book.sheetnames:
                raise ValueError(f'No worksheets in {name}')
            book.close()
            # Do not silently replace a workbook with an unrelated workbook.
            previous = site_root / name
            if previous.exists():
                old = load_workbook(previous, read_only=True)
                new = load_workbook(io.BytesIO(data), read_only=True)
                if old.sheetnames != new.sheetnames:
                    raise ValueError(f'Worksheet names/order changed for {name}: {old.sheetnames!r} -> {new.sheetnames!r}')
                old.close(); new.close()
        # Confirm source directory exists before deploying.
        if not (site_root / 'index.html').is_file():
            raise ValueError('Run from repository website root containing index.html')
        for m in members:
            if m.filename in EXTRA:
                continue
            dest = (site_root / m.filename).resolve()
            if not dest.is_relative_to(site_root):
                raise ValueError(f'Path escaped checkout: {m.filename}')
            dest.parent.mkdir(parents=True, exist_ok=True)
            with z.open(m) as src, dest.open('wb') as target:
                shutil.copyfileobj(src, target)
            print('Applied:', m.filename)
    print(f'Updated {len(workbooks)} Excel workbook(s) and corresponding new attachments.')


if __name__ == '__main__':
    p = argparse.ArgumentParser()
    p.add_argument('zip_path', type=Path)
    p.add_argument('--site-root', type=Path, default=Path('.'))
    args = p.parse_args()
    try:
        apply(args.zip_path, args.site_root)
    except Exception as exc:
        print(f'Update rejected: {exc}', file=sys.stderr)
        sys.exit(1)
