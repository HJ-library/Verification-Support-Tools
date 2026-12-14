"""미배포 도구를 별도 디렉터리에 빌드하고 지문을 기록한다."""
import argparse
import hashlib
import json
import platform
import subprocess
from datetime import datetime, timezone
from pathlib import Path

import xlsxwriter

from tools.external_flash.generator import build as flash
from tools.modbus_tcp.generator import build as modbus
from .excel import Layout
from .guide import add_guide
from .history import ROOT, label, load_catalog, sync

BUILDERS = {"efst": flash, "mtst": modbus}


def git(*args):
    return subprocess.check_output(["git", *args], cwd=ROOT, encoding="utf-8").strip()


def generate(key, project, directory):
    current = project["history"][0]
    if "date" in current:
        raise ValueError("개발 빌드에는 미배포 버전이 필요합니다.")
    name = project["name"].replace(" ", "_")
    path = directory / f"{name}_{label(current)}.xlsx"
    with path.open("xb") as target, xlsxwriter.Workbook(target, {
        "strings_to_formulas": False, "strings_to_urls": False,
    }) as book:
        ui = Layout(book, project)
        BUILDERS[key](ui)
        add_guide(ui, key)
        ui.history()
    return path


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--sync-history", action="store_true", help="변경 이력 문서만 갱신")
    parser.add_argument("--out", type=Path, help="새 출력 폴더")
    parser.add_argument("--tool", choices=BUILDERS)
    args = parser.parse_args()
    catalog = load_catalog()
    sync(catalog, write=args.sync_history)
    if args.sync_history:
        return
    now = datetime.now(timezone.utc)
    directory = args.out or ROOT / "dist" / now.strftime("%Y%m%dT%H%M%S%fZ")
    directory.mkdir(parents=True, exist_ok=False)
    manifest = {
        "project": label(catalog["vst"]["history"][0]),
        "created_utc": now.isoformat(), "head": git("rev-parse", "HEAD"),
        "dirty": bool(git("status", "--porcelain")),
        "python": platform.python_version(), "xlsxwriter": xlsxwriter.__version__,
        "command": "python -m vst.build" + (f" --tool {args.tool}" if args.tool else ""),
        "files": {},
    }
    for key in ([args.tool] if args.tool else BUILDERS):
        project = catalog[key]
        path = generate(key, project, directory)
        manifest["files"][key] = {
            "version": label(project["history"][0]), "schema": project["schema"],
            "name": path.name, "sha256": hashlib.sha256(path.read_bytes()).hexdigest(),
        }
        print(path.resolve())
    (directory / "build.json").write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")


if __name__ == "__main__":
    main()
