"""선택한 도구를 새 디렉터리에 빌드하고 검증용 지문을 기록한다."""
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
    name = project["name"].replace(" ", "_")
    path = directory / f"{name}_{label(current)}.xlsx"
    with path.open("xb") as target, xlsxwriter.Workbook(target, {
        "strings_to_formulas": False, "strings_to_urls": False,
    }) as book:
        if "date" in current:
            # 같은 배포본을 다시 만들 때 생성 시각만으로 지문이 달라지지 않게 한다.
            book.set_properties({"created": datetime.combine(current["date"], datetime.min.time())})
        ui = Layout(book, project)
        BUILDERS[key](ui)
        add_guide(ui, key)
        ui.history()
    return path


def check_release(catalog, dirty, tool=None):
    if dirty:
        raise ValueError("배포 빌드는 변경 사항을 모두 커밋한 상태에서 실행하세요.")
    versions = {}
    for key in ([tool] if tool else BUILDERS):
        entry = catalog[key]["history"][0]
        if "date" not in entry:
            raise ValueError(f"{key} 배포일 누락")
        versions[key] = entry["version"]
    if not tool:
        suite = catalog["vst"]["history"][0]
        if "date" not in suite or versions != suite["tools"]:
            raise ValueError("통합 배포일 또는 도구 버전 조합을 확인하세요.")


def main():
    parser = argparse.ArgumentParser()
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--sync-history", action="store_true", help="변경 이력 문서만 갱신")
    mode.add_argument("--release", action="store_true", help="배포일과 소스 상태를 확인한 뒤 배포용 파일 생성")
    parser.add_argument("--out", type=Path, help="새 출력 폴더")
    parser.add_argument("--tool", choices=BUILDERS)
    args = parser.parse_args()
    catalog = load_catalog()
    sync(catalog, write=args.sync_history)
    if args.sync_history:
        return
    head = git("rev-parse", "HEAD")
    dirty = bool(git("status", "--porcelain"))
    if args.release:
        check_release(catalog, dirty, args.tool)
    now = datetime.now(timezone.utc)
    directory = args.out or ROOT / "dist" / now.strftime("%Y%m%dT%H%M%S%fZ")
    directory.mkdir(parents=True, exist_ok=False)
    manifest = {
        "project": label(catalog["vst"]["history"][0]),
        "created_utc": now.isoformat(), "head": head,
        "dirty": dirty, "release": args.release,
        "python": platform.python_version(), "xlsxwriter": xlsxwriter.__version__,
        "command": ("python -m vst.build" + (" --release" if args.release else "")
                    + (f" --tool {args.tool}" if args.tool else "")),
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
    if args.release and (git("rev-parse", "HEAD") != head or git("status", "--porcelain")):
        raise ValueError("빌드 도중 소스 상태가 바뀌어 배포 기록을 생성하지 않았습니다.")
    (directory / "build.json").write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")


if __name__ == "__main__":
    main()
