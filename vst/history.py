"""프로젝트와 도구별 문서 및 Excel에서 같은 변경 이력을 사용한다."""
import re
import tomllib
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DIRECTORIES = {"vst": ".", "efst": "tools/external_flash", "mtst": "tools/modbus_tcp"}


def label(entry):
    return "v" + entry["version"] + ("" if "date" in entry else "-dev")


def load_catalog(path=ROOT / "versions.toml"):
    with path.open("rb") as source:
        catalog = tomllib.load(source)
    if catalog.keys() != DIRECTORIES.keys():
        raise ValueError("도구 목록과 버전 원본이 일치하지 않습니다.")
    for key, project in catalog.items():
        if not project["history"] or not project["name"].strip():
            raise ValueError(key)
        if key != "vst" and not re.fullmatch(r"[0-9]+\.[0-9]+", project["schema"]):
            raise ValueError(f"{key} 설정 버전 오류")
        previous = None
        for entry in project["history"]:
            if not re.fullmatch(r"(?:0|[1-9][0-9]*)(?:\.(?:0|[1-9][0-9]*)){2}", entry["version"]):
                raise ValueError(f"{key} 버전 형식 오류")
            version = tuple(map(int, entry["version"].split(".")))
            if previous is not None and (version >= previous or "date" not in entry):
                raise ValueError(f"{key} 버전 중복, 순서 또는 배포일 오류")
            if "date" in entry and type(entry["date"]) is not date:
                raise ValueError(f"{key} 배포일 형식 오류")
            previous = version
            if not entry["changes"]:
                raise ValueError(f"{key} 변경 이력 누락")
            for kind, change, impact in entry["changes"]:
                if not all(field.strip() for field in (kind, change, impact)):
                    raise ValueError(f"{key} 변경 내용 또는 영향 누락")
    for entry in catalog["vst"]["history"]:
        for key, version in entry["tools"].items():
            if key == "vst" or not any(
                item["version"] == version and ("date" not in entry or "date" in item)
                for item in catalog[key]["history"]
            ):
                raise ValueError(f"통합 이력에 유효하지 않은 도구 버전 {key} {version}")
    return catalog


def markdown(project):
    lines = [f'# {project["name"]} 변경 이력', "", "<!-- versions.toml에서 자동 생성 -->"]
    for entry in project["history"]:
        lines += ["", f'## {label(entry)} ({entry.get("date", "미배포")})', ""]
        if "tools" in entry:
            lines += [", ".join(f"{k.upper()} v{v}" for k, v in entry["tools"].items()), ""]
        for kind, change, impact in entry["changes"]:
            lines.append(f"- **{kind}** {change} ({impact})")
    return "\n".join(lines) + "\n"


def sync(catalog, write=False):
    for key, project in catalog.items():
        target = ROOT / DIRECTORIES[key] / "CHANGELOG.md"
        expected = markdown(project)
        if write:
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_text(expected, encoding="utf-8", newline="\n")
        elif not target.exists() or target.read_text(encoding="utf-8") != expected:
            raise ValueError(f"{target.name} 불일치. python -m vst.build --sync-history 실행 필요")
