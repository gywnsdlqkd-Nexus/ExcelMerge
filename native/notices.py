"""잠긴 Windows 빌드 의존성의 고지문을 로컬 Cargo 원본에서 재현한다."""
import argparse
import hashlib
import os
from pathlib import Path
import subprocess
import tarfile
import tomllib


ROOT = Path(__file__).resolve().parent
OUTPUT = ROOT / "THIRD_PARTY_NOTICES.txt"
TARGET = "x86_64-pc-windows-gnu"


def packages():
    # Cargo.lock에는 현재 대상·기능에서 사용하지 않는 부품도 있다.
    cargo = Path.home() / ".cargo/bin/cargo.exe"
    tree = subprocess.check_output(
        [cargo, "tree", "--locked", "--offline", "--target", TARGET,
         "--edges", "normal,build", "--prefix", "none", "--color", "never"],
        cwd=ROOT, encoding="utf-8")
    used = {tuple(line.split()[:2]) for line in tree.splitlines()}
    lock = tomllib.loads((ROOT / "Cargo.lock").read_text(encoding="utf-8"))
    for pkg in lock["package"]:
        key = (pkg["name"], "v" + pkg["version"])
        if key in used:
            used.remove(key)
            if pkg["name"] != "excelmerge_native":
                yield pkg
    if used:
        raise ValueError(f"Cargo.lock 불일치 {used}")


def read_crate(pkg):
    key = pkg["name"] + "-" + pkg["version"]
    cache = Path(os.environ.get("CARGO_HOME", Path.home() / ".cargo")) / "registry/cache"
    for path in cache.glob("*/" + key + ".crate"):
        if hashlib.sha256(path.read_bytes()).hexdigest() == pkg["checksum"]:
            break
    else:
        raise ValueError(f"{key} 원본이 없거나 체크섬이 다릅니다.")
    with tarfile.open(path) as archive:
        def read(name):
            return archive.extractfile(key + "/" + name).read().decode("utf-8")

        meta = tomllib.loads(read("Cargo.toml"))["package"]
        files = {}
        for member in archive:
            name = member.name[len(key) + 1:]
            if member.isfile() and Path(name).name.upper().startswith(
                    ("LICENSE", "LICENCE", "COPYING", "COPYRIGHT", "UNLICENSE", "NOTICE")):
                files[name] = "\n".join(line.rstrip() for line in read(name).splitlines()).strip()
        if not files and key != "atoi_simd-0.17.0":
            raise ValueError(f"{key} 라이선스 본문 확인 필요")
        return meta["license"], files


def render():
    rows = ["ExcelMerge · Rust 확장 모듈의 외부 라이브러리", TARGET,
            "빌드 도구와 전이 의존성을 포함합니다. 동일한 원문은 번호로 연결합니다.", ""]
    crates = {(p["name"], p["version"]): read_crate(p) for p in packages()}
    # 이 배포본의 Cargo.toml은 MIT OR Apache-2.0을 명시하나 원문 파일은 없다.
    apache = crates["zopfli", "0.8.3"][1]["COPYING"]
    crates["atoi_simd", "0.17.0"][1]["Apache-2.0 (zopfli 0.8.3 COPYING)"] = apache
    texts = {}
    for (name, version), (license_id, files) in sorted(crates.items()):
        rows.append(f"{name} {version} — {license_id}")
        for filename, body in sorted(files.items()):
            number = texts.setdefault(body, len(texts) + 1)
            rows.append(f"    [{number}] {filename}")
    for body, number in texts.items():
        rows.extend(["", f"===== [{number}] =====", body])
    return "\n".join(rows) + "\n"


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--write", action="store_true", help="고지문을 새로 작성합니다.")
    args = parser.parse_args()
    expected = render()
    if args.write:
        OUTPUT.write_text(expected, encoding="utf-8", newline="\n")
    elif not OUTPUT.is_file() or OUTPUT.read_text(encoding="utf-8") != expected:
        raise SystemExit("네이티브 고지문이 없거나 다릅니다. native/notices.py --write 후 검토하세요.")
