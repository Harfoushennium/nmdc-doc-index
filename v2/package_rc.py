"""Assemble and verify a portable native desktop candidate; never publish Production/Latest."""
import argparse
import csv
import hashlib
import importlib.metadata
import json
import platform
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

PINNED_WEBVIEW2_SDK = "1.0.4258.31"
PINNED_WEBVIEW2_SHA256 = "56f7f4b8bf9aee4b8efefbbdd4f67d5f74ebd1b100ed0806da71bf76af481aa9"
REQUIRED_DESKTOP_FILES = (
    "Launch.exe",
    "NMDC.Engine.exe",
    "Launch.exe.config",
    "Microsoft.Web.WebView2.Core.dll",
    "Microsoft.Web.WebView2.WinForms.dll",
    "WebView2Loader.dll",
    "WebView2-LICENSE.txt",
    "WebView2-NOTICE.txt",
    "desktop-build.json",
)
FORBIDDEN_TEST_TOKENS = ("nativesmoke", "shellpolicytests")
UI_ASSETS = ("index.html", "app.js", "grid.js", "desktop_bridge.js", "style.css")


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def validate_native_build(built):
    built = Path(built)
    missing = [name for name in REQUIRED_DESKTOP_FILES if not (built / name).is_file()]
    if missing:
        raise ValueError("Missing required native desktop build file(s): " + ", ".join(missing))
    meta = json.loads((built / "desktop-build.json").read_text(encoding="utf-8-sig"))
    if meta.get("host_kind") != "CANDIDATE":
        raise ValueError("Refusing non-candidate host_kind: " + str(meta.get("host_kind")))
    if meta.get("sdk") != PINNED_WEBVIEW2_SDK or meta.get("sdk_sha256") != PINNED_WEBVIEW2_SHA256:
        raise ValueError("WebView2 SDK version or SHA-256 pin mismatch in desktop-build.json")
    launch_pin = meta.get("launch_sha256")
    engine_pin = meta.get("engine_sha256")
    if not isinstance(launch_pin, str) or not launch_pin or launch_pin.lower() != digest(built / "Launch.exe"):
        raise ValueError("Launch.exe SHA-256 missing or does not match desktop-build.json")
    if not isinstance(engine_pin, str) or not engine_pin or engine_pin.lower() != digest(built / "NMDC.Engine.exe"):
        raise ValueError("NMDC.Engine.exe SHA-256 missing or does not match desktop-build.json")
    # Build identity is compiled into the assembly, independently of mutable sidecar metadata.
    host_bytes = (built / "Launch.exe").read_bytes()
    if b"NMDC-DESKTOP-HOST-KIND:CANDIDATE" not in host_bytes or b"NMDC-DESKTOP-HOST-KIND:TEST_ONLY" in host_bytes:
        raise ValueError("Refusing missing or test-only compiled host identity")
    for path in built.rglob("*"):
        if path.is_symlink():
            raise ValueError("Build contains a symlink: " + path.name)
        lowered = path.name.casefold()
        if any(tok in lowered for tok in FORBIDDEN_TEST_TOKENS):
            raise ValueError("Test-only host artifact is forbidden in candidate package: " + path.name)
        rel_parts = [p.casefold() for p in path.relative_to(built).parts]
        if any(part in ("data", "state", "backups", "migration-evidence") for part in rel_parts):
            raise ValueError("Operational area in candidate: " + path.relative_to(built).as_posix())
        if path.is_file() and path.suffix.lower() in (".xlsx", ".xlsm", ".jsonl"):
            raise ValueError("Operational record/workbook in candidate: " + path.name)
    return meta


def verify_packaged_ui(built, root):
    """Fail packaging if any deployed UI file differs from the checked-out source.

    Compare exact working-tree bytes (including Windows checkout line endings).
    This is a provenance gate, not a claim of visual acceptance.
    """
    evidence = {}
    for name in UI_ASSETS:
        source = root / "v2" / name
        packaged = built / "_internal" / "v2" / name
        if not packaged.is_file() or not source.is_file():
            raise ValueError("Missing deployed UI asset: " + name)
        if packaged.read_bytes() != source.read_bytes():
            raise ValueError("Packaged UI asset differs from checked-out source: " + name)
        evidence[name] = digest(packaged)
    return evidence


def assemble(built, destination):
    root = Path(__file__).resolve().parents[1]
    if destination.exists():
        raise ValueError("Candidate destination already exists")
    desktop_meta = validate_native_build(built)
    commit = subprocess.check_output(["git", "rev-parse", "HEAD"], cwd=root, text=True).strip()
    dirty = subprocess.check_output(["git", "status", "--porcelain", "--untracked-files=no"], cwd=root, text=True)
    if dirty.strip():
        raise ValueError("Commit tracked release changes before pinning the candidate")
    ui_asset_hashes = verify_packaged_ui(built, root)
    shutil.copytree(built, destination)
    for name in ("Run-UAT.ps1", "UAT-GUIDE.md", "README.md"):
        shutil.copy2(root / "v2" / name, destination / name)
    notices = destination / "licenses"
    notices.mkdir()
    shutil.copy2(Path(sys.base_prefix) / "LICENSE.txt", notices / "Python-LICENSE.txt")
    shutil.copy2(destination / "WebView2-LICENSE.txt", notices / "WebView2-LICENSE.txt")
    shutil.copy2(destination / "WebView2-NOTICE.txt", notices / "WebView2-NOTICE.txt")
    for package in ("xlsxwriter", "pyinstaller"):
        distribution = importlib.metadata.distribution(package)
        found = False
        for item in distribution.files or []:
            if any(term in item.name.lower() for term in ("license", "copying", "notice")) and item.suffix.lower() not in (".py", ".pyc"):
                path = distribution.locate_file(item)
                if path.is_file():
                    shutil.copy2(path, notices / (package + "-" + item.name))
                    found = True
        if not found:
            raise ValueError("Missing third-party license: " + package)
    (notices / "NOTICE.txt").write_text(
        "Includes CPython and its bundled third-party components, XlsxWriter, PyInstaller bootloader, "
        f"and Microsoft Edge WebView2 SDK {PINNED_WEBVIEW2_SDK} assemblies/loader (Evergreen WebView2 Runtime and "
        ".NET Framework 4.7.2+ are PC prerequisites and are not installed automatically). See complete license texts. "
        "PyInstaller GPL includes its bootloader exception. Playwright is a build/test dependency and is not distributed. "
        "Application ownership and release approval remain with the repository owner.\n",
        encoding="utf-8",
    )
    plan = (root / "docs/architecture/NMDC-V2-FINAL-RELEASE-PLAN.md").read_text(encoding="utf-8")
    cases = re.findall(r"^\| ([FMEBPU]\d{2}) \| (.*?) \| (.*?) \|$", plan, re.M)
    if len(cases) != 46:
        raise ValueError("Acceptance contract must contain exactly 46 cases")
    with (destination / "ACCEPTANCE.csv").open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(["ID", "Verification", "Expected", "Build", "Machine", "Status", "Actual", "Evidence", "Finding"])
        writer.writerows([case[0], case[1], case[2], commit, "", "NOT RUN", "", "", ""] for case in cases)

    native_spec = (root / "docs/architecture/NMDC-V2-NATIVE-DESKTOP-SPEC.md").read_text(encoding="utf-8")
    native_cases = re.findall(r"^- (N\d{2}): (.*?) -> (.*?)$", native_spec, re.M)
    if len(native_cases) != 12:
        raise ValueError("Native desktop spec must contain exactly 12 cases (N01-N12)")
    with (destination / "ACCEPTANCE-NATIVE.csv").open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(["ID", "Verification", "Expected", "Build", "Machine", "Status", "Actual", "Evidence", "Finding"])
        writer.writerows([case[0], case[1], case[2], commit, "", "NOT RUN", "", "", ""] for case in native_cases)

    files = []
    for path in sorted(destination.rglob("*")):
        if path.is_symlink():
            raise ValueError("Package contains a symlink")
        if not path.is_file():
            continue
        rel = path.relative_to(destination).as_posix()
        if any(part.casefold() in ("data", "state", "backups", "migration-evidence") for part in path.relative_to(destination).parts):
            raise ValueError("Operational area in candidate")
        if path.suffix.lower() in (".xlsx", ".xlsm", ".jsonl"):
            raise ValueError("Operational record/workbook in candidate")
        if any(tok in path.name.casefold() for tok in FORBIDDEN_TEST_TOKENS):
            raise ValueError("Test-only host artifact in candidate")
        files.append({"path": rel, "bytes": path.stat().st_size, "sha256": digest(path)})
    manifest = {
        "schema": 2,
        "version": "Desktop-RC1-" + commit[:12],
        "status": "candidate - owner acceptance pending",
        "commit": commit,
        "ux_contract": "RC-NMDC-UX-001 v1.0",
        "ui_asset_sha256": ui_asset_hashes,
        "visual_acceptance": "NOT RUN unless supported by separate exact-build evidence",
        "desktop": {
            "host_kind": desktop_meta["host_kind"],
            "entrypoint": "Launch.exe",
            "engine": "NMDC.Engine.exe",
            "webview2_sdk": desktop_meta["sdk"],
            "webview2_sdk_sha256": desktop_meta["sdk_sha256"],
            "runtime_prerequisites": desktop_meta.get("runtime", ""),
        },
        "toolchain": {
            "python": platform.python_version(),
            "pyinstaller": importlib.metadata.version("pyinstaller"),
            "xlsxwriter": importlib.metadata.version("xlsxwriter"),
        },
        "files": files,
    }
    (destination / "manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
    archive = destination.with_suffix(".zip")
    if archive.exists():
        raise ValueError("Candidate ZIP already exists")
    with zipfile.ZipFile(archive, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as output:
        for path in sorted(destination.rglob("*")):
            if path.is_file():
                output.write(path, path.relative_to(destination).as_posix())
    with zipfile.ZipFile(archive) as check:
        assert check.testzip() is None
        assert set(check.namelist()) == {f["path"] for f in files} | {"manifest.json"}
        for entry in files:
            content = check.read(entry["path"])
            assert len(content) == entry["bytes"] and hashlib.sha256(content).hexdigest() == entry["sha256"]
    checksum = archive.with_suffix(".zip.sha256")
    checksum.write_text(digest(archive) + "  " + archive.name + "\n", encoding="ascii")
    print(json.dumps({"archive": str(archive), "sha256": digest(archive), "commit": commit, "files": len(files), "bytes": archive.stat().st_size}))


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("built", type=Path)
    parser.add_argument("destination", type=Path)
    args = parser.parse_args()
    assemble(args.built.resolve(), args.destination.resolve())
