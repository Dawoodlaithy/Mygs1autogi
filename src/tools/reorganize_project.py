"""One-time migration record/script for the established workspace layout.

Moves only named project items and never overwrites destinations. Production
Input/Output are checked by SHA256 before and after and are not moved.
"""
import hashlib
import json
from pathlib import Path
import shutil

ROOT = Path(__file__).resolve().parents[2]
APP = ROOT / "src"
RECORDS = APP / "tests" / "artifacts" / "reorganization"


def digest(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def user_data():
    return {str(p.relative_to(ROOT)): {"bytes": p.stat().st_size, "sha256": digest(p)}
            for folder in (ROOT / "Input", ROOT / "Output")
            for p in folder.rglob("*") if p.is_file()}


def move(source, destination):
    source, destination = ROOT / source, ROOT / destination
    if not source.exists():
        return
    # Validate both absolute targets before directory moves. No link traversal.
    if not source.resolve().is_relative_to(ROOT) or not destination.resolve().is_relative_to(ROOT):
        raise ValueError(f"Move leaves workspace: {source} -> {destination}")
    if source.is_symlink() or source.is_junction():
        raise ValueError(f"Refusing to move a top-level link: {source}")
    if destination.exists():
        raise FileExistsError(destination)
    destination.parent.mkdir(parents=True, exist_ok=True)
    shutil.move(str(source), str(destination))
    print(f"Moved {source.relative_to(ROOT)} -> {destination.relative_to(ROOT)}", flush=True)


def main():
    before = user_data()
    # Move tests before creating the migration record beneath them.
    for name in ("main.py", "converter", "tests", "Reference", "pyproject.toml", "uv.lock", "README.md"):
        move(name, f"src/{name}")
    RECORDS.mkdir(parents=True, exist_ok=True)
    (RECORDS / "user-data-before.json").write_text(json.dumps(before, indent=2), encoding="utf-8")
    move("35820.xlsx", "src/tests/fixtures/35820.xlsx")
    comparisons = {}
    for name in ("Gysnc Sheet.xlsx", "GPC as of May 2026 v20260520 GB.xlsx"):
        loose, reference = ROOT / name, APP / "Reference" / name
        if loose.exists():
            comparisons[name] = {"root_sha256": digest(loose), "reference_sha256": digest(reference),
                                 "identical": digest(loose) == digest(reference)}
            # Preserve even identical originals; archive differing copies equally safely.
            move(name, f"src/Reference/archive/root-copies/{name}")
    (RECORDS / "reference-comparison.json").write_text(json.dumps(comparisons, indent=2), encoding="utf-8")
    for folder in list(ROOT.iterdir()):
        if folder.name == ".test-tmp" or folder.name.startswith("pytest-cache-files-"):
            move(folder.name, f"src/.cache/pytest/legacy/{folder.name}")
        elif folder.name == ".qa" or folder.name.startswith(".test-"):
            move(folder.name, f"src/tests/artifacts/{folder.name}")
    move(".uv-cache", "src/.cache/uv")
    move("__pycache__", "src/.cache/legacy-bytecode")
    after = user_data()
    assert before == after, "Production Input/Output integrity mismatch"
    (RECORDS / "user-data-after.json").write_text(json.dumps(after, indent=2), encoding="utf-8")
    print(f"Verified {len(after)} production input/output files unchanged. Old .venv retained pending replacement verification.")


if __name__ == "__main__":
    main()
