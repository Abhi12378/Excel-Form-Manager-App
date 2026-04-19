"""
Pre-release checks for Excel Form Manager.
Run before packaging or distribution.
"""

from __future__ import annotations

import ast
import os
import re
import sys
import tempfile
from pathlib import Path
from importlib import metadata

ROOT = Path(__file__).resolve().parent
REQUIREMENTS = ROOT / "requirements.txt"
MAIN_FILE = ROOT / "main.py"
LOG_FILE = ROOT / "efm_app.log"


def parse_version(version: str) -> tuple[int, ...]:
    nums = re.findall(r"\d+", version)
    return tuple(int(x) for x in nums)


def parse_requirement(line: str):
    line = line.strip()
    if not line or line.startswith("#"):
        return None

    m = re.match(r"^([A-Za-z0-9_.-]+)(.*)$", line)
    if not m:
        return None

    name = m.group(1)
    spec = m.group(2).strip()
    return name, spec


def version_satisfies(installed: str, spec: str) -> bool:
    if not spec:
        return True

    installed_tuple = parse_version(installed)
    clauses = [x.strip() for x in spec.split(",") if x.strip()]

    for clause in clauses:
        if clause.startswith(">="):
            if installed_tuple < parse_version(clause[2:]):
                return False
        elif clause.startswith("<="):
            if installed_tuple > parse_version(clause[2:]):
                return False
        elif clause.startswith(">"):
            if installed_tuple <= parse_version(clause[1:]):
                return False
        elif clause.startswith("<"):
            if installed_tuple >= parse_version(clause[1:]):
                return False
        elif clause.startswith("=="):
            if installed_tuple != parse_version(clause[2:]):
                return False
    return True


def check_python_version(errors: list[str], warnings: list[str]):
    if sys.version_info < (3, 9):
        errors.append("Python 3.9+ is required.")
    elif sys.version_info < (3, 11):
        warnings.append("Python 3.11+ is recommended for best support lifecycle.")


def check_requirements(errors: list[str], warnings: list[str]):
    if not REQUIREMENTS.exists():
        errors.append("requirements.txt not found.")
        return

    for raw in REQUIREMENTS.read_text(encoding="utf-8").splitlines():
        parsed = parse_requirement(raw)
        if not parsed:
            continue

        pkg, spec = parsed
        try:
            installed = metadata.version(pkg)
        except metadata.PackageNotFoundError:
            errors.append(f"Missing dependency: {pkg}{spec}")
            continue

        if not version_satisfies(installed, spec):
            errors.append(f"Dependency out of range: {pkg} {installed} (expected {spec})")
        elif spec:
            warnings.append(f"Dependency OK: {pkg} {installed} matches {spec}")


def check_main_parses(errors: list[str]):
    if not MAIN_FILE.exists():
        errors.append("main.py not found.")
        return

    try:
        source = MAIN_FILE.read_text(encoding="utf-8")
        ast.parse(source)
    except Exception as exc:
        errors.append(f"main.py parse failed: {exc}")


def check_writable_paths(errors: list[str]):
    for path in [ROOT, LOG_FILE.parent]:
        if not os.access(path, os.W_OK):
            errors.append(f"Not writable: {path}")

    try:
        with tempfile.NamedTemporaryFile(prefix="efm_preflight_", suffix=".tmp", dir=ROOT, delete=True):
            pass
    except Exception as exc:
        errors.append(f"Could not create temporary file in app directory: {exc}")


def main() -> int:
    errors: list[str] = []
    warnings: list[str] = []

    check_python_version(errors, warnings)
    check_requirements(errors, warnings)
    check_main_parses(errors)
    check_writable_paths(errors)

    print("Excel Form Manager Preflight")
    print("============================")
    print(f"Python: {sys.version.split()[0]}")
    print(f"Project: {ROOT}")
    print("")

    if warnings:
        print("Warnings")
        print("--------")
        for item in warnings:
            print(f"- {item}")
        print("")

    if errors:
        print("Errors")
        print("------")
        for item in errors:
            print(f"- {item}")
        print("")
        print("Result: FAIL")
        return 1

    print("Result: PASS")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
