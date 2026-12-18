"""Read-only comparison of the frozen CLI's --help and --version on one runner."""

import math
import os
from pathlib import Path
import statistics
import subprocess
import sys
import tempfile
from time import perf_counter

ROOT = Path(__file__).resolve().parents[2]
BOOTSTRAP = ROOT / "oj_entry.py"
BASE = "f1e4415b26bd8975591484b6f1f538f8173dad7b"


def measure(exe: Path, arg: str, env: dict[str, str]) -> tuple[float, str]:
    start = perf_counter()
    res = subprocess.run(
        [str(exe), arg], cwd=exe.parent, env=env, capture_output=True,
        encoding="utf-8", errors="replace", timeout=30, check=True,
    )
    elapsed = (perf_counter() - start) * 1000
    if arg == "--help" and "usage:" not in res.stdout.lower():
        raise AssertionError("Package did not return help text")
    if arg == "--version" and not res.stdout.strip():
        raise AssertionError("Package did not return version text")
    if "[FAILED]" in res.stdout or "[FAILED]" in res.stderr:
        raise AssertionError("Bootstrap logged a failed import")
    return elapsed, res.stdout


def main() -> None:
    env = dict(os.environ)
    env.pop("OFFICE_JANITOR_BOOTSTRAP_DEBUG", None)
    candidate = BOOTSTRAP.read_bytes()
    baseline = subprocess.check_output(["git", "show", f"{BASE}:oj_entry.py"], cwd=ROOT)
    if baseline == candidate:
        raise AssertionError("No bootstrap difference to compare")
    with tempfile.TemporaryDirectory(prefix="janitor-startup-") as directory:
        root = Path(directory)
        variants = {}
        try:
            for label, src in (("baseline", baseline), ("candidate", candidate)):
                BOOTSTRAP.write_bytes(src)
                subprocess.run(
                    [sys.executable, "-m", "PyInstaller", "--clean", "--noconfirm",
                     "--distpath", str(root / label / "dist"),
                     "--workpath", str(root / label / "work"), "office-janitor.spec"],
                    cwd=ROOT, timeout=360, check=True,
                )
                variants[label] = root / label / "dist" / "office-janitor.exe"
        finally:
            BOOTSTRAP.write_bytes(candidate)
        for arg in ("--help", "-h", "--version"):
            reference = measure(variants["baseline"], arg, env)[1]
            candidate_text = measure(variants["candidate"], arg, env)[1]
            if reference != candidate_text:
                raise AssertionError(f"Fast CLI output changed for {arg}")
        print("Exact packaged stdout preserved for --help, -h and --version.")
        for arg in ("--help", "--version"):
            for _ in range(3):
                for exe in variants.values():
                    measure(exe, arg, env)
            samples = {label: [] for label in variants}
            for run in range(24):
                order = ("baseline", "candidate") if run % 2 == 0 else ("candidate", "baseline")
                for label in order:
                    samples[label].append(measure(variants[label], arg, env)[0])
            for label, elapsed in samples.items():
                p95 = sorted(elapsed)[math.ceil(len(elapsed) * 0.95) - 1]
                print(f"{arg} {label}: samples={len(elapsed)} p50_ms={statistics.median(elapsed):.2f} p95_ms={p95:.2f}")


if __name__ == "__main__":
    main()
