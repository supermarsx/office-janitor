"""Require the complete Office Janitor release set and verify SHA-256 hashes."""

from __future__ import annotations

import argparse
import hashlib
from pathlib import Path


def manifest(directory: Path, version: str) -> bytes:
    names = {
        "office-janitor.exe",
        "office-janitor-setup.exe",
        "office-janitor.msi",
        f"office-janitor.{version}.0.nupkg",
        "config.example.json",
    }
    for pattern in ("*.whl", "*.tar.gz"):
        matches = list(directory.glob(pattern))
        if len(matches) != 1:
            raise ValueError(f"Expected exactly one {pattern}, found {len(matches)}")
        names.add(matches[0].name)
    rows = []
    for name in sorted(names):
        path = directory / name
        if not path.is_file() or path.stat().st_size == 0:
            raise ValueError(f"Missing or empty release artifact: {name}")
        digest = hashlib.sha256()
        with path.open("rb") as stream:
            for chunk in iter(lambda: stream.read(1024 * 1024), b""):
                digest.update(chunk)
        rows.append(f"{digest.hexdigest()}  {name}\n")
    return "".join(rows).encode("ascii")


def check(directory: Path, version: str, *, write: bool = False) -> None:
    expected = manifest(directory, version)
    for name in ("SHA256SUMS.txt", "checksums.sha256"):
        path = directory / name
        if write:
            path.write_bytes(expected)
        elif not path.is_file() or path.read_bytes() != expected:
            raise ValueError(f"Missing or mismatched checksum manifest: {name}")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("mode", choices=("write", "verify"))
    parser.add_argument("directory", type=Path)
    parser.add_argument("version")
    args = parser.parse_args()
    try:
        check(args.directory, args.version, write=args.mode == "write")
    except (OSError, ValueError) as error:
        parser.exit(1, f"{error}\n")


if __name__ == "__main__":
    main()
