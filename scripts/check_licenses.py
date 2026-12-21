#!/usr/bin/env python3
"""Strict SPDX dependency license audit (zero GPL / AGPL / LGPL / MPL)."""

from __future__ import annotations

import argparse
import importlib.metadata as meta
import re
import sys
import tomllib
from pathlib import Path

ALLOWED_SPDX = {
    "MIT",
    "MIT-0",
    "MIT-CMU",
    "HPND",
    "APACHE-2.0",
    "BSD",
    "BSD-2-CLAUSE",
    "BSD-3-CLAUSE",
    "ISC",
    "PSF-2.0",
    "PYTHON-2.0",
    "POSTGRESQL",
    "0BSD",
}
FORBIDDEN_TOKENS = ("GPL", "AGPL", "LGPL", "MPL", "SSPL", "CPAL", "EPL")
TOKEN_RE = re.compile(r"\(|\)|\bAND\b|\bOR\b|[^()\s]+", re.IGNORECASE)


def _norm(atom: str) -> str:
    s = atom.strip().strip('"').strip("'").upper()
    if s.endswith(" LICENSE"):
        s = s[:-8].strip()
    return {
        "APACHE": "APACHE-2.0",
        "APACHE-2": "APACHE-2.0",
        "APACHE SOFTWARE LICENSE": "APACHE-2.0",
        "MIT LICENSE": "MIT",
        "BSD LICENSE": "BSD",
        "BSD 3-CLAUSE": "BSD-3-CLAUSE",
        "BSD 2-CLAUSE": "BSD-2-CLAUSE",
    }.get(s, s)


def _allowed(expr: str) -> bool:
    if not expr or not expr.strip():
        return False
    parts = [p for p in TOKEN_RE.findall(expr) if p.upper() not in ("(", ")", "AND", "OR")]
    if not parts:
        return False
    for p in parts:
        n = _norm(p)
        if any(bad in n for bad in FORBIDDEN_TOKENS):
            return False
        if n not in ALLOWED_SPDX:
            return False
    return True


def _extract_license(dist: meta.Distribution) -> str:
    md = dist.metadata
    for k in ("License-Expression", "License"):
        v = (md.get(k) or "").strip()
        if v and v.upper() != "UNKNOWN" and len(v) <= 120:
            return v
    for c in md.get_all("Classifier") or []:
        if c.startswith("License :: "):
            leaf = c.split(" :: ")[-1].strip()
            if leaf != "OSI Approved":
                return leaf
    return "UNKNOWN"


def _req_name(req_str: str) -> str | None:
    m = re.match(r"^([A-Za-z0-9_.-]+)", req_str.split(";", 1)[0].strip())
    return m.group(1).lower().replace("_", "-") if m else None


def _should_include(req_str: str) -> str | None:
    try:
        from packaging.requirements import Requirement

        req = Requirement(req_str)
        if req.marker is not None and not req.marker.evaluate():
            return None
        return req.name.lower().replace("_", "-")
    except Exception:
        return _req_name(req_str)


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--prod-from", type=Path, default=Path("pyproject.toml"))
    args = parser.parse_args()

    data = tomllib.loads(args.prod_from.read_text(encoding="utf-8"))
    queue = [n for r in data.get("project", {}).get("dependencies", []) if (n := _should_include(r))]
    visited: set[str] = set()
    violations: list[str] = []

    while queue:
        pkg = queue.pop(0)
        if pkg in visited:
            continue
        dist = meta.distribution(pkg)
        visited.add(pkg)
        lic = _extract_license(dist)
        if not _allowed(lic):
            violations.append(f"{pkg}: {lic}")
        for dep in dist.requires or []:
            if "extra" in dep:
                continue
            dn = _should_include(dep)
            if dn and dn not in visited:
                queue.append(dn)

    print(f"Python prod license audit checked {len(visited)} packages; violations={len(violations)}")
    if violations:
        for v in violations:
            print("VIOLATION:", v, file=sys.stderr)
        return 1
    print("OK: All dependencies satisfy MIT / Apache-2.0 / BSD / MIT-CMU policy.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
