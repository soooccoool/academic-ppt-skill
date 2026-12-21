#!/usr/bin/env python3
"""Build a clean marketplace zip for academic-ppt-skill and audit it for private data.

Usage: python scripts/package_skill.py [-o output.zip]
Default output: <repo parent>/release/academic-ppt-skill-v<version>.zip
"""
import argparse, hashlib, re, sys, zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SKILL_NAME = "academic-ppt-skill"

INCLUDE_DIRS = ["agents", "design", "engine", "examples", "resources", "scripts", "tests"]
INCLUDE_FILES = ["SKILL.md", "README.md", "LICENSE", "NOTICE.md", "CHANGELOG.md", "CONTRIBUTING.md"]
EXCLUDE_NAMES = {".git", ".github", ".gitignore", "__pycache__", ".pytest_cache", ".DS_Store", "Thumbs.db"}
EXCLUDE_SUFFIXES = {".pyc", ".pyo", ".pptx", ".ppt", ".pdf", ".zip", ".log", ".tmp"}

PRIVATE_PATTERNS = [
    ("email", r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"),
    ("windows-user-path", r"[A-Za-z]:[\\/]+Users[\\/]+"),
    ("secret-token", r"sk-[A-Za-z0-9_-]{16,}|ghp_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,}|AKIA[0-9A-Z]{16}|-----BEGIN [A-Z ]*PRIVATE KEY-----"),
    ("password-assignment", r"(?i)(password|passwd|api[_-]?key|secret|token)\s*[:=]\s*['\"][^'\"]{6,}['\"]"),
]
DEFAULT_BLOCKLIST = Path.home() / ".academic-ppt-release-blocklist.txt"


def blocklist_patterns(path):
    if not path.is_file():
        return []
    terms = [t.strip() for t in path.read_text(encoding="utf-8").splitlines() if t.strip() and not t.startswith("#")]
    return [("local-blocklist", re.escape(t)) for t in terms]
TEXT_SUFFIXES = {".md", ".txt", ".py", ".json", ".yaml", ".yml", ".toml", ".ini", ".csv", ".xml", ".html", ".js", ".css"}


def version():
    m = re.search(r"##\s*([0-9]+\.[0-9]+\.[0-9]+)", (ROOT / "CHANGELOG.md").read_text(encoding="utf-8"))
    return m.group(1) if m else "0.0.0"


def collect():
    files = []
    for name in INCLUDE_FILES:
        p = ROOT / name
        if p.is_file():
            files.append(p)
        else:
            print(f"[WARN] missing file: {name}")
    for d in INCLUDE_DIRS:
        base = ROOT / d
        if not base.is_dir():
            continue
        for p in sorted(base.rglob("*")):
            if not p.is_file():
                continue
            rel = p.relative_to(ROOT)
            if any(part in EXCLUDE_NAMES for part in rel.parts):
                continue
            if p.suffix.lower() in EXCLUDE_SUFFIXES:
                continue
            files.append(p)
    # tests: only fixtures + two test scripts; skip generated reports/pptx if any
    out = []
    for p in files:
        rel = p.relative_to(ROOT)
        if rel.parts[0] == "tests" and len(rel.parts) > 1 and rel.parts[1] == "outputs":
            continue
        out.append(p)
    return out


def audit(files, extra_patterns=()):
    problems = []
    patterns = PRIVATE_PATTERNS + list(extra_patterns)
    for p in files:
        rel = p.relative_to(ROOT).as_posix()
        if p.suffix.lower() not in TEXT_SUFFIXES:
            continue
        try:
            text = p.read_text(encoding="utf-8", errors="ignore")
        except OSError:
            continue
        for label, pat in patterns:
            for m in re.finditer(pat, text):
                line = text.count("\n", 0, m.start()) + 1
                snippet = text[m.start():m.end()].replace("\n", " ")[:60]
                problems.append(f"{rel}:{line}: {label}: {snippet}")
    skill = ROOT / "SKILL.md"
    if not skill.is_file():
        problems.append("SKILL.md missing")
    else:
        head = skill.read_text(encoding="utf-8")
        if not head.startswith("---"):
            problems.append("SKILL.md missing YAML frontmatter")
        if "name:" not in head.split("---", 2)[1]:
            problems.append("SKILL.md frontmatter missing name")
    return problems


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("-o", "--out", default=None)
    ap.add_argument("--list-only", action="store_true")
    ap.add_argument("--blocklist", default=str(DEFAULT_BLOCKLIST))
    a = ap.parse_args()
    files = collect()
    problems = audit(files, blocklist_patterns(Path(a.blocklist)))
    v = version()
    out = Path(a.out) if a.out else (ROOT.parents[2] / "ppt" / "release" / f"{SKILL_NAME}-v{v}.zip")
    print(f"skill={SKILL_NAME} version={v} files={len(files)}")
    for p in files:
        print("  +", p.relative_to(ROOT).as_posix())
    if problems:
        print("\nPRIVACY/SECURITY AUDIT FAILED:")
        for x in problems:
            print("  !", x)
        sys.exit(1)
    print("\nAudit passed: no emails, personal paths, known names, or secrets found.")
    if a.list_only:
        return
    out.parent.mkdir(parents=True, exist_ok=True)
    if out.exists():
        out.unlink()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for p in files:
            z.write(p, f"{SKILL_NAME}/{p.relative_to(ROOT).as_posix()}")
    # verify structure: single top-level folder with SKILL.md at its root
    with zipfile.ZipFile(out) as z:
        names = z.namelist()
        tops = {n.split("/", 1)[0] for n in names}
        assert tops == {SKILL_NAME}, tops
        assert f"{SKILL_NAME}/SKILL.md" in names
        assert not any(n.endswith("/") for n in names)
    digest = hashlib.sha256(out.read_bytes()).hexdigest()
    print(f"\nWrote {out} ({out.stat().st_size/1024:.1f} KB)")
    print(f"SHA256 {digest}")


if __name__ == "__main__":
    main()
