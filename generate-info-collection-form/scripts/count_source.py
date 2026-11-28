#!/usr/bin/env python3
"""Count source lines, excluding vendor/build directories."""

from __future__ import annotations

import argparse
from collections import Counter
from pathlib import Path

CODE_EXT = {
    ".swift", ".kt", ".kts", ".java", ".m", ".mm", ".h", ".hpp", ".c", ".cc", ".cpp",
    ".cs", ".go", ".rs", ".py", ".rb", ".php", ".ts", ".tsx", ".js", ".jsx", ".vue",
    ".dart", ".lua", ".scala", ".sql", ".xml", ".gradle",
}

SKIP_DIRS = {
    ".git", "node_modules", "vendor", "dist", "build", "Pods", "DerivedData",
    ".next", ".nuxt", "coverage", "__pycache__", ".venv", "venv", "Carthage",
    "xcuserdata", ".idea", ".gradle", "target", "out", "miniprogram_npm",
}

LANG_NAME = {
    ".swift": "Swift", ".kt": "Kotlin", ".kts": "Kotlin", ".java": "Java",
    ".m": "Objective-C", ".mm": "Objective-C++", ".h": "C/C++头文件",
    ".c": "C", ".cc": "C++", ".cpp": "C++", ".hpp": "C++",
    ".cs": "C#", ".go": "Go", ".rs": "Rust", ".py": "Python",
    ".rb": "Ruby", ".php": "PHP", ".ts": "TypeScript", ".tsx": "TypeScript",
    ".js": "JavaScript", ".jsx": "JavaScript", ".vue": "Vue",
    ".dart": "Dart", ".lua": "Lua", ".scala": "Scala",
}


def iter_files(root: Path):
    for path in root.rglob("*"):
        if not path.is_file():
            continue
        if any(part in SKIP_DIRS for part in path.parts):
            continue
        if path.suffix.lower() not in CODE_EXT:
            continue
        yield path


def count_file(path: Path) -> int:
    try:
        text = path.read_text(encoding="utf-8", errors="ignore")
    except OSError:
        return 0
    return sum(1 for line in text.splitlines() if line.strip())


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--root", required=True)
    args = parser.parse_args()
    root = Path(args.root).expanduser().resolve()
    if not root.exists():
        raise SystemExit(f"路径不存在: {root}")

    by_ext: Counter[str] = Counter()
    total = 0
    files = 0
    for path in iter_files(root):
        n = count_file(path)
        total += n
        files += 1
        by_ext[path.suffix.lower()] += n

    print(f"root\t{root}")
    print(f"files\t{files}")
    print(f"loc\t{total}")
    print("by_language:")
    for ext, n in by_ext.most_common():
        print(f"  {LANG_NAME.get(ext, ext)}\t{n}")


if __name__ == "__main__":
    main()
