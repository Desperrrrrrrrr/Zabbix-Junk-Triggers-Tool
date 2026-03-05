# -*- coding: utf-8 -*-
"""Перед сборкой увеличить APP_VERSION в zabbix_junk_triggers_tool.py.
Запуск: python bump_version.py [patch|minor|major]
  patch (по умолчанию) — мелкие правки, +0.00.001  (1.00.005 → 1.00.006)
  minor — средние,          +0.01.000 (minor+1, patch остаётся)  (1.00.005 → 1.01.005)
  major — значительные,     +1.00.000 (major+1, minor и patch остаются)  (1.01.005 → 2.01.005)
"""
import os
import re
import sys

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
MAIN_PY = os.path.join(SCRIPT_DIR, "zabbix_junk_triggers_tool.py")
PATTERN = re.compile(r'(APP_VERSION\s*=\s*)"(\d+)\.(\d+)\.(\d+)"')


def bump(bump_type: str) -> str:
    with open(MAIN_PY, "r", encoding="utf-8") as f:
        content = f.read()
    m = PATTERN.search(content)
    if not m:
        print("1.00.001", file=sys.stderr)
        return "1.00.001"
    prefix, major, minor, patch = m.group(1), int(m.group(2)), int(m.group(3)), int(m.group(4))
    if bump_type == "major":
        major += 1
    elif bump_type == "minor":
        minor += 1
        if minor > 99:
            minor = 0
            major += 1
    else:
        patch += 1
        if patch > 999:
            patch = 0
            minor += 1
            if minor > 99:
                minor = 0
                major += 1
    new_ver = f"{major}.{minor:02d}.{patch:03d}"
    new_line = f'{prefix}"{new_ver}"'
    content = PATTERN.sub(new_line, content, count=1)
    with open(MAIN_PY, "w", encoding="utf-8") as f:
        f.write(content)
    return new_ver


if __name__ == "__main__":
    kind = (sys.argv[1] if len(sys.argv) > 1 else "patch").strip().lower()
    if kind not in ("patch", "minor", "major"):
        kind = "patch"
    new_version = bump(kind)
    print(new_version)
