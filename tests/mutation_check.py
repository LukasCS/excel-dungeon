"""Shows that tests/check.py catches a wrong formula.

Copies the repo to a temporary folder, makes a goblin cost 3 HP instead of 2,
first in the plain-formula engine and then in the LAMBDA version, and runs
`check.py --quick` on each copy. Both runs must fail.
"""

import os
import shutil
import subprocess
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MUTATIONS = [
    ("plain-formula engine", '{P("M")}-IF({R("J")}="g",2,4)', '{P("M")}-IF({R("J")}="g",3,4)'),
    ("LAMBDA engine", 'INDEX(st,3)-IF(t="g",2,4)', 'INDEX(st,3)-IF(t="g",3,4)'),
]
all_caught = True
for label, old, new in MUTATIONS:
    tmp = tempfile.mkdtemp(prefix="dungeon-mutant-")
    copy = os.path.join(tmp, "repo")
    shutil.copytree(ROOT, copy, ignore=shutil.ignore_patterns(".git", "__pycache__", "*.xlsx"))
    src = os.path.join(copy, "build_workbook.py")
    text = open(src).read()
    if text.count(old) != 1:
        print(f"{label}: could not find the formula to change")
        all_caught = False
        continue
    open(src, "w").write(text.replace(old, new))
    r = subprocess.run([sys.executable, "tests/check.py", "--quick"], cwd=copy, capture_output=True, text=True)
    summary = [line for line in r.stdout.splitlines() if "matching" in line or "passed" in line]
    caught = r.returncode != 0
    all_caught &= caught
    print(f"{label} with a 3-HP goblin: {'caught' if caught else 'NOT caught'}")
    for line in summary:
        print("   ", line.strip())
    shutil.rmtree(tmp, ignore_errors=True)
sys.exit(0 if all_caught else 1)
