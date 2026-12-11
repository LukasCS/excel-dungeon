"""Checks everything the README says, against the real thing.

    python tools/see_it_run.py

1. tests/check.py (410 games in LibreOffice, 120 in the formula evaluator) and tests/mutation_check.py (three wrong
   versions must be caught), in the ubuntu:24.04 Docker image with LibreOffice. This rebuilds excel-dungeon.xlsx.
2. On Windows with Microsoft 365 Excel and pywin32: the 410 games in a hidden Excel (tests/excel_check.py --all),
   the Power Query (tests/powerquery_check.py) and the macros of excel-dungeon.xlsm (tests/macro_check.py). Elsewhere (GitHub Actions) these are reported as not run.

Needs Docker. Exit code 1 when a check fails.
"""
import json
import pathlib
import re
import subprocess
import sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
SETUP = ("apt-get update -qq >/dev/null && apt-get install -y -qq --no-install-recommends libreoffice-calc-nogui python3-uno"
         " python3-pip >/dev/null 2>&1 && pip3 install -q --break-system-packages xlsxwriter openpyxl 2>/dev/null"
         " && python3 tests/check.py && python3 tests/mutation_check.py")
results = []


def check(name, good, detail=""):
    results.append(bool(good))
    print(("ok   " if good else "FAIL ") + name, detail, flush=True)


def libreoffice():
    ran = subprocess.run(["docker", "run", "--rm", "-v", f"{ROOT}:/src", "-w", "/src", "-e", "DEBIAN_FRONTEND=noninteractive",
                          "ubuntu:24.04", "sh", "-c", SETUP], capture_output=True, timeout=1500)
    said = ran.stdout.decode("utf-8", "replace")
    lo = re.search(r"LibreOffice games matching the reference: (\d+) of (\d+)", said)
    lam = re.search(r"LAMBDA games matching the reference: (\d+) of (\d+)", said)
    total = re.search(r"(\d+) passed, (\d+) failed", said)
    check("tests/check.py passes", total is not None and total.group(2) == "0", total.group(0) if total else said[-500:])
    check("410 of 410 games match in LibreOffice, cell by cell", lo is not None and lo.groups() == ("410", "410"))
    check("120 of 120 games match in the LAMBDA evaluator", lam is not None and lam.groups() == ("120", "120"))
    caught = re.findall(r"^(.+): caught$", said, re.M)
    check("all three wrong versions are caught (two 3-HP goblins, the old CHOOSE state)", ran.returncode == 0 and len(caught) == 3,
          "; ".join(caught))


def excel():
    try:
        import win32com.client  # noqa: F401
    except ImportError:
        print("not run: Excel parts need Windows with Excel and pywin32")
        return
    games = subprocess.run([sys.executable, str(ROOT / "tests" / "excel_check.py"), "--all"], capture_output=True, timeout=1200)
    said = games.stdout.decode("utf-8", "replace").strip()
    check("real Excel: 410 of 410 games match in both engines", games.returncode == 0 and " 410 of 410 games" in said, said.splitlines()[-1] if said else "")
    pq = subprocess.run([sys.executable, str(ROOT / "tests" / "powerquery_check.py")], capture_output=True, timeout=600)
    said = pq.stdout.decode("utf-8", "replace").strip()
    print("\n".join("     " + line for line in said.splitlines()[:-1]))
    check("real Excel: the Power Query loads a level that then plays correctly, and refuses a broken one",
          pq.returncode == 0, said.splitlines()[-1] if said else "")
    mac = subprocess.run([sys.executable, str(ROOT / "tests" / "macro_check.py")], capture_output=True, timeout=600)
    said = mac.stdout.decode("utf-8", "replace").strip()
    print("\n".join("     " + line for line in said.splitlines()[:-1]))
    check("real Excel: every macro of excel-dungeon.xlsm does what the README says", mac.returncode == 0,
          said.splitlines()[-1] if said else "")
    stored = json.loads((ROOT / "results" / "excel.json").read_text(encoding="utf-8"))
    check("results/excel.json records the run", stored["games"] == 410 and stored["matching"] == 410, f"Excel {stored['excel_version']}")


def main():
    libreoffice()
    excel()
    print(sum(results), "of", len(results))
    return 0 if all(results) else 1


if __name__ == "__main__":
    sys.exit(main())
