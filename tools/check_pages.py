"""Checks the browser page in docs/ (the workbook's formulas recalculated in the tab by HyperFormula).

    python tools/check_pages.py                      serve docs/ here and check it
    python tools/check_pages.py --url https://...    check the published page
    python tools/check_pages.py --shots DIR          also save a picture of the page

It copies excel-dungeon.xlsx and levels/level1.solution.txt into docs/ first: the page loads the real workbook.
50 games (tests/games.py: the 10 fixed ones and 40 random walks) are played on the page; every map square, the
status line, HP, gold and keys must be what dungeon/reference.py says.
"""
from __future__ import annotations

import argparse
import functools
import http.server
import shutil
import sys
import threading
from pathlib import Path

from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tests"))
sys.path.insert(0, str(ROOT))

from dungeon.reference import load_map, run, view  # noqa: E402
from games import make_games  # noqa: E402


def serve() -> tuple[str, http.server.ThreadingHTTPServer]:
    shutil.copyfile(ROOT / "excel-dungeon.xlsx", ROOT / "docs" / "excel-dungeon.xlsx")
    shutil.copyfile(ROOT / "levels" / "level1.solution.txt", ROOT / "docs" / "level1.solution.txt")
    handler = functools.partial(http.server.SimpleHTTPRequestHandler, directory=str(ROOT / "docs"))
    handler.log_message = lambda *a: None
    server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), handler)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    return f"http://127.0.0.1:{server.server_address[1]}/", server


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--url")
    parser.add_argument("--shots", type=Path)
    parser.add_argument("--channel", default=None)
    parser.add_argument("--random", type=int, default=40)
    args = parser.parse_args()
    url, server = (args.url, None) if args.url else serve()
    grid = load_map(str(ROOT / "levels" / "level1.txt"))
    solution = (ROOT / "levels" / "level1.solution.txt").read_text().strip()
    games = make_games(grid, solution, args.random)
    failures = []

    def check(ok: bool, what: str) -> None:
        print(("ok   " if ok else "FAIL ") + what)
        if not ok:
            failures.append(what)

    with sync_playwright() as p:
        browser = p.chromium.launch(channel=args.channel) if args.channel else p.chromium.launch()
        page = browser.new_page(viewport={"width": 1200, "height": 760})
        errors = []
        page.on("console", lambda m: errors.append(m.text) if m.type == "error" else None)
        page.on("pageerror", lambda e: errors.append(str(e)))
        response = page.goto(url)
        check(response is not None and response.status == 200, f"page answers 200 ({url})")
        page.wait_for_function("window.xlReady === true", timeout=120_000)
        print("     " + page.inner_text("#status"))
        check(page.evaluate("window.xlFormulas") > 8000, "more than 8,000 formulas loaded from the workbook")
        # Keys change the map.
        before = page.inner_text("#map")
        for key in ["ArrowDown", "ArrowDown", "ArrowDown", "ArrowRight", "ArrowRight", "ArrowRight"]:
            page.keyboard.press(key)
        check(page.input_value("#moves") == "DDDRRR" and page.inner_text("#map") != before, "arrow keys type DDDRRR and the map changes")
        bad = 0
        for g in games:
            got = page.evaluate("m => window.xlRun(m)", g)
            fin = run(grid, g)
            want_status = (f"You escaped! Score: {fin['gold'] + 5 * fin['hp']}" if fin["won"]
                           else "You died. Delete the moves to try again." if fin["hp"] <= 0 else "Exploring")
            same = (got["map"] == view(grid, fin) and got["status"] == want_status and got["gold"] == fin["gold"]
                    and got["keys"] == fin["keys"] and str(got["hp"]).startswith(f"{max(0, fin['hp'])} / 12"))
            if not same:
                bad += 1
                print(f"     differs for {g[:40]!r}: {got['status']!r} vs {want_status!r}")
                if bad == 1:
                    print("     page:", {k: v for k, v in got.items() if k != "map"}, "reference:", {k: fin[k] for k in ("hp", "gold", "keys")})
                    for a, b in zip(got["map"], view(grid, fin)):
                        print(f"     {a!r:28} {b!r}")
        check(bad == 0, f"{len(games) - bad} of {len(games)} games match dungeon/reference.py (map, status, HP, gold, keys)")
        page.click("#solve")
        page.wait_for_timeout(300)
        check(page.inner_text("#verdict") == "You escaped! Score: 80", "the stored solution wins with score 80: " + page.inner_text("#verdict"))
        if args.shots:
            args.shots.mkdir(parents=True, exist_ok=True)
            page.screenshot(path=str(args.shots / "play.png"), clip={"x": 0, "y": 0, "width": 1200, "height": 640})
        check(not errors, "no console errors" + ("" if not errors else ": " + " | ".join(errors[:3])))
        browser.close()
    if server:
        server.shutdown()
    print(f"{len(failures)} failed")
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
