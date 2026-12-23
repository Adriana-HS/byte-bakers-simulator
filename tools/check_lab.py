"""Check the static lab using Chrome. Optionally pass Qiskit reference JSON with --reference."""
import argparse
import json
import math
from pathlib import Path
from tempfile import TemporaryDirectory

from playwright.sync_api import sync_playwright


def close(a, b):
    assert len(a) == len(b) and all(math.isclose(x, y, abs_tol=1e-10) for x, y in zip(a, b)), (a, b)


def check_reference(page, cases):
    for case in cases:
        args, expected = case["args"], case["expected"]
        if case["kind"] == "pair":
            got = page.evaluate("args => quantum.pair(...args)", args)
        else:
            got = page.evaluate("args => quantum.vector(...quantum.apply(...args))", args)
        close(got, expected)
    print(len(cases), "independent Qiskit comparisons")


def check_view(page, width, en, shots):
    lang = "en" if en else "es"
    suffix = "-en" if en else ""
    page.set_viewport_size({"width": width, "height": 820})
    page.goto(Path("docs/lab.html").resolve().as_uri() + "?lang=" + lang)
    page.evaluate("document.fonts.ready")
    assert page.locator("html").get_attribute("lang") == lang
    assert page.locator("#lab-byte .bb-friend").count() == 1
    assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
    page.locator("#measure").click()
    assert page.locator("#bars .labels b").nth(1).inner_text().startswith("0 / ")
    page.locator("#cx").uncheck()
    assert page.locator("#download").is_hidden()
    page.locator("#cx").check()
    page.select_option("#basis", "X")
    page.locator("#loss").press("End")
    assert page.locator(".labels span").all_text_contents() == ["25 %"] * 4
    for n in (10, 100, 1024, 10000):
        page.select_option("#shots", str(n))
        page.locator("#measure").click()
        counts = [int(v.split()[0]) for v in page.locator(".labels b").all_text_contents()]
        assert sum(counts) == n
    with TemporaryDirectory() as directory:
        with page.expect_download() as event:
            page.locator("#download").click()
        dest = Path(directory, "trial.json")
        event.value.save_as(dest)
        data = json.loads(dest.read_text(encoding="utf8"))
        assert data["counts"] == counts and data["basis"] == "X"
        assert data["probabilities"] == [.25] * 4 and data["shots"] == 10000
    if shots and width == 1300 and not en:
        page.screenshot(path=str(shots / "lab-es.png"), full_page=True)
    page.locator("#bloch").click()
    assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
    for sequence, expected in [("HH", 0), ("HSSH", 1), ("X", 1)]:
        page.locator("#reset").click()
        for gate in sequence:
            page.locator(f"[data-gate={gate}]").click()
        page.locator("#measure").click()
        assert page.locator(".labels b").nth(expected).inner_text().startswith("1024 / ")
    page.locator("#reset").click()
    for gate in "HT":
        page.locator(f"[data-gate={gate}]").click()
    if shots and width == 390 and en:
        page.screenshot(path=str(shots / "sphere-en.png"), full_page=True)
    page.locator("#language").click()
    assert page.locator("#single-controls").is_visible()
    assert page.locator("#theta").input_value() == "90" and page.locator("#phi").input_value() == "45"
    page.locator("#bell").click()
    assert page.locator("#basis").input_value() == "X" and page.locator("#loss").input_value() == "100"
    page.goto(Path(f"docs/bell{suffix}.html").resolve().as_uri() + "#theory")
    page.locator("details[open]#theory").wait_for(state="attached")
    for topic in ["hardware", "protocol", "architecture"]:
        page.locator(f'article a[href="#{topic}"]').click()
        page.locator(f"details[open]#{topic}").wait_for(state="attached")
        assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
    print(lang, width, "OK", flush=True)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--screenshots", type=Path)
    parser.add_argument("--reference", type=Path)
    args = parser.parse_args()
    if args.screenshots:
        args.screenshots.mkdir(exist_ok=True, parents=True)
    with sync_playwright() as pw:
        browser = pw.chromium.launch(channel="chrome")
        page = browser.new_page(reduced_motion="reduce")
        page.set_default_timeout(4500)
        errors = []
        page.on("pageerror", lambda e: errors.append(str(e)))
        page.on("requestfailed", lambda r: errors.append(r.url))
        for width, en in [(1300, False), (390, True), (320, False), (1024, True)]:
            check_view(page, width, en, args.screenshots)
        page.goto(Path("docs/lab.html").resolve().as_uri())
        if args.reference:
            cases = json.loads(args.reference.read_text(encoding="utf8"))
            assert len(cases) >= 84
            check_reference(page, cases)
        assert not errors, errors[:5]
        browser.close()


if __name__ == "__main__":
    main()
