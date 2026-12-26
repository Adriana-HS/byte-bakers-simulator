"""Run with Playwright and Chrome from the repository root. No account required."""
import argparse
from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from threading import Thread

from playwright.sync_api import sync_playwright


class Quiet(SimpleHTTPRequestHandler):
    def log_message(self, *args):
        pass


def check(page, url, shots, lang, width):
    name = "index-en.html" if lang == "en" else "index.html"
    page.set_viewport_size({"width": width, "height": 840})
    page.goto(url + name, wait_until="domcontentloaded")
    page.wait_for_selector("#topicList button")
    page.evaluate("document.fonts.ready")
    assert page.evaluate("document.querySelector('.ucb').naturalWidth > 0")
    assert page.locator("html").get_attribute("lang") == lang
    assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
    assert page.locator("#sheetTabs button").count() == 6
    assert page.locator("#tree button").count() == 4
    if shots and (width == 390 or lang == "es"):
        page.screenshot(path=str(shots / f"console-{lang}-{width}.png"))
    page.keyboard.press("Tab")
    assert page.evaluate("document.activeElement.classList.contains('skip')")
    # Check both localized models across the full one-byte input range.
    assert page.evaluate("""() => {
      let count=0;
      for (const op of ['add','inc','err']) for(let a=0;a<256;a++) for(const c of [0,1]){
        const states=trace(op,a,c), final=states.at(-1);
        if (states.length !== ({add:10,inc:9,err:7})[op] ||
            final.AX !== (op==='err'?a:(a+1)%256) ||
            final.CF !== (op==='add'?Number(a===255):c) ||
            final.PC !== (op==='err'?36:2)) return -1;
        count++;
      }
      return count;
    }""") == 1536
    page.evaluate("go(steps.length-1)")
    assert page.locator("#decimal").inner_text().strip() == "0 · 00h"
    # Gallery, playback and storage are separate from the CPU teaching model.
    for index in range(6):
        page.evaluate("i=>slide(i)", index)
        page.wait_for_function("document.querySelector('#frame').naturalWidth>0")
    page.locator("#zoom").click()
    assert page.locator("#light").is_visible()
    page.keyboard.press("Escape")
    page.locator("#startOver").evaluate("b=>b.click()")
    for n, answer in enumerate([1, 1, 0, 2]):
        page.locator("#tree button").nth(n).evaluate("b=>b.click()")
        page.locator("#opts button").nth(answer).evaluate("b=>b.click()")
    assert page.evaluate("wins.size===4 && !!document.querySelector('.bb-gold')")
    page.reload(wait_until="domcontentloaded")
    page.wait_for_selector("#tree button")
    assert page.evaluate("wins.size===4")
    page.locator(".bb-friend").first.click()
    page.locator(".bb-hide").click()
    assert page.locator(".bb-restore").is_visible()
    page.locator(".bb-restore").click()
    page.locator("#search").fill("V16")
    assert page.locator("#topicList button").count() == 1
    page.locator("#search").fill("")
    for n in range(1,9):
        page.evaluate("n=>location.hash='pair-'+n", n)
        page.wait_for_function("n=>pair===n-1", arg=n)
        assert page.locator("#players .watch").count() == 2
        assert page.locator("#players .by img").count() == 2
        assert page.locator("#players .watch b").count() == 2
        for i in range(2):
            page.locator("#players .picture").nth(i).locator(".watch").evaluate("b=>b.click()")
            assert page.locator("#players iframe").count() == 1
    page.evaluate('showReel(1)')
    page.wait_for_function("document.getElementById('reel').readyState>=1")
    page.evaluate("showReel(0)")
    page.wait_for_function("document.getElementById('reel').readyState>=1")

    for prefix in ["manual", "bell"]:
        page.goto(url + name.replace("index",prefix), wait_until="domcontentloaded")
        page.evaluate("document.fonts.ready")
        assert page.evaluate("document.documentElement.scrollWidth<=innerWidth"), prefix
        if shots and prefix=="bell" and lang=="es" and width==1360:
            page.locator("#intro2").evaluate("el => el.scrollIntoView()")
            page.wait_for_timeout(300)
            page.screenshot(path=str(shots / "bell-es.png"))
        assert page.locator("article h2").count() >= (16 if prefix=="manual" else 9)
        if prefix == "manual":
            assert page.locator('article h2[id^="s"]').count() == 16
            assert page.locator('article h3').count() == 4
            assert page.locator('#carry + p img').evaluate("img => img.naturalWidth > 0")
            example = page.locator('#carry ~ pre').first.inner_text().strip()
            assert example == "MOV AX, 0xFF\nADD AX, 1\nHLT"
            assert page.locator('a[href*="/issues/137"]').count() == 0
            assert "excel/ByteBakers.xlsm" in page.locator("article").inner_text()
            assert "img/manual-ByteBakers" not in page.locator("article").inner_text()
        if prefix == "bell":
            assert "10–15 mK" in page.locator("article").inner_text()
    print(lang, width, "OK", flush=True)
    page.evaluate("localStorage.clear()")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--screenshots", type=Path)
    args = parser.parse_args()
    if args.screenshots:
        args.screenshots.mkdir(parents=True, exist_ok=True)
    server = ThreadingHTTPServer(("127.0.0.1", 0), partial(Quiet, directory="docs"))
    Thread(target=server.serve_forever, daemon=True).start()
    url = f"http://127.0.0.1:{server.server_port}/"
    with sync_playwright() as pw:
        browser = pw.chromium.launch(channel="chrome")
        page = browser.new_page(reduced_motion="reduce")
        page.set_default_timeout(6000)
        errors = []
        page.on("pageerror", lambda e: errors.append(str(e)))
        page.on("response", lambda r: errors.append(r.url) if r.status==404 else None)
        # Exercise the iframe handoff without sending requests to third parties.
        page.route("https://**/*", lambda route: route.abort())
        for lang, width in [("es",1360),("en",390),("en",1360),("es",390)]:
            check(page,url,args.screenshots,lang,width)
        page.goto(url+"?lang=en&recorrido=1#pair-8", wait_until="domcontentloaded")
        page.wait_for_function("document.documentElement.lang==='en' && pair===7")
        page.goto(url+"404.html?lang=en")
        assert page.locator("main a").get_attribute("href")=="index-en.html"
        assert not errors, errors[:8]
        browser.close()
    server.shutdown()


if __name__ == "__main__":
    main()
