"""Validate the two root guides without fetching external resources."""
from collections import Counter
from html.parser import HTMLParser
from pathlib import Path
import re
import sys
from urllib.parse import unquote, urlsplit

from markdown_it import MarkdownIt

ROOT = Path(__file__).resolve().parents[1]
FILES = ("README.md", "README_EN.md")
MD = MarkdownIt("commonmark").enable("table")


class References(HTMLParser):
    def __init__(self):
        super().__init__()
        self.links = []
        self.errors = []

    def handle_starttag(self, tag, attrs):
        if tag in ("a", "img"):
            fields = dict(attrs)
            if tag == "img" and not (fields.get("alt") or "").strip():
                self.errors.append("image needs alternative text")
            self.links.append(fields.get("href" if tag == "a" else "src") or "")


def structure(source, errors):
    tokens = MD.parse(source)
    anchors = {}
    levels = []
    chapters = []
    lines = source.splitlines()
    for i, token in enumerate(tokens):
        if token.type == "fence":
            start, end = token.map
            if end <= start + 1 or not re.fullmatch(
                re.escape(token.markup[0]) + "{%d,}" % len(token.markup),
                lines[end - 1].strip(),
            ):
                errors.append(f"unclosed fence at line {start + 1}")
        if token.type != "heading_open":
            continue
        label = tokens[i + 1].content.strip()
        level = int(token.tag[1])
        if not label or level > (levels[-1] if levels else 0) + 1:
            errors.append(f"invalid heading: {label}")
        levels.append(level)
        slug = re.sub(r"[^\w -]", "", label.lower()).replace(" ", "-")
        if slug in anchors:
            errors.append(f"ambiguous heading: {label}")
        anchors[slug] = len(levels)
        if level == 2 and (number := re.match(r"(\d+)\. ", label)):
            chapters.append(int(number[1]))
    if levels.count(1) != 1 or chapters != list(range(1, 17)):
        errors.append("expected one title and chapters 1–16 in order")
    return levels, anchors


def check(guides):
    errors = []
    shapes = {}
    targets = {}
    for name, source in guides.items():
        problems = []
        shapes[name], anchors = structure(source, problems)
        refs = References()
        refs.feed(MD.render(source))
        problems.extend(refs.errors)
        other = FILES[1] if name == FILES[0] else FILES[0]
        if other not in refs.links or "cuantica/" + name not in refs.links:
            problems.append("missing language switch or localized lab")
        destinations = Counter()
        for link in refs.links:
            url = urlsplit(link)
            path = unquote(url.path)
            fragment = unquote(url.fragment)
            if url.scheme or url.netloc:
                if url.scheme != "https" or not url.netloc:
                    problems.append(f"unexpected URL: {link}")
                if url.netloc == "adriana-hs.github.io" and url.query == "lang=en":
                    url = url._replace(query="")
                destinations[url.geturl()] += 1
                continue
            if not path:
                if fragment not in anchors:
                    problems.append(f"missing anchor: {link}")
                destinations[("heading", anchors.get(fragment))] += 1
                continue
            target = (ROOT / path).resolve()
            if not target.is_relative_to(ROOT) or not target.exists():
                problems.append(f"missing local target: {link}")
                continue
            if fragment and target.suffix == ".md":
                _, linked = structure(target.read_text(encoding="utf8"), [])
                if fragment not in linked:
                    problems.append(f"missing anchor: {link}")
            destinations[path.replace("README_EN.md", "README.md"), fragment] += 1
        targets[name] = destinations
        errors.extend(f"{name}: {message}" for message in problems)
    es, en = FILES
    if shapes[es] != shapes[en]:
        errors.append("ES/EN sections differ")
    for a, b in ((es, en), (en, es)):
        if extra := targets[a] - targets[b]:
            errors.append(f"{b} lacks matching destinations: {list(extra)}")
    return errors


def read_guides():
    return {name: (ROOT / name).read_text(encoding="utf8") for name in FILES}


if __name__ == "__main__":
    issues = check(read_guides())
    if issues:
        sys.exit("\n".join(issues))
    print("ES/EN guides passed: Markdown, sections, anchors, assets and links.")
