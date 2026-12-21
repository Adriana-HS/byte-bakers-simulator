"""Render the two lab pages from the reviewed guides with markdown-it-py.

Run from the repository root. Before #158 merges, pass its branch as --ref.
"""
import argparse
import html
from pathlib import Path
import re
import subprocess

from markdown_it import MarkdownIt

REPO = "https://github.com/Adriana-HS/byte-bakers-simulator"
MATH = [
    "H = [[1,1],[1,−1]] / √2\n|00⟩ → (|00⟩ + |01⟩)/√2 → (|00⟩ + |11⟩)/√2",
    "X = [[0,1],[1,0]]    H = [[1,1],[1,−1]] / √2\nS = diag(1,i)      T = diag(1,exp(iπ/4))",
    "CX(0,1) = [[1,0,0,0],[0,0,0,1],[0,0,1,0],[0,1,0,0]]\nU†U = I",
]


def render(en, ref):
    name = "README_EN.md" if en else "README.md"
    path = Path("cuantica", name)
    source = (subprocess.check_output(["git", "show", f"{ref}:{path.as_posix()}"]).decode()
              if ref else path.read_text(encoding="utf-8"))
    language, tail, switch, other = ("en", "-en", "Español", "") if en else ("es", "", "English", "-en")
    title, back = ("Quantum computing", "Back to portal") if en else ("Cuántica", "Volver al portal")
    # Accessible, offline equivalents of the three display equations in the handout.
    equations = iter(MATH)
    source, n = re.subn(r"\$\$(.*?)\$\$", lambda _: "~~~\n" + next(equations) + "\n~~~", source, flags=re.S)
    if n != len(MATH):
        raise ValueError("Review the equation equivalents after changes to the guide")
    for original, replacement in {
        r"\lvert\Phi^+\rangle": "|Φ⁺⟩", "q_0": "q₀", "q_1": "q₁", r"\lvert0\rangle": "|0⟩", r"\lvert1\rangle": "|1⟩", "q_i": "qᵢ", "c_i": "cᵢ",
        "q_1q_0": "q₁q₀", "c_1c_0": "c₁c₀", "T_1": "T₁", "T_2": "T₂",
    }.items():
        source = source.replace("$" + original + "$", replacement)
    source = re.sub(r"\$(P\([^)]+\)[^$]+)\$", r"\1", source)
    source = re.sub(r"\x60{3}mermaid.*?\x60{3}",
                    "~~~\nCPU → " + ("control pulses → QPU → readout → bits" if en else
                    "pulsos de control → QPU → lectura → bits") + " → CPU\nCPU → Aer → CPU\n~~~",
                    source, flags=re.S)
    body = MarkdownIt().enable("table").render(source)
    body = body.replace("<table>", '<div class="scroll" tabindex="0"><table>').replace("</table>", "</table></div>")
    body = re.sub(r'href="README(?:_EN)?.md"', f'href="bell{other}.html"', body)
    body = body.replace('src="resultados/bell_circuit.png"', 'src="media/circuit.png"')
    body = body.replace('src="resultados/bell_histogram.png"', 'src="media/bell.png"')
    body = re.sub(r'href="(?!https:|bell(?:-en)?\.html)([^"]+)"',
                  lambda m: f'href="{REPO}/blob/develop/cuantica/{m[1]}"', body)
    ids = iter(["qubits", "phase", "pairs", "intro0", "intro1", "intro2", "intro3", "videos", "defense"])
    nav = []

    def chapter(match):
        anchor = next(ids)
        nav.append(f'<a href="#{anchor}">{match[1]}</a>')
        return f'<h2 id="{anchor}">{match[1]}</h2>'

    body = re.sub("<h2>(.+?)</h2>", chapter, body)
    if len(nav) != 9:
        raise ValueError("Expected nine lab headings")
    page = f"""<!doctype html>
<html lang="{language}">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Byte Bakers · {html.escape(title)}</title>
<link rel="stylesheet" href="base.css">
<link rel="stylesheet" href="docs.css">
<link rel="stylesheet" href="companion.css">
<script defer src="companion.js"></script>
</head>
<body id="top">
<header><div class="wrap">
<a class="logo" href="index{tail}.html"><img src="media/chef.png" alt="" width="42">Byte Bakers</a>
<a class="outline" id="language" href="bell{other}.html">{switch}</a>
</div></header>
<main class="wrap reader">
<aside><small>{title.upper()}</small>
<nav>{chr(10).join(nav)}</nav>
<a class="back" href="index{tail}.html#cuantica">← {back}</a>
<a class="back" href="index{tail}.html#pair-8">V15 + V16 →</a></aside>
<article>{body}<a href="#top">↑ {title}</a></article>
</main>
<script>
const sw = document.getElementById("language");
sw.onclick = () => {{ sw.hash = location.hash; }};
</script>
</body>
</html>
"""
    Path(f"docs/bell{tail}.html").write_text(page, encoding="utf-8", newline="\n")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--ref", help="Local Git revision containing the two lab guides")
    args = parser.parse_args()
    for english in (False, True):
        render(english, args.ref)
