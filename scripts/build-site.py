#!/usr/bin/env python3
"""Build the static documentation site published to GitHub Pages.

    python3 scripts/build-site.py OUT_DIR

Renders docs/site/ and a fixed set of reference documents to HTML, keeps a
Markdown copy of each page next to it, and writes llms.txt, llms-full.txt and
sitemap.xml. Needs the `markdown` package. Fails on a link to a missing file.
The playground is copied into OUT_DIR/playground/ by the workflow.
"""

import html
import json
import posixpath
import re
import sys
from pathlib import Path

import markdown

ROOT = Path(__file__).resolve().parent.parent
BASE = "https://kent-tokyo.github.io/elixcee/"
REPO = "https://github.com/kent-tokyo/elixcee"

GUIDES = [
    "guides/run-vba-without-excel.md",
    "guides/run-vba-without-excel-ja.md",
    "guides/run-vba-without-excel-zh.md",
    "guides/recalculate-excel-formulas-python.md",
    "guides/python-excel-libraries.md",
    "guides/excel-mcp-server.md",
    "guides/test-vba-in-ci.md",
]
REFERENCE = [
    "quickstart.md",
    "quickstart-ja.md",
    "quickstart-zh.md",
    "tutorial-beginners.md",
    "tutorial-beginners-ja.md",
    "tutorial-beginners-zh.md",
    "openpyxl-migration.md",
    "pandas.md",
    "agent-contract.md",
    "ci-vba-diagnostics.md",
    "validate.md",
    "repair.md",
    "audit.md",
    "cjk.md",
    "european.md",
    "limits.md",
    "rust-api.md",
]


# Search descriptions for documents whose first paragraph does not make one.
DESCRIPTIONS = {
    "FUNCTIONS.md": "Which VBA statements, Excel objects and worksheet functions elixcee runs without Excel, and which it does not.",
    "openpyxl-migration.md": "Move an openpyxl script to elixcee.openpyxl to get formula recalculation and VBA without Excel.",
    "pandas.md": "Read and write Excel files with pandas through elixcee, without openpyxl.",
    "agent-contract.md": "JSON output and exit codes of the elixcee CLI, for scripts and AI agents.",
    "validate.md": "Find the problems that make Excel offer to repair an xlsx/xlsm file, without Excel.",
    "repair.md": "Repair a damaged xlsx/xlsm file without Excel and list every change made.",
    "audit.md": "Find broken formula patterns in a workbook and see what inserting, deleting or sorting rows would break.",
}


def pages():
    """Repository path of each source file -> path of the page on the site."""
    found = {"docs/site/index.md": "index.md"}
    found.update({f"docs/site/{name}": name for name in GUIDES})
    found.update({f"docs/{name}": name for name in REFERENCE})
    found["FUNCTIONS.md"] = "FUNCTIONS.md"
    return found


def rewrite_links(text, source, target, site):
    """Point relative links at the site page, or at GitHub if not published."""
    by_target = {t: s for s, t in site.items()}
    missing = []

    def replace(match):
        link = match.group(1)
        if re.match(r"[a-z]+:|#", link):
            return match.group(0)
        path, _, anchor = link.partition("#")
        in_repo = posixpath.normpath(posixpath.join(posixpath.dirname(source), path))
        on_site = posixpath.normpath(posixpath.join(posixpath.dirname(target), path))
        if on_site == "playground":
            url = posixpath.relpath("playground", posixpath.dirname(target) or ".") + "/"
        elif in_repo in site or (source.startswith("docs/site/") and on_site in by_target):
            dest = site.get(in_repo, on_site)
            url = posixpath.relpath(dest, posixpath.dirname(target) or ".")
        else:
            if not (ROOT / in_repo).exists():
                missing.append(f"{source}: {link}")
            kind = "tree" if (ROOT / in_repo).is_dir() else "blob"
            url = f"{REPO}/{kind}/main/{in_repo}"
        return f"]({url}{'#' + anchor if anchor else ''})"

    return re.sub(r"\]\(([^)\s]+)\)", replace, text), missing


def front_matter(text):
    meta = {}
    if text.startswith("---\n"):
        head, text = text[4:].split("\n---\n", 1)
        meta = dict(line.split(": ", 1) for line in head.splitlines())
    return meta, text


def describe(meta, body, target):
    title = meta.get("title")
    if not title:
        heading = re.search(r"^# (.+)$", body, re.M)
        title = re.sub(r"[`*]", "", heading.group(1)) if heading else target
    description = meta.get("description")
    if not description:
        for block in re.split(r"\n\s*\n", body):
            if block and block[0] not in "#|`>-*[!<":
                description = re.sub(r"\[([^\]]+)\]\([^)]*\)|[`*]", r"\1", block)
                description = " ".join(description.split())[:200]
                break
    lang = meta.get("lang") or (target[-5:-3] if target[-6:-3] in ("-ja", "-zh") else "en")
    return title, description or title, lang


STYLE = """body{font:16px/1.65 system-ui,sans-serif;max-width:52rem;margin:0 auto;padding:1rem;color:#1a1a1a;background:#fff}
pre{background:#f6f8fa;padding:.8rem;overflow-x:auto;border-radius:6px}code{font-size:.9em}
table{border-collapse:collapse;display:block;overflow-x:auto}td,th{border:1px solid #d0d7de;padding:.3rem .6rem;text-align:left}
nav,footer{font-size:.9rem}a{color:#0969da}
@media(prefers-color-scheme:dark){body{color:#e6e6e6;background:#111}pre{background:#1d1d1d}a{color:#6cb6ff}td,th{border-color:#444}}
"""


def render(target, body, title, description, lang):
    url = BASE + ("" if target == "index.md" else target[:-3] + ".html")
    up = "../" * target.count("/")
    data = {
        "@context": "https://schema.org",
        "@type": "SoftwareSourceCode" if target == "index.md" else "TechArticle",
        "headline" if target != "index.md" else "name": title,
        "description": description,
        "inLanguage": lang,
        "url": url,
    }
    if target == "index.md":
        data.update(
            codeRepository=REPO,
            programmingLanguage=["Rust", "Python"],
            runtimePlatform=["Linux", "macOS", "Windows"],
            license="https://opensource.org/license/mit",
        )
    md = markdown.Markdown(extensions=["tables", "fenced_code", "toc"])
    content = md.convert(body)
    content = re.sub(r'href="(?![a-z]+:)([^"#]*)\.md(#[^"]*)?"', lambda m: f'href="{m[1]}.html{m[2] or ""}"', content)
    esc = html.escape
    return f"""<!doctype html>
<html lang="{lang}">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{esc(title)}</title>
<meta name="description" content="{esc(description)}">
<link rel="canonical" href="{url}">
<link rel="alternate" type="text/markdown" href="{BASE + target}">
<meta property="og:title" content="{esc(title)}">
<meta property="og:description" content="{esc(description)}">
<meta property="og:url" content="{url}">
<script type="application/ld+json">{json.dumps(data, ensure_ascii=False).replace("<", chr(92) + "u003c")}</script>
<link rel="stylesheet" href="{up}style.css">
</head>
<body>
<nav><a href="{up}index.html">elixcee</a> · <a href="{up}playground/">Playground</a> · <a href="{REPO}">GitHub</a></nav>
<main>
{content}
</main>
<footer><hr><a href="{REPO}/blob/main/LICENSE">MIT license</a> · <a href="{up}llms.txt">llms.txt</a></footer>
</body>
</html>
""", url


def build(out):
    site = pages()
    out.mkdir(parents=True, exist_ok=True)
    (out / "style.css").write_text(STYLE, encoding="utf-8")
    missing, listed, urls = [], {}, []
    for source, target in site.items():
        meta, body = front_matter((ROOT / source).read_text(encoding="utf-8"))
        body, bad = rewrite_links(body, source, target, site)
        missing += bad
        title, description, lang = describe(meta, body, target)
        description = DESCRIPTIONS.get(target, description)
        page, url = render(target, body, title, description, lang)
        (out / target).parent.mkdir(parents=True, exist_ok=True)
        (out / target).write_text(body, encoding="utf-8")
        (out / target).with_suffix(".html").write_text(page, encoding="utf-8")
        listed[target] = (title, description, body)
        urls.append(url)
    if missing:
        sys.exit("broken links:\n  " + "\n  ".join(missing))

    index = listed["index.md"]
    lines = ["# elixcee", "", f"> {index[1]}", "",
             "Install with `pip install elixcee` (Python), `cargo add elixcee` (Rust) "
             "or `cargo install elixcee-mcp` (MCP server). It is not a full Excel "
             "replacement: check a workbook with `elixcee report book.xlsm`."]
    for heading, names in (("Guides", GUIDES), ("Reference", ["FUNCTIONS.md", *REFERENCE])):
        lines += ["", f"## {heading}", ""]
        lines += [f"- [{listed[n][0]}]({BASE}{n}): {listed[n][1]}" for n in names]
    (out / "llms.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    full = [listed[n][2].strip() for n in ["index.md", *GUIDES, "FUNCTIONS.md", *REFERENCE]]
    (out / "llms-full.txt").write_text("\n\n---\n\n".join(full) + "\n", encoding="utf-8")
    entries = "".join(f"<url><loc>{u}</loc></url>\n" for u in urls + [BASE + "playground/"])
    (out / "sitemap.xml").write_text(
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        f'<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n{entries}</urlset>\n',
        encoding="utf-8",
    )
    print(f"built {len(site)} pages into {out}")


if __name__ == "__main__":
    build(Path(sys.argv[1]).resolve())
