"""Check editorial scope and local navigation in the two generated Help editions."""

import argparse
from hashlib import sha256
from html import unescape
from html.parser import HTMLParser
import json
from pathlib import Path, PurePosixPath
import posixpath
import re
import unicodedata
from urllib.parse import unquote, urlsplit
from xml.etree import ElementTree


HELP = Path(__file__).resolve().parents[1]
DOCS = HELP / "docs"
BLOCKS = set("address article aside blockquote br div dl dt dd figcaption figure footer h1 h2 h3 h4 h5 h6 header hr li main nav ol p pre section table td th tr ul".split())
PROCESS = re.compile(
    r"BESHStatNG_CrossPlatform_MasterPlan"
    r"|\bcross-platform (?:master )?plan\b"
    r"|\bsoftware[- ]owner review\b"
    r"|\bPHASE_04A_CLOSED_BY_OWNER\b"
    r"|\b\d+ of \d+ (?:roadmap )?batches accepted\b"
    r"|\btracked in (?:batch )?10\.04\b"
    r"|\bowner (?:checks?|matching[- ]XLL retest|retests?|verification)\b"
    r"|\bowner[- ]authorized correction\b"
    r"|\bnative pixel acceptance\b"
    r"|\bscientific reconciliation and fit lifecycle\b",
    re.IGNORECASE,
)
INTERNAL_LINK = re.compile(
    r"(?:^|/)(?:planning(?:/|$)|BESHStatNG_CrossPlatform_MasterPlan[^/]*|docs/architecture/help-history(?:/|$))",
    re.IGNORECASE,
)
DASHES = str.maketrans({char: "-" for char in "‐‑‒–—−"})


def normalize(text):
    return " ".join(unicodedata.normalize("NFKC", unescape(text)).translate(DASHES).split())


class Page(HTMLParser):
    def __init__(self, html):
        super().__init__()
        self.article = []
        self.title = []
        self.visible = []
        self.descriptions = []
        self.links = []
        self.ids = set()
        self.canonical = None
        self.has_article = False
        self.in_article = False
        self.in_title = False
        self.suppressed = 0
        self.feed(html)
        self.close()

    def handle_starttag(self, tag, attributes):
        attrs = dict(attributes)
        if tag in {"script", "style", "template"}:
            self.suppressed += 1
        if tag == "article":
            self.in_article = self.has_article = True
        if tag == "title":
            self.in_title = True
        if attrs.get("id"):
            self.ids.add(attrs["id"])
        for attr in ("href", "src"):
            if attrs.get(attr):
                self.links.append(attrs[attr])
        for attr in ("alt", "title", "aria-label"):
            if attrs.get(attr):
                self.descriptions.append(attrs[attr])
        if tag == "link" and attrs.get("rel") == "canonical":
            self.canonical = attrs.get("href")
        if tag in BLOCKS:
            self.handle_data(" ")

    def handle_endtag(self, tag):
        if tag in BLOCKS:
            self.handle_data(" ")
        if tag == "article":
            self.in_article = False
        if tag == "title":
            self.in_title = False
        if tag in {"script", "style", "template"}:
            self.suppressed -= 1

    def handle_data(self, data):
        if self.suppressed:
            return
        self.visible.append(data)
        if self.in_article:
            self.article.append(data)
        if self.in_title:
            self.title.append(data)


def editorial_findings(text):
    normalized = normalize(text)
    for match in PROCESS.finditer(normalized):
        first = max(0, match.start() - 34)
        last = min(len(normalized), match.end() + 42)
        yield normalized[first:last]


def internal_link(target):
    url = urlsplit(unquote(unescape(target)))
    if url.netloc:
        host = url.netloc.lower().removeprefix("www.")
        path = url.path.lower()
        owned = host == "beshstat.eu" or (
            host in {"github.com", "raw.githubusercontent.com"}
            and path.startswith("/peterslezak/beshstatng/")
        )
        if not owned:
            return False
    return bool(INTERNAL_LINK.search(url.path))


def page_findings(page):
    # The visible text includes navigation and link labels, even on unlisted pages.
    for text in ("".join(page.visible), "".join(page.title), *page.descriptions):
        yield from editorial_findings(text)
    for link in page.links:
        if internal_link(link):
            yield f"internal planning link {link}"


def search_findings(entry):
    for field in ("title", "text"):
        # MkDocs search entries are HTML and may encode whitespace or entities.
        body = Page(entry.get(field, ""))
        yield from page_findings(body)
    if internal_link(entry.get("location", "")):
        yield f"internal planning search location {entry['location']}"


def target_path(source, link, edition):
    url = urlsplit(link)
    if url.scheme and url.scheme not in {"https", "http"}:
        return None
    path = unquote(url.path)
    if url.netloc or path.startswith("/"):
        series = f"/beshstatng/help/{edition}/"
        if not path.startswith(series) or (
            url.netloc and url.netloc.lower().removeprefix("www.") != "beshstat.eu"
        ):
            return None
        path = path.removeprefix(series) or "index.html"
    elif path:
        path = posixpath.normpath(posixpath.join(posixpath.dirname(source), path))
    else:
        path = source
    return path, unquote(url.fragment)


def existing_path(path, files):
    if path in files:
        return path
    index = str(PurePosixPath(path) / "index.html")
    return index if index in files else None


def inspect_site(site, edition):
    files = {path.relative_to(site).as_posix(): path for path in site.rglob("*") if path.is_file()}
    pages = {name: Page(path.read_text(encoding="utf-8")) for name,path in files.items() if name.endswith(".html")}
    problems = []
    for name in files:
        if name.startswith(("_meta/", "docs/architecture/", "planning/")):
            problems.append(f"{edition}/{name}: a maintainer source was published")
    for route,page in pages.items():
        name = f"{edition}/{route}"
        problems.extend(f"{name}: {finding}" for finding in page_findings(page))
        for link in page.links:
            target = target_path(route, link, edition)
            if target is None:
                continue
            path, anchor = target
            resolved = existing_path(path, files)
            if resolved is None:
                problems.append(f"{name}: missing link target {link}")
            elif anchor and resolved in pages and anchor not in pages[resolved].ids:
                problems.append(f"{name}: missing fragment {link}")
    search = json.loads(files["search/search_index.json"].read_text(encoding="utf-8"))["docs"]
    for entry in search:
        location = entry["location"]
        problems.extend(f"{edition} search {location}: {finding}" for finding in search_findings(entry))
        target = target_path("index.html", location, edition)
        if target is not None:
            path, anchor = target
            resolved = existing_path(path, files)
            if resolved not in pages or (anchor and anchor not in pages[resolved].ids):
                problems.append(f"{edition} search: invalid route {location}")
    required = {
        "methods/aalen-johansen/index.html": ("what-the-estimate-means",),
        "methods/fine-gray/index.html": ("six-subject-worked-control", "worked-example-with-six-subjects"),
        "implementation-status/index.html": ("products-and-contracts",),
    }
    for route,anchors in required.items():
        page = pages.get(route)
        if page is None:
            problems.append(f"{edition}: missing required page {route}")
            continue
        expected = "/beshstatng/help/"+edition+"/"+posixpath.dirname(route)+"/"
        if not page.canonical or urlsplit(page.canonical).path != expected:
            problems.append(f"{edition}/{route}: unexpected canonical URL {page.canonical}")
        for anchor in anchors:
            if anchor not in page.ids:
                problems.append(f"{edition}/{route}: missing compatible fragment #{anchor}")
    status_page = pages.get("implementation-status/index.html")
    if status_page and "Feature availability and limits" not in normalize("".join(status_page.title)):
        problems.append(f"{edition}/implementation-status: availability title is missing")
    downloads = {name: sha256(path.read_bytes()).hexdigest() for name,path in files.items()
                 if name.startswith("assets/data/")}
    counts = {
        "articles": sum(page.has_article for page in pages.values()),
        "html": len(pages),
        "search_entries": len(search),
        "downloads": len(downloads),
    }
    owner_uses = sum(len(re.findall(r"\bowner\b", normalize("".join(page.article)), re.I)) for page in pages.values())
    counts["whole_word_owner_in_articles"] = owner_uses
    return problems, downloads, counts


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--site-root", type=Path, default=HELP / ".site")
    args = parser.parse_args()
    props = ElementTree.parse(HELP.parent / "Directory.Build.props")
    version = next(node.text.strip() for node in props.iter() if node.tag.rsplit("}",1)[-1] == "BeshVersion")
    source = {"assets/data/"+path.relative_to(DOCS/"assets/data").as_posix():sha256(path.read_bytes()).hexdigest()
              for path in (DOCS/"assets/data").rglob("*") if path.is_file()}
    all_problems = []
    for edition in ("latest", "v"+version):
        problems, downloads, counts = inspect_site(args.site_root/edition,edition)
        for name in sorted(downloads.keys() | source.keys()):
            if downloads.get(name) != source.get(name):
                problems.append(f"{edition}/{name}: missing, extra or changed download bytes")
        print(edition, json.dumps(counts,sort_keys=True))
        all_problems.extend(problems)
    for error in all_problems:
        print(error)
    return int(bool(all_problems))


if __name__ == "__main__":
    raise SystemExit(main())
