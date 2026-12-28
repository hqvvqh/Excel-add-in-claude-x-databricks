"""The guides: every link, picture and heading they point to exists, the Vietnamese pages follow the English ones, and the version is right."""
import re
import unicodedata
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PAGES = [ROOT / "README.md", *sorted((ROOT / "docs").rglob("*.md"))]
PICTURE = (".png", ".gif")
bad = []


def check(ok, what):
    if not ok:
        bad.append(what)


def anchors(page):
    """The names that GitHub gives to the headings of a page."""
    text = re.sub(r"```.*?```", "", page.read_text(encoding="utf-8"), flags=re.S)
    names = []
    for heading in re.findall(r"^#+ (.+)$", text, re.M):
        name = "".join(c for c in re.sub(r"[*`]", "", heading).strip().lower() if c in " -_" or unicodedata.category(c)[0] in "LNM").replace(" ", "-")
        names.append(name + (f"-{n}" if (n := sum(x == name or re.fullmatch(re.escape(name) + r"-\d+", x) is not None for x in names)) else ""))
    return names


def links(page):
    text = re.sub(r"```.*?```|`[^`\n]*`", "", page.read_text(encoding="utf-8"), flags=re.S)
    return re.findall(r"\]\(([^)\s]+)\)", text) + re.findall(r'src="([^"]+)"', text)


for page in PAGES:
    name = page.relative_to(ROOT).as_posix()
    for link in links(page):
        if link.startswith("https://"):
            continue
        path, _, anchor = link.partition("#")
        target = (page.parent / path).resolve() if path else page
        if path and ROOT not in target.parents:  # a page of GitHub itself, such as the issues: two folders above the root
            check(re.fullmatch(r"issues|releases|releases/latest/download/Claude-x-Databricks\.zip", target.relative_to(ROOT.parent.parent).as_posix()), f"{name}: {link}")
            continue
        check(target.exists(), f"{name}: {link} does not exist")
        if anchor and target.exists():
            check(anchor in anchors(target), f"{name}: {link} has no such heading")

for page in sorted((ROOT / "docs" / "vi").glob("*.md")):
    english = ROOT / "README.md" if page.name == "README.md" else ROOT / "docs" / "en" / page.name
    pictures, headings = [[[Path(x).name.replace(".vi.", ".en.") for x in links(p) if x.endswith(PICTURE)] for p in (page, english)],
                          [[len(x) for x in re.findall(r"^#+(?= )", p.read_text(encoding="utf-8"), re.M)] for p in (page, english)]]
    check(pictures[0] == pictures[1], f"docs/vi/{page.name}: not the same pictures as the English page")
    check(headings[0] == headings[1], f"docs/vi/{page.name}: not the same headings as the English page")

version, newest = re.search(r'^VERSION = "(.+)"', (ROOT / "server" / "update.py").read_text(encoding="utf-8"), re.M)[1], re.search(r"^## (.+)$", (ROOT / "docs" / "CHANGELOG.md").read_text(encoding="utf-8"), re.M)[1]
check(version == newest, f"docs/CHANGELOG.md starts with {newest}, but the add-in is {version}")

used = {Path(x).name for p in PAGES for x in links(p) if x.endswith(PICTURE)}
for picture in (ROOT / "docs" / "images").glob("*"):
    check(picture.name in used, f"docs/images/{picture.name} is not used")

print("\n".join(bad) or f"PASS: {len(PAGES)} pages, {sum(len(links(p)) for p in PAGES)} links and pictures")
raise SystemExit(bool(bad))
