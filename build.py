#!/usr/bin/env python3
"""Turns the lab spreadsheet into the website.

    python build.py             writes the website to _site/
    python build.py --preview   writes a single-page preview to _preview/

Content comes from the Google Sheet in the SHEET_URL setting if there is one,
otherwise from content/lab-content.xlsx. Nobody should need to edit this file
to update the site.
"""
import csv, datetime, hashlib, html, io, json, os, re, shutil, sys, time, urllib.error, urllib.parse, urllib.request
from pathlib import Path

from openpyxl import load_workbook
from PIL import Image, ImageOps

ROOT = Path(__file__).resolve().parent
PREVIEW = "--preview" in sys.argv
OUT = ROOT / ("_preview" if PREVIEW else "_site")
PAGES = [("", "Home"), ("team", "Team"), ("projects", "Projects"),
         ("publications", "Publications"), ("news", "News"), ("media", "Media")]
TABS = {"Settings": "Setting", "Research": "Title", "People": "Name", "Projects": "Title",
        "Publications": "Title", "News": "Headline"}
warnings = []


def warn(message):
    warnings.append(message)


# ---------- reading the spreadsheet ----------

def fetch(url):
    request = urllib.request.Request(url, headers={"User-Agent": "lab-site-builder"})
    for attempt in range(3):
        try:
            with urllib.request.urlopen(request, timeout=30) as response:
                return response.read()
        except OSError:
            if attempt == 2:
                raise
            time.sleep(3 * (attempt + 1))


def open_workbook():
    url = os.environ.get("SHEET_URL", "").strip()
    if not url:
        return load_workbook(ROOT / "content" / "lab-content.xlsx", data_only=True)
    google = re.search(r"/spreadsheets/d/([\w-]+)", url)
    if google:
        url = f"https://docs.google.com/spreadsheets/d/{google[1]}/export?format=xlsx"
    try:
        data = fetch(url)
    except urllib.error.HTTPError as error:
        if error.code not in (401, 403, 404):
            raise
        data = b""
    if data[:2] != b"PK":
        sys.exit("Could not read the Google Sheet. In the sheet choose Share > General access > "
                 "Anyone with the link > Viewer, then run this again.")
    return load_workbook(io.BytesIO(data), data_only=True)


def text(value):
    if value is None:
        return ""
    if isinstance(value, (datetime.datetime, datetime.date)):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).replace("\r\n", "\n").strip()


def read_tabs():
    book, data = open_workbook(), {}
    for tab, key in TABS.items():
        if tab not in book.sheetnames:
            sys.exit(f'The spreadsheet has no tab called "{tab}". Tabs must keep their names.')
        rows = [[text(c) for c in row] for row in book[tab].iter_rows(values_only=True)]
        head = rows[0] if rows else []
        if key not in head:
            sys.exit(f'The "{tab}" tab needs a column called "{key}" in its first row.')
        items = [dict(zip(head, row)) for row in rows[1:] if any(row)]
        data[tab] = [i for i in items if i.get("Hide", "").lower() not in ("yes", "y", "x", "true")]
    return data


def back_up(data):
    """Readable copies of every tab, so each change has a history on GitHub."""
    folder = ROOT / "content" / "backup"
    folder.mkdir(parents=True, exist_ok=True)
    for tab, rows in data.items():
        if rows:
            with open(folder / f"{tab.lower()}.csv", "w", newline="", encoding="utf-8") as f:
                writer = csv.DictWriter(f, fieldnames=[k for k in rows[0] if k], extrasaction="ignore")
                writer.writeheader()
                writer.writerows(rows)


def fill_from_doi(pub):
    """A row holding only a DOI gets the rest of its citation from Crossref."""
    doi = re.sub(r"^(https?://(dx\.)?doi\.org/|doi:\s*)", "", pub.get("DOI", ""), flags=re.I)
    pub["DOI"] = doi
    if pub.get("Title") or not doi:
        return
    store = ROOT / "content" / "backup" / "doi.json"  # answers are kept, so a paper never vanishes when Crossref is down
    known = json.loads(store.read_text(encoding="utf-8")) if store.exists() else {}
    if doi in known:
        for column, value in known[doi].items():
            pub[column] = pub.get(column) or value
        return
    try:
        work = json.loads(fetch("https://api.crossref.org/works/" + urllib.parse.quote(doi)))["message"]
    except (OSError, ValueError, KeyError) as error:
        warn(f"Publications: could not look up DOI {doi} ({error}). The paper is left out for now.")
        return

    def author(a):
        if "family" not in a:
            return a.get("name", "")
        return f'{a["family"]} {"".join(p[0] for p in re.split(r"[ -]", a.get("given", "")) if p)}'.strip()

    date = (work.get("published-print") or work.get("published") or work.get("issued") or {})
    volume, issue = work.get("volume", ""), work.get("issue", "")
    pages = work.get("page") or work.get("article-number") or ""
    found = {
        "Title": re.sub(r"<[^>]+>|\s+", " ", re.sub(r"</?i>", "*", (work.get("title") or [""])[0])).replace("  ", " ").strip(),
        "Authors": ", ".join(author(a) for a in work.get("author", [])),
        "Journal": html.unescape((work.get("container-title") or [""])[0]),
        "Year": str((date.get("date-parts") or [[""]])[0][0] or ""),
        "Details": f'{volume}{f"({issue})" if issue else ""}{": " if volume and pages else ""}{pages}' or "",
        "Type": "Book or chapter" if "book" in work.get("type", "") else "Article",
    }
    known[doi] = found
    store.parent.mkdir(parents=True, exist_ok=True)
    store.write_text(json.dumps(known, ensure_ascii=False, indent=1), encoding="utf-8")
    for column, value in found.items():
        pub[column] = pub.get(column) or value


# ---------- small formatting helpers ----------

esc = lambda s: html.escape(str(s), quote=True)


def safe_url(url):
    url = url.strip()
    return url if re.match(r"(https?://|mailto:)", url) else ""


def rich(s):
    """Plain text plus [links](https://...), **bold**, "- " lists and blank-line paragraphs."""
    def inline(t):
        t = esc(t)
        t = re.sub(r"\[([^\]]+)\]\((https?://[^\s)]+)\)", r'<a href="\2">\1</a>', t)
        return re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", t)
    out, items = [], []
    for line in s.split("\n") + [""]:
        line = line.strip()
        if line.startswith("- "):
            items.append(f"<li>{inline(line[2:])}</li>")
            continue
        if items:
            out.append(f"<ul>{''.join(items)}</ul>")
            items = []
        if line:
            out.append(f"<p>{inline(line)}</p>")
    return "".join(out)


# Animals named in paper titles, shown in italics. For a genus that is not listed
# here, write *Genus species* with asterisks in the sheet.
GENERA = """Apodemus Artibeus Cabassous Carollia Centropomus Coendou Dasypus Didelphis Dipus Dryadonycteris
Eptesicus Histiotus Leopardus Leptodactylus Lontra Macrophyllum Manis Marmosops Micronycteris Molossops Myotis
Nasua Natalus Niviventer Nyctinomops Orientallactaga Speothos Sylvilagus Tolypeutes Trachops Trichechus Uroderma""".split()
LATIN = re.compile(rf"\b(?:{'|'.join(GENERA)})\b(?: \([A-Z][a-z]+\)(?= [a-z]))?(?: [a-z]{{2,}}(?:us|is|a|um|i|er|os|ys|ae|ans|ens)\b)?")


def title_text(title):
    """A paper title with the animals' Latin names in italics."""
    t = esc(title)
    if "*" in t:
        return re.sub(r"\*([^*]+)\*", r"<em>\1</em>", t)
    return LATIN.sub(lambda m: f"<em>{m[0]}</em>", t)


def pairs(cell):
    """One entry per line, written as: first | second"""
    for line in cell.split("\n"):
        if line.strip():
            a, _, b = line.partition("|")
            yield a.strip(), b.strip()


def slug(s):
    s = s.lower().translate(str.maketrans("áàâãäéèêíìóòôõöúùûüçñ", "aaaaaeeeiiooooouuuucn"))
    return re.sub(r"[^a-z0-9]+", "-", s).strip("-")


def when(item):
    shown = item.get("Date shown", "")
    if shown:
        return "" if shown.lower() == "none" else shown
    d = item.get("Date", "")
    for pattern, style in (("%Y-%m-%d", "%B {day}, %Y"), ("%Y-%m", "%B %Y"), ("%Y", "%Y")):
        try:
            date = datetime.datetime.strptime(d, pattern)
            return date.strftime(style).replace("{day}", str(date.day))
        except ValueError:
            pass
    if d:
        warn(f'News: the date "{d}" is not like 2026-07-15 or 2026-07.')
    return d


# ---------- pictures ----------

made = {}


def picture(name, width):
    """Shrinks a picture and returns its address, or "" if it cannot be used.
    A name is a file in photos/ or a link, including a Google Drive share link."""
    if not name:
        return ""
    if (name, width) in made:
        return made[name, width]
    made[name, width] = ""
    try:
        if re.match(r"https?://", name):
            drive = re.search(r"drive\.google\.com/.*?(?:/d/|[?&]id=)([\w-]+)", name)
            link = f"https://drive.google.com/uc?export=download&id={drive[1]}" if drive else name
            source, stem = io.BytesIO(fetch(link)), hashlib.sha1(name.encode()).hexdigest()[:12]
        else:
            source = (ROOT / "photos" / name).resolve()
            if not source.is_relative_to(ROOT / "photos"):
                raise OSError("outside the photos folder")
            stem = slug(str(Path(name).with_suffix("")))
        image = ImageOps.exif_transpose(Image.open(source))
        if image.mode in ("RGBA", "LA", "P"):
            image = image.convert("RGBA")
            ground = Image.new("RGBA", image.size, "white")
            image = Image.alpha_composite(ground, image)
        image = image.convert("RGB")
        image.thumbnail((width, width * 2))
        target = OUT / "photos" / f"{stem}-{width}.jpg"
        target.parent.mkdir(parents=True, exist_ok=True)
        image.save(target, quality=82, optimize=True, progressive=True)
        made[name, width] = f"photos/{target.name}"
    except OSError as error:
        warn(f'Picture "{name}" could not be used: {type(error).__name__}. For a Google Drive picture, '
             "check that it is shared with anyone who has the link.")
    return made[name, width]


def img(name, width, alt, cls=""):
    src = picture(name, width)
    return f'<img src="{{root}}{src}" alt="{esc(alt)}" loading="lazy"{f" class={cls}" if cls else ""}>' if src else ""


def gallery(cell, title):
    shots = [(p, c) for p, c in pairs(cell) if picture(p, 1400) and picture(p, 640)]
    if not shots:
        return ""
    figures = "".join(
        f'<figure><a href="{{root}}{picture(p, 1400)}" data-zoom>{img(p, 640, c or title)}</a>'
        f'{f"<figcaption>{esc(c)}</figcaption>" if c else ""}</figure>' for p, c in shots)
    buttons = ('<div class="move"><button type="button" data-move="-1" aria-label="Previous photos">←</button>'
               '<button type="button" data-move="1" aria-label="More photos">→</button></div>') if len(shots) > 2 else ""
    return f'<div class="gallery n{min(len(shots), 3)}"><div class="strip" tabindex="0" aria-label="Photos: {esc(title)}">{figures}</div>{buttons}</div>'


# ---------- pages ----------

def link(page):
    if PREVIEW:
        return "#" + (page or "home")
    return "{root}" + (page + "/" if page else "")


def head(title, intro=""):
    return f'<header class="top"><h1>{esc(title)}</h1>{rich(intro)}</header>'


def publication(p, names):
    who = esc(p["Authors"])
    for name in names:
        who = re.sub(rf"(?<!\w){re.escape(esc(name))}(?!\w)", f"<b>{esc(name)}</b>", who)
    url = safe_url(p.get("Link", "")) or (f'https://doi.org/{p["DOI"]}' if p["DOI"] else "")
    title = f'<a href="{esc(url)}">{title_text(p["Title"])}</a>' if url else title_text(p["Title"])
    where = f'<i>{esc(p["Journal"])}</i>' + (f', {esc(p["Details"])}' if p.get("Details") else "")
    marks = "".join(f"<mark>{esc(h.strip())}</mark>" for h in p.get("Highlight", "").split(",") if h.strip())
    press = [f'<a href="{esc(safe_url(u))}">{esc(n)}</a>' for n, u in pairs(p.get("Coverage", "")) if safe_url(u)]
    press = f'<details><summary>In the press ({len(press)})</summary><p>{", ".join(press)}</p></details>' if press else ""
    return (f'<li class="pub" data-year="{esc(p["Year"])}" data-topics="{esc(p.get("Topics", ""))}" data-type="{esc(p["Type"])}">'
            f'<h3>{title}</h3><p class="who">{who}</p><p class="where">{where} ({esc(p["Year"])}) {marks}</p>{press}</li>')


def story(n):
    url = safe_url(n.get("Link", ""))
    date = when(n)
    more = f'<p><a class="go" href="{esc(url)}">{esc(n.get("Link text") or "Read more")}</a></p>' if url else ""
    return (f'<article class="story" id="{slug(n["Headline"])[:60]}" data-kind="{esc(n["Category"])}"><div class="words">'
            f'{f"<time>{esc(date)}</time>" if date else ""}<h2>{esc(n["Headline"])}</h2>{rich(n.get("Text", ""))}{more}</div>'
            f'{gallery(n.get("Photos", ""), n["Headline"])}</article>')


def page_home(d, s):
    def card(n):
        first = next((p for p, _ in pairs(n.get("Photos", "")) if picture(p, 640)), "")
        page = "news" if n["Category"] == "News" else "media"
        target = f'#{slug(n["Headline"])[:60]}'
        return (f'<a class="card" href="{link(page) + ("" if PREVIEW else target)}">{img(first, 640, "")}'
                f'<time>{esc(when(n) or n["Category"])}</time><h3>{esc(n["Headline"])}</h3></a>')
    names = [n for p in d["People"] for n in re.split(r",\s*", p.get("Name in papers", "")) if n]
    areas = "".join(
        f'<article class="area"><div><h3>{esc(r["Title"])}</h3><p class="tag">{esc(r.get("Tagline", ""))}</p>{rich(r["Text"])}</div>'
        f'<a class="plate" href="{{root}}{picture(r.get("Picture", ""), 1400)}" data-zoom>{img(r.get("Picture", ""), 900, r["Title"] + " figure")}</a></article>'
        for r in d["Research"])
    return (f'<div class="hero"><img src="{{root}}{picture(s.get("Front page photo", ""), 1800)}" alt="{esc(s.get("Front page photo description", ""))}">'
            f'<div><h1>{esc(s["Front page headline"])}</h1></div></div>'
            f'<section class="band lead{" opened" if s.get("Opening sentence") else ""}">'
            f'{f"""<p class="opening">{esc(s["Opening sentence"])}</p>""" if s.get("Opening sentence") else ""}{rich(s["Introduction"])}</section>'
            f'<section class="band tint"><div class="row"><h2>Latest from the lab</h2><a class="go" href="{link("news")}">All news</a></div>'
            f'<div class="cards">{"".join(card(n) for n in d["News"][:3])}</div></section>'
            f'<section class="band"><h2>What we study</h2>{areas}</section>'
            f'<section class="band tint"><div class="row"><h2>Recent papers</h2><a class="go" href="{link("publications")}">All {len(d["Publications"])} publications</a></div>'
            f'<ol class="pubs">{"".join(publication(p, names) for p in [p for p in d["Publications"] if p["Type"] == "Article"][:4])}</ol></section>')


def page_team(d, s):
    out, groups = head("The team"), {}
    for p in d["People"]:
        groups.setdefault(p.get("Group") or "Members", []).append(p)
    for group in sorted(groups, key=lambda g: g == "Alumni"):
        if group == "Alumni":
            people = "".join(f'<li><b>{esc(p["Name"])}</b>{"".join(", " + esc(p[c]) for c in ("Role", "Affiliation", "Years") if p.get(c))}</li>' for p in groups[group])
            out += f'<section class="band"><h2>Alumni</h2><ul class="alumni">{people}</ul></section>'
            continue
        cards = ""
        for p in groups[group]:
            links = "".join(f'<a href="{esc(safe_url(p[c]))}">{esc(c)}</a>' for c in ("Google Scholar", "ResearchGate", "Website") if safe_url(p.get(c, "")))
            mail = f'<a href="mailto:{esc(p["Email"])}">{esc(p["Email"])}</a>' if p.get("Email") else ""
            note = rich(p["Note"]) if p.get("Note") else ""
            bio = rich(p.get("Bio", "")) + note
            lead = group == "Principal investigator"
            bio = f'<div class="bio">{bio}</div>' if lead else (f'<details class="bio"><summary>About {esc(p["Name"].split()[0])}</summary>{bio}</details>' if bio else "")
            face = img(p.get("Photo", ""), 640, p["Name"]) or '<span class="noface" aria-hidden="true"></span>'
            role = ", ".join(esc(p[c]) for c in ("Role", "Affiliation") if p.get(c))
            cards += (f'<article class="person{" pi" if lead else ""}">{face}<div><h3>{esc(p["Name"])}</h3><p class="role">{role}</p>'
                      f'<p class="links">{mail}{links}</p>{bio}</div></article>')
        title = "" if group == "Principal investigator" else f"<h2>{esc(group)}</h2>"
        out += f'<section class="band">{title}<div class="people">{cards}</div></section>'
    return out


def page_projects(d, s):
    out = head("Projects")
    for status in ("Ongoing", "Past"):
        block = ""
        for p in (p for p in d["Projects"] if (p.get("Status") or "Ongoing") == status):
            papers = [q for q in d["Publications"] if p["Title"].lower() in [t.lower() for t, _ in pairs(q.get("Project", ""))]]
            listed = "".join(f'<li>{publication(q, [])[publication(q, []).index("<h3>") + 4:].split("</h3>")[0]} <span>{esc(q["Journal"])}, {esc(q["Year"])}</span></li>' for q in papers)
            listed = f'<details><summary>Related publications ({len(papers)})</summary><ul>{listed}</ul></details>' if papers else ""
            photo = next(pairs(p.get("Picture", "")), ("", ""))
            shot = img(photo[0], 900, photo[1] or p["Title"])
            shot = f'<figure>{shot}{f"<figcaption>{esc(photo[1])}</figcaption>" if photo[1] else ""}</figure>' if shot else ""
            block += f'<article class="project{" withphoto" if shot else ""}"><h3>{esc(p["Title"])}</h3><div>{rich(p["Text"])}{listed}</div>{shot}</article>'
        if block:
            out += f'<section class="band{" tint" if status == "Past" else ""}"><h2>{status} projects</h2>{block}</section>'
    return out


def page_publications(d, s):
    names = [n for p in d["People"] for n in re.split(r",\s*", p.get("Name in papers", "")) if n]
    pubs = d["Publications"]
    counts, topics = {}, {}
    for p in pubs:
        counts[p["Year"]] = counts.get(p["Year"], 0) + 1
        for t in filter(None, (t.strip() for t in p.get("Topics", "").split(","))):
            topics[t] = topics.get(t, 0) + 1
    top = max(counts.values(), default=1)
    bars = "".join(f'<button type="button" data-year="{esc(y)}" aria-pressed="false" aria-label="{esc(y)}: {n} publications">'
                   f'<b>{n}</b><i style="height:{n / top * 100:.0f}%"></i><span>’{esc(y)[-2:]}</span></button>' for y, n in sorted(counts.items()))
    chips = "".join(f'<button type="button" data-topic="{esc(t)}" aria-pressed="false">{esc(t)} <small>{n}</small></button>'
                    for t, n in sorted(topics.items(), key=lambda x: -x[1]))
    covers = "".join(f'<figure>{img(p["Cover picture"], 480, "Cover of " + p["Journal"])}</figure>' for p in pubs if p.get("Cover picture"))
    covers = f'<section class="covers" aria-label="Journal and book covers"><div class="strip" tabindex="0">{covers}</div></section>' if covers else ""
    listed, year = "", None
    for p in pubs:
        if p["Year"] != year:
            year = p["Year"]
            listed += f'{"</ol></section>" if listed else ""}<section class="year"><h2>{esc(year)}</h2><ol class="pubs">'
        listed += publication(p, names)
    return (head("Publications") + covers +
            f'<section class="band finder"><label for="q">Search titles, authors and journals</label><input id="q" type="search" placeholder="armadillo, Dasypus, 2021…" autocomplete="off">'
            f'<div class="chips">{chips}</div><div class="bars">{bars}</div>'
            f'<div class="row"><p id="count" role="status">{len(pubs)} publications</p><button type="button" id="clear" hidden>Clear filters</button></div></section>'
            f'<div class="band list">{listed}</ol></section></div>')


def page_news(d, s):
    return head("News") + '<div class="band">' + "".join(story(n) for n in d["News"] if n["Category"] == "News") + "</div>"


def page_media(d, s):
    items = [n for n in d["News"] if n["Category"] != "News"]
    kinds = list(dict.fromkeys(n["Category"] for n in items))
    tabs = "".join(f'<button type="button" data-kind="{esc(k)}" aria-pressed="false">{esc(k)}</button>' for k in kinds)
    return head("Media and outreach") + f'<div class="band"><div class="chips kinds">{tabs}</div>{"".join(map(story, items))}</div>'


def shell(s, page, title, body, root):
    nav = "".join(f'<a href="{link(p)}"{" aria-current=page" if p == page else ""}>{n}</a>' for p, n in PAGES)
    phone = re.sub(r"[^\d+]", "", s.get("Phone", ""))
    about = " ".join(s["Introduction"].split())[:155]
    search = ('<meta name="claude:search" content="Preview of a redesigned research lab website: home, team, projects, publications, news and media. '
              'Visitors search and filter publications by year or animal group, open bios and browse field photos.">') if PREVIEW else ""
    full = f'{title} · {s["Lab name"]}' if title != "Home" else s["Lab name"]
    out = f'''<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><title>{esc(full)}</title>{search}
<meta name="viewport" content="width=device-width,initial-scale=1"><meta name="description" content="{esc(about)}…">
<link rel="icon" href="{{root}}assets/mark.png"><link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,500;1,500&amp;family=Lato:ital,wght@0,400;0,700;1,400&amp;display=swap">
<link rel="stylesheet" href="{{root}}assets/style.css"></head><body>
<a class="skip" href="#main">Skip to content</a>
<nav class="site"><a class="brand" href="{link("")}"><i></i><b>{esc(s["Lab name"])}</b></a><button type="button" id="menu" aria-expanded="false" aria-controls="links">Menu</button><div id="links">{nav}</div></nav>
<main id="main">{body}</main>
<footer><div class="quilt"></div><div class="band"><p><b>{esc(s["Lab name"])}</b><br>{esc(s["Institution"])}<br>{esc(s["Address"])}</p>
<p><a href="mailto:{esc(s["Email"])}">{esc(s["Email"])}</a><br><a href="tel:{phone}">{esc(s["Phone"])}</a></p><div>{rich(s.get("Footer note", ""))}</div></div></footer>
<dialog id="zoom"><button type="button" aria-label="Close">×</button><img alt=""><p></p></dialog>
<script src="{{root}}assets/site.js"></script></body></html>'''
    return out.replace("{root}", root)


# ---------- checks that catch slips before visitors do ----------

def check(d):
    seen_link, seen_title = {}, {}
    titles = {p["Title"].lower() for p in d["Projects"]}
    for p in d["Publications"]:
        short = p["Title"][:60]
        url = p.get("Link", "")
        if not url and not p["DOI"]:
            warn(f'Publications: no link for "{short}" ({p["Year"]}).')
        if url and not safe_url(url):
            warn(f'Publications: the link for "{short}" does not start with https://.')
        if "token=" in url:
            warn(f'Publications: the link for "{short}" is a temporary download link that will expire.')
        if url and url in seen_link:
            warn(f'Publications: "{short}" has the same link as "{seen_link[url]}".')
        seen_link.setdefault(url, short)
        if p["Title"].lower() in seen_title:
            warn(f'Publications: "{short}" is listed twice.')
        seen_title[p["Title"].lower()] = 1
        if not re.fullmatch(r"(19|20)\d\d", p["Year"]):
            warn(f'Publications: "{short}" needs a four-digit year.')
        for t, _ in pairs(p.get("Project", "")):
            if t.lower() not in titles:
                warn(f'Publications: "{short}" names a project that is not in the Projects tab: "{t}".')
    for p in d["People"]:
        if p.get("Email") and not re.fullmatch(r"[^@\s]+@[^@\s]+\.[a-z]{2,}", p["Email"]):
            warn(f'People: the email for {p["Name"]} looks wrong: {p["Email"]}')
        if p.get("Group") != "Alumni" and not p.get("Photo"):
            warn(f'People: {p["Name"]} has no photo.')


def main():
    d = read_tabs()
    if "--backup" in sys.argv:
        back_up(d)
    s = {r["Setting"]: r.get("Value", "") for r in d["Settings"]}
    # Used until the sheet has its own "Opening sentence" row. A row with an empty Value hides it.
    s.setdefault("Opening sentence", "We study how mammals evolve, how they spread across the world, "
                                     "and why some survive while others vanish.")
    needed = ("Lab name", "Institution", "Address", "Email", "Phone", "Introduction", "Front page headline")
    missing = [k for k in needed if not s.get(k)]
    if missing:
        sys.exit("The Settings tab is missing: " + ", ".join(missing))
    for tab, key in TABS.items():
        if tab == "Publications":
            for p in d[tab]:
                fill_from_doi(p)
        d[tab] = [r for r in d[tab] if r.get(key)]
        for r in d[tab]:
            for column in ("Text", "Authors", "Journal", "Category", "Year"):
                r.setdefault(column, "")
    for p in d["Publications"]:
        p["Type"] = p.get("Type") or "Article"
    for n in d["News"]:
        n["Category"] = n["Category"] or "News"
    d["Publications"].sort(key=lambda p: p["Year"], reverse=True)
    d["News"].sort(key=lambda n: n.get("Date", ""), reverse=True)
    check(d)

    shutil.rmtree(OUT, ignore_errors=True)
    OUT.mkdir()
    shutil.copytree(ROOT / "assets", OUT / "assets")
    build = {"": page_home, "team": page_team, "projects": page_projects,
             "publications": page_publications, "news": page_news, "media": page_media}
    if PREVIEW:
        body = "".join(f'<div class="view" id="{p or "home"}"{"" if not p else " hidden"}>{build[p](d, s)}</div>' for p, _ in PAGES)
        (OUT / "index.html").write_text(shell(s, "", "Home", body, ""), encoding="utf-8")
    else:
        for page, title in PAGES:
            folder = OUT / page
            folder.mkdir(exist_ok=True)
            (folder / "index.html").write_text(shell(s, page, title, build[page](d, s), "../" if page else ""), encoding="utf-8")
        (OUT / "home").mkdir()  # the old site's front page address
        (OUT / "home" / "index.html").write_text('<!DOCTYPE html><title>Feijó Lab</title><meta http-equiv="refresh" content="0;url=../"><a href="../">Home</a>', encoding="utf-8")
        (OUT / "404.html").write_text(shell(s, None, "Page not found", head("Page not found", "Use the menu above to find your way back."), "/"), encoding="utf-8")
    print(f'Built {OUT.name}: {len(d["Publications"])} publications, {len(d["People"])} people, {len(d["Projects"])} projects, {len(d["News"])} stories.')
    if warnings:
        report = f"{len(warnings)} things to check in the spreadsheet:\n" + "\n".join("- " + w for w in warnings)
        print(report)
        if os.environ.get("GITHUB_STEP_SUMMARY"):
            Path(os.environ["GITHUB_STEP_SUMMARY"]).write_text(report, encoding="utf-8")


if __name__ == "__main__":
    main()
