#!/usr/bin/env python3
"""Generates the SwissKnife landing page (GitHub Pages) in English, Russian and Chinese.

Run by .github/workflows/pages.yml after every release. Pulls the recent releases
via `gh` (GH_TOKEN provided by the workflow) so the page always shows the latest
version, download links and release notes without manual edits.

  texts.py    every text of the page, per language
  style.css   styles, inlined into each page
  script.js   download button, knife, task search; the page also works without it
  knife.svg   drawing on the first screen, moved by the demo's switches
  fonts/      Inter (OFL, see fonts/OFL.txt)

Usage: python3 packaging/site/generate.py --out site
Needs: gh, Pillow (screenshots, share image)
"""

import argparse
import html
import json
import re
import shutil
import subprocess
from datetime import datetime
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont

from texts import LANGS, TEXTS

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent.parent
REPO = "Nemu-x/SwissKnife-for-MS-Graph"
GITHUB = f"https://github.com/{REPO}"
SITE = "https://swissknife.nemux.dev/"
DL = f"{GITHUB}/releases/latest/download"
SUPPORT = "https://web.tribute.tg/d/REw"
SCREENSHOTS = {  # name on the page: (file, part of the picture)
    "palette": ("palette.png", (361, 109, 999, 341)),
    "teams": ("teams.png", (224, 0, 1074, 560)),
    "hub": ("action-hub.png", (232, 80, 922, 534)),
}
# Stable asset names, version-free: (file, label key in texts.py or the label itself, extension).
DOWNLOADS = {
    "windows": [
        ("SwissKnifeGraph-windows-amd64-installer.exe", "win-installer", "exe"),
        ("SwissKnifeGraph-windows-amd64-portable.exe", "win-portable", "exe"),
        ("SwissKnifeGraph-windows-arm64-installer.exe", "arm-installer", "exe"),
        ("SwissKnifeGraph-windows-arm64-portable.exe", "arm-portable", "exe"),
    ],
    "mac": [
        ("SwissKnifeGraph-macos-arm64.dmg", "mac-arm", "dmg"),
        ("SwissKnifeGraph-macos-intel.dmg", "mac-intel", "dmg"),
    ],
    "linux": [
        ("SwissKnifeGraph-x86_64.AppImage", "AppImage", ""),
        ("SwissKnifeGraph-linux-amd64.deb", "Debian, Ubuntu", "deb"),
        ("SwissKnifeGraph-linux-amd64.rpm", "Fedora, openSUSE", "rpm"),
        ("SwissKnifeGraph-linux-amd64.tar.gz", "tar.gz", ""),
    ],
}
LINUX_ARM = [
    ("SwissKnifeGraph-aarch64.AppImage", "AppImage"),
    ("SwissKnifeGraph-linux-arm64.deb", "deb"),
    ("SwissKnifeGraph-linux-arm64.rpm", "rpm"),
    ("SwissKnifeGraph-linux-arm64.tar.gz", "tar.gz"),
]
MONTHS = {
    "en": "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split(),
    "ru": "января февраля марта апреля мая июня июля августа сентября октября ноября декабря".split(),
}

esc = html.escape


# ---------- data ----------

def gh_json(*args):
    out = subprocess.run(["gh", *args], capture_output=True, text=True, check=True,
                         encoding="utf-8", errors="replace").stdout
    return json.loads(out)


def gh_releases(limit=6):
    try:
        rels = gh_json("release", "list", "--repo", REPO, "--limit", str(limit),
                       "--exclude-pre-releases", "--exclude-drafts",
                       "--json", "tagName,publishedAt")
    except Exception as error:
        print(f"::warning::release feed unavailable: {error}")
        return []
    for r in rels:
        # One broken release must not blank the whole feed.
        try:
            r.update(gh_json("release", "view", r["tagName"], "--repo", REPO, "--json", "body,assets"))
        except Exception:
            r.update(body="", assets=[])
    return rels


# ---------- text ----------

def fmt_date(iso, lang):
    try:
        d = datetime.fromisoformat(iso.replace("Z", "+00:00"))
    except ValueError:
        return ""
    if lang == "zh":
        return f"{d.year}年{d.month}月{d.day}日"
    return f"{d.day} {MONTHS[lang][d.month - 1]} {d.year}"


def fmt_size(size, lang):
    return f"{size / 1_000_000:.0f} {'МБ' if lang == 'ru' else 'MB'}"


def inline(text):
    """Inline Markdown to HTML. Code spans and links are set aside so nothing else touches them."""
    kept = []

    def keep(fragment):
        kept.append(fragment)
        return f"\0{len(kept) - 1}\0"

    def link(m):
        return keep(f'<a href="{m[2]}">{inline_marks(m[1])}</a>')

    def bare(m):
        url = m[0]
        short = re.sub(rf"^https://github\.com/{REPO}/(pull|issues)/(\d+)$", r"#\2", url)
        short = re.sub(rf"^https://github\.com/{REPO}/compare/", "", short)
        return keep(f'<a href="{url}">{short}</a>')

    def inline_marks(s):
        s = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", s)
        return re.sub(r"(?<![\w*])\*([^*\s][^*]*?)\*(?![\w*])", r"<em>\1</em>", s)

    s = esc(text, quote=False).replace('"', "&quot;")
    s = re.sub(r"`([^`]+)`", lambda m: keep(f"<code>{m[1]}</code>"), s)
    s = re.sub(r"\[([^\]]+)\]\((https?://[^)\s]+)\)", link, s)
    s = re.sub(r"https?://[^\s<)]+[^\s<).,;:]", bare, s)
    s = re.sub(r"(?<![\w/&])#(\d{2,5})\b", rf'<a href="{GITHUB}/issues/\1">#\1</a>', s)
    s = inline_marks(s)
    while "\0" in s:
        s = re.sub(r"\0(\d+)\0", lambda m: kept[int(m[1])], s)
    return s


def markdown(text):
    """Small, safe Markdown subset for release notes: headings, lists, quotes, code, rules, paragraphs."""
    out = []
    block = []  # lines of the paragraph, list item or quote being collected
    kind = None

    def flush():
        nonlocal block, kind
        if block:
            body = inline(" ".join(block))
            out.append({"li": f"<li>{body}</li>", "quote": f"<blockquote>{body}</blockquote>"}.get(kind, f"<p>{body}</p>"))
        block, kind = [], None

    lines = iter(re.sub(r"<!--.*?-->", "", text, flags=re.S).splitlines())
    for raw in lines:
        line = raw.strip()
        if line.startswith("```"):
            flush()
            code = []
            for raw in lines:
                if raw.strip().startswith("```"):
                    break
                code.append(raw)
            out.append(f"<pre>{esc(chr(10).join(code))}</pre>")
        elif not line:
            flush()
        elif re.fullmatch(r"([-*_])\1{2,}", line):
            flush()
            out.append("<hr>")
        elif m := re.match(r"#{1,6} +(.+)", line):
            flush()
            out.append(f"<h4>{inline(m[1])}</h4>")
        elif m := re.match(r"(?:[-*+]|\d+\.) +(.+)", line):
            flush()
            kind, block = "li", [m[1]]
        elif line.startswith(">"):
            if kind != "quote":
                flush()
            kind = "quote"
            block.append(line.lstrip("> "))
        else:
            block.append(line)  # a wrapped line continues the block it is in
    flush()
    joined = "\n".join(out)
    return re.sub(r"(?:<li>.*?</li>\n?)+", lambda m: f"<ul>{m[0]}</ul>", joined, flags=re.S)


def teaser(body):
    """First sentences of the notes, or the names of the first sections."""
    body = re.sub(r"\A\s*# .*\n", "", re.sub(r"<!--.*?-->", "", body, flags=re.S)).strip()
    first = re.split(r"\n\s*\n", body)[0]
    if first and not re.match(r"[#>\-*`|<]|\d+\. ", first):
        plain = re.sub(r"[*`]", "", re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", " ".join(first.split())))
        short = ""
        for sentence in re.split(r"(?<=[.!?]) +", plain):
            if short and len(short) + len(sentence) > 260:
                break
            short = f"{short} {sentence}".strip()
        return short.rstrip(":")
    heads = [re.sub(r"[*`]", "", h) for h in re.findall(r"^#{2,3} +(.+)$", body, flags=re.M)]
    heads = [re.sub(r"^\W+", "", h).strip() for h in heads]
    return ", ".join([h for h in heads if h not in ("What's Changed", "Highlights")][:3])


# ---------- images ----------

def build_images(out):
    img = out / "img"
    img.mkdir(parents=True, exist_ok=True)
    sizes = {}
    for name, (file, box) in SCREENSHOTS.items():
        with Image.open(ROOT / "docs" / "screenshots" / file) as im:
            part = im.convert("RGB").crop(box)
        part.save(img / f"{name}.webp", quality=90, method=6)
        sizes[name] = part.size

    # The icon is a hexagon on a dark square: keep the hexagon only.
    with Image.open(ROOT / "app/build/appicon.png") as im:
        icon = im.convert("RGBA").resize((1254, 1254), Image.LANCZOS)
    mask = Image.new("L", icon.size, 0)
    ImageDraw.Draw(mask).polygon([(627, 68), (1108, 346), (1108, 900), (627, 1184), (146, 900), (146, 346)], fill=255)
    icon.putalpha(mask.filter(ImageFilter.GaussianBlur(3)))
    icon = icon.crop((127, 127 - 64, 1127, 1127 + 64))
    square = Image.new("RGBA", (1128, 1128), (0, 0, 0, 0))
    square.paste(icon, (64, 0))
    square.resize((256, 256), Image.LANCZOS).save(out / "logo.png", optimize=True)

    # Picture for link previews in chats.
    def font(size, weight):
        f = ImageFont.truetype(str(HERE / "fonts/inter-latin-wght-normal.woff2"), size)
        f.set_variation_by_axes([weight])
        return f

    card = Image.new("RGB", (1200, 630), "#100e17")
    with Image.open(ROOT / "docs/screenshots/workflow-preview.png") as im:
        plan = im.convert("RGB").crop((240, 310, 660, 1180)).resize((556, 1152), Image.LANCZOS)
    mask = Image.new("L", plan.size, 0)
    ImageDraw.Draw(mask).rounded_rectangle((0, 0, *plan.size), 26, fill=255)
    card.paste(plan, (596, -522 + 50), mask)
    small = square.resize((132, 132), Image.LANCZOS)
    card.paste(small, (70, 80), small)
    draw = ImageDraw.Draw(card)
    draw.text((70, 262), "SwissKnife", font=font(80, 700), fill="#f4f2fa")
    draw.multiline_text((74, 376), "Microsoft 365 admin\nwith a preview", font=font(38, 500), fill="#c8b6f2", spacing=12)
    card.save(out / "og.png", optimize=True)
    return sizes


# ---------- task search ----------

def app_strings(lang, section):
    """One flat section of the app's own translations, e.g. the task names."""
    text = (ROOT / f"app/frontend/src/locales/{lang}.ts").read_text(encoding="utf-8")
    block = re.search(rf"^  {section}: \{{\n(.*?)^  \}},", text, flags=re.S | re.M)
    return {k: re.sub(r"\\(.)", r"\1", v) for k, v in re.findall(r"(\w+): '((?:[^'\\]|\\.)*)'", block[1])} if block else {}


def app_tasks(lang):
    """The app's Ctrl+K registry as [name, page, search terms], in the app's order."""
    ui = "ru" if lang == "ru" else "en"  # the app has no Chinese
    names, pages = app_strings(ui, "tasks"), app_strings(ui, "nav")
    source = (ROOT / "app/frontend/src/lib/tasks.ts").read_text(encoding="utf-8")
    found = re.findall(r"\{ id: '(\w+)', group: '\w+', page: '(\w+)'.*?keywords: '([^']*)'", source)
    tasks = [[names[i], pages[page], words] for i, page, words in found if i in names and page in pages]
    if len(tasks) < 40:
        print(f"::warning::only {len(tasks)} tasks read from tasks.ts, showing a screenshot instead of the search")
        return []
    return tasks


# ---------- page ----------

def render_search(t, tasks, picture):
    if not tasks:
        return picture
    f = t["search"]
    ideas = "".join(f'<button type="button">{esc(word)}</button>' for word in f["ideas"])
    rows = "".join(f"<li><span>{esc(name)}</span><small>{esc(page)}</small></li>" for name, page, _ in tasks[:5])
    return f"""<div><div class="search"><label><svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="11" cy="11" r="7"/><path d="m16.500 16.500 4 4"/></svg>
<input id="q" type="text" placeholder="{esc(f["placeholder"])}" aria-label="{esc(t["find_title"])}" autocomplete="off" spellcheck="false" disabled></label>
<ul id="hits" aria-live="polite" data-empty="{esc(f["empty"])}">{rows}</ul></div>
<p class="ideas">{esc(f["try"])} {ideas}</p></div>"""


def render_demo(d):
    """The app's preview → apply flow as a working form. CSS only, see "demo" in style.css."""
    user = "nadia@contoso.com"
    steps = [  # (switch that includes the step, title, [(before, after)])
        ("", d["block"], [(d["allowed"], d["blocked"])]),
        ("", d["sessions"], [(d["active"], d["revoked"])]),
        ("password", d["password"], [("•••••", d["random"])]),
        ("mfa", d["mfa"], [("Authenticator (iPhone 15)", d["removed"]), ("+1 555 0100", d["removed"])]),
        ("mail", d["rules"], [(f'{d["rule"]} {d["on"]}', d["off"])]),
        ("mail", d["forward"], [("billing@contoso-invoices.example", d["removed"])]),
    ]
    switches = "".join(
        f'<label class="switch"><span>{esc(d[key])}</span><input type="checkbox" id="d-{key}" checked autocomplete="off">'
        f'<span class="seg" aria-hidden="true"><i>{esc(d["yes"])}</i><i>{esc(d["no"])}</i></span></label>'
        for key in ("password", "mfa", "mail")
    )
    n = 0
    plan = ""
    for key, title, changes in steps:
        rows = ""
        for before, after in changes:
            rows += (f'<p class="change" style="--n:{n}"><span class="mark" aria-hidden="true"></span><s>{esc(before)}</s>'
                     f'<span class="to"> → </span><b>{esc(after)}</b></p>')
            n += 1
        plan += f'<li{f" class=if-{key}" if key else ""}><h3>{esc(title)}</h3><div>{rows}</div></li>'
    flags = "".join(f' <span class="flag if-{key}">{flag}</span>' for key, flag in (
        ("password", "--reset-password"), ("mfa", "--reset-mfa"), ("mail", "--clear-forwarding"), ("mail", "--disable-rules")))
    return f"""<div class="demo" role="group" aria-label="{esc(d["label"])}">
<div class="form"><p class="job"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M13 2 4 14h7l-1 8 9-12h-7z"/></svg>{esc(d["title"])}</p>
<p class="who"><span>{esc(d["account"])}</span>Nadia Fisher<small>{user}</small></p>{switches}</div>
<div class="plan"><h2>{esc(d["plan"])}</h2><ul>{plan}</ul>
<div class="run"><p class="count"><span class="todo">{esc(d["changes"])}: </span><span class="done">{esc(d["done"])}: </span></p>
<label class="apply"><input type="checkbox" id="d-apply" autocomplete="off"><span class="todo">{esc(d["apply"])}</span><span class="done">{esc(d["again"])}</span></label></div></div>
<p class="cli"><span>{esc(d["cli"])}</span><code>SwissKnifeGraph compromised {user} --confirm {user}{flags}</code></p>
</div>"""


def render(lang, rels, sizes):
    t = TEXTS[lang]
    base = "" if lang == "en" else "../"
    path = {code: "" if code == "en" else f"{code}/" for code in LANGS}
    latest = rels[0] if rels else None
    assets = {a["name"]: a["size"] for a in latest["assets"]} if latest else {}

    def wiki(page):
        return f"{GITHUB}/wiki/{page}"

    def img(name, alt):
        w, h = sizes[name]
        return f'<img src="{base}img/{name}.webp" width="{w}" height="{h}" alt="{esc(alt)}" loading="lazy">'

    def exists(file):
        # Asset sets change between versions. Without a list of files, show every link.
        return not assets or file in assets

    langs = "".join(
        f'<a href="{base}{path[code] or "./"}" lang="{tag}" hreflang="{tag}" title="{name}"'
        + (' aria-current="true"' if code == lang else "") + f'>{ {"en": "EN", "ru": "RU", "zh": "中文"}[code] }</a>'
        for code, (name, tag) in LANGS.items()
    )
    alternates = "".join(
        f'<link rel="alternate" hreflang="{tag}" href="{SITE}{path[code]}">' for code, (_, tag) in LANGS.items()
    ) + f'<link rel="alternate" hreflang="x-default" href="{SITE}">'

    shots = "".join(
        f"<figure>{img(name, alt)}<figcaption><h3>{esc(title)}</h3><p>{esc(text)}</p></figcaption></figure>"
        for name, (title, text, alt) in zip(("teams", "hub"), t["shots"], strict=True)
    )
    features = "".join(
        "<div><dt>" + (f'<a href="{wiki(page)}">{esc(title)}</a>' if page else esc(title)) + f"</dt><dd>{esc(text)}</dd></div>"
        for title, text, page in t["features"]
    )
    safe = "".join(f"<li>{esc(line)}</li>" for line in t["safe"])

    systems = ""
    for system, files in DOWNLOADS.items():
        title, note = t["os"][system]
        rows = "".join(
            f'<li><a href="{DL}/{file}"><b>{esc(t["files"].get(label, label))}</b>'
            f'<small>{" · ".join(filter(None, [kind, fmt_size(assets[file], lang) if file in assets else ""]))}</small></a></li>'
            for file, label, kind in files if exists(file)
        )
        if system == "linux":
            arm = "".join(f'<a href="{DL}/{file}">{label}</a>' for file, label in LINUX_ARM if exists(file))
            if arm:
                rows += f'<li class="arm"><b>{esc(t["files"]["arm"])}</b><span>{arm}</span></li>'
            rows += f'<li class="aur"><b>{esc(t["aur"])}</b><code>yay -S swissknife-graph-bin</code></li>'
        systems += f'<div><h3>{title}</h3><ul>{rows}</ul><p>{esc(note)}</p></div>'

    start = "".join(
        f'<li><h3>{esc(title)}</h3><p>{esc(text)}</p><a href="{wiki(page)}">{esc(link)}</a></li>'
        for title, text, page, link in t["start"]
    )

    def version(rel):
        return esc(rel["tagName"].lstrip("v"))

    def notes(rel):
        # The page already shows the version, so the title of the notes is a repeat.
        return markdown(re.sub(r"\A\s*# .*\n", "", rel["body"]))

    if latest:
        news = (f'<article class="latest"><h3>SwissKnife {version(latest)}<span class="date">{fmt_date(latest["publishedAt"], lang)}</span></h3>'
                f'<p class="teaser" lang="en">{esc(teaser(latest["body"]))}</p>'
                f'<details><summary>{esc(t["rel_full"])}</summary><div class="notes" lang="en">{notes(latest)}</div></details></article>')
        news += "".join(
            f'<details class="old"><summary><b>{version(r)}</b><span class="teaser" lang="en">{esc(teaser(r["body"]))}</span>'
            f'<span class="date">{fmt_date(r["publishedAt"], lang)}</span></summary>'
            f'<div class="notes" lang="en">{notes(r)}</div></details>' for r in rels[1:]
        )
        release_fact = f'<a href="#news">{version(latest)}</a>, {fmt_date(latest["publishedAt"], lang)} · '
    else:
        news = f'<p class="muted">{esc(t["rel_none"])}</p>'
        release_fact = ""

    tasks = app_tasks(lang)
    picture = img("palette", t["find_alt"])
    knife = (HERE / "knife.svg").read_text(encoding="utf-8").replace("LABEL", esc(t["knife"]))

    # The big button follows the visitor's system; without scripts it stays on Windows.
    main_files = {"windows": DOWNLOADS["windows"][0][0], "mac": DOWNLOADS["mac"][0][0], "linux": DOWNLOADS["linux"][0][0]}
    choices = {key: [t["download"][key], f"{DL}/{file}"] for key, file in main_files.items() if exists(file)}
    choices["any"] = [t["download"]["any"], "#download"]
    first = choices.get("windows", choices["any"])
    data = json.dumps({"downloads": choices, "tasks": tasks}, ensure_ascii=False, separators=(",", ":")).replace("<", "\\u003c")
    script = (HERE / "script.js").read_text(encoding="utf-8").replace("DATA", data, 1)

    css = (HERE / "style.css").read_text(encoding="utf-8").replace("BASE", base)
    preload = "cyrillic" if lang == "ru" else "latin"
    return f"""<!doctype html>
<html lang="{LANGS[lang][1]}">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{esc(t["title"])}</title>
<meta name="description" content="{esc(t["description"])}">
<meta name="theme-color" content="#100e17">
<link rel="canonical" href="{SITE}{path[lang]}">
{alternates}
<link rel="icon" href="{base}logo.png">
<link rel="preload" href="{base}fonts/inter-{preload}-wght-normal.woff2" as="font" type="font/woff2" crossorigin>
<meta property="og:type" content="website">
<meta property="og:title" content="{esc(t["title"])}">
<meta property="og:description" content="{esc(t["description"])}">
<meta property="og:url" content="{SITE}{path[lang]}">
<meta property="og:image" content="{SITE}og.png">
<meta property="og:image:width" content="1200">
<meta property="og:image:height" content="630">
<meta name="twitter:card" content="summary_large_image">
<style>{css}</style>
</head>
<body>
<header class="wrap top">
<a class="name" href="./"><img src="{base}logo.png" width="32" height="32" alt="">SwissKnife</a>
<a class="ext" href="{wiki("Home")}">{esc(t["wiki"])}</a>
<a class="ext" href="{GITHUB}">GitHub</a>
<a class="ext" href="https://t.me/nemux_dev">Telegram</a>
<nav class="langs" aria-label="{esc(t["language"])}">{langs}</nav>
</header>
<main>
<div class="stage">
<div class="wrap hero">
<div><h1>{esc(t["h1"])}</h1>
<p class="lead">{esc(t["lead"])}</p>
<div class="actions"><a class="btn" id="get" href="{first[1]}">{esc(first[0])}</a><a href="#download">{esc(t["other"])}</a></div>
<p class="facts">{release_fact}{esc(t["min"])}</p></div>
<div class="toy">{knife}<p class="hint">{esc(t["knife_hint"])}</p></div>
</div>
<div class="wrap">{render_demo(t["demo"])}</div>
</div>
<section><div class="wrap find"><div><h2>{esc(t["find_title"])}</h2><p>{esc(t["find"])}</p><a href="{wiki("Task-First-UI")}">{esc(t["find_link"])}</a></div>{render_search(t, tasks, picture)}</div>
<div class="wrap shots">{shots}</div></section>
<section><div class="wrap"><h2>{esc(t["more"])}</h2><dl class="features">{features}</dl></div></section>
<section><div class="wrap safe"><div><h2>{esc(t["safe_title"])}</h2><a href="{wiki("Security")}">{esc(t["safe_link"])}</a></div><ul>{safe}</ul></div></section>
<section id="download"><div class="wrap"><h2>{esc(t["dl_title"])}</h2><p class="sub">{esc(t["dl_lead"])}</p>
<div class="systems">{systems}</div>
<p class="sub">{esc(t["verify"])} <a href="{wiki("Installation#verify-your-download")}">{esc(t["verify_link"])}</a></p></div></section>
<section><div class="wrap"><h2>{esc(t["start_title"])}</h2><ol class="start">{start}</ol></div></section>
<section id="news"><div class="wrap"><h2>{esc(t["rel_title"])}</h2>{f'<p class="sub">{esc(t["rel_note"])}</p>' if t["rel_note"] else ""}
{news}
<p class="all"><a href="{GITHUB}/releases">{esc(t["rel_all"])}</a></p></div></section>
</main>
<footer><div class="wrap">
<a href="{wiki("Home")}">{esc(t["wiki"])}</a>
<a href="https://github.com/Nemu-x/SwissKnife-Action-Hub">Action Hub</a>
<a href="https://t.me/nemux_dev">Telegram</a>
<a href="{GITHUB}">GitHub</a>
<a href="{SUPPORT}">{esc(t["support"])}</a>
<span>MIT</span>
<a class="by" href="https://nemux.dev/{path[lang]}">{esc(t["by"])}</a>
</div></footer>
<script>{script}</script>
</body>
</html>
"""


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="site")
    out = Path(ap.parse_args().out)
    out.mkdir(parents=True, exist_ok=True)

    def shape(value):
        return {k: shape(v) for k, v in value.items()} if isinstance(value, dict) else len(value) if isinstance(value, list) else None

    for lang, texts in TEXTS.items():
        if shape(texts) != shape(TEXTS["en"]):
            raise SystemExit(f"texts.py: '{lang}' does not have the same keys and list lengths as 'en'")

    sizes = build_images(out)
    shutil.copytree(HERE / "fonts", out / "fonts", dirs_exist_ok=True)
    rels = gh_releases()
    for lang in LANGS:
        folder = out if lang == "en" else out / lang
        folder.mkdir(exist_ok=True)
        (folder / "index.html").write_text(render(lang, rels, sizes), encoding="utf-8")
    (out / ".nojekyll").write_text("", encoding="utf-8")
    print(f"wrote {len(LANGS)} pages to {out} ({len(rels)} releases)")


if __name__ == "__main__":
    main()
