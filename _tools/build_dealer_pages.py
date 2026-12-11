#!/usr/bin/env python3
"""Generate state and dealer pages under /find-aluminum-boat-dock-dealer/.

Usage (from the repository root):
    python3 _tools/build_dealer_pages.py [path/to/business-profiles.xlsx]

With a spreadsheet path, _tools/dealers.json is refreshed from the "Dealers"
sheet first (needs openpyxl). Without one, the existing JSON is used.

Output:
    find-aluminum-boat-dock-dealer/<state>/index.html          one per state
    find-aluminum-boat-dock-dealer/<state>/<dealer>/index.html one per dealer
      (each dealer lives under the state of its business address; the other
       states it serves link to that page)
    sitemap.xml gets a generated block between DEALER-PAGES markers.
"""
import datetime
import html
import json
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
HUB_DIR = "find-aluminum-boat-dock-dealer"
SITE = "https://aluminumboatdocks.com"
DATA = os.path.join(ROOT, "_tools", "dealers.json")
NOT_FOUND = "not found in reviewed sources"

# Version tag on the stylesheet link, from the file's contents: when the CSS
# changes, browsers and caches fetch the new file instead of reusing the old one.
import hashlib
with open(os.path.join(ROOT, "css", "dealer-pages.css"), "rb") as _f:
    CSS_VERSION = hashlib.md5(_f.read()).hexdigest()[:8]

STATES = {
    "AL": "Alabama", "CA": "California", "GA": "Georgia", "IL": "Illinois",
    "KS": "Kansas", "KY": "Kentucky", "MI": "Michigan", "NC": "North Carolina",
    "OK": "Oklahoma", "SC": "South Carolina", "TN": "Tennessee", "TX": "Texas",
    "VA": "Virginia", "FL": "Florida", "MS": "Mississippi", "MO": "Missouri",
    "AR": "Arkansas", "LA": "Louisiana", "IN": "Indiana", "OH": "Ohio",
    "WV": "West Virginia", "PA": "Pennsylvania", "NY": "New York",
    "WI": "Wisconsin", "MN": "Minnesota", "IA": "Iowa", "NE": "Nebraska",
    "CO": "Colorado", "AZ": "Arizona", "NM": "New Mexico", "NV": "Nevada",
    "UT": "Utah", "ID": "Idaho", "OR": "Oregon", "WA": "Washington",
    "MD": "Maryland", "DE": "Delaware", "NJ": "New Jersey", "CT": "Connecticut",
    "MA": "Massachusetts", "NH": "New Hampshire", "VT": "Vermont", "ME": "Maine",
    "RI": "Rhode Island", "MT": "Montana", "WY": "Wyoming", "SD": "South Dakota",
    "ND": "North Dakota",
}
ABBR = {v: k for k, v in STATES.items()}


# --------------------------------------------------------------------------- data

def load_xlsx(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["Dealers"]
    rows = list(ws.iter_rows(values_only=True))
    head = [h for h in rows[0] if h]
    out = []
    for r in rows[1:]:
        if not r[0]:
            continue
        rec = {}
        for k, v in zip(head, r):
            if hasattr(v, "isoformat"):
                v = v.isoformat()[:10]
            rec[k] = v.strip() if isinstance(v, str) else v
        out.append(rec)
    with open(DATA, "w", encoding="utf-8") as f:
        json.dump(out, f, indent=1, ensure_ascii=False)
    return out


def has(v):
    return bool(v) and str(v).strip().lower() != NOT_FOUND


def slugify(s):
    s = s.lower().replace("&", " and ")
    s = re.sub(r"[^a-z0-9]+", "-", s).strip("-")
    return s


def strip_parens(s):
    return re.sub(r"\s*\([^)]*\)", "", s).strip()


def split_list(v):
    return [p.strip() for p in str(v).split(";") if p.strip()]


def cap(s):
    return s[:1].upper() + s[1:] if s and not s.startswith("http") else s


PILL_MAX = 60  # longer items read better as a sentence than as a pill


def label_h3(text):
    return '<h3 class="dp-svc-label">%s</h3>' % e(text)


def pill_list(items, solid=False):
    return '<ul class="dp-pills%s">%s</ul>' % (" dp-pills-solid" if solid else "",
                                              "".join("<li>%s</li>" % linkify(cap(i)) for i in items))


def pills_or_text(items, solid=False):
    if items and all(len(i) <= PILL_MAX for i in items):
        return pill_list(items, solid)
    return "<p>%s</p>" % linkify(sentence("; ".join(items), lower=False))


def territory_items(v):
    """Split a territory on semicolons; a single comma list ("Boone, Watauga")
    splits on commas only when every piece is a short name."""
    items = split_list(v)
    if len(items) == 1 and "," in items[0]:
        parts = [p.strip() for p in items[0].split(",") if p.strip()]
        if all(len(p.split()) <= 3 and not re.fullmatch(r"[A-Z]{2}", p) for p in parts):
            items = parts
    return items


def notes_block(blocks, divided=True):
    return '<div class="dp-svc-notes%s">%s</div>' % ("" if divided else " dp-svc-notes-only", "".join(blocks))


def source_pills(v):
    urls = URL_RE.findall(str(v))
    hosts = [re.sub(r"^www\.", "", re.sub(r"^https?://", "", u).split("/")[0]) for u in urls]
    out, seen = [], {}
    for u, h in zip(urls, hosts):
        seen[h] = seen.get(h, 0) + 1
        label = h + (" &mdash; source %d" % seen[h] if hosts.count(h) > 1 else "")
        out.append('<li><a href="%s" rel="nofollow noopener" target="_blank">%s <span aria-hidden="true">&#8599;</span></a></li>' % (e(u), label))
    return '<ul class="dp-pills dp-pills-links">%s</ul>' % "".join(out)


def _lower_first(item):
    """Lower-case an item's first letter when it continues a sentence, but keep
    names and acronyms as they are ("Lake Norman", "Town of Lake Lure", "CAD")."""
    words = item.split()
    if not words:
        return item
    w, nxt = words[0], (words[1] if len(words) > 1 else "")
    if (not w[:1].isupper() or w.isupper() or any(c.isdigit() for c in w)
            or nxt[:1].isupper() or w in ("Town", "City", "County")):
        return item
    return w[:1].lower() + w[1:] + item[len(w):]


def sentence(v, lower=True):
    """'a; b; c' -> 'A, b and c.' (lower=False keeps each item's capitals, for place names)"""
    items = split_list(v)
    items = [cap(items[0])] + [_lower_first(i) if lower else i for i in items[1:]]
    if len(items) == 1:
        s = items[0]
    else:
        s = ", ".join(items[:-1]) + " and " + items[-1]
    return s if s[-1:] in ".!?)" else s + "."


def parse_location(loc):
    """Return (display location, city, state abbreviation)."""
    clean = strip_parens(loc)
    m = re.search(r"([A-Za-z .'-]+),\s*([A-Z]{2})\b", clean)
    city, st = (m.group(1).strip(), m.group(2)) if m else (clean, "")
    return clean, city, st


def split_permitting(v):
    """Split 'Local permitting: ... Dealer assistance: ...' and return the assistance part."""
    if not has(v):
        return ""
    m = re.search(r"Dealer assistance:\s*(.*)$", str(v), re.S)
    part = m.group(1).strip() if m else str(v)
    if part.lower().startswith("not confirmed"):
        return ""
    part = re.sub(r"^Unverified:\s*", "", part)
    return part


def counties(v):
    if not has(v):
        return "", False
    s = str(v).strip()
    inferred = s.lower().startswith("inferred coverage")
    s = re.sub(r"^Inferred coverage:\s*", "", s, flags=re.I)
    return s, inferred


# Research notes in the sheet about where a detail was found ("company
# Facebook", "reviewed About page", "... not stated") are not shown on the site.
SOURCE_NOTES = [
    (r"\s*\((?:current )?company Facebook(?: address)?\)", ""),
    (r"\s+(?:shown|documented) on company Facebook", ""),
    (r"\s+shown in public company posts", ""),
    (r";\s*additional lakes not named on reviewed About page", ""),
    (r"\s*\(general construction services; dock-specific process not stated\)", ""),
    (r";\s*application submission or guaranteed approval not stated", ""),
]
SHOWN_FIELDS = ["Location", "Primary Service Territory", "Additional Service Territory",
                "Core Services", "Products and Features", "Local Expertise",
                "Site-Specific Planning", "Permitting Assistance"]


def scrub_source_notes(r):
    r = dict(r)
    for k in SHOWN_FIELDS:
        v = r.get(k)
        if isinstance(v, str):
            for pat, sub in SOURCE_NOTES:
                v = re.sub(pat, sub, v)
            r[k] = v
    return r


def build_dealers(rows):
    dealers = []
    used = set()
    for r in rows:
        r = scrub_source_notes(r)
        name = r["Business Name"].strip()
        slug = slugify(name)
        while slug in used:
            slug += "-2"
        used.add(slug)
        loc, city, st = parse_location(r.get("Location") or "")
        listed = [s for s in split_list(r.get("Directory State Listings") or "")]
        home = STATES.get(st)
        if home not in listed:
            home = listed[0] if listed else home
        phones = []
        for p in split_list(r.get("Phone") or ""):
            num = strip_parens(p)
            note = re.search(r"\(([^)]*)\)", p)
            digits = re.sub(r"\D", "", num)
            if digits:
                phones.append((num, digits, note.group(1) if note else ""))
        dealers.append({
            "row": r, "name": name, "slug": slug, "location": loc, "city": city,
            "st": st, "home_state": home, "states": listed, "phones": phones,
        })
    return dealers


# ------------------------------------------------------------------------ helpers

URL_RE = re.compile(r"https?://[^\s;,]+")
EMAIL_RE = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+")


def e(s):
    return html.escape(str(s), quote=True)


def linkify(text):
    """Escape text and turn e-mail addresses and URLs into links."""
    out, pos = [], 0
    pat = re.compile(URL_RE.pattern + "|" + EMAIL_RE.pattern)
    for m in pat.finditer(text):
        out.append(e(text[pos:m.start()]))
        tok = m.group(0)
        if tok.startswith("http"):
            out.append('<a href="%s" rel="nofollow noopener" target="_blank">%s</a>' % (e(tok), e(pretty_url(tok))))
        else:
            out.append('<a href="mailto:%s">%s</a>' % (e(tok), e(tok)))
        pos = m.end()
    out.append(e(text[pos:]))
    return "".join(out)


def pretty_url(u):
    u = re.sub(r"^https?://(www\.)?", "", u)
    u = u.split("#")[0].rstrip("/")
    return u if len(u) <= 60 else u[:57] + "..."


def bullets(v):
    items = split_list(v)
    if len(items) <= 1:
        return "<p>%s</p>" % linkify(str(v))
    return "<ul>%s</ul>" % "".join("<li>%s</li>" % linkify(cap(i)) for i in items)


def link_list(v):
    urls = URL_RE.findall(str(v))
    return "<ul class=\"link-list\">%s</ul>" % "".join(
        '<li><a href="%s" rel="nofollow noopener" target="_blank">%s</a></li>' % (e(u), e(pretty_url(u)))
        for u in urls)


def state_slug(state):
    return slugify(state)


def dealer_url(d):
    return "/%s/%s/%s/" % (HUB_DIR, state_slug(d["home_state"]), d["slug"])


# ----------------------------------------------------------------- page template

def site_chrome(prefix):
    """Header and footer markup taken from the dealer hub page, re-rooted at prefix."""
    with open(os.path.join(ROOT, HUB_DIR, "index.html"), encoding="utf-8") as f:
        hub = f.read()
    start = hub.index("<!-- Tracking tag.")
    end = hub.index('<div id="tagline"')
    header = hub[start:end]
    fstart = hub.index('<div id="breakbox"')
    fend = hub.index("</body>")
    footer = hub[fstart:fend]

    def reroot(s):
        s = re.sub(r'(href|src)="\.\./', r'\1="' + prefix, s)
        s = s.replace('<a href="#">Find A Dealer</a>', '<a href="%s%s/">Find A Dealer</a>' % (prefix, HUB_DIR))
        return s
    return reroot(header), reroot(footer)


HEAD_TRACKING = """<!-- Google Tag Manager -->
<script>(function(w,d,s,l,i){w[l]=w[l]||[];w[l].push({'gtm.start':
new Date().getTime(),event:'gtm.js'});var f=d.getElementsByTagName(s)[0],
j=d.createElement(s),dl=l!='dataLayer'?'&l='+l:'';j.async=true;j.src=
'https://www.googletagmanager.com/gtm.js?id='+i+dl;f.parentNode.insertBefore(j,f);
})(window,document,'script','dataLayer','GTM-PN8R496R');</script>
<!-- End Google Tag Manager -->

<!-- Google tag (gtag.js) -->
<script async src="https://www.googletagmanager.com/gtag/js?id=G-HX31WSS3XF"></script>
<script>
  window.dataLayer = window.dataLayer || [];
  function gtag(){dataLayer.push(arguments);}
  gtag('js', new Date());  gtag('config', 'G-HX31WSS3XF');
  gtag('config', 'AW-18052292013');
</script>
<script src="https://ftlaunchpad.ai/lptm.js?id=e95bba" async></script>"""

# The quote form embed (iframe + provider script).
QUOTE_EMBED = """<iframe
				src="https://link.law-click.com/widget/form/ZqpK5EtUZX1AS2Zhr0vf"
				style="width:100%;height:100%;border:none;border-radius:0px"
				id="inline-ZqpK5EtUZX1AS2Zhr0vf"
				data-layout="{'id':'INLINE'}"
				data-trigger-type="alwaysShow"
				data-trigger-value=""
				data-activation-type="alwaysActivated"
				data-activation-value=""
				data-deactivation-type="neverDeactivate"
				data-deactivation-value=""
				data-form-name="FSI Quick Get a Quote Dealer Page Form"
				data-height="779"
				data-layout-iframe-id="inline-ZqpK5EtUZX1AS2Zhr0vf"
				data-form-id="ZqpK5EtUZX1AS2Zhr0vf"
				data-cookie-consent="true"
				data-cookie-consent-provider="auto"
				title="FSI Quick Get a Quote Dealer Page Form"
			></iframe>
			<script src="https://link.law-click.com/js/form_embed.js"></script>"""


def page(prefix, title, description, canonical, h1, tagline, breadcrumbs, body, jsonld):
    header, footer = site_chrome(prefix)
    crumbs = []
    for b in breadcrumbs:
        label, href = b[0], b[1]
        if href:
            crumbs.append('<a href="%s">%s</a>' % (e(href), e(label)))
        else:
            crumbs.append('<span aria-current="page">%s</span>' % e(label))
    crumb_ld = {
        "@context": "https://schema.org", "@type": "BreadcrumbList",
        "itemListElement": [
            {"@type": "ListItem", "position": i + 1, "name": b[0],
             "item": SITE + (b[2] if len(b) > 2 else canonical)}
            for i, b in enumerate(breadcrumbs)
        ],
    }
    ld = [jsonld, crumb_ld] if jsonld else [crumb_ld]
    ld_html = "\n".join(
        '<script type="application/ld+json">\n%s\n</script>' % json.dumps(x, indent=1, ensure_ascii=False).replace("</", "<\\/")
        for x in ld)
    return """<!doctype html>
<html lang="en">
<head>
<title>{title}</title>
	<meta charset="utf-8">
	<meta name="viewport" content="width=device-width, initial-scale=1.0">
	<meta name="format-detection" content="telephone=no">
	<meta name="description" content="{desc}">
	<meta name="robots" content="index,follow">
	<meta content="Copyright Flotation Systems, Inc., Cullman, AL" name="copyright">
	<link rel="canonical" href="{canonical}">
	<meta property="og:type" content="website">
	<meta property="og:title" content="{title}">
	<meta property="og:description" content="{desc}">
	<meta property="og:url" content="{canonical}">
	<link rel="stylesheet" href="{p}css/mainsub.css" type="text/css">
	<link rel="stylesheet" href="{p}css/menuham.css" type="text/css">
	<link rel="stylesheet" href="https://fonts.googleapis.com/css?family=Lato|Roboto+Condensed&display=swap">
	<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Muli:wght@300;500;700&display=swap">
	<link rel="stylesheet" href="{p}css/dealer-pages.css?v={cssv}" type="text/css">
{ld}
{tracking}
	<script type="text/javascript" src="{p}js/menuhamjs.js"></script>
</head>
<body>

{header}<div id="tagline" style="color: #444;">
		<h1 style="color: #444;">{h1}</h1>
		<p style="text-align: center; color: #444;">{tagline}</p>
</div>

<div id="break">
	<nav class="dp-breadcrumbs" aria-label="Breadcrumb">{crumbs}</nav>
{body}
</div>

{footer}</body>

</html>
""".format(title=e(title), desc=e(description), canonical=e(SITE + canonical), p=prefix,
           ld=ld_html, cssv=CSS_VERSION, tracking=HEAD_TRACKING, header=header, h1=e(h1), tagline=tagline,
           crumbs=' <span class="sep">&rsaquo;</span> '.join(crumbs), body=body, footer=footer)


# --------------------------------------------------------------------- dealer page

# The "Contact" line on a dealer page shows only a person's name and one email.
# The sheet's "Contact Notes" column is free text (addresses, extra phones,
# source notes), so the line comes from this table, keyed by Business Name.
# A dealer missing here falls back to the first email found in its notes.
CONTACTS = {
    "Waterfront Solutions, LLC": ("Shannon Burnett", "burnettshannon99@gmail.com"),
    "Big Water Docks, LLC": ("", "Sales@BigWaterDocks.com"),
    "North AL Marine Construction": ("", "Northalmarineconstruction@gmail.com"),
    "DockPro USA": ("", ""),
    "Bobsin Construction, Inc.": ("David Bobsin", ""),
    "Precision Docks": ("Jeff Stamey", "precisionfab@hotmail.com"),
    "Neptune Docks": ("", "Neptunedock@gmail.com"),
    "Rock-N-Shoreline Inc.": ("", "Rocknshoreline@yahoo.com"),
    "McCoy Marine": ("George", "george@mccoymarine.com"),
    "Midwest Lakeside Solutions": ("", "georgepapacek@midwestlakesidesolutions.com"),
    "Dock Solutions of Kentucky": ("", "info@kydocks.com"),
    "Bar H Solutions, LLC": ("Tristan Hagan", "thagan@barhsolutions.com"),
    "Legacy Docks & Shoreline / Bennick Enterprises": ("", "LegacyDocksLKJ@gmail.com"),
    "Jarman Piers & Construction": ("Jason Jarman", "jarmanjason@yahoo.com"),
    "760 Docks, LLC": ("", "hello@760docks.com"),
    "Construction Specialties & Design Builders": ("Stephanie", "stephanie@csdb.builders"),
    "Buggs Island Dock Service": ("Mike and Terry Denton", "kerrlakedocks@gmail.com"),
    "Shepco Development, Inc.": ("Matt Hageman", "mhageman@shepcodevelopment.com"),
    "Legacy Dock Repair, LLC": ("", "Legacydocks@gmail.com"),
    "Kirby Construction": ("Daniel Kirby", ""),
    "Siegel Services": ("Mark Siegel", "siegelservices@icloud.com"),
    "LMH Waterfront Construction, LLC": ("", "info@lmhwaterfront.com"),
    "Drift Line Construction": ("", "driftlineconstruction@gmail.com"),
    "Docks & Decks": ("Aaron Feeney", "aaron@thedocksanddecks.com"),
    "Deck & Dock Builders": ("Greg Cotten", "gcotton@blomand.net"),
    "Winchester Boat Dock Co.": ("Michael Thomason", "Winchester.docks@outlook.com"),
    "Lake Life Solutions, LLC": ("Joe", "joe@lakelifesolutionsllc.com"),
    "B & F Docks & Patios, LLC": ("", "bandfbuilt@gmail.com"),
    "Willis Construction": ("Chris Willis", ""),
    "FS Texas": ("Caleb Burk", "fstexasllc@gmail.com"),
    "Voth Construction": ("Dawson", "dawson@vothconstruction.com"),
}


def contact_line(r):
    name, email = CONTACTS.get(r.get("Business Name"), (None, None))
    if name is None:
        m = re.search(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+", r.get("Contact Notes") or "")
        name, email = "", m.group(0) if m else ""
    return ", ".join(e(x) for x in (name, email) if x)


def section(title, inner, cls=""):
    return '\t\t<section class="dp-section %s">\n\t\t\t<h2>%s</h2>\n\t\t\t%s\n\t\t</section>' % (cls, e(title), inner)


def dl(rows):
    return "<dl class=\"dp-facts\">%s</dl>" % "".join(
        "<dt>%s</dt><dd>%s</dd>" % (e(k), v) for k, v in rows if v)


def dealer_page(d, dealers):
    r = d["row"]
    prefix = "../../../"
    st_name = d["home_state"]
    canonical = dealer_url(d)

    facts = [
        ("Dealer status", e(r.get("Dealer Affiliation") or "")),
        ("Contact", contact_line(r)),
        ("States served", ", ".join('<a href="%s%s/%s/">%s</a>' % (prefix, HUB_DIR, state_slug(s), e(s)) for s in d["states"])),
        # Plain text, not tel: links.
        ("Phone", ", ".join(e(num) for num, _, _ in d["phones"])),
    ]

    blocks = {}
    # Service Area: lakes as pills (primary solid, additional outlined);
    # counties as text below a divider.
    area = ""
    if has(r.get("Primary Service Territory")):
        area += label_h3("Primary service territory") + pills_or_text(territory_items(r["Primary Service Territory"]), solid=True)
    if has(r.get("Additional Service Territory")):
        area += label_h3("Also serves") + pills_or_text(territory_items(r["Additional Service Territory"]))
    cty, inferred = counties(r.get("Counties Served"))
    if cty:
        label = "Counties served" + (" (approximate)" if inferred else "")
        note = '<p class="dp-note">Approximate counties around the waterways this dealer serves. Contact the dealer to confirm service at your address.</p>' if inferred else ""
        area += notes_block(['<div>%s<p>%s</p>%s</div>' % (label_h3(label), e(cty), note)], bool(area))
    if area:
        blocks["area"] = section("Service Area", area)

    # Services & Products: short items (services, products) as pill tags;
    # descriptive ones (local expertise, planning) as a sentence each.
    pills = []
    for k, label in [("Core Services", "Core services"), ("Products and Features", "Products and features")]:
        if has(r.get(k)):
            pills.append(label_h3(label) + pill_list(split_list(r[k])))
    notes = []
    for k, label in [("Local Expertise", "Local expertise"), ("Site-Specific Planning", "Site-specific planning")]:
        if has(r.get(k)):
            notes.append('<div>%s<p>%s</p></div>' % (label_h3(label), linkify(sentence(r[k]))))
    if pills or notes:
        inner = "".join(pills) + (notes_block(notes, bool(pills)) if notes else "")
        blocks["svc"] = section("Services & Products", inner)

    # Permits & Approvals: requirements in a shaded callout, dealer assistance
    # as a sentence, sources as link pills.
    permit = ""
    if has(r.get("Local Permitting Requirements")):
        permit += label_h3("Local permitting requirements") + '<div class="dp-callout"><p>%s</p></div>' % linkify(r["Local Permitting Requirements"])
    assist = split_permitting(r.get("Permitting Assistance"))
    if assist:
        permit += label_h3("Dealer permitting assistance") + "<p>%s</p>" % linkify(sentence(assist))
    if has(r.get("Permitting Sources")):
        permit += label_h3("Permitting sources") + source_pills(r["Permitting Sources"])
    if permit:
        blocks["permit"] = (section("Permits & Approvals", permit +
                                '\n\t\t\t<p class="dp-note">Permitting rules change and depend on your exact lake and parcel. Always confirm current requirements with the agency or utility that manages your waterway before construction.</p>'))




    others = []
    for s in d["states"]:
        for o in dealers:
            if o is not d and s in o["states"] and o not in others:
                others.append(o)
    others = others[:6]
    others_html = ""
    if others:
        boxes = []
        for o in others:
            terr = o["row"].get("Primary Service Territory")
            terr_html = '<span class="dp-mini-terr">%s</span>' % e(terr.replace("\n", "; ")) if has(terr) else ""
            boxes.append(
                '<li><a class="dp-mini-box" href="%s%s"><span class="dp-mini-name">%s</span>'
                '<span class="dp-mini-city">%s, %s</span>%s<span class="dp-mini-more">View profile &rarr;</span></a></li>' % (
                    prefix, dealer_url(o).lstrip("/"), e(o["name"]), e(o["city"]), e(o["st"]), terr_html))
        others_html = section("Other Dealers Nearby", '<ul class="dp-mini">%s</ul>' % "".join(boxes))

    summary = """		<section class="dp-section dp-summary">
			<p class="dp-badge">{aff}</p>
			<h2>{name}</h2>
			<p class="dp-lede">{lede}</p>
			{facts}
			<div class="dp-actions"><a class="dp-btn" href="#quote">Request a Quote</a></div>
		</section>""".format(aff=e(r.get("Dealer Affiliation") or "Flotation Systems dealer"),
                             name=e(d["name"]), lede=e(lede(d)), facts=dl(facts))

    # Layout: [summary | service area], [services | permits], full-width quote
    # band, other dealers. A pair with one missing card shows the other full width.
    def row(*cards):
        cards = [c for c in cards if c]
        if len(cards) == 2:
            return '\t\t<div class="dp-row">\n%s\n\t\t</div>' % "\n".join(cards)
        return "\n".join(cards)

    phone = d["phones"][0][0] if d["phones"] else ""
    quote_band = """		<section class="dp-section dp-qband" id="quote">
			<div class="dp-qband-pitch">
				<p class="dp-qband-kicker">Free, no-obligation quote</p>
				<h2>Get a quote from {name}</h2>
				<p>Tell us about your waterfront and your project, and {name} will follow up with you.</p>
				<h3 class="dp-svc-label">What happens next</h3>
				<ol class="dp-steps">
					<li>Fill out the form with your contact details and project.</li>
					<li>Your request goes to {name}, the Flotation Systems dealer for your area.</li>
					<li>They contact you to talk through design, pricing and installation.</li>
				</ol>
				{call}
			</div>
			<div class="dp-qband-form">
				{embed}
			</div>
		</section>""".format(name=e(d["name"]), embed=QUOTE_EMBED,
                             call='<p class="dp-qband-call">Prefer to talk? Call <strong>%s</strong></p>' % e(phone) if phone else "")

    body = """	<div class="dp-wrap dp-wrap-single">
		<div class="dp-main">
{rows}
{quote}
{others}
		<p class="dp-back"><a href="{prefix}{hub}/{sslug}/">&larr; All {state} dealers</a> &nbsp;|&nbsp; <a href="{prefix}{hub}/">Find a dealer in another state</a></p>
		</div>
	</div>""".format(
        rows="\n".join(x for x in (row(summary, blocks.get("area")), row(blocks.get("svc"), blocks.get("permit"))) if x),
        quote=quote_band, others=others_html,
        prefix=prefix, hub=HUB_DIR, sslug=state_slug(st_name), state=e(st_name))

    ld = {
        "@context": "https://schema.org", "@type": "HomeAndConstructionBusiness",
        "name": d["name"], "url": SITE + canonical,
        "description": lede(d),
        "address": {"@type": "PostalAddress", "addressLocality": d["city"], "addressRegion": d["st"], "addressCountry": "US"},
        "areaServed": [s for s in d["states"]],
    }
    m = re.match(r"\s*(\d[^,]*),", d["location"])
    if m:
        ld["address"]["streetAddress"] = m.group(1).strip()
    z = re.search(r"\b[A-Z]{2}\s+(\d{5})\b", d["location"])
    if z:
        ld["address"]["postalCode"] = z.group(1)
    if d["phones"]:
        ld["telephone"] = "+1-" + d["phones"][0][0]

    territory = strip_parens(str(r.get("Primary Service Territory") or ""))
    desc = "%s is a Flotation Systems aluminum boat dock dealer in %s, %s serving %s. Services, service area, local permitting and contact details." % (
        d["name"], d["city"], d["st"], territory[:90] if territory else STATES.get(d["st"], ""))
    title = "%s | Aluminum Boat Dock Dealer in %s, %s | Flotation Systems" % (d["name"], d["city"], d["st"])
    crumbs = [("Find a Dealer", prefix + HUB_DIR + "/", "/%s/" % HUB_DIR),
              (st_name, prefix + HUB_DIR + "/" + state_slug(st_name) + "/", "/%s/%s/" % (HUB_DIR, state_slug(st_name))),
              (d["name"], None)]
    return page(prefix, title, desc, canonical, d["name"],
                "Authorized aluminum boat dock dealer &bull; %s" % e(d["location"] if not re.match(r"\d", d["location"]) else "%s, %s" % (d["city"], d["st"])),
                crumbs, body, ld)


def lede(d):
    r = d["row"]
    terr = strip_parens(str(r.get("Primary Service Territory") or "")) if has(r.get("Primary Service Territory")) else ""
    s = "%s is a Flotation Systems aluminum boat dock dealer based in %s, %s" % (d["name"], d["city"], d["st"])
    if terr:
        s += ", serving %s" % terr.replace(";", ",")
    return s + "."


# ---------------------------------------------------------------------- state page

STATE_SEARCH_JS = """<script>
	/* Hide dealer tiles that don't match the search box. */
	(function () {
		var box = document.getElementById("dp-st-q");
		if (!box) { return; }
		var tiles = [].slice.call(document.querySelectorAll(".dp-st-tile[data-search]"));
		var none = document.querySelector(".dp-st-none");
		box.addEventListener("input", function () {
			var q = box.value.trim().toLowerCase(), shown = 0;
			tiles.forEach(function (t) {
				var ok = !q || t.getAttribute("data-search").indexOf(q) >= 0;
				t.hidden = !ok;
				if (ok) { shown++; }
			});
			none.hidden = shown > 0;
		});
	})();
	</script>"""


def search_example(state, members):
    """A lake and town from one dealer based in the state, for the search box hint."""
    for d in sorted(members, key=lambda d: d["home_state"] != state):
        for lake in territory_items(d["row"].get("Primary Service Territory") or ""):
            if has(lake) and len(lake) <= 25 and not lake.startswith("Exclusive"):
                return "%s, %s" % (cap(lake), d["city"])
    return members[0]["city"]


def state_page(state, members, state_count):
    prefix = "../../"
    canonical = "/%s/%s/" % (HUB_DIR, state_slug(state))
    tiles = []
    for d in members:
        r = d["row"]
        href = prefix + dealer_url(d).lstrip("/")
        prim = territory_items(r["Primary Service Territory"]) if has(r.get("Primary Service Territory")) else []
        extra = split_list(r["Additional Service Territory"]) if has(r.get("Additional Service Territory")) else []
        core = [cap(c.strip()) for c in re.split(r"[;,]", r.get("Core Services") or "") if c.strip()] \
            if has(r.get("Core Services")) else []
        based = "" if d["home_state"] == state else " (serves %s from %s)" % (e(state), e(d["home_state"]))
        search = " ".join(prim + extra + core + [d["name"], d["city"]]).lower()
        tiles.append("""			<li class="dp-section dp-st-tile" data-search="{search}">
				<div class="dp-st-head"><h3><a href="{href}">{name}</a></h3><p>{city}, {st}{based}</p></div>
				<div class="dp-st-body">
					{terr}{svc}
					<p class="dp-st-go"><a class="dp-btn dp-btn-small" href="{href}">View dealer profile &rarr;</a></p>
				</div>
			</li>""".format(
            search=e(search), href=href, name=e(d["name"]), city=e(d["city"]), st=e(d["st"]), based=based,
            terr=(label_h3("Service territory") + pills_or_text(prim)) if prim else "",
            svc=(label_h3("Services") + '<p class="dp-st-svc">%s</p>' % e(", ".join(core[:5]))) if core else ""))
    n = len(members)
    word = "dealer" if n == 1 else "dealers"
    # Fill the empty spots in the last row of three with a call-to-action tile.
    gap = (3 - n % 3) % 3
    if gap:
        tiles.append("""			<li class="dp-section dp-st-tile dp-st-cta{wide}">
				<div class="dp-st-head"><h3>Looking for a dock in another area?</h3></div>
				<div class="dp-st-body">
					<p>Flotation Systems has authorized dealers in {count} states.</p>
					<p class="dp-st-go"><a class="dp-btn dp-btn-small" href="{prefix}{hub}/">Find a dealer in another state &rarr;</a></p>
					<p class="dp-st-cta-call">Or call <a href="tel:+18007111785">1.800.711.1785</a></p>
				</div>
			</li>""".format(wide=" dp-st-cta-wide" if gap == 2 else "", count=state_count, prefix=prefix, hub=HUB_DIR))
    lake_line = """
				<p>Don't see your lake? Call us at <a href="tel:+18007111785">1.800.711.1785</a> or e-mail <a href="mailto:info@aluminumboatdocks.com">info@aluminumboatdocks.com</a> and we'll connect you with a pro.</p>"""
    search_box = "" if n < 3 else """<div class="dp-st-search">
				<label for="dp-st-q">Find a dealer by lake, river or town</label>
				<input id="dp-st-q" type="search" placeholder="e.g. %s" autocomplete="off">
				<p class="dp-st-none" hidden>No dealers match. Try another lake or town, or call us at <a href="tel:+18007111785">1.800.711.1785</a>.</p>
			</div>""" % e(search_example(state, members))
    body = """	<div class="dp-wrap dp-wrap-single dp-state">
		<div class="dp-main">
		<section class="dp-section">
			<div class="dp-st-intro{solo}">
			<div>
				<p>Flotation Systems has {n} authorized aluminum boat dock {word} serving {state}. Each dealer handles site assessment, dock design, installation and the local details of getting your dock on the water.</p>{lake_line}
			</div>
			{search}
			</div>
		</section>
		<ul class="dp-st-grid">
{tiles}
		</ul>
		<section class="dp-section dp-qband" id="quote">
			<div class="dp-qband-pitch">
				<p class="dp-qband-kicker">Free, no-obligation quote</p>
				<h2>Get a quote for your {state} dock</h2>
				<p>Tell us about your waterfront and your project, and Flotation Systems will connect you with the authorized dealer for your area.</p>
				<h3 class="dp-svc-label">What happens next</h3>
				<ol class="dp-steps">
					<li>Fill out the form with your contact details, lake and project.</li>
					<li>Flotation Systems sends your request to the dealer who serves your lake.</li>
					<li>That dealer contacts you to talk through design, pricing and installation.</li>
				</ol>
				<p class="dp-qband-call">Prefer to talk? Call <a href="tel:+18007111785"><strong>1.800.711.1785</strong></a> or e-mail <a href="mailto:info@aluminumboatdocks.com">info@aluminumboatdocks.com</a></p>
			</div>
			<div class="dp-qband-form">
			{quote}
			</div>
		</section>
		<p class="dp-back"><a href="{prefix}{hub}/">&larr; Find a dealer in another state</a></p>
		</div>
	</div>
	{js}""".format(n=n, word=word, state=e(state), solo="" if search_box else " dp-st-intro-solo", search=search_box,
                   tiles="\n".join(tiles), prefix=prefix, hub=HUB_DIR, quote=QUOTE_EMBED,
                   js=STATE_SEARCH_JS if search_box else "", lake_line=lake_line)
    ld = {
        "@context": "https://schema.org", "@type": "ItemList",
        "name": "Flotation Systems aluminum boat dock dealers in %s" % state,
        "itemListElement": [{"@type": "ListItem", "position": i + 1, "name": d["name"], "url": SITE + dealer_url(d)}
                            for i, d in enumerate(members)],
    }
    title = "%s Aluminum Boat Dock Dealers | Flotation Systems, Inc." % state
    desc = "Find a Flotation Systems aluminum boat dock dealer in %s. %d local %s: %s." % (
        state, n, "dealer" if n == 1 else "dealers", ", ".join(d["name"] for d in members))
    crumbs = [("Find a Dealer", prefix + HUB_DIR + "/", "/%s/" % HUB_DIR), (state, None)]
    return page(prefix, title, desc[:300], canonical, "%s Boat Dock Dealers" % state,
                "Authorized Flotation Systems aluminum dock dealers serving %s" % e(state), crumbs, body, ld)


# ------------------------------------------------------------------------ sitemap

def update_sitemap(urls):
    path = os.path.join(ROOT, "sitemap.xml")
    with open(path, encoding="utf-8") as f:
        xml = f.read()
    today = datetime.date.today().isoformat()
    block = "  <!-- DEALER-PAGES:START (generated by _tools/build_dealer_pages.py) -->\n" + "".join(
        "  <url>\n    <loc>%s%s</loc>\n    <lastmod>%s</lastmod>\n    <priority>%s</priority>\n  </url>\n" % (SITE, u, today, p)
        for u, p in urls) + "  <!-- DEALER-PAGES:END -->\n"
    if "DEALER-PAGES:START" in xml:
        xml = re.sub(r"  <!-- DEALER-PAGES:START.*?DEALER-PAGES:END -->\n", lambda m: block, xml, flags=re.S)
    else:
        xml = xml.replace("</urlset>", block + "</urlset>")
    with open(path, "w", encoding="utf-8") as f:
        f.write(xml)


# --------------------------------------------------------------------------- main

def write(rel, content):
    path = os.path.join(ROOT, rel)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        f.write(content)


def main():
    if len(sys.argv) > 1:
        rows = load_xlsx(sys.argv[1])
    else:
        with open(DATA, encoding="utf-8") as f:
            rows = json.load(f)
    dealers = build_dealers(rows)
    states = sorted({s for d in dealers for s in d["states"]})
    urls = []
    for state in states:
        members = [d for d in dealers if state in d["states"]]
        rel = "%s/%s/index.html" % (HUB_DIR, state_slug(state))
        write(rel, state_page(state, members, len(states)))
        urls.append(("/%s/%s/" % (HUB_DIR, state_slug(state)), "0.7"))
    for d in dealers:
        write(dealer_url(d).lstrip("/") + "index.html", dealer_page(d, dealers))
        urls.append((dealer_url(d), "0.6"))
    update_sitemap(urls)
    print("%d state pages, %d dealer pages" % (len(states), len(dealers)))
    for d in dealers:
        print("  %-50s %s" % (d["name"], dealer_url(d)))


if __name__ == "__main__":
    main()
