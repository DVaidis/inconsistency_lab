#!/usr/bin/env python3
"""Inconsistency Lab — construit le site à partir du Google Doc.

Le Google Doc est téléchargé au format Word (.docx) puis lu : seuls les tableaux comptent,
rangés sous les titres de niveau 1 (sections), 2 et 3 (éléments). Les suggestions non
acceptées sont ignorées (le site montre le texte validé).

Usage :
  python3 generateur/build_site.py --out _site           # lit le Doc indiqué dans generateur/google-doc.txt
  python3 generateur/build_site.py --docx fichier.docx    # lit un fichier local (essai)
Bibliothèque standard Python uniquement (Pillow facultatif, pour réduire les photos).
"""
import argparse, hashlib, html, io, json, os, re, shutil, sys, unicodedata, urllib.request, zipfile
import xml.etree.ElementTree as ET
from urllib.parse import quote, urlparse, parse_qs

GH = bool(os.environ.get("GITHUB_ACTIONS"))
HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)

WARNINGS = []
def warn(msg):
    WARNINGS.append(msg)
    print(("::warning::" if GH else "ATTENTION : ") + msg, file=sys.stderr)
def fail(msg):
    print(("::error::" if GH else "ERREUR : ") + msg, file=sys.stderr)
    sys.exit(1)

# ============================================================== lecture du .docx
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
V = "{urn:schemas-microsoft-com:vml}"

def norm(s):
    s = unicodedata.normalize("NFKD", s or "")
    s = "".join(ch for ch in s if not unicodedata.combining(ch)).lower()
    s = s.replace("’", "'").replace("·", " ")
    s = re.sub(r"[^a-z0-9&]+", " ", s).strip()
    return re.sub(r"^\d+\s*(bis\s+)?", "", s).strip()

def unwrap(url):
    """Liens Google (google.com/url?q=...) -> lien réel."""
    if url and re.match(r"https?://(www\.)?google\.[a-z.]+/url\?", url):
        q = parse_qs(urlparse(url).query).get("q")
        if q:
            return q[0]
    return url

def as_url(text):
    t = (text or "").strip()
    if not t or " " in t:
        return ""
    if re.match(r"^(https?:)?//", t) or t.startswith("mailto:"):
        return t if not t.startswith("//") else "https:" + t
    if re.match(r"^[\w.-]+\.[a-z]{2,}(/\S*)?$", t, re.I):
        return "https://" + t
    return ""

def on(el):
    return el is not None and el.get(W + "val", "true") not in ("0", "false", "none")

class Para:
    def __init__(self):
        self.segs, self.images = [], []
    def add(self, text, it=False, b=False, link=None):
        if text:
            self.segs.append((text, it, b, link))
    @property
    def text(self):
        return "".join(s[0] for s in self.segs).strip()
    @property
    def links(self):
        return [s[3] for s in self.segs if s[3]]
    @property
    def html(self):
        out, i, segs = [], 0, self.segs
        while i < len(segs):
            link = segs[i][3]
            j = i
            while j < len(segs) and segs[j][3] == link:
                j += 1
            inner = ""
            for text, it, b, _ in segs[i:j]:
                t = html.escape(text, quote=False).replace("\n", "<br>")
                if b: t = f"<strong>{t}</strong>"
                if it: t = f"<em>{t}</em>"
                inner += t
            out.append(f'<a href="{html.escape(link)}">{inner}</a>' if link else inner)
            i = j
        s = "".join(out).strip()
        s = re.sub(r"</em><em>|</strong><strong>", "", s)
        return s

class Cell:
    def __init__(self, paras=None):
        self.paras = [p for p in (paras or []) if p.text or p.images]
    @property
    def text(self):
        return "\n".join(p.text for p in self.paras if p.text).strip()
    @property
    def html(self):       # en ligne
        return "<br>".join(p.html for p in self.paras if p.text)
    @property
    def blocks(self):     # un élément par paragraphe
        return [p.html for p in self.paras if p.text]
    @property
    def link(self):
        for p in self.paras:
            for l in p.links:
                return unwrap(l)
        return as_url(self.text.split("\n")[0] if self.text else "")
    @property
    def images(self):
        return [im for p in self.paras for im in p.images]
EMPTY = Cell()

class Docx:
    def __init__(self, data):
        try:
            self.z = zipfile.ZipFile(io.BytesIO(data))
            self.root = ET.fromstring(self.z.read("word/document.xml"))
        except Exception as e:
            fail(f"Le fichier reçu n'est pas un document Word lisible ({e}). Le Doc est-il partagé en lecture « Tous les utilisateurs disposant du lien » ?")
        self.rels = {}
        try:
            for rel in ET.fromstring(self.z.read("word/_rels/document.xml.rels")):
                self.rels[rel.get("Id")] = (rel.get("Target"), rel.get("TargetMode"))
        except KeyError:
            pass
        self.styles = {}
        try:
            for s in ET.fromstring(self.z.read("word/styles.xml")).findall(W + "style"):
                n = s.find(W + "name")
                self.styles[s.get(W + "styleId")] = (n.get(W + "val") if n is not None else s.get(W + "styleId")).lower()
        except KeyError:
            pass

    def image(self, rid):
        t = self.rels.get(rid)
        if not t:
            return None
        target, mode = t
        if mode == "External":
            return ("url", target, "")
        path = target[1:] if target.startswith("/") else os.path.normpath("word/" + target).replace("\\", "/")
        try:
            return ("data", self.z.read(path), os.path.splitext(path)[1].lower())
        except KeyError:
            return None

    def level(self, p):
        ppr = p.find(W + "pPr")
        if ppr is None:
            return 0
        ps = ppr.find(W + "pStyle")
        if ps is not None:
            sid = ps.get(W + "val")
            name = self.styles.get(sid, sid.lower())
            if name in ("title", "titre"):
                return -1
            m = re.match(r"(heading|titre)\s*(\d)", name) or re.match(r"(heading|titre)(\d)$", sid.lower())
            if m:
                return int(m.group(2))
        ol = ppr.find(W + "outlineLvl")
        if ol is not None and ol.get(W + "val", "9").isdigit() and int(ol.get(W + "val")) < 9:
            return int(ol.get(W + "val")) + 1
        return 0

    def para(self, p):
        out = Para()
        self._walk(p, out, None)
        return out

    def _walk(self, el, out, link):
        for ch in el:
            tag = ch.tag
            if tag in (W + "pPr", W + "ins", W + "moveTo"):
                continue  # mise en forme, ou suggestion d'ajout pas encore acceptée
            if tag == W + "r":
                self._run(ch, out, link)
            elif tag == W + "hyperlink":
                rid = ch.get(R + "id")
                url = self.rels[rid][0] if rid in self.rels else None
                self._walk(ch, out, unwrap(url) or link)
            elif tag in (W + "del", W + "moveFrom", W + "smartTag", W + "sdt", W + "sdtContent", W + "fldSimple", W + "customXml"):
                self._walk(ch, out, link)  # suggestion de suppression pas encore acceptée : le texte reste

    def _run(self, r, out, link):
        rpr = r.find(W + "rPr")
        it = on(rpr.find(W + "i")) if rpr is not None else False
        b = on(rpr.find(W + "b")) if rpr is not None else False
        for ch in r:
            if ch.tag in (W + "t", W + "delText"):
                out.add(ch.text or "", it, b, link)
            elif ch.tag == W + "tab":
                out.add(" ", it, b, link)
            elif ch.tag in (W + "br", W + "cr"):
                out.add("\n", it, b, link)
            elif ch.tag in (W + "drawing", W + "pict", W + "object"):
                for bl in ch.iter(A + "blip"):
                    im = self.image(bl.get(R + "embed") or bl.get(R + "link"))
                    if im: out.images.append(im)
                for bl in ch.iter(V + "imagedata"):
                    im = self.image(bl.get(R + "id"))
                    if im: out.images.append(im)

    def table(self, tbl):
        rows = []
        for tr in tbl.findall(W + "tr"):
            trpr = tr.find(W + "trPr")
            if trpr is not None and trpr.find(W + "ins") is not None:
                continue  # ligne ajoutée en suggestion
            rows.append([Cell([self.para(p) for p in tc.iter(W + "p")]) for tc in tr.findall(W + "tc")])
        return rows

    def blocks(self):
        body = self.root.find(W + "body")
        def walk(el):
            for ch in el:
                if ch.tag == W + "p":
                    yield ("p", ch)
                elif ch.tag == W + "tbl":
                    yield ("t", ch)
                elif ch.tag in (W + "sdt", W + "sdtContent", W + "customXml"):
                    yield from walk(ch)
        yield from walk(body)

class Node:
    def __init__(self, title, level):
        self.title, self.level, self.tables, self.children = title, level, [], []
        self.key = norm(title)

def parse(data):
    d = Docx(data)
    root = Node("", 0)
    stack = [root]
    for kind, el in d.blocks():
        if kind == "p":
            lv = d.level(el)
            if lv >= 1:
                lv = min(lv, 3)
                title = d.para(el).text
                if not title:
                    continue
                while len(stack) > lv:
                    stack.pop()
                while len(stack) < lv:  # niveau sauté
                    n = Node("", len(stack)); stack[-1].children.append(n); stack.append(n)
                n = Node(title, lv)
                stack[-1].children.append(n)
                stack.append(n)
        else:
            rows = d.table(el)
            if rows:
                stack[-1].tables.append(rows)
    return root

# ============================================================== accès au contenu
FALSY = {"non", "no", "n", "0", "false", "faux", "masquer", "cacher"}

class Fields:
    """Tableaux « Champ | English | Français » (ou « Champ | Valeur ») d'un élément."""
    def __init__(self, node, where):
        self.where, self.d, self.used = where, {}, set()
        for rows in node.tables:
            if not rows or not rows[0] or norm(rows[0][0].text) != "champ":
                continue
            two = len(rows[0]) == 2
            for r in rows[1:]:
                if not r: continue
                k = norm(r[0].text)
                if not k or k in self.d: continue
                en = r[1] if len(r) > 1 else EMPTY
                fr = en if two else (r[2] if len(r) > 2 else EMPTY)
                self.d[k] = (en, fr)
    def cells(self, *labels):
        for lab in labels:
            k = norm(lab)
            self.used.add(k)
            if k in self.d:
                return self.d[k]
        return EMPTY, EMPTY
    def has(self, label):
        return norm(label) in self.d
    def bi(self, label, *alts, block=False):
        en, fr = self.cells(label, *alts)
        if block:
            e, f = en.blocks, fr.blocks
            return e, (f or e)
        e, f = en.html, fr.html
        return e, (f or e)
    def text(self, label, *alts):
        return self.cells(label, *alts)[0].text
    def link(self, label, *alts):
        return self.cells(label, *alts)[0].link
    def show(self):
        return norm(self.text("Afficher")) not in FALSY
    def images(self, label):
        return self.cells(label)[0].images
    def unused(self):
        for k in self.d:
            if k not in self.used:
                warn(f"{self.where} : la ligne « {k} » n'est pas reconnue (renommée ?). Elle est ignorée.")

def list_rows(node, first_col=None):
    """Tableaux de liste : la 1re ligne donne les noms de colonnes."""
    out = []
    for rows in node.tables:
        if not rows or not rows[0]:
            continue
        head = [norm(c.text) for c in rows[0]]
        if head[0] == "champ" or (first_col and head[0] != norm(first_col)):
            continue
        for r in rows[1:]:
            if not any(c.text or c.images for c in r):
                continue
            row = {h: (r[i] if i < len(r) else EMPTY) for i, h in enumerate(head)}
            if norm(row.get("afficher", EMPTY).text) in FALSY:
                continue
            out.append(row)
    return out

def col(row, *names):
    for n in names:
        c = row.get(norm(n))
        if c is not None:
            return c
    return EMPTY

def child(node, *starts):
    for c in node.children:
        for s in starts:
            if c.key.startswith(norm(s)):
                return c
    return None

SECTIONS = [("reglages", "reglage"), ("accueil", "accueil"), ("approche", "approche"), ("recherche", "recherche"),
            ("projets", "projet"), ("mms", "atelier"), ("actualites", "actualite"), ("enseignement", "enseignement"),
            ("equipe", "equipe"), ("rejoindre", "rejoindre"), ("logiciels", "logiciel"), ("videos", "video"),
            ("publications", "publication"), ("contact", "contact"), ("reseau", "reseau"), ("pi", "page"),
            ("vie", "vie"), ("vie", "fun"), ("vie", "lab life")]
IGNORED = ("mode d'emploi", "mode d emploi", "identite visuelle", "a completer")

def sections(root):
    found = {}
    for n in root.children:
        key = next((k for k, start in SECTIONS if n.key.startswith(start)), None)
        if key and key not in found:
            found[key] = n
        elif not key and not n.key.startswith(IGNORED):
            warn(f"Section « {n.title} » non reconnue : ignorée (titre de niveau 1 renommé ?).")
    for k in ("accueil", "projets", "equipe"):
        if k not in found:
            fail(f"Section indispensable introuvable dans le Doc : « {k} ». Les titres de niveau 1 ont-ils été renommés ? Le site en ligne n'est pas modifié.")
    return found

# ============================================================== rendu HTML
def esc(s):
    return html.escape(s or "", quote=True)

def bi(en, fr, tag="span", cls=None):
    c = f' class="{cls}"' if cls else ""
    if (en or "") == (fr or ""):
        return f"<{tag}{c}>{en}</{tag}>" if (tag != "span" or cls) else (en or "")
    return f'<{tag}{c} lang="en">{en}</{tag}><{tag}{c} lang="fr">{fr}</{tag}>'

def bib(pair, tag="span", cls=None):
    return bi(pair[0], pair[1], tag, cls)

def blocks(pair, tag="p", cls=None):
    en, fr = pair
    c = f' class="{cls}"' if cls else ""
    if en == fr:
        return "".join(f"<{tag}{c}>{x}</{tag}>" for x in en)
    return "".join(f'<{tag}{c} lang="en">{x}</{tag}>' for x in en) + "".join(f'<{tag}{c} lang="fr">{x}</{tag}>' for x in fr)

AND = "0,72 22,0 38,0 60,72 45,72 30,22 15,72"
OR = "0,0 15,0 30,50 45,0 60,0 38,72 22,72"
GT = "0,0 18,0 60,36 18,72 0,72 42,36"
def glyph(pts, cls):
    return f'<svg viewBox="0 0 60 72" aria-hidden="true"><polygon class="{cls}" points="{pts}"></polygon></svg>'
def signature():
    m = {"D": glyph(GT, "g-ink"), "A": glyph(AND, "g-acc"), "V": glyph(OR, "g-acc")}
    return '<span aria-hidden="true">' + "".join(m.get(ch, ch) for ch in "DAVID VAIDIS") + '</span><span class="sr-only">David C. Vaidis</span>'

FONTS = '<link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin><link href="https://fonts.googleapis.com/css2?family=Archivo:wdth,wght@62..125,400..900&family=Inter:wght@400;500;600&family=IBM+Plex+Mono:wght@400;500&display=swap" rel="stylesheet">'

def head(title, desc):
    return f'''<!doctype html>
<html lang="en" data-lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{esc(title)}</title>
<meta name="description" content="{esc(desc)}">
<meta property="og:title" content="{esc(title)}">
<meta property="og:description" content="{esc(desc)}">
<meta property="og:image" content="assets/img/avatar-400.png">
<link rel="icon" href="assets/img/favicon.svg" type="image/svg+xml">
<link rel="icon" href="assets/img/favicon.ico" sizes="any">
<link rel="apple-touch-icon" href="assets/img/apple-touch-icon.png">
{FONTS}
<link rel="stylesheet" href="assets/style.css">
</head>
<body>
'''

NAV = [("approach", "Approach", "Approche"), ("research", "Research", "Recherche"), ("projects", "Projects", "Projets"),
       ("mms", "M&amp;Ms", "M&amp;Ms"), ("team", "Team", "Équipe"), ("publications", "Publications", "Publications"),
       ("software", "Software", "Logiciels"), ("videos", "Videos", "Vidéos"), ("teaching", "Teaching", "Enseignement"), ("lablife", "Lab life", "Vie du labo"), ("contact", "Contact", "Contact")]

EGG_SVG = '<svg viewBox="0 0 36 24" width="30" height="20" aria-hidden="true"><rect x="0" y="0" width="11" height="11"/><rect x="12" y="0" width="11" height="11"/><rect x="24" y="0" width="11" height="11"/><rect x="12" y="12" width="11" height="11"/></svg>'

def header(home, pi_slug, have):
    base = "" if home else "index.html"
    nav = "".join(f'<a href="{base}#{a}">{bi(en, fr)}</a>' for a, en, fr in NAV if a in have)
    sig = f'<a class="sig hdr-sig" href="{pi_slug}.html">{signature()}</a>' if pi_slug else f'<span class="sig hdr-sig">{signature()}</span>'
    return f'''<header class="site-header">
<div class="wrap hdr-row1">
<a class="brand" href="{base or "#top"}" aria-label="Inconsistency Lab"><img src="assets/img/logo-inconsistency-lab.svg" alt=""><span>Inconsistency Lab</span></a>
<div class="egg-zone"><button class="egg" type="button" aria-label="Tetris" title="?">{EGG_SVG}</button></div>
{sig}
</div>
<div class="wrap hdr-row2">
<nav class="nav" aria-label="Main">{nav}</nav>
<div class="lang-toggle" role="group" aria-label="Language / Langue"><button type="button" data-l="en" aria-pressed="true">EN</button><button type="button" data-l="fr" aria-pressed="false">FR</button></div>
</div>
</header>
'''

def simple_footer(pi_slug):
    sig = f'<a class="sig" style="font-size: 22px" href="{pi_slug}.html">{signature()}</a>' if pi_slug else ""
    return f'''<footer class="dark on-dark">
<div class="wrap" style="padding-top: 40px; padding-bottom: 40px; display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 16px">
{sig}
<p style="margin: 0; font-size: 13px; color: #A3A39C">© <span id="year">2026</span> Inconsistency Lab · <a href="index.html#contact" style="text-decoration: underline">Contact</a></p>
</div>
</footer>
<script src="assets/config.js"></script>
<script src="assets/site.js"></script>
</body>
</html>
'''

ICON_CLOCK = '<svg width="26" height="26" viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="#14141A" stroke-width="1.8"><circle cx="12" cy="12" r="9"></circle><path d="M12 7v5l3 2"></path></svg>'
ICON_PAPER = '<svg width="26" height="26" viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="#14141A" stroke-width="1.8"><path d="M6 2.5h8l4 4v15H6z"></path><path d="M14 2.5v4h4"></path><path d="M9 11h6M9 14.5h6M9 18h4"></path></svg>'
ICON_BTS = '<svg width="26" height="26" viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="#14141A" stroke-width="1.8"><circle cx="12" cy="12" r="9.5"></circle><circle cx="12" cy="6.5" r="1.6" fill="#14141A"></circle><circle cx="6.8" cy="14.5" r="1.6" fill="#14141A"></circle><circle cx="17.2" cy="14.5" r="1.6" fill="#14141A"></circle><path d="M12 6.5 6.8 14.5 17.2 14.5Z"></path></svg>'

def pubcol(icon, ten, tfr, sen, sfr, key):
    return f'''<div class="pub-col">
<div class="pub-head">{icon}<div><h3 class="h3">{bi(ten, tfr)}</h3><span class="label-muted" style="font-size: 12px">{bi(sen, sfr)}</span></div></div>
<ol class="pubs" id="pubs-{key}"></ol>
</div>'''

def tlink(name, url=""):
    url = url or f"https://theses.fr/resultats?q={quote(name)}&domaine=theses"
    return f'<a class="tlink" href="{esc(url)}">theses.fr ↗</a>'

def slugify(s):
    s = unicodedata.normalize("NFKD", s or "")
    s = "".join(ch for ch in s if not unicodedata.combining(ch)).lower()
    return re.sub(r"[^a-z0-9.-]+", "-", s).strip("-.")

def initials(name):
    parts = [p for p in re.split(r"[\s-]+", name) if p and p[0].isalpha()]
    return (parts[0][0] + parts[-1][0]).upper() if len(parts) > 1 else name[:2].upper()

# ============================================================== photos
class Photos:
    def __init__(self, out):
        self.out = out
        self.dir = os.path.join(out, "assets", "img", "team")
        os.makedirs(self.dir, exist_ok=True)

    def _save(self, slug, data, ext, size=(720, 900)):
        ext = {".jpeg": ".jpg", ".jpe": ".jpg"}.get(ext, ext) or ".jpg"
        try:
            from PIL import Image
            im = Image.open(io.BytesIO(data))
            im = im.convert("RGB")
            im.thumbnail(size)
            buf = io.BytesIO()
            im.save(buf, "JPEG", quality=84, optimize=True)
            data, ext = buf.getvalue(), ".jpg"
        except Exception:
            if ext not in (".jpg", ".png", ".gif", ".webp"):
                return None
        name = f"{slug}{ext}"
        for old in os.listdir(self.dir):
            if os.path.splitext(old)[0] == slug and old != name:
                os.remove(os.path.join(self.dir, old))
        with open(os.path.join(self.dir, name), "wb") as f:
            f.write(data)
        return os.path.relpath(os.path.join(self.dir, name), self.out).replace(os.sep, "/")

    def get(self, slug, cell, who):
        """Photo insérée dans le Doc > lien dans le Doc > fichier déjà dans assets/img/team > rien."""
        for kind, *rest in cell.images:
            if kind == "data":
                p = self._save(slug, rest[0], rest[1])
                if p: return p
            elif kind == "url":
                p = self._download(slug, rest[0], who)
                if p: return p
        existing = next((slug + e for e in (".jpg", ".jpeg", ".png", ".webp") if os.path.exists(os.path.join(self.dir, slug + e))), None)
        url = cell.link
        if url:
            p = self._download(slug, url, who, quiet=bool(existing))
            if p: return p
        return f"assets/img/team/{existing}" if existing else None

    def _download(self, slug, url, who, quiet=False):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (site Inconsistency Lab)"})
            with urllib.request.urlopen(req, timeout=20) as r:
                data = r.read()
                ext = os.path.splitext(urlparse(url).path)[1].lower() or ".jpg"
            return self._save(slug, data, ext if len(ext) <= 5 else ".jpg")
        except Exception as e:
            if not quiet:
                warn(f"Photo de {who} : le lien ne répond pas ({e.__class__.__name__}). Insère plutôt l'image dans le Doc.")
            return None

def fetch_listed_photos(repo):
    """generateur/photos-liens.txt : télécharge une fois les photos listées et les garde dans assets/img/team."""
    path = os.path.join(HERE, "photos-liens.txt")
    if not os.path.exists(path):
        return
    keeper = Photos(repo)  # enregistre dans <dépôt>/assets/img/team
    for line in open(path, encoding="utf-8"):
        line = line.split("#", 1)[0].strip() if line.lstrip().startswith("#") else line.strip()
        parts = line.split()
        if len(parts) < 2 or not parts[1].startswith("http"):
            continue
        slug, url = slugify(parts[0]), parts[1]
        if any(os.path.exists(os.path.join(keeper.dir, slug + e)) for e in (".jpg", ".jpeg", ".png", ".webp")):
            continue
        if keeper._download(slug, url, slug):
            print(f"Photo récupérée : {slug}")

def photo_html(src, ini, pi=False):
    cls = "photo pi" if pi else "photo"
    img = f'<img src="{esc(src)}" alt="" loading="lazy" onerror="this.remove()">' if src else ""
    return f'<div class="{cls}">{img}{esc(ini)}</div>'

# ============================================================== construction
def build(root, out):
    S = sections(root)
    have = set()
    pages = {}

    # ---------- réglages
    st = Fields(S["reglages"], "Réglages") if "reglages" in S else None
    def setting(label, default=""):
        return (st.text(label) if st else "") or default
    contact = Fields(S["contact"], "Contact") if "contact" in S else None
    email = (contact.text("E-mail") if contact else "") or "david.vaidis@univ-tlse2.fr"
    def num(label, default):
        try:
            return max(1, min(10, int(re.sub(r"\D", "", setting(label)) or default)))
        except ValueError:
            return default
    config = {
        "orcid": setting("ORCID", "0000-0002-1954-2219"),
        "bluesky": setting("Compte Bluesky", "vaidis.bsky.social").lstrip("@"),
        "blueskyCount": num("Nombre de posts Bluesky", 3),
        "pubsPerColumn": num("Publications par colonne (accueil)", 3),
        "web3formsKey": setting("Clé Web3Forms", "502b2f2e-a6a6-41f5-8dfe-ddb9fb9c55ec"),
        "contactEmail": email,
        "excludeDois": [x.strip().lower().replace("https://doi.org/", "") for x in setting("DOI à exclure").split("\n") if x.strip()],
        "addDois": [x.strip().lower().replace("https://doi.org/", "") for x in re.split(r"[\n,;\s]+", setting("DOI à ajouter")) if x.strip()],
    }
    site_title = setting("Titre de l’onglet", "Inconsistency Lab — David C. Vaidis")
    site_desc = setting("Description (moteurs de recherche)", "Inconsistency Lab: how people build their worldview and handle information that contradicts their expectations. Social psychology, meta-science and Big Team Science, Toulouse.")
    if st: st.unused()

    photos = Photos(out)

    # ---------- page PI
    pi_slug, pi = None, None
    if "pi" in S:
        pi = Fields(S["pi"], "Page PI")
        pi_slug = slugify(pi.text("Identifiant de la page")) or "vaidis.david"

    sections_html = []

    # ---------- accueil
    home = Fields(S["accueil"], "Accueil")
    hero = f'''<section class="wrap hero">
<div class="hero-main">
<div class="hero-title">
<img src="assets/img/logo-inconsistency-lab.svg" alt="">
<h1 class="wm"><span class="w1">Inconsistency</span> <span class="w2">Lab</span></h1>
</div>
<p class="hero-sub">{bib(home.bi("Sous-titre"))}</p>
<p class="hero-text">{bib(home.bi("Texte d’accroche", "Texte d'accroche"))}</p>
<div class="btns"><a class="btn btn-dark" href="#approach">{bi("Our approach →", "Notre approche →")}</a><a class="btn" href="#publications">Publications</a></div>
</div>
<div class="hero-fig" aria-hidden="true">
<div class="grid96" id="grid96"></div>
<p class="label-muted" style="font-size: 12px">{bib(home.bi("Légende de la figure"))}</p>
</div>
</section>'''
    home.unused()
    sections_html.append(hero)

    # ---------- approche
    if "approche" in S:
        n = S["approche"]; f = Fields(n, "Approche")
        cols = ""
        for b in n.children:
            bf = Fields(b, f"Approche › {b.title}")
            if not bf.show(): continue
            cols += f'<div><p class="sym">{esc(bf.text("Symbole"))}</p><h3>{bib(bf.bi("Titre"))}</h3>\n<p class="txt">{bib(bf.bi("Texte"))}</p></div>\n'
            bf.unused()
        sections_html.append(f'''<section id="approach" class="dark">
<div class="wrap section">
<div class="sec-head">
<p class="label" style="color: var(--acc-dark)">01 / {bi("Approach", "Approche")}</p>
<h2 class="h2" style="flex: 1 1 600px">{bib(f.bi("Titre"))}</h2>
</div>
<div class="approach-cols">
{cols}</div>
</div>
</section>''')
        f.unused(); have.add("approach")

    # ---------- recherche
    if "recherche" in S:
        n = S["recherche"]; f = Fields(n, "Recherche")
        arts = ""
        for i, b in enumerate(n.children):
            bf = Fields(b, f"Recherche › {b.title}")
            if not bf.show(): continue
            letter = esc(bf.text("Lettre") or "ABC"[i % 3])
            cls = "big-letter c" if letter.upper() == "C" else "big-letter"
            arts += f'''<article><p class="{cls}" aria-hidden="true">{letter}</p><h3 class="h3" style="font-size: 24px">{bib(bf.bi("Titre"))}</h3>
<p class="question">{bib(bf.bi("Questions"))}</p>
<p class="txt">{bib(bf.bi("Texte"))}</p></article>\n'''
            bf.unused()
        sections_html.append(f'''<section id="research" class="wrap section">
<div class="sec-head"><p class="label">02 / {bi("Research", "Recherche")}</p><h2 class="h2">{bib(f.bi("Titre"))}</h2></div>
<div class="axes">
{arts}</div>
</section>''')
        f.unused(); have.add("research")

    # ---------- projets
    n = S["projets"]; f = Fields(n, "Projets")
    rows = ""
    for b in n.children:
        bf = Fields(b, f"Projets › {b.title}")
        if not bf.show(): continue
        name = bf.bi("Nom")
        if not name[0]:
            name = (esc(b.title), esc(b.title))
        href = bf.link("Lien")
        who = bf.bi("Avec")
        partners = bf.bi("Partenaires")
        who_html = ""
        if who[0] or partners[0]:
            sep = " · " if who[0] and partners[0] else ""
            who_html = f'<span class="who">{bi(who[0] + sep + partners[0], who[1] + sep + partners[1])}</span>'
        tag = "a" if href else "div"
        hr = f' href="{esc(href)}"' if href else ""
        rows += f'<{tag} class="row"{hr}><span class="num">{esc(bf.text("Code"))}</span><span class="ttl">{bib(name)}</span><span class="dsc">{bib(bf.bi("Description"))}{who_html}</span><span class="arrow" aria-hidden="true">{"↗" if href else ""}</span></{tag}>\n'
        bf.unused()
    sections_html.append(f'''<section id="projects" class="wrap section tight">
<div class="sec-head"><p class="label">03 / {bi("Projects", "Projets")}</p><h2 class="h2">{bib(f.bi("Titre"))}</h2></div>
<div class="rows">
{rows}</div>
</section>''')
    f.unused(); have.add("projects")

    # ---------- M&Ms
    if "mms" in S:
        f = Fields(S["mms"], "Ateliers M&Ms")
        info = f.bi("Infos pratiques")
        sections_html.append(f'''<section id="mms" class="wrap section tight">
<div class="mms">
<p class="mms-logo" aria-hidden="true">M<span>&amp;</span>Ms</p>
<div class="mms-body">
<p class="label">{bib(f.bi("Étiquette"))}</p>
<h2 class="h3" style="font-size: 28px; font-weight: 800">{bib(f.bi("Titre"))}</h2>
<p class="txt">{bib(f.bi("Texte"))}</p>
{f'<p class="label-muted">{bib(info)}</p>' if info[0] else ""}
</div>
</div>
</section>''')
        f.unused(); have.add("mms")

    # ---------- actualités
    if "actualites" in S:
        items = list_rows(S["actualites"])[:5]
        if items:
            lis = ""
            for r in items:
                en, fr = col(r, "English").html, col(r, "Français").html or col(r, "English").html
                link = col(r, "Lien").link
                txt = bi(en, fr)
                if link: txt = f'<a href="{esc(link)}" style="text-decoration: underline; text-underline-offset: 3px">{txt}</a>'
                lis += f'<li><span class="lvl" style="width: auto; min-width: 88px">{esc(col(r, "Date").text)}</span><span>{txt}</span></li>\n'
            sections_html.append(f'''<section id="news" class="wrap section tight">
<div class="sec-head"><p class="label">{bi("News", "Actualités")}</p></div>
<ul class="courses news">
{lis}</ul>
</section>''')

    # ---------- bandeau Bluesky + enseignement
    teach = ""
    if "enseignement" in S:
        lis = ""
        for r in list_rows(S["enseignement"]):
            en, fr = col(r, "English").html, col(r, "Français").html or col(r, "English").html
            code = col(r, "Code").text
            code_html = f' <span class="code">· {esc(code)}</span>' if code else ""
            lis += f'<li><span class="lvl">{esc(col(r, "Niveau").text)}</span><span>{bi(en, fr)}{code_html}</span></li>\n'
        if lis:
            teach = f'''<div class="teaching" id="teaching">
<h2 class="h3" style="font-size: 30px; font-weight: 800">{bi("Teaching", "Enseignement")}</h2>
<ul class="courses">
{lis}</ul>
</div>'''
            have.add("teaching")
    bs = config["bluesky"]
    sections_html.append(f'''<section class="band">
<div class="wrap band-inner">
<div class="bsky">
<div class="bsky-head"><h2 class="h3" style="font-size: 30px; font-weight: 800">{bi("Latest from Bluesky", "Derniers posts Bluesky")}</h2><a href="https://bsky.app/profile/{esc(bs)}" style="font-weight: 600">{bi(f"Follow @{esc(bs)} ↗", f"Suivre @{esc(bs)} ↗")}</a></div>
<div class="posts" id="bsky-posts"><p class="muted">{bi(f'Posts are loading… <a href="https://bsky.app/profile/{esc(bs)}">See them on Bluesky ↗</a>', f'Chargement des posts… <a href="https://bsky.app/profile/{esc(bs)}">Les voir sur Bluesky ↗</a>')}</p></div>
</div>
{teach}
</div>
</section>''')

    # ---------- équipe
    n = S["equipe"]; f = Fields(n, "Équipe")
    cards, side, alumni, m2 = [], "", [], []
    members = []  # pour les pages individuelles
    if pi:
        src = photos.get(pi_slug, pi.cells("Photo")[0], "David C. Vaidis")
        role = pi.bi("Ligne sur l’accueil")
        cards.append(f'<div class="card">{photo_html(src, pi.text("Initiales") or "DV", True)}<p class="name"><a href="{pi_slug}.html">{esc(pi.text("Nom") or "David C. Vaidis")}</a></p><p class="role">{bib(role)}</p></div>')
    for g in n.children:
        gk = g.key
        if gk.startswith(("projets annexes", "projet annexe", "mentorat")):
            for r in list_rows(g):
                nm = col(r, "Nom").text
                side += f'<li><strong>{esc(nm)}</strong> <span class="muted">· {bi(col(r, "English").html, col(r, "Français").html or col(r, "English").html)}</span></li>\n'
            continue
        if gk.startswith(("master", "stagiaire", "m2")):
            m2.extend(list_rows(g))
            continue
        alum = gk.startswith("ancien")
        for p in g.children:
            pf = Fields(p, f"Équipe › {p.title}")
            if not pf.show(): continue
            name = p.title.strip()
            slug = slugify(pf.text("Identifiant de la page"))
            ini = pf.text("Initiales") or initials(name)
            src = photos.get(slug or slugify(name), pf.cells("Photo")[0], name)
            thl = pf.link("Lien theses.fr")
            line = pf.bi("Ligne sur l’accueil")
            name_html = f'<a href="{slug}.html">{esc(name)}</a>' if slug else esc(name)
            if alum:
                nm = f'<a href="{slug}.html" style="text-decoration: underline; text-underline-offset: 3px">{esc(name)}</a>' if slug else esc(name)
                alumni.append(f'<li><strong>{nm}</strong> <span class="muted">· {bib(line)}</span> {tlink(name, thl)}</li>')
            else:
                cards.append(f'<div class="card">{photo_html(src, ini)}<p class="name">{name_html}</p><p class="role">{bib(line)}</p>{tlink(name, thl)}</div>')
            if slug:
                members.append((slug, name, ini, src, pf, thl))
            else:  # pas de page individuelle : les lignes propres à la page ne servent pas
                for lab in ("Statut", "Direction", "Titre de la thèse", "Résumé de la thèse", "Avant", "Projet", "Financement", "Devenir"):
                    pf.cells(lab)
                pf.unused()
    m2_html = ""
    if m2:
        groups = {}
        for r in m2:
            groups.setdefault(col(r, "Université").text or "—", []).append(r)
        for uni, rs in groups.items():
            names = ", ".join(esc(col(r, "Nom").text) for r in rs)
            m2_html += f'<li class="full"><strong>Master 2 · {esc(uni)} :</strong> {names}</li>\n'
        det = ""
        for r in m2:
            fr = col(r, "Sujet (Français)", "Sujet (FR)", "Sujet").html
            en = col(r, "Sujet (English)", "Sujet (EN)").html or fr
            yr = col(r, "Diplôme et année", "Année").text
            subj = f" — {bi(en, fr)}" if fr or en else ""
            det += f'<li><strong>{esc(col(r, "Nom").text)}</strong> <span class="muted">· {esc(yr)}</span>{subj}</li>\n'
        m2_html += f'<li class="full"><details class="m2"><summary>{bi("Master’s theses: years and topics", "Mémoires de Master : années et sujets")}</summary><ul>\n{det}</ul></details></li>\n'
    team = f'''<section id="team" class="wrap section">
<div class="sec-head"><p class="label">04 / {bi("Team", "Équipe")}</p><h2 class="h2">{bib(f.bi("Titre"))}</h2></div>
<div class="cards">
{chr(10).join(cards)}
</div>'''
    if side:
        team += f'''
<div class="peers">
<div class="side"><p class="label-muted">{bi("Side projects &amp; mentoring", "Projets annexes &amp; mentorat")}</p></div>
<ul>
{side}</ul>
</div>'''
    if alumni or m2_html:
        team += f'''
<div class="peers">
<div class="side"><p class="label-muted">{bi("Alumni", "Anciens")}</p><a class="tlink" href="https://theses.fr/resultats?q=Vaidis&amp;page=1&amp;nb=10&amp;tri=pertinence&amp;domaine=theses">{bi("All theses on theses.fr ↗", "Toutes les thèses sur theses.fr ↗")}</a></div>
<ul>
{chr(10).join(alumni)}
{m2_html}</ul>
</div>'''
    team += "\n</section>"
    sections_html.append(team)
    f.unused(); have.add("team")

    # ---------- vie du labo (photos « fun time ») : placée en fin de page, avant le contact
    lablife_html = ""
    pics = []
    vdir = os.path.join(out, "assets", "img", "vie")
    os.makedirs(vdir, exist_ok=True)
    vf = None
    if "vie" in S:
        vf = Fields(S["vie"], "Vie du labo")
        vf.cells("Titre"); vf.cells("Texte")
        saver = Photos(out); saver.dir = vdir
        for i, r in enumerate(list_rows(S["vie"]), 1):
            cellp = col(r, "Photo")
            src = None
            for kind, *rest in cellp.images:
                if kind == "data":
                    src = saver._save(f"vie-{i:02d}", rest[0], rest[1], size=(1400, 1400))
                elif kind == "url":
                    src = saver._download(f"vie-{i:02d}", rest[0], f"photo {i} (Vie du labo)")
                if src: break
            if not src and cellp.link:
                src = saver._download(f"vie-{i:02d}", cellp.link, f"photo {i} (Vie du labo)")
            en = col(r, "English").html
            fr = col(r, "Français").html or en
            if src:
                pics.append((src, en, fr))
            elif en:  # légende sans photo : vignette provisoire
                pics.append((None, en, fr))
    # photos déposées directement dans assets/img/vie-du-labo/ (sans légende)
    extra_dir = os.path.join(out, "assets", "img", "vie-du-labo")
    if os.path.isdir(extra_dir):
        for fn in sorted(os.listdir(extra_dir)):
            if fn.lower().endswith((".jpg", ".jpeg", ".png", ".webp")):
                pics.append((f"assets/img/vie-du-labo/{fn}", "", ""))
    if pics:
        figs = ""
        for src, en, fr in pics:
            cap = f"<figcaption>{bi(en, fr)}</figcaption>" if en else ""
            if src:
                figs += f'<figure><a href="{esc(src)}" class="lb"><img src="{esc(src)}" alt="" loading="lazy"></a>{cap}</figure>\n'
            else:
                figs += f'<figure><div class="ph" aria-hidden="true">p ∧ ¬p</div>{cap}</figure>\n'
        ttl = vf.bi("Titre") if vf else ("", "")
        txt = vf.bi("Texte") if vf else ("", "")
        lablife_html = (f'''<section id="lablife" class="wrap section tight">
<div class="sec-head"><p class="label">{bi("Lab life", "Vie du labo")}</p><h2 class="h2">{bib(ttl) if ttl[0] else bi("Not only work", "Pas que du travail")}</h2></div>
{f'<p class="txt" style="max-width: 720px">{bib(txt)}</p>' if txt[0] else ""}
<div class="gallery">
{figs}</div>
</section>''')
        have.add("lablife")
    if vf: vf.unused()

    # ---------- rejoindre
    if "rejoindre" in S:
        n = S["rejoindre"]; f = Fields(n, "Rejoindre le labo")
        offers = ""
        oc = child(n, "offre")
        if oc:
            for r in list_rows(oc):
                en, fr = col(r, "English").html, col(r, "Français").html or col(r, "English").html
                link = col(r, "Lien").link
                t = bi(en, fr)
                item = f'<a href="{esc(link)}" style="text-decoration: underline">{t} ↗</a>' if link else t
                offers += f"<li>{item}</li>"
        offers_html = f'<ul class="offers">{offers}</ul>' if offers else ""
        btn = f.bi("Bouton")
        sections_html.append(f'''<section class="wrap section tight">
<div class="mms" style="border-color: var(--acc)">
<div class="mms-body">
<p class="label">{bib(f.bi("Titre"))}</p>
<p class="txt">{bib(f.bi("Texte"))}</p>
{offers_html}
</div>
<a class="btn btn-dark" href="#contact">{bib(btn) if btn[0] else bi("Contact us →", "Nous écrire →")}</a>
</div>
</section>''')
        f.unused()

    # ---------- logiciels + vidéos
    rows = ""
    soft_f = None
    if "logiciels" in S:
        n = S["logiciels"]; soft_f = Fields(n, "Logiciels")
        for b in n.children:
            bf = Fields(b, f"Logiciels › {b.title}")
            if not bf.show(): continue
            href = bf.link("Lien")
            lic = bf.text("Licence")
            d = bf.bi("Description")
            if lic:
                d = (d[0] + f'<span class="who">Licence {esc(lic)}</span>', d[1] + f'<span class="who">Licence {esc(lic)}</span>')
            tag = "a" if href else "div"
            hr = f' href="{esc(href)}"' if href else ""
            rows += f'<{tag} class="row"{hr}><span class="num">{esc(bf.text("Code"))}</span><span class="ttl">{bib(bf.bi("Nom"))}</span><span class="dsc">{bib(d)}</span><span class="arrow" aria-hidden="true">{"↗" if href else ""}</span></{tag}>\n'
            bf.unused()
    if rows:
        lab = soft_f.bi("Étiquette") if soft_f else ("", "")
        ttl = soft_f.bi("Titre") if soft_f else ("", "")
        sections_html.append(f'''<section id="software" class="wrap section tight">
<div class="sec-head" style="justify-content: space-between"><div class="sec-head"><p class="label">{bib(lab) if lab[0] else bi("Software", "Logiciels")}</p><h2 class="h2">{bib(ttl) if ttl[0] else bi("Tools we build", "Nos outils")}</h2></div></div>
<div class="rows">
{rows}</div>
</section>''')
        have.add("software")
    if soft_f: soft_f.unused()

    vrows, more = "", ""
    if "videos" in S:
        n = S["videos"]; vf = Fields(n, "Vidéos")
        more_url = vf.link("Lien « toutes les conférences »", "Lien toutes les conférences")
        vlab, vttl = vf.bi("Étiquette"), vf.bi("Titre")
        for b in n.children:
            bf = Fields(b, f"Vidéos › {b.title}")
            if not bf.show(): continue
            href = bf.link("Lien")
            tag = "a" if href else "div"
            hr = f' href="{esc(href)}"' if href else ""
            vrows += f'<{tag} class="row"{hr}><span class="num">{esc(bf.text("Code"))}</span><span class="ttl"><em>{bib(bf.bi("Titre"))}</em></span><span class="dsc">{bib(bf.bi("Détail"))}</span><span class="arrow" aria-hidden="true">{"↗" if href else ""}</span></{tag}>\n'
            bf.unused()
        if more_url:
            more = f'<a href="{esc(more_url)}" style="font-weight: 600">{bi("All talks ↗", "Toutes les conférences ↗")}</a>'
        vf.unused()
        if vrows:
            sections_html.append(f'''<section id="videos" class="wrap section tight">
<div class="sec-head" style="justify-content: space-between"><div class="sec-head"><p class="label">{bib(vlab) if vlab[0] else bi("Videos &amp; talks", "Vidéos &amp; conférences")}</p><h2 class="h2">{bib(vttl) if vttl[0] else bi("Talks, podcasts, media", "Conférences, podcasts, médias")}</h2></div>{more}</div>
<div class="rows">
{vrows}</div>
</section>''')
            have.add("videos")


    # ---------- publications
    pnote = ("English-language articles · citations: OpenAlex, updated automatically · cit./yr = citations ÷ years since publication (publication year counted)",
             "Articles en anglais · citations : OpenAlex, mises à jour automatiquement · cit./an = citations ÷ années depuis la publication (année de publication comprise)")
    if "publications" in S:
        pf = Fields(S["publications"], "Publications")
        x = pf.bi("Note sous la liste")
        if x[0]: pnote = x
        pf.unused()
    sections_html.append(f'''<section id="publications" class="wrap section tight">
<div class="sec-head" style="justify-content: space-between">
<div class="sec-head"><p class="label">05 / Publications</p><h2 class="h2">Publications</h2></div>
<a href="publications.html" style="font-weight: 600">{bi("All publications →", "Toutes les publications →")}</a>
</div>
<div class="pub-cols">
{pubcol(ICON_CLOCK, "Latest", "Derniers articles", "1st, 2nd or last author", "1er, 2e ou dernier auteur", "latest")}
{pubcol(ICON_PAPER, "Most cited", "Les plus cités", "1st, 2nd or last author", "1er, 2e ou dernier auteur", "cited")}
{pubcol(ICON_BTS, "Big Team Science", "Big Team Science", "member of a large consortium", "membre d’un grand consortium", "bts")}
</div>
<p class="pub-note">{bib(pnote)}</p>
</section>''')
    have.add("publications")
    if lablife_html:
        sections_html.append(lablife_html)

    # ---------- contact + réseau (pied de page)
    pitch, addr, mention = ("", ""), ([], []), ("", "")
    topics, profiles = [], ""
    if contact:
        pitch = contact.bi("Phrase d’accroche")
        addr = contact.bi("Adresse", block=True)
        mention = contact.bi("Mention sous le formulaire")
        sc = child(S["contact"], "sujet")
        if sc:
            topics = [(col(r, "English").text, col(r, "Français").text or col(r, "English").text) for r in list_rows(sc)]
        pc = child(S["contact"], "profil")
        if pc:
            for r in list_rows(pc):
                nm, link = col(r, "Nom").text, col(r, "Lien").link
                if link:
                    profiles += f'<a href="{esc(link)}">{esc(nm)} ↗</a>'
                elif nm:
                    profiles += f'<span style="color: #A3A39C">{esc(nm)} {bi("(on request)", "(sur demande)")}</span>'
        contact.unused()
    if not topics:
        topics = [("PhD", "Thèse"), ("Internship", "Stage"), ("Collaboration", "Collaboration"), ("Media", "Médias"), ("Other", "Autre")]
    opts = "".join(f"<option>{esc(e) if e == f_ else esc(e) + ' / ' + esc(f_)}</option>" for e, f_ in topics)
    addr_html = "<br>".join(addr[0]) if addr[0] == addr[1] else bi("<br>".join(addr[0]), "<br>".join(addr[1]))
    net_html = ""
    if "reseau" in S:
        n = S["reseau"]; rf = Fields(n, "Réseau")
        names = ""
        ic = child(n, "institution")
        if ic:
            for r in list_rows(ic):
                nm, link = col(r, "Nom").html, col(r, "Lien").link
                names += f'<a href="{esc(link)}">{nm}</a>' if link else f"<span>{nm}</span>"
        coll = ""
        cc = child(n, "collaborat")
        if cc:
            items = []
            for r in list_rows(cc):
                inst = col(r, "Institution").text
                inst_html = f' <span style="color: #8A8A84">({esc(inst)})</span>' if inst else ""
                items.append(esc(col(r, "Nom").text) + inst_html)
            if items:
                coll = f'<p class="collabs">{bi("Collaborators", "Collaborations")} : {" · ".join(items)}</p>'
        ttl = rf.bi("Titre")
        if names or coll:
            net_html = f'''<div class="network">
<p class="label-muted" style="color: #A3A39C; font-size: 12px; text-transform: uppercase; letter-spacing: 0.06em">{bib(ttl) if ttl[0] else bi("Network &amp; partners", "Réseau &amp; partenaires")}</p>
{f'<div class="names">{names}</div>' if names else ""}
{coll}
</div>'''
        rf.unused()
    footer = f'''<footer id="contact" class="dark on-dark">
<div class="wrap footer-inner">
<div class="contact">
<div class="contact-form">
<p class="label" style="color: var(--acc-dark)">Contact</p>
<p class="pitch">{bib(pitch)}</p>
<form id="contact-form" action="https://api.web3forms.com/submit" method="POST">
<input type="hidden" name="access_key" value="">
<input type="hidden" name="subject" value="Inconsistency Lab — website message">
<input type="hidden" name="from_name" value="Inconsistency Lab website">
<input type="checkbox" name="botcheck" class="sr-only" tabindex="-1" autocomplete="off" aria-hidden="true">
<div class="f-row">
<label>{bi("Name", "Nom")}<input type="text" name="name" required autocomplete="name"></label>
<label>E-mail<input type="email" name="email" required autocomplete="email"></label>
</div>
<label>{bi("Subject", "Sujet")}<select name="topic">{opts}</select></label>
<label>Message<textarea name="message" rows="5" required></textarea></label>
<div class="f-actions">
<div class="h-captcha" data-captcha="true"></div>
<button type="submit" class="btn-acc">{bi("Send message →", "Envoyer →")}</button>
</div>
<p class="form-msg" id="form-msg" role="status" aria-live="polite"></p>
<p class="muted" style="margin: 0; font-size: 13px; color: #A3A39C">{bib(mention)}</p>
</form>
</div>
<div class="contact-info">
<p>{addr_html}</p>
<a href="mailto:{esc(email)}">{esc(email)}</a>
</div>
<nav class="profiles" aria-label="Profiles">
{profiles}
</nav>
</div>
{net_html}
<div class="foot-last">
<p>© <span id="year">2026</span> Inconsistency Lab · D. C. Vaidis</p>
<p class="pnp" aria-hidden="true">p ∧ <span>¬p</span></p>
</div>
</div>
</footer>
<script src="https://web3forms.com/client/script.js" async defer></script>
<script src="assets/config.js"></script>
<script src="assets/site.js"></script>
</body>
</html>
'''
    have.add("contact")
    pages["index.html"] = head(site_title, site_desc) + header(True, pi_slug, have) + '<main id="top">\n\n' + "\n\n".join(sections_html) + "\n\n</main>\n\n" + footer

    hdr = header(False, pi_slug, have)
    foot = simple_footer(pi_slug)

    def kv(k, en, fr):
        return f'<li><span class="k">{k}</span><span>{bi(en, fr)}</span></li>'

    # ---------- page PI
    if pi:
        src = photos.get(pi_slug, pi.cells("Photo")[0], "David C. Vaidis")
        name = pi.text("Nom") or "David C. Vaidis"
        cv = pi.link("Lien du CV (PDF)")
        chips = "".join(f'<a href="{esc(u)}">{t} ↗</a>' for t, u in [("ORCID", f"https://orcid.org/{config['orcid']}")] if u)
        if contact:
            pc = child(S["contact"], "profil")
            if pc:
                chips = "".join(f'<a href="{esc(col(r, "Lien").link)}">{esc(col(r, "Nom").text)} ↗</a>' for r in list_rows(pc)
                                if col(r, "Lien").link and norm(col(r, "Nom").text) in ("orcid", "hal", "google scholar", "bluesky"))
        if cv:
            chips += f'<a class="solid" href="{esc(cv)}">CV (PDF) ↓</a>'
        roles = ""
        rc = child(S["pi"], "fonction")
        if rc:
            roles = "".join(kv(esc(col(r, "Années", "Année").text) or "—", col(r, "English").html, col(r, "Français").html or col(r, "English").html) for r in list_rows(rc))
        path = ""
        pc2 = child(S["pi"], "parcours")
        if pc2:
            for r in list_rows(pc2):
                path += f'<li><span class="yr">{esc(col(r, "Année", "Années").text)}</span><span>{bi(col(r, "English").html, col(r, "Français").html or col(r, "English").html)}</span></li>\n'
        boxes = ""
        for lab, en, fr in (("Financements", "Funding (as PI)", "Financements (porteur)"), ("Encadrement", "Supervision", "Encadrement"), ("Dans les médias", "In the media", "Dans les médias")):
            v = pi.bi(lab)
            if v[0]:
                if lab == "Encadrement":
                    v = tuple(x.replace("in the team", 'in the <a href="index.html#team" style="text-decoration: underline">team</a>').replace("dans l’équipe", 'dans l’<a href="index.html#team" style="text-decoration: underline">équipe</a>') for x in v)
                boxes += f'<div><h2 class="h3">{bi(en, fr)}</h2><p>{bib(v)}</p></div>\n'
        about = pi.bi("Présentation", block=True)
        pages[f"{pi_slug}.html"] = head(f"{name} — Inconsistency Lab", re.sub("<[^>]+>", "", (about[0] or [""])[0])[:300] or site_desc) + hdr + f'''<main>
<section class="wrap person">
{photo_html(src, pi.text("Initiales") or "DV", True)}
<div class="person-main">
<p class="label-muted" style="letter-spacing: 0.06em; text-transform: uppercase">{bib(pi.bi("Statut"))}</p>
<p class="sig" style="font-size: clamp(44px, 6vw, 84px); font-weight: 900; margin: 0">{signature()}</p>
<h1 class="h3" style="font-size: 28px">{esc(name)}</h1>
<p class="lead" style="margin: 0; color: var(--soft)">{bib(pi.bi("Titre"))}</p>
<div class="chips">{chips}</div>
</div>
</section>

<section class="wrap two-col">
<div class="wide"><h2 class="h3" style="font-size: 30px; font-weight: 800">{bi("About", "Présentation")}</h2>
{blocks(about, "p", "lead")}
</div>
{f'<div><h2 class="h3" style="font-size: 30px; font-weight: 800">{bi("Current roles", "Fonctions actuelles")}</h2><ul class="kv">{roles}</ul></div>' if roles else ""}
</section>
''' + (f'''
<section class="dark on-dark"><div class="wrap section" style="padding-top: 72px; padding-bottom: 72px">
<h2 class="h3" style="font-size: 30px; font-weight: 800">{bi("Path", "Parcours")}</h2>
<ol class="path">
{path}</ol>
</div></section>
''' if path else "") + (f'''
<section class="wrap two-col" style="padding-top: 72px">
{boxes}</section>
''' if boxes else "") + "</main>\n" + foot
        pi.text("Identifiant de la page"); pi.text("Ligne sur l’accueil")
        pi.unused()

    # ---------- pages membres
    KEYS = [("Avant", "Before", "Avant"), ("Projet", "Project", "Projet"), ("Financement", "Funding", "Financement"), ("Devenir", "Now", "Aujourd’hui")]
    pi_link = f'<a href="{pi_slug}.html" style="text-decoration: underline">David C. Vaidis</a>' if pi_slug else "David C. Vaidis"
    for slug, name, ini, src, pf, thl in members:
        thesis = pf.bi("Titre de la thèse")
        summ = pf.bi("Résumé de la thèse", block=True)
        th = ""
        if thesis[0] or thesis[1]:
            th = f'''<p class="label">{bi("Thesis", "Thèse")}</p>
<h2 class="h3" style="font-size: 26px; font-weight: 800">{bib(thesis)}</h2>
{blocks(summ, "p", "lead") if summ[0] else f'<p class="lead" style="color: var(--muted)">{bi("Summary coming soon.", "Résumé à venir.")}</p>'}'''
        kvs = "".join(kv(bi(en_k, fr_k), *pf.bi(lab)) for lab, en_k, fr_k in KEYS if pf.bi(lab)[0])
        sup = tuple(x.replace("David C. Vaidis", pi_link) for x in pf.bi("Direction"))
        pages[f"{slug}.html"] = head(f"{name} — Inconsistency Lab", f"{name} — Inconsistency Lab (CLLE, Université de Toulouse, CNRS).") + hdr + f'''<main>
<section class="wrap person">
{photo_html(src, ini)}
<div class="person-main">
<p class="label-muted" style="letter-spacing: 0.06em; text-transform: uppercase">{bib(pf.bi("Statut"))}</p>
<h1 class="person-name">{esc(name)}</h1>
<p class="lead" style="margin: 0; color: var(--soft)">{bib(sup)}</p>
<div class="chips"><a href="{esc(thl or f"https://theses.fr/resultats?q={quote(name)}&domaine=theses")}">theses.fr ↗</a><a href="index.html#team">{bi("← The team", "← L’équipe")}</a></div>
</div>
</section>
<section class="wrap two-col">
<div class="wide">{th}</div>
{f'<div><ul class="kv">{kvs}</ul></div>' if kvs else ""}
</section>
</main>
''' + foot
        for lab in ("Identifiant de la page", "Initiales", "Photo", "Ligne sur l’accueil", "Lien theses.fr", "Afficher"):
            pf.cells(lab)
        pf.unused()

    # ---------- page publications
    pages["publications.html"] = head("Publications — Inconsistency Lab", "All publications of David C. Vaidis and the Inconsistency Lab, updated automatically from OpenAlex.") + hdr + f'''<main class="wrap section">
<div class="sec-head" style="justify-content: space-between">
<div class="sec-head"><p class="label">05 / Publications</p><h1 class="h2">{bi("All publications", "Toutes les publications")}</h1></div>
<a href="https://cv.hal.science/dcvaidis" style="font-weight: 600">HAL ↗</a>
</div>
<div class="pub-filters" style="display: flex; flex-wrap: wrap; gap: 12px 20px; align-items: center">
<div class="lang-toggle" role="group" aria-label="Category" id="pf-cat">
<button type="button" data-v="all" aria-pressed="true">{bi("All", "Toutes")}</button><button type="button" data-v="key" aria-pressed="false">{bi("1st, 2nd or last author", "1er, 2e ou dernier auteur")}</button><button type="button" data-v="bts" aria-pressed="false">Big Team Science</button>
</div>
<label style="display: flex; gap: 8px; align-items: center; font-size: 14px"><input type="checkbox" id="pf-oa"> {bi("Open access only", "Accès ouvert seulement")}</label>
<label style="display: flex; gap: 8px; align-items: center; font-size: 14px"><input type="checkbox" id="pf-en"> {bi("English only", "Anglais seulement")}</label>
<input type="search" id="pf-q" placeholder="Search / Rechercher" style="min-height: 40px; padding: 0 12px; border: 1px solid var(--ink); background: #fff; font: inherit; flex: 1 1 220px">
</div>
<p class="pub-note" id="pf-count">{bi("Loading the list from OpenAlex…", "Chargement de la liste depuis OpenAlex…")}</p>
<ol class="pubs" id="pubs-all"></ol>
<p class="pub-note">{bi("Journal articles and reviews · source: OpenAlex (ORCID), updated at each visit · cit./yr = citations ÷ years since publication", "Articles et revues de littérature · source : OpenAlex (ORCID), mise à jour à chaque visite · cit./an = citations ÷ années depuis la publication")}</p>
</main>
''' + foot
    return pages, config

# ============================================================== sources
def doc_id():
    path = os.path.join(HERE, "google-doc.txt")
    if not os.path.exists(path):
        return None
    for line in open(path, encoding="utf-8"):
        m = re.search(r"/document/d/([A-Za-z0-9_-]{20,})", line) or re.match(r"^\s*([A-Za-z0-9_-]{40,})\s*$", line)
        if m:
            return m.group(1)
    return None

def fetch_doc(did):
    url = f"https://docs.google.com/document/d/{did}/export?format=docx"
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (site Inconsistency Lab)"})
        with urllib.request.urlopen(req, timeout=60) as r:
            data = r.read()
    except Exception as e:
        fail(f"Impossible de télécharger le Google Doc ({e}). Vérifie le partage : « Tous les utilisateurs disposant du lien » en lecture. Le site en ligne n'est pas modifié.")
    if not data.startswith(b"PK"):
        fail("Google a renvoyé une page au lieu du document : le Doc n'est sans doute pas partagé « Tous les utilisateurs disposant du lien ». Le site en ligne n'est pas modifié.")
    return data

def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--docx", help="lire ce fichier .docx au lieu du Google Doc")
    ap.add_argument("--out", default="_site", help="dossier de sortie (défaut : _site)")
    ap.add_argument("--repo", default=REPO, help="dossier du dépôt (assets/)")
    a = ap.parse_args()

    if a.docx:
        data, source = open(a.docx, "rb").read(), a.docx
    else:
        did = doc_id()
        if did:
            data, source = fetch_doc(did), f"Google Doc {did}"
        else:
            fb = os.path.join(HERE, "contenu-secours.docx")
            warn("Aucun lien de Google Doc dans generateur/google-doc.txt : le site est construit avec le contenu de secours.")
            data, source = open(fb, "rb").read(), fb

    fetch_listed_photos(os.path.abspath(a.repo))
    out = os.path.abspath(a.out)
    if os.path.exists(out):
        shutil.rmtree(out)
    os.makedirs(out)
    shutil.copytree(os.path.join(a.repo, "assets"), os.path.join(out, "assets"))
    for fn in os.listdir(a.repo):  # fichiers publics à la racine (CV, CNAME…)
        if fn.lower().endswith((".pdf", ".ico")) or fn == "CNAME":
            shutil.copy(os.path.join(a.repo, fn), out)

    pages, config = build(parse(data), out)
    for name, content in pages.items():
        with open(os.path.join(out, name), "w", encoding="utf-8") as fh:
            fh.write(content)
    with open(os.path.join(out, "assets", "config.js"), "w", encoding="utf-8") as fh:
        fh.write("/* Généré à partir du Google Doc (section 1. Réglages) — ne pas modifier ici. */\nwindow.IL_CONFIG = " + json.dumps(config, ensure_ascii=False, indent=1) + ";\n")
    open(os.path.join(out, ".nojekyll"), "w").close()

    h = hashlib.sha256()
    for dirpath, _, files in sorted(os.walk(out)):
        for fn in sorted(files):
            if fn == "version.txt": continue
            p = os.path.join(dirpath, fn)
            h.update(os.path.relpath(p, out).encode()); h.update(open(p, "rb").read())
    with open(os.path.join(out, "version.txt"), "w") as fh:
        fh.write(h.hexdigest()[:16] + "\n")
    print(f"Site construit depuis {source} : {len(pages)} pages, {len(WARNINGS)} avertissement(s).")

if __name__ == "__main__":
    main()
