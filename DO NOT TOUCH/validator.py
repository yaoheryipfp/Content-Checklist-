#!/usr/bin/env python3
"""
Content Upload Validator
Usage:
    python3 validate_uploads.py urls.txt [--sitemap https://site.com/sitemap.xml] [--out results.xlsx]
or:
    python3 validate_uploads.py https://a.com/page1 https://a.com/page2 --sitemap ...

Runs DETERMINISTIC SEO checks on each live URL and writes a results .xlsx
(one column per URL). Subjective/judgement items are flagged MANUAL for a human.
"""
import sys, re, argparse, urllib.parse as up
from concurrent.futures import ThreadPoolExecutor
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

UA = ("Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")
HEADERS = {"User-Agent": UA}
IMG_ACCEPT = {"User-Agent": UA, "Accept": "image/avif,image/webp,image/apng,image/*,*/*;q=0.8"}
TIMEOUT = 20
ASSET_TIMEOUT = 12
MAX_LINKS = 150          # cap broken-link checks per page
MAX_IMAGES = 80          # cap image format checks per page
WORKERS = 12

PASS, FAIL, WARN, MANUAL = "✅ PASS", "❌ FAIL", "⚠️ CHECK", "👤 MANUAL"
NEXTGEN = {"image/webp", "image/avif"}
LEGACY  = {"image/jpeg", "image/jpg", "image/png", "image/gif", "image/bmp", "image/tiff"}
ASSET_EXT = {"jpg", "jpeg", "png", "gif", "webp", "avif", "svg", "bmp", "tiff", "ico",
             "pdf", "doc", "docx", "xls", "xlsx", "ppt", "pptx", "zip", "rar",
             "mp4", "mp3", "mov", "avi", "wav", "csv", "txt"}

# Per-site CSS selector for the editorial article body (so the link check ignores
# nav/footer/sidebar/related-widgets on sites that lack a semantic <main>/<article>).
# Add one line per client as you onboard them: "host": "css selector".
CONTENT_SELECTORS = {
    "www.stpaul.org.hk": ".content-table-container",
}

def fetch(url):
    return requests.get(url, headers=HEADERS, timeout=TIMEOUT, allow_redirects=True)

def head_status(url, accept_img=False):
    """Return (status_code, content_type). Falls back to GET when HEAD is unsupported."""
    h = IMG_ACCEPT if accept_img else HEADERS
    try:
        r = requests.head(url, headers=h, timeout=ASSET_TIMEOUT, allow_redirects=True)
        if r.status_code in (403, 405, 501) or r.status_code == 0:
            r = requests.get(url, headers=h, timeout=ASSET_TIMEOUT, allow_redirects=True, stream=True)
        return r.status_code, r.headers.get("Content-Type", "").split(";")[0].strip().lower()
    except Exception:
        try:
            r = requests.get(url, headers=h, timeout=ASSET_TIMEOUT, allow_redirects=True, stream=True)
            return r.status_code, r.headers.get("Content-Type", "").split(";")[0].strip().lower()
        except Exception:
            return 0, ""

def get_robots_disallows(base):
    try:
        r = requests.get(up.urljoin(base, "/robots.txt"), headers=HEADERS, timeout=TIMEOUT)
        if r.status_code != 200:
            return None
        rules, active = [], False
        for line in r.text.splitlines():
            line = line.strip()
            if line.lower().startswith("user-agent:"):
                active = line.split(":", 1)[1].strip() == "*"
            elif active and line.lower().startswith("disallow:"):
                rules.append(line.split(":", 1)[1].strip())
        return rules
    except Exception:
        return None

def load_sitemap_urls(sitemap_url):
    if not sitemap_url:
        return None
    try:
        r = requests.get(sitemap_url, headers=HEADERS, timeout=TIMEOUT)
        locs = re.findall(r"<loc>\s*(.*?)\s*</loc>", r.text, re.I)
        if locs and all(l.strip().endswith(".xml") for l in locs[:3]) and "sitemapindex" in r.text.lower()[:400]:
            all_urls = set()
            for sm in locs[:50]:
                try:
                    rr = requests.get(sm, headers=HEADERS, timeout=TIMEOUT)
                    all_urls.update(u.strip() for u in re.findall(r"<loc>\s*(.*?)\s*</loc>", rr.text, re.I))
                except Exception:
                    pass
            return all_urls
        return set(l.strip() for l in locs)
    except Exception:
        return None

def norm(u):
    return u.strip().rstrip("/")

def find_content_root(soup, min_prose=200, frac=0.6):
    """Auto-detect the article body: the smallest container holding the bulk of the
    page's paragraph text. Lets the link check ignore nav/footer/sidebar on sites
    without a semantic <main>/<article>, with no per-site config. Returns None when
    the page isn't article-like (too little prose)."""
    allp = sum(len(p.get_text(strip=True)) for p in soup.find_all("p"))
    if allp < min_prose:
        return None
    best = None
    for el in soup.find_all(["main", "article", "section", "div"]):
        pt = sum(len(p.get_text(strip=True)) for p in el.find_all("p"))
        if pt >= frac * allp:
            size = len(str(el))
            if best is None or size < best[0]:
                best = (size, el)
    return best[1] if best else None

# Class/id names that almost always denote site chrome (not editorial content).
CHROME_RE = re.compile(
    r"(?:^|[\s_-])(?:footer|navbar|breadcrumbs?|site-?header|main-?header|global-?header|"
    r"page-?header|mega-?menu|menu-?bar|top-?bar|site-?nav|main-?nav|primary-?nav)(?:[\s_-]|$)",
    re.I)

def strip_chrome(node):
    """Remove nav/header/footer/sidebar from a parse tree so their links are never
    counted — by semantic tag, ARIA role, and common class/id naming."""
    for tag in list(node.find_all(["nav", "header", "footer", "aside"])):
        try: tag.decompose()
        except Exception: pass
    for tag in list(node.find_all(attrs={"role": ["navigation", "banner", "contentinfo", "complementary"]})):
        try: tag.decompose()
        except Exception: pass
    for tag in list(node.find_all(class_=True)):
        try:
            if CHROME_RE.search(" ".join(tag.get("class") or [])):
                tag.decompose()
        except Exception: pass
    for tag in list(node.find_all(id=True)):
        try:
            if CHROME_RE.search(tag.get("id") or ""):
                tag.decompose()
        except Exception: pass

def check_url(url, sitemap_set):
    res = {}
    try:
        r = fetch(url)
    except Exception as e:
        for k in CHECK_KEYS:
            res[k] = (FAIL, f"Could not fetch: {e}")
        return res
    final = r.url
    html = r.text
    soup = BeautifulSoup(html, "html.parser")
    headers_l = {k.lower(): v for k, v in r.headers.items()}
    page_host = up.urlparse(final).netloc

    # 1. Live URL loads
    if r.status_code == 200:
        res["live"] = (WARN, f"200 but redirected → {final}") if norm(final) != norm(url) else (PASS, "200 OK")
    else:
        res["live"] = (FAIL, f"HTTP {r.status_code}")

    # 2. Title
    t = soup.title.string.strip() if soup.title and soup.title.string else ""
    if not t:
        res["title"] = (FAIL, "No title tag")
    else:
        n = len(t)
        res["title"] = (PASS if 30 <= n <= 65 else WARN, f'{n} chars: "{t}"')

    # 3. Meta description
    md = soup.find("meta", attrs={"name": re.compile("^description$", re.I)})
    mdc = (md.get("content") or "").strip() if md else ""
    if not mdc:
        res["meta"] = (FAIL, "No meta description")
    else:
        n = len(mdc)
        res["meta"] = (PASS if 120 <= n <= 165 else WARN, f'{n} chars: "{mdc[:120]}{"…" if n>120 else ""}"')

    # 4. H1 + hierarchy
    h1s = soup.find_all("h1")
    levels = [int(h.name[1]) for h in soup.find_all(re.compile("^h[1-6]$"))]
    skip, prev = "", 0
    for lv in levels:
        if prev and lv > prev + 1:
            skip = f"; jumps H{prev}→H{lv}"; break
        prev = lv
    if len(h1s) == 1:
        res["h1"] = (PASS if not skip else WARN, f'1 H1: "{h1s[0].get_text(strip=True)[:60]}"{skip}')
    elif len(h1s) == 0:
        res["h1"] = (FAIL, "No H1")
    else:
        res["h1"] = (FAIL, f"{len(h1s)} H1s (should be 1)")

    # 5. Images — alt text + next-gen format (WebP/AVIF)
    imgs = soup.find_all("img")
    # alt
    missing_alt = [i for i in imgs if not (i.get("alt") or "").strip()]
    # build list of (img_url, is_picture_nextgen) for format check
    def abs_src(i):
        s = (i.get("src") or i.get("data-src") or "").strip()
        if not s:
            return ""
        u = up.urljoin(final, s)
        if " " in u:
            p = up.urlsplit(u)
            u = up.urlunsplit((p.scheme, p.netloc, up.quote(p.path), up.quote(p.query, safe="=&"), p.fragment))
        return u
    def picture_has_nextgen(i):
        pic = i.find_parent("picture")
        if not pic: return False
        for src in pic.find_all("source"):
            ty = (src.get("type") or "").lower()
            srcset = (src.get("srcset") or "").lower()
            if ty in NEXTGEN or ".webp" in srcset or ".avif" in srcset:
                return True
        return False
    img_targets = []
    for i in imgs[:MAX_IMAGES]:
        u = abs_src(i)
        if not u or u.startswith("data:"):
            continue
        img_targets.append((u, picture_has_nextgen(i)))
    # resolve content-types in parallel
    legacy_imgs = []
    if img_targets:
        def img_fmt(item):
            u, pic_ng = item
            if pic_ng:
                return ("nextgen", u)
            ext = up.urlparse(u).path.lower()
            if ext.endswith(".svg"):
                return ("ok", u)
            st, ct = head_status(u, accept_img=True)
            if ct in NEXTGEN or ext.endswith((".webp", ".avif")):
                return ("nextgen", u)
            if ct in LEGACY or ext.endswith((".jpg", ".jpeg", ".png", ".gif", ".bmp")):
                return ("legacy", u)
            return ("unknown", u)
        with ThreadPoolExecutor(max_workers=WORKERS) as ex:
            for kind, u in ex.map(img_fmt, img_targets):
                if kind == "legacy":
                    legacy_imgs.append(u)
    # verdict (combine alt + format into one cell)
    parts = []
    alt_ok = not missing_alt
    fmt_ok = not legacy_imgs
    if not imgs:
        res["images"] = (WARN, "No <img> found")
    else:
        parts.append(("alt ✓" if alt_ok else f"{len(missing_alt)}/{len(imgs)} missing alt"))
        if legacy_imgs:
            sample = legacy_imgs[0].split("/")[-1][:40]
            parts.append(f"{len(legacy_imgs)} non-WebP/AVIF (e.g. {sample})")
        else:
            parts.append("format ✓ (all WebP/AVIF/SVG)")
        cap = "  [capped @%d imgs]" % MAX_IMAGES if len(imgs) > MAX_IMAGES else ""
        status = PASS if (alt_ok and fmt_ok) else FAIL
        res["images"] = (status, "; ".join(parts) + cap)

    # 6. Internal links inserted & not broken (MAIN CONTENT only — excludes nav/header/footer)
    content = BeautifulSoup(html, "html.parser")
    strip_chrome(content)                                  # nav/header/footer/sidebar removed first — never counted
    sel = CONTENT_SELECTORS.get(page_host)
    root = content.select_one(sel) if sel else None
    if root is not None:                                   # 1. explicit per-site override
        scope_note = f"selector '{sel}'"
    elif (auto := find_content_root(content)) is not None:  # 2. auto-detect article body
        root = auto
        cls = auto.get("class")
        scope_note = "auto " + (("." + ".".join(cls)) if cls else f"<{auto.name}>")
    elif (m2 := content.find("main") or content.find("article")) is not None:  # 3. semantic tag
        root = m2
        scope_note = f"<{m2.name}>"
    else:                                                  # 4. fallback: whole body (chrome already stripped)
        root = content.find("body") or content
        scope_note = "body (chrome stripped)"
    link_root = root
    links, malformed = [], []
    for a in link_root.find_all("a", href=True):
        href = a["href"].strip()
        if not href or href.startswith(("mailto:", "tel:", "javascript:", "#")):
            continue
        if "/cdn-cgi/l/email-protection" in href:   # Cloudflare email obfuscation — 404 to bots, fine in browser
            continue
        absu = up.urljoin(final, href)
        if not absu.startswith(("http://", "https://")):
            continue
        p = up.urlsplit(absu)
        if " " in p.netloc:                          # broken markup, e.g. href="...hk class=..."
            malformed.append(absu); continue
        if p.path.lower().rsplit(".", 1)[-1] in ASSET_EXT:   # file/asset link, not a navigational link
            continue
        if " " in absu:                              # valid resource with unencoded spaces → encode
            absu = up.urlunsplit((p.scheme, p.netloc, up.quote(p.path), up.quote(p.query, safe="=&"), p.fragment))
        links.append(absu)
    links = list(dict.fromkeys(links))   # dedupe, preserve order
    malformed = list(dict.fromkeys(malformed))
    capped = len(links) > MAX_LINKS
    to_check = links[:MAX_LINKS]
    BLOCKED_CODES = {401, 403, 405, 429, 451, 503, 999}  # usually bot-protection, not a real break
    broken, blocked = [], []
    if to_check:
        def lk(u):
            st, _ = head_status(u)
            return (u, st)
        with ThreadPoolExecutor(max_workers=WORKERS) as ex:
            for u, st in ex.map(lk, to_check):
                if st in (404, 410) or (500 <= st <= 599 and st != 503) or st == 0:
                    broken.append((u, st))
                elif st >= 400:
                    blocked.append((u, st))
    cap = f"  [capped @{MAX_LINKS}]" if capped else ""
    sc = f" [scope: {scope_note}]"
    mal = f"; {len(malformed)} malformed anchor(s) — fix markup (e.g. {malformed[0][:45]})" if malformed else ""
    if not to_check and not malformed:
        res["links"] = (WARN, f"No content links found{sc}")
    elif broken:
        internal_b = [b for b in broken if up.urlparse(b[0]).netloc == page_host]
        eg = broken[0]
        extra = f"; +{len(blocked)} blocked/403 (likely bot-protection, verify)" if blocked else ""
        res["links"] = (FAIL, f"{len(broken)} broken ({len(internal_b)} internal) of {len(to_check)} "
                              f"— e.g. [{eg[1]}] {eg[0][:55]}{extra}{mal}{cap}{sc}")
    elif malformed:
        res["links"] = (WARN, f"{len(to_check)} links resolve OK, but {len(malformed)} malformed anchor(s) "
                              f"in content — fix markup: {malformed[0][:60]}{cap}{sc}")
    elif blocked:
        eg = blocked[0]
        res["links"] = (WARN, f"0 broken, but {len(blocked)} returned [{eg[1]}] "
                              f"(likely bot-protection — spot-check) e.g. {eg[0][:50]}{cap}{sc}")
    else:
        res["links"] = (PASS, f"all {len(to_check)} content links OK{cap}{sc}")

    # 7. URL slug (report live slug — human confirms vs agreed)
    slug = up.urlparse(final).path.rstrip("/").split("/")[-1] or "(root)"
    res["slug"] = (MANUAL, f"live slug: /{slug} — confirm matches the agreed slug")

    # 8. Canonical
    can = soup.find("link", attrs={"rel": re.compile("canonical", re.I)})
    canh = (can.get("href") or "").strip() if can else ""
    if not canh:
        res["canonical"] = (WARN, "No canonical tag")
    elif norm(canh) in (norm(final), norm(url)):
        res["canonical"] = (PASS, "self-referencing")
    else:
        res["canonical"] = (WARN, f"points elsewhere → {canh}")

    # 9. noindex
    robots_meta = soup.find("meta", attrs={"name": re.compile("^robots$", re.I)})
    rmc = (robots_meta.get("content") or "").lower() if robots_meta else ""
    xrobots = headers_l.get("x-robots-tag", "").lower()
    res["noindex"] = (FAIL, f"noindex present (meta='{rmc}' header='{xrobots}')") if ("noindex" in rmc or "noindex" in xrobots) else (PASS, "indexable")

    # 10. robots.txt
    path = up.urlparse(final).path or "/"
    disallows = get_robots_disallows(final)
    if disallows is None:
        res["robotstxt"] = (WARN, "no robots.txt / unreadable")
    else:
        blocked = [d for d in disallows if d and path.startswith(d)]
        res["robotstxt"] = (FAIL, f"blocked by: {blocked}") if blocked else (PASS, "not blocked")

    # 11. In sitemap
    if sitemap_set is None:
        res["sitemap"] = (MANUAL, "no sitemap provided")
    else:
        sm = {norm(u) for u in sitemap_set}
        res["sitemap"] = (PASS, "in sitemap") if (norm(final) in sm or norm(url) in sm) else (FAIL, "NOT in sitemap")

    # 12. OG tags
    def og(p):
        m = soup.find("meta", attrs={"property": p})
        return (m.get("content") or "").strip() if m else ""
    ogs = {p: og(p) for p in ("og:title", "og:description", "og:image")}
    miss = [p for p, v in ogs.items() if not v]
    res["og"] = (PASS, "og:title/description/image present") if not miss else (WARN, f"missing: {', '.join(miss)}")

    # 13. Schema (raw HTML only — JS-injected schema is NOT visible to a static fetch)
    ld = soup.find_all("script", attrs={"type": "application/ld+json"})
    types = re.findall(r'"@type"\s*:\s*"([^"]+)"', " ".join(s.get_text() for s in ld))
    if types:
        res["schema"] = (PASS, f"JSON-LD in raw HTML: {', '.join(sorted(set(types)))}  "
                               f"⚠ static only — JS-injected schema not counted (use Rich Results Test to confirm all)")
    else:
        res["schema"] = (WARN, "no JSON-LD in raw HTML (note: JS-injected schema not visible to static fetch)")

    return res

# AUTO checks (machine verdict) — shown at the TOP of the sheet
AUTO_ROWS = [
    ("title",     "Internal", "Title tag (present, length)"),
    ("meta",      "Internal", "Meta description (present, length)"),
    ("h1",        "Internal", "H1 + heading hierarchy"),
    ("images",    "Internal", "Images: alt text + next-gen format (WebP/AVIF)"),
    ("links",     "Internal", "Internal links inserted & not broken (content only)"),
    ("canonical", "Internal", "Canonical tag"),
    ("og",        "Internal", "OG / social preview tags (optional)"),
    ("schema",    "Internal", "Schema / structured data (optional)"),
    ("live",      "External", "Live URL loads (no 404 / bad redirect)"),
    ("noindex",   "External", "Not noindex (meta / header)"),
    ("robotstxt", "External", "Not blocked in robots.txt"),
    ("sitemap",   "External", "URL in sitemap"),
]
# HUMAN checks (manual) — shown as a clear NEXT STEPS block below
HUMAN_ROWS = [
    ("slug",     "Internal", "URL slug — confirm live slug matches the agreed slug"),
    ("m_body",   "Internal", "Body content formatted (no broken styling)"),
    ("m_tax",    "Internal", "Category / tag / author / date correct"),
    ("m_mobile", "Internal", "Mobile preview check"),
    ("m_gsc",    "External", "GSC → request indexing done"),
]
CHECK_KEYS = [k for k, *_ in AUTO_ROWS]

def fillc(c): return PatternFill("solid", fgColor=c)

def write_xlsx(urls, results, out):
    from openpyxl.utils import get_column_letter
    wb = Workbook(); ws = wb.active; ws.title = "Validation Results"
    thin = Side(style="thin", color="BFBFBF"); border = Border(thin, thin, thin, thin)
    wrap = Alignment(vertical="top", wrap_text=True)
    ctr = Alignment(horizontal="center", vertical="center", wrap_text=True)
    NAVY, BLUE, GREEN_BAND, AMBER_BAND = "1F3864", "2E5496", "538135", "BF8F00"
    ncol = 2 + len(urls)
    last_col = get_column_letter(ncol)

    # Title
    ws["A1"] = "CONTENT UPLOAD — VALIDATION RESULTS"
    ws["A1"].font = Font(bold=True, size=14, color="FFFFFF"); ws["A1"].fill = fillc(NAVY)
    ws.merge_cells(f"A1:{last_col}1"); ws["A1"].alignment = Alignment(vertical="center"); ws.row_dimensions[1].height = 24

    # Column header
    hr = 3
    hdr = ["Area", "Checklist Item"] + [f"{i+1}. {u}" for i, u in enumerate(urls)]
    for i, h in enumerate(hdr, 1):
        c = ws.cell(hr, i, h); c.font = Font(bold=True, color="FFFFFF"); c.fill = fillc(BLUE)
        c.alignment = ctr; c.border = border

    def band(row, text, color):
        c = ws.cell(row, 1, text); c.font = Font(bold=True, size=11, color="FFFFFF"); c.fill = fillc(color)
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
        ws.cell(row, 1).alignment = Alignment(vertical="center", horizontal="left")
        ws.row_dimensions[row].height = 20

    def data_row(row, area, label, render):
        ws.cell(row, 1, area).alignment = ctr; ws.cell(row, 1).font = Font(size=9, color=NAVY); ws.cell(row, 1).border = border
        ws.cell(row, 2, label).alignment = wrap; ws.cell(row, 2).border = border
        for ci, u in enumerate(urls):
            cell = ws.cell(row, 3 + ci); render(cell, u); cell.alignment = wrap; cell.border = border

    r = hr + 1
    # ---- AUTOMATED block ----
    band(r, "✅  AUTOMATED CHECKS  —  machine-validated", GREEN_BAND); r += 1
    for key, area, label in AUTO_ROWS:
        def render(cell, u, key=key):
            status, detail = results[u].get(key, (WARN, "n/a"))
            cell.value = f"{status}\n{detail}"
            cell.fill = fillc({PASS: "C6EFCE", FAIL: "FFC7CE", WARN: "FFEB9C", MANUAL: "F2F2F2"}.get(status, "FFFFFF"))
        data_row(r, area, label, render); r += 1
    # summary
    ws.cell(r, 2, "▶ Fails / warnings").font = Font(bold=True, color="C00000"); ws.cell(r, 2).border = border
    ws.cell(r, 1).border = border
    for ci, u in enumerate(urls):
        fails = sum(1 for k in CHECK_KEYS if results[u].get(k, ("", ""))[0] == FAIL)
        warns = sum(1 for k in CHECK_KEYS if results[u].get(k, ("", ""))[0] == WARN)
        c = ws.cell(r, 3 + ci, f"{fails} fail / {warns} check")
        c.font = Font(bold=True); c.border = border
        c.fill = fillc("FFC7CE" if fails else ("FFEB9C" if warns else "C6EFCE"))
    r += 2

    # ---- HUMAN block ----
    band(r, "👤  NEXT STEPS  —  HUMAN CHECKS (verify manually)", AMBER_BAND); r += 1
    for key, area, label in HUMAN_ROWS:
        def render(cell, u, key=key):
            if key in results[u]:                 # slug carries an auto-extracted value
                _, detail = results[u][key]
                cell.value = f"👤 {detail}"
            else:
                cell.value = "👤 to check"
            cell.fill = fillc("FFF2CC")
        data_row(r, area, label, render); r += 1

    ws.column_dimensions["A"].width = 9; ws.column_dimensions["B"].width = 40
    for ci in range(len(urls)):
        ws.column_dimensions[get_column_letter(3 + ci)].width = 46
    ws.freeze_panes = "C4"
    wb.save(out)

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("inputs", nargs="+")
    ap.add_argument("--sitemap", default=None)
    ap.add_argument("--out", default="/Users/YaoYip/Downloads/Upload_Validation_Results.xlsx")
    a = ap.parse_args()
    urls = []
    for x in a.inputs:
        if x.startswith("http"):
            urls.append(x)
        else:
            with open(x) as f:
                urls += [l.strip() for l in f if l.strip() and not l.startswith("#")]
    sitemap_set = load_sitemap_urls(a.sitemap)
    if a.sitemap:
        print(f"Sitemap: {'loaded ' + str(len(sitemap_set)) + ' urls' if sitemap_set else 'FAILED to load'}")
    results = {}
    for i, u in enumerate(urls, 1):
        print(f"[{i}/{len(urls)}] {u}")
        results[u] = check_url(u, sitemap_set)
    write_xlsx(urls, results, a.out)
    print("SAVED", a.out)

if __name__ == "__main__":
    main()
