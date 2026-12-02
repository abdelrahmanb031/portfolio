"""
Find where a price website keeps its numbers.

Modern sites (Rubix / Mubasher Trade, SNDUK, ...) build their pages with JavaScript, so the page itself is
empty. The prices come from a data address ("API") that the page's JavaScript calls. This module:
  1. reads the page and the JavaScript files it loads,
  2. collects every address in them that could be a price list,
  3. tries each one and keeps the one that really contains YOUR stocks / funds with a price.
Standard library only. Works with whatever the site allows a normal browser-like request to read.
"""
import re
from urllib.parse import urljoin, urlparse

import tracker_core as core

KEYWORDS = ("quote", "price", "stock", "market", "fund", "securit", "ticker", "snapshot", "instrument", "nav",
            "equit", "trade", "list", "symbol", "all", "data", "api")
SKIP_EXT = (".js", ".css", ".png", ".jpg", ".jpeg", ".gif", ".svg", ".ico", ".woff", ".woff2", ".ttf", ".map",
            ".webp", ".mp4", ".pdf", ".json.map")
URL_RE = re.compile(r"""https?://[A-Za-z0-9._~:/?#@!$&*+,;=%\-\[\]]{6,300}""")
REL_RE = re.compile(r"""["'`](/[A-Za-z0-9_\-./]{2,160}(?:\?[A-Za-z0-9_\-.=&%,]{0,120})?)["'`]""")
SRC_RE = re.compile(r"""(?:src|href)\s*=\s*["']([^"']+\.js[^"']*)["']""", re.I)
JSIMP_RE = re.compile(r"""["'`]([A-Za-z0-9_\-./]+\.js)["'`]""")
BROWSER = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
                         "Chrome/120.0 Safari/537.36",
           "Accept": "application/json, text/plain, */*", "Accept-Language": "ar,en;q=0.8"}


def _origin(url):
    p = urlparse(url)
    return f"{p.scheme}://{p.netloc}"


def _score(u):
    low = u.lower()
    return sum(2 for k in KEYWORDS if k in low) + (3 if "/api" in low else 0) - (2 if low.count("/") > 9 else 0)


def _ok_candidate(u):
    low = u.lower().split("?")[0]
    if low.endswith(SKIP_EXT) or "{" in u or "${" in u or "%7b" in u.lower() or "%24%7b" in u.lower():
        return False
    host = urlparse(u).netloc.lower()
    if any(b in host for b in ("google", "facebook", "twitter", "gstatic", "doubleclick", "cloudflare", "w3.org",
                               "apple.com", "youtube", "schema.org", "sentry", "fontawesome", "jquery")):
        return False
    return True


def _clean(u):
    return u.rstrip("\\'\"`).,;:")


def extract_candidates(page_url, html, scripts):
    """All addresses in the page + JavaScript worth trying, best guess first."""
    base = _origin(page_url)
    found = {}
    for text in [html] + scripts:
        for m in URL_RE.findall(text):
            u = _clean(m)
            if _ok_candidate(u):
                found[u] = max(found.get(u, -99), _score(u))
        for m in REL_RE.findall(text):
            u = urljoin(base + "/", _clean(m))
            if _ok_candidate(u) and any(k in u.lower() for k in KEYWORDS):
                found[u] = max(found.get(u, -99), _score(u) + 1)
    found.pop(page_url, None)
    ranked = sorted(found.items(), key=lambda kv: -kv[1])
    return [u for u, _s in ranked]


def script_urls(page_url, html):
    base = page_url
    out = []
    for m in SRC_RE.findall(html):
        out.append(urljoin(base, m))
    for m in JSIMP_RE.findall(html):
        out.append(urljoin(base, m))
    seen, uniq = set(), []
    for u in out:
        if u not in seen and urlparse(u).scheme in ("http", "https"):
            seen.add(u)
            uniq.append(u)
    return uniq


def _fetch(url, headers=None, timeout=15):
    return core.http_get(url, timeout, dict(BROWSER, **(headers or {})))


def probe(text, symbols, names):
    """Which of your symbols/names can be read, with their prices, from this response."""
    t = text.lstrip()
    fmt = "json" if t[:1] in "[{" else "text"
    got = {}
    for sym in symbols:
        try:
            got[sym] = core.parse_table_price(text, sym, fmt, "", names.get(sym, ""))
        except Exception:
            pass
    return fmt, got


def find_source(page_url, symbols, names=None, log=print, max_js=12, max_try=70):
    """
    Returns dict(ok, url, format, headers, matched, tried, report).  `report` is a list of lines.
    `symbols` = what you hold (the proof that the address really lists your securities).
    """
    names = names or {}
    rep = []

    def say(msg):
        rep.append(msg)
        log(msg)
    symbols = [s for s in dict.fromkeys(x.strip().upper() for x in symbols) if s]
    if not symbols:
        return {"ok": False, "report": rep, "tried": 0, "error": "Add at least one stock/fund of this kind first, so I can check the prices against it."}
    origin = _origin(page_url)
    hdr_ref = {"Referer": page_url, "Origin": origin}
    say(f"Reading {page_url} …")
    try:
        html = _fetch(page_url)
    except Exception as e:
        return {"ok": False, "report": rep, "tried": 0, "error": f"Could not open the page: {e}"}
    # 1. maybe the page itself already holds the table
    fmt, got = probe(html, symbols, names)
    if got:
        say(f"The page itself lists {len(got)} of your securities.")
        return {"ok": True, "url": page_url, "format": fmt, "headers": {}, "matched": got, "tried": 1, "report": rep}
    say("The page has no prices in it (it loads them with JavaScript). Looking inside its JavaScript …")
    scripts = []
    for su in script_urls(page_url, html)[:max_js]:
        try:
            scripts.append(_fetch(su, hdr_ref)[:3_000_000])
            say(f"  read {su.split('/')[-1][:60]}")
        except Exception as e:
            say(f"  could not read {su.split('/')[-1][:60]} ({str(e)[:60]})")
    cands = extract_candidates(page_url, html, scripts)
    say(f"Found {len(cands)} possible data addresses. Testing the best ones …")
    best = None
    tried = 0
    for u in cands[:max_try]:
        tried += 1
        for hdrs in ({}, hdr_ref):
            try:
                body = _fetch(u, hdrs)
            except Exception as e:
                last = str(e)[:70]
                continue
            fmt, got = probe(body, symbols, names)
            if got:
                if best is None or len(got) > len(best["matched"]):
                    best = {"ok": True, "url": u, "format": fmt, "headers": hdrs, "matched": got}
                say(f"  ✔ {u[:90]}  -> {len(got)} of your securities")
                break
        if best and len(best["matched"]) == len(symbols):
            break
    if best:
        best.update(tried=tried, report=rep)
        return best
    say("No address contained your securities with a price.")
    return {"ok": False, "tried": tried, "report": rep, "candidates": cands[:max_try],
            "error": ("I could not find the price list automatically. The site may need a login, send prices "
                      "in a way a normal request cannot read, or use other names/codes than yours.")}


# ═════════════ list of ALL securities of a site (for the Securities list) ═════════════
CODE_RE = re.compile(r"^[A-Za-z][A-Za-z0-9.\-]{1,9}$")
NAME_HINT = ("name", "company", "title", "fund", "security", "issuer", "description", "desc")
CODE_HINT = ("symbol", "ticker", "code", "isin", "reuters", "ric", "short")
TAG_RE = re.compile(r"(?s)<[^>]+>")
ROW_RE = re.compile(r"(?is)<tr[^>]*>(.*?)</tr>")
CELL_RE = re.compile(r"(?is)<t[dh][^>]*>(.*?)</t[dh]>")
ANCHOR_RE = re.compile(r"""(?is)<a\s[^>]*href\s*=\s*["']([^"'#]+)["'][^>]*>""")
LINK_WORDS = ("price", "stock", "compan", "listed", "fund", "market", "securit", "equit", "quote", "list", "board")


def _text(s):
    import html as _h
    return re.sub(r"\s+", " ", _h.unescape(TAG_RE.sub(" ", s))).strip()


def _has_letters(v):
    return bool(re.search(r"[A-Za-z؀-ۿ]{3}", v))


def listing_from_json(text, kind="stock"):
    """[(code, name)] from the biggest list of records that looks like a securities list."""
    import json
    try:
        data = json.loads(text)
    except Exception:
        return []
    best = []
    stack = [data]
    while stack:
        o = stack.pop()
        if isinstance(o, dict):
            stack.extend(o.values())
        elif isinstance(o, list):
            stack.extend(x for x in o if isinstance(x, (dict, list)))
            recs = [x for x in o if isinstance(x, dict)]
            if len(recs) < 8:
                continue
            keys = {}
            for r in recs:
                for k, v in r.items():
                    if isinstance(v, str) and v.strip():
                        keys.setdefault(k, []).append(v.strip())
            n = len(recs)
            codes = [k for k, v in keys.items() if len(v) >= 0.8 * n and len(set(v)) >= 0.9 * len(v)
                     and sum(bool(CODE_RE.match(x)) for x in v) >= 0.8 * len(v)]
            names = [k for k, v in keys.items() if len(v) >= 0.8 * n and len(set(v)) >= 0.8 * len(v)
                     and sum(_has_letters(x) and len(x) >= 4 for x in v) >= 0.8 * len(v)
                     and sum(bool(CODE_RE.match(x)) for x in v) < 0.5 * len(v)]
            if not names:
                continue
            def rank(k, hints):
                low = k.lower()
                return (0 if any(h in low for h in hints) else 1, 0 if "en" in low.split("_")[-1:] or low.endswith("en") else 1)
            names.sort(key=lambda k: rank(k, NAME_HINT))
            codes.sort(key=lambda k: rank(k, CODE_HINT))
            nk = names[0]
            ck = codes[0] if codes else None
            if ck is None and kind != "fund":
                continue
            pairs = []
            for r in recs:
                nm = str(r.get(nk) or "").strip()
                cd = str(r.get(ck) or "").strip().upper() if ck else nm
                if nm and cd:
                    pairs.append((cd, nm))
            if len(pairs) > len(best):
                best = pairs
    return best


def listing_from_html(html, kind="stock"):
    pairs = []
    for row in ROW_RE.findall(html):
        cells = [_text(c) for c in CELL_RE.findall(row)]
        cells = [c for c in cells if c]
        if len(cells) < 2:
            continue
        code = next((c for c in cells if CODE_RE.match(c) and c.upper() == c), None)
        names = [c for c in cells if c != code and _has_letters(c) and len(c) >= 4 and not CODE_RE.match(c)]
        if code and names:
            pairs.append((code.upper(), max(names[:2], key=len)))
        elif kind == "fund" and names:
            pairs.append((names[0], names[0]))
    return pairs


def listing_from(text, kind="stock"):
    t = text.lstrip()
    got = listing_from_json(text, kind) if t[:1] in "[{" else []
    if not got:
        got = listing_from_html(text, kind)
    if not got:                                   # JSON data embedded inside a page / script
        for m in re.finditer(r"(\[\s*\{.{200,}?\}\s*\])", text, re.S):
            g = listing_from_json(m.group(1), kind)
            if len(g) > len(got):
                got = g
    seen, out = set(), []
    for c, n in got:
        if c not in seen:
            seen.add(c)
            out.append((c, n))
    return out


def find_listing(page_url, kind="stock", log=print, min_count=10, max_js=12, max_try=60, max_pages=14):
    """Find the data address / page that lists EVERY security. Returns dict(ok, pairs, url, report)."""
    rep = []

    def say(m):
        rep.append(m)
        log(m)
    origin = _origin(page_url)
    ref = {"Referer": page_url, "Origin": origin}
    say(f"Reading {page_url} …")
    try:
        html = _fetch(page_url)
    except Exception as e:
        return {"ok": False, "report": rep, "error": f"Could not open the page: {e}", "pairs": []}
    best = {"pairs": [], "url": ""}

    def consider(url, body):
        got = listing_from(body, kind)
        if len(got) > len(best["pairs"]):
            best["pairs"], best["url"] = got, url
            say(f"  ✔ {url[:90]} -> {len(got)} names")
        return len(got)
    consider(page_url, html)
    # other pages of the same site that probably hold the list
    host = urlparse(page_url).netloc
    pages = []
    for h in ANCHOR_RE.findall(html):
        u = urljoin(page_url, h.strip())
        if urlparse(u).netloc == host and any(w in u.lower() for w in LINK_WORDS) and u not in pages \
                and not u.lower().split("?")[0].endswith(SKIP_EXT):
            pages.append(u)
    for u in pages[:max_pages]:
        try:
            consider(u, _fetch(u, ref))
        except Exception:
            pass
    if len(best["pairs"]) < min_count:
        say("Looking inside the page's JavaScript for the list …")
        scripts = []
        for su in script_urls(page_url, html)[:max_js]:
            try:
                scripts.append(_fetch(su, ref)[:3_000_000])
            except Exception:
                pass
        for u in extract_candidates(page_url, html, scripts)[:max_try]:
            try:
                consider(u, _fetch(u, ref))
            except Exception:
                continue
            if len(best["pairs"]) >= min_count * 8:
                break
    if len(best["pairs"]) >= min_count:
        return {"ok": True, "pairs": best["pairs"], "url": best["url"], "report": rep}
    return {"ok": False, "pairs": best["pairs"], "report": rep,
            "error": "I could not find the full list on that site automatically."}
