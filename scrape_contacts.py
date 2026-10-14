#!/usr/bin/env python
"""
Company website contact scraper.

Reads an Excel file with columns: Company Name | website | Country
Visits each company website (homepage + contact/about pages) and extracts:
  - emails
  - phone numbers
  - social links (X/Twitter, Facebook, YouTube, LinkedIn, Instagram,
    TikTok, Weibo, WeChat, Telegram, WhatsApp, Pinterest, Reddit, ...)

Usage:
  py scrape_contacts.py
  py scrape_contacts.py --workers 16 --pages 5 --out result.xlsx
  py scrape_contacts.py --no-js          (disable headless-browser fallback)
  py scrape_contacts.py --start 100      (resume from row 100)
  py scrape_contacts.py --limit 20       (only first 20 rows)
"""

import argparse
import csv
import os
import queue
import re
import sys
import threading
import time
import warnings
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from urllib.parse import urljoin, urlparse, urlunparse, parse_qsl, urlencode

import openpyxl
import requests
from bs4 import BeautifulSoup

warnings.filterwarnings("ignore")

# --------------------------------------------------------------------------
# patterns
# --------------------------------------------------------------------------

EMAIL_RE = re.compile(
    r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,24}", re.I
)

_LOCAL_CH = set("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789._%+-")
_DOMAIN_CH = set("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789.-")


def scan_emails(s):
    """Linear-time email finder: anchor on '@', expand outward.

    (A naive [\\w.+-]+@[\\w.-]+ regex is O(n^2) on long JS/base64 blobs.)
    """
    out = []
    if not s:
        return out
    for m in re.finditer(r"@", s):
        at = m.start()
        i = at - 1
        while i >= 0 and s[i] in _LOCAL_CH and (at - i) <= 65:
            i -= 1
        local = s[i + 1:at]
        if not local or local[0] in ".-+%" or ".." in local:
            continue
        j = at + 1
        while j < len(s) and s[j] in _DOMAIN_CH and (j - at) <= 70:
            j += 1
        dom = s[at + 1:j].rstrip(".-")
        if "." not in dom:
            continue
        tld = dom.rsplit(".", 1)[1]
        if 2 <= len(tld) <= 24 and tld.isalpha():
            out.append(local + "@" + dom)
    return out


def deobfuscated_copy(s):
    s = re.sub(r"[\(\[]\s*at\s*[\)\]]", "@", s, flags=re.I)
    return re.sub(r"[\(\[]\s*dot\s*[\)\]]", ".", s, flags=re.I)

PHONE_CAND_RE = re.compile(
    r"(?:\+?\d{1,3}[\s\-\(\)]?)?(?:\d[\d\s\-\(\)]{6,18}\d)"
)

PHONE_LABELED_RE = re.compile(
    r"(?:tel(?:ephone)?|phone|mobile|fax|hotline|whatsapp|call\s*us|whatsapp|"
    r"电话|電話|热线|熱線|傳真|传真|联系电话|全国免费|全国服务热线)\s*[:：]?\s*"
    r"((?:\+?\d[\d\s\-\(\)]{5,20}\d))",
    re.I,
)

TEL_HREF_RE = re.compile(r"""tel:([+0-9][\d\s\-().]{4,25}\d)""", re.I)
WA_ME_RE = re.compile(r"""wa\.me/(\+?\d{7,15})""", re.I)

IMAGE_EXT = re.compile(
    r"\.(png|jpe?g|gif|svg|webp|ico|bmp|css|js|woff2?|ttf|eot|mp4|mp3|"
    r"pdf|zip|gz|xml|json)$",
    re.I
)

DATEISH_RE = re.compile(
    r"^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}$|^\d{1,2}[-/.]\d{1,2}[-/.]\d{4}$"
)

EMAIL_BLOCK = {
    "example.com", "example.org", "example.net", "domain.com", "email.com",
    "yourdomain.com", "company.com", "sentry.io", "wixpress.com",
    "sendgrid.net", "mailchimp.com", "googleusercontent.com", "schema.org",
    "w3.org", "jquery.com", "cloudflare.com", "github.io", "wordpress.com",
    "gmail.com", "yahoo.com", "hotmail.com", "outlook.com", "qq.com",
    "163.com", "126.com", "sina.com", "test.com", "test.local",
    "email-protect.com", "emailprotect.com", "antispam.de", "blockly.de",
}

SOCIAL_PATTERNS = [
    ("Twitter/X",   ["twitter.com", "x.com"]),
    ("Facebook",    ["facebook.com", "fb.com", "fb.me"]),
    ("YouTube",     ["youtube.com", "youtu.be"]),
    ("LinkedIn",    ["linkedin.com", "lnkd.in"]),
    ("Instagram",   ["instagram.com", "instagr.am"]),
    ("TikTok",      ["tiktok.com"]),
    ("Weibo",       ["weibo.com", "weibo.cn"]),
    ("WeChat",      ["wechat.com", "weixin.qq.com"]),
    ("Douyin",      ["douyin.com"]),
    ("Kuaishou",    ["kuaishou.com", "ksurl.cn"]),
    ("Xiaohongshu", ["xiaohongshu.com", "xhslink.com"]),
    ("Zhihu",       ["zhihu.com"]),
    ("Bilibili",    ["bilibili.com", "b23.tv"]),
    ("Pinterest",   ["pinterest.com", "pin.it"]),
    ("Reddit",      ["reddit.com", "redd.it"]),
    ("Telegram",    ["t.me", "telegram.me", "telegram.org"]),
    ("WhatsApp",    ["wa.me", "whatsapp.com"]),
    ("Discord",     ["discord.com", "discord.gg", "discordapp.com"]),
    ("VK",          ["vk.com", "vk.ru"]),
    ("Tumblr",      ["tumblr.com"]),
    ("Flickr",      ["flickr.com"]),
    ("Spotify",     ["spotify.com"]),
    ("Snapchat",    ["snapchat.com"]),
    ("Threads",     ["threads.net"]),
    ("Quora",       ["quora.com"]),
    ("Medium",      ["medium.com"]),
    ("GitHub",      ["github.com"]),
    ("Vimeo",       ["vimeo.com"]),
    ("Twitch",      ["twitch.tv"]),
    ("Douban",      ["douban.com"]),
]

CONTACT_WORDS = re.compile(
    r"contact|about|investor|\bir\b|impressum|imprint|support|enquiry|"
    r"inquiry|feedback|reach|connect|media|press|address|location|office|"
    r"branch|customer[- ]?service|call[- ]?us|getting[- ]?here|"
    r"联系|聯絡|关于|關於|投资者|投資者|服务|服務|地址|客服",
    re.I,
)

SKIP_EXT = re.compile(
    r"\.(pdf|zip|rar|7z|docx?|xlsx?|pptx?|jpg|jpeg|png|gif|svg|mp4|avi|"
    r"mov|mp3|wav|exe|dmg|apk|css|js)$",
    re.I,
)

GUESS_PATHS = ["/contact", "/contact-us", "/contactus", "/about/contact",
               "/en/contact", "/en/contact-us", "/connect"]

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
)


# --------------------------------------------------------------------------
# url / text helpers
# --------------------------------------------------------------------------

def norm_site(raw):
    raw = (raw or "").strip()
    if not raw or raw.lower() in {"none", "nan", "null"}:
        return None
    if not re.match(r"^https?://", raw, re.I):
        raw = "https://" + raw
    return raw


def same_domain(a, b):
    def core(h):
        h = (h or "").lower()
        return h[4:] if h.startswith("www.") else h
    return core(urlparse(a).netloc) == core(urlparse(b).netloc)


def clean_url(u, base=None):
    if not u:
        return None
    u = u.strip()
    if u.startswith("//"):
        u = "https:" + u
    if base:
        u = urljoin(base, u)
    if not re.match(r"^https?://", u, re.I):
        return None
    p = urlparse(u)
    if SKIP_EXT.search(p.path):
        return None
    keep = [(k, v) for k, v in parse_qsl(p.query)
            if not re.match(r"^(utm_|fbclid|gclid|ref|source|spm|from|lang)", k, re.I)]
    q = urlencode(keep)
    path = p.path.rstrip("/") or "/"
    return urlunparse((p.scheme, p.netloc.lower(), path, "", q, ""))


def fix_encoding(resp):
    if resp.encoding in (None, "ISO-8859-1") and resp.content:
        m = re.search(rb"charset=[\"']?([\w\-]+)", resp.content[:4000], re.I)
        if m:
            resp.encoding = m.group(1).decode("ascii", "ignore")
        else:
            resp.encoding = resp.apparent_encoding or "utf-8"
    return resp.text


def strip_tags_text(soup):
    for t in soup(["script", "style", "noscript", "template"]):
        t.decompose()
    return soup.get_text(" ", strip=True)


# --------------------------------------------------------------------------
# extraction
# --------------------------------------------------------------------------

def clean_email(e):
    if not e:
        return None
    e = e.strip().strip(".,;:<>[]()\"'{}`")
    e = e.replace("mailto:", "")
    if "?" in e:
        e = e.split("?")[0]
    if not EMAIL_RE.fullmatch(e):
        return None
    local, _, domain = e.rpartition("@")
    domain = domain.lower().rstrip(".")
    if domain in EMAIL_BLOCK:
        return None
    if IMAGE_EXT.search(domain):
        return None
    if len(local) < 1 or len(local) > 64:
        return None
    if local.lower() in {"test", "null", "none", "nobody", "noreply",
                         "no-reply", "donotreply", "postmaster", "abuse"}:
        return None
    if len(domain.split(".")) < 2 or len(domain.split(".")[-1]) < 2:
        return None
    return f"{local}@{domain}"


def extract_emails(html, soup, site_host):
    found = set()

    for m in scan_emails(html or ""):
        e = clean_email(m)
        if e:
            found.add(e)

    text = strip_tags_text(soup)
    for m in scan_emails(text):
        e = clean_email(m)
        if e:
            found.add(e)

    # obfuscated: info [at] company [dot] com
    for m in scan_emails(deobfuscated_copy(text)):
        e = clean_email(m)
        if e:
            found.add(e)

    for a in soup.find_all("a", href=True):
        if a["href"].lower().startswith("mailto:"):
            e = clean_email(a["href"][7:])
            if e:
                found.add(e)

    core = site_host.lower().removeprefix("www.")

    def score(e):
        d = e.rpartition("@")[2]
        return 0 if (d == core or d.endswith("." + core)) else 1

    return sorted(found, key=lambda e: (score(e), e))


def _phone_ok(raw, confidence):
    """confidence: 3 = tel:/wa.me link, 2 = labelled, 1 = bare text"""
    raw = (raw or "").strip()
    if not raw:
        return None
    raw = re.sub(r"(?i)\s*(?:ext\.?|extension|x|转|分机)\s*\d+\s*$", "", raw)
    if re.search(r"[A-Za-z!=<>{}\[\]@#$%&*\"'^~]", raw):
        return None
    raw = raw.strip(" .,:;#/|")
    raw = re.sub(r"\s+", " ", raw)
    if not raw or DATEISH_RE.match(raw):
        return None

    digits = re.sub(r"\D", "", raw)
    if not (7 <= len(digits) <= 15):
        return None
    if len(set(digits)) == 1:
        return None

    plus = raw.startswith("+")
    paren_groups = re.findall(r"\(([^)]*)\)", raw)
    if any(not (2 <= len(re.sub(r"\D", "", g)) <= 4) for g in paren_groups):
        return None
    has_paren = bool(paren_groups)
    groups = [g for g in re.split(r"[\s\-().]+", raw) if g]

    # ID-like: long digit blob without a country code
    if not plus and len(digits) > 13:
        return None
    # year / year-range (1998-2001, 2019 2020, 2019/2020)
    if len(groups) >= 2 and all(re.fullmatch(r"(19|20)\d{2}", g) for g in groups):
        return None
    # leading year (2025-1208, 2019(002950)
    if not plus and groups and re.fullmatch(r"(19|20)\d{2}", groups[0]) and len(digits) <= 12:
        return None
    # single separator with a tiny tail group (11008753-1)
    if not plus and len(groups) == 2 and min(len(g) for g in groups) <= 2:
        return None

    if confidence == 1:
        if plus and len(digits) < 8:
            return None
        if len(digits) < 8:
            return None
        shaped = bool(re.search(r"[\s\-]", raw)) or has_paren
        if not plus and not shaped:
            # unformatted blob: only accept a CN mobile (11 digits, starts with 1)
            if not (len(digits) == 11 and raw.startswith("1")):
                return None

    out = raw
    if not plus and re.fullmatch(r"[\d\s\-()]+", out):
        out = out.replace(" ", "")
    return out


def extract_phones(html, soup):
    loose, labelled, tight = [], [], []

    for a in soup.find_all("a", href=True):
        h = a["href"]
        if h.lower().startswith("tel:"):
            p = _phone_ok(h[4:], 3)
            if p:
                tight.append(p)

    for m in TEL_HREF_RE.findall(html or ""):
        p = _phone_ok(m, 3)
        if p:
            tight.append(p)

    for m in WA_ME_RE.findall(html or ""):
        p = _phone_ok(m, 3)
        if p:
            tight.append(p)

    text = strip_tags_text(soup)
    for m in PHONE_LABELED_RE.findall(text):
        p = _phone_ok(m, 2)
        if p:
            labelled.append(p)
    for m in PHONE_CAND_RE.findall(text):
        p = _phone_ok(m, 1)
        if p:
            loose.append(p)

    out = []
    for p in tight + labelled + loose:
        if p not in out:
            out.append(p)
    return out


def extract_socials(soup, base_url):
    out, seen = {}, set()
    for a in soup.find_all("a", href=True):
        u = clean_url(a["href"], base_url)
        if not u:
            continue
        try:
            host = urlparse(u).netloc.lower()
        except Exception:
            continue
        label = None
        for lab, hosts in SOCIAL_PATTERNS:
            for h in hosts:
                if host == h or host.endswith("." + h):
                    label = lab
                    break
            if label:
                break
        if not label:
            continue
        p = urlparse(u)
        path = p.path.rstrip("/")
        for junk in ("/admin", "/edit", "/posts", "/share"):
            if path.endswith(junk):
                path = path[: -len(junk)]
        url = urlunparse(("https", p.netloc, path, "", "", ""))
        key = (label, p.netloc.lower() + path)
        if key in seen:
            continue
        seen.add(key)
        out.setdefault(label, []).append(url)
    return out


def extract_contact_links(soup, base_url):
    links, seen = [], set()
    for a in soup.find_all("a", href=True):
        href = a["href"]
        if href.startswith(("mailto:", "tel:", "javascript:", "#")):
            continue
        u = clean_url(href, base_url)
        if not u or not same_domain(u, base_url):
            continue
        hay = (a.get_text(" ", strip=True) or "") + " " + href
        if CONTACT_WORDS.search(hay) and u not in seen:
            seen.add(u)
            links.append(u)
    return links


# --------------------------------------------------------------------------
# fetch: requests first, headless browser as fallback
# --------------------------------------------------------------------------

class BrowserRenderer:
    def __init__(self, timeout):
        from playwright.sync_api import sync_playwright
        self.timeout = timeout
        self.pw = sync_playwright().start()
        self.br = self.pw.chromium.launch(headless=True)
        self.ctx = self.br.new_context(
            user_agent=UA, ignore_https_errors=True, locale="en-US",
            viewport={"width": 1400, "height": 1000},
            extra_http_headers={"Accept-Language": "en-US,en;q=0.9,zh-CN;q=0.8"},
        )

    def render(self, url, timeout):
        page = self.ctx.new_page()
        try:
            page.goto(url, timeout=int(timeout * 1000), wait_until="domcontentloaded")
            page.wait_for_timeout(800)
            return page.content(), page.url
        finally:
            page.close()

    def close(self):
        try:
            self.br.close()
            self.pw.stop()
        except Exception:
            pass


class RendererPool:
    """Bounded pool of headless browsers (one per slot)."""

    def __init__(self, size):
        self.size = max(1, size)
        self.q = queue.Queue()
        self._lock = threading.Lock()
        self._created = 0
        self.enabled = True

    def acquire(self, timeout=30):
        # browser slots are created lazily, one at a time
        try:
            return self.q.get_nowait()
        except queue.Empty:
            pass
        if not self.enabled:
            return None
        with self._lock:
            if self._created >= self.size or not self.enabled:
                need_new = False
            else:
                self._created += 1
                need_new = True
        if need_new:
            try:
                import playwright  # noqa: F401
                r = BrowserRenderer(timeout=timeout)
                print("[i] headless-browser fallback active", flush=True)
                return r
            except Exception as ex:
                with self._lock:
                    first = self.enabled
                    self.enabled = False
                if first:
                    print(f"[i] headless browser unavailable ({type(ex).__name__}) "
                          f"-> JS fallback off; run 'py -m playwright install chromium' "
                          f"to enable it", flush=True)
                return None
        # wait for a free slot, but bail out as soon as the pool is disabled
        deadline = time.time() + timeout
        while time.time() < deadline:
            if not self.enabled:
                return None
            try:
                return self.q.get(timeout=2)
            except queue.Empty:
                continue
        return None

    def release(self, r):
        if r is not None:
            self.q.put(r)

    def close(self):
        while True:
            try:
                r = self.q.get_nowait()
            except queue.Empty:
                break
            if r is not None:
                r.close()


def grab_page(url, timeout, session):
    headers = {
        "User-Agent": UA,
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-US,en;q=0.9,zh-CN;q=0.8,zh;q=0.7",
        "Connection": "keep-alive",
        "Upgrade-Insecure-Requests": "1",
    }
    tmo = (min(4.0, timeout), timeout)  # (connect, read)
    for verify in (True, False):
        try:
            r = session.get(url, headers=headers, timeout=tmo,
                            verify=verify, allow_redirects=True)
        except requests.exceptions.RequestException as ex:
            if "ssl" in str(ex).lower() or "certificate" in str(ex).lower():
                continue
            return None
        except Exception:
            return None
        if r.status_code >= 400:
            return None
        ctype = r.headers.get("Content-Type", "")
        if ctype and not any(k in ctype for k in ("html", "xml", "text", "octet")):
            return None
        return r
    return None


def fetch_page(url, args, session, pool, budget):
    """Returns (html, final_url) or (None, url)."""
    force = budget.get("force_url") == url
    r = None

    if not force:
        r = grab_page(url, args.timeout, session)
        if r is not None:
            html = fix_encoding(r)
            if len(re.sub(r"\s+", "", html)) >= 300:
                return html, r.url

    if pool is not None and pool.enabled and args.js and budget["js"] > 0:
        budget["js"] -= 1
        rr = pool.acquire(timeout=45)
        if rr is not None:
            try:
                out = rr.render(url, min(12.0, args.timeout))
            except Exception:
                out = None
            finally:
                pool.release(rr)
            if out and len(re.sub(r"\s+", "", out[0])) >= 300:
                return out

    if force and r is None:
        r = grab_page(url, args.timeout, session)
        if r is not None:
            html = fix_encoding(r)
            if len(re.sub(r"\s+", "", html)) >= 300:
                return html, r.url
    return None, url


# --------------------------------------------------------------------------
# per-company worker
# --------------------------------------------------------------------------

@dataclass
class Result:
    company: str = ""
    website: str = ""
    country: str = ""
    emails: list = field(default_factory=list)
    phones: list = field(default_factory=list)
    socials: dict = field(default_factory=dict)
    pages: list = field(default_factory=list)
    status: str = ""


def collect(html, page_url, store):
    soup = BeautifulSoup(html, "lxml")
    host = urlparse(page_url).netloc

    for e in extract_emails(html, soup, host):
        if e not in store["emails"]:
            store["emails"].append(e)
    for p in extract_phones(html, soup):
        if p not in store["phones"]:
            store["phones"].append(p)
    for label, urls in extract_socials(soup, page_url).items():
        bucket = store["socials"].setdefault(label, [])
        for u in urls:
            if u not in bucket:
                bucket.append(u)
    return soup


def scrape_company(company, url, country, args, session, pool):
    res = Result(company=company, website=url or "", country=country)
    if not url:
        res.status = "NO WEBSITE"
        return res

    store = {"emails": [], "phones": [], "socials": {}}
    budget = {"js": args.js_limit, "force": False}
    deadline = time.time() + args.max_secs

    for attempt in (0, 1):
        prev_pages = res.pages[:]
        store = {"emails": [], "phones": [], "socials": {}}
        res.pages = []
        visited, queue_, html_pages = set(), [url], []

        while queue_ and len(visited) < args.pages:
            if time.time() > deadline:
                break
            target = queue_.pop(0)
            if target in visited:
                continue
            visited.add(target)

            html, final = fetch_page(target, args, session, pool, budget)
            if not html:
                continue
            res.pages.append(final)
            html_pages.append((html, final))

            soup = BeautifulSoup(html, "lxml")
            for link in extract_contact_links(soup, final):
                if link not in visited and len(queue_) + len(visited) < args.pages:
                    queue_.append(link)

        for html, page_url in html_pages:
            collect(html, page_url, store)

        has_data = bool(store["emails"] or store["phones"] or store["socials"])
        if has_data or attempt == 1 or not html_pages:
            break
        # nothing found in static HTML -> retry with the headless browser
        if not (args.js and budget["js"] > 0 and pool is not None and pool.enabled):
            break
        budget["force_url"] = url

    if not res.pages:
        res.pages = prev_pages
    if not res.pages:
        res.status = "UNREACHABLE"
        return res

    # nothing found -> probe a few standard contact URLs
    if args.guess and not store["emails"] and not store["phones"]:
        base = url.rstrip("/")
        for path in GUESS_PATHS[:3]:
            if time.time() > deadline:
                break
            if path in "".join(res.pages):
                continue
            html, final = fetch_page(base + path, args, session, pool, budget)
            if html:
                res.pages.append(final)
                collect(html, final, store)
            if store["emails"] or store["phones"]:
                break

    res.emails, res.phones, res.socials = store["emails"], store["phones"], store["socials"]
    res.status = "OK" if (res.emails or res.phones or res.socials) else "NO DATA"
    return res


# --------------------------------------------------------------------------
# I/O
# --------------------------------------------------------------------------

SOCIAL_COLUMNS = ["Twitter/X", "Facebook", "YouTube", "LinkedIn", "Instagram",
                  "TikTok", "Weibo", "WeChat", "Douyin", "Xiaohongshu",
                  "Telegram", "WhatsApp", "Pinterest", "Reddit", "Others"]


def read_input(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        raise SystemExit("Empty Excel file")

    header = [str(c or "").strip().lower() for c in rows[0]]
    idx = {"company": None, "website": None, "country": None}
    for i, h in enumerate(header):
        if idx["company"] is None and ("company" in h or "name" in h):
            idx["company"] = i
        if idx["website"] is None and any(k in h for k in ("web", "site", "url", "domain")):
            idx["website"] = i
        if idx["country"] is None and "countr" in h:
            idx["country"] = i
    if idx["company"] is None:
        idx["company"] = 0
    if idx["website"] is None:
        idx["website"] = 1

    data = []
    for r in rows[1:]:
        if not r:
            continue
        def g(i):
            if i is None or i >= len(r) or r[i] is None:
                return ""
            return str(r[i]).strip()
        company, site, country = g(idx["company"]), g(idx["website"]), g(idx["country"])
        if not company and not site:
            continue
        data.append((company, norm_site(site), country))
    return data


def social_cells(res, sep):
    known = set(SOCIAL_COLUMNS)
    cells, others = {}, []
    for label, urls in res.socials.items():
        if label in known:
            cells[label] = sep.join(urls)
        else:
            others.extend(urls)
    for col in SOCIAL_COLUMNS:
        if col not in cells:
            cells[col] = sep.join(others) if col == "Others" else ""
    return cells


def result_row(res, sep=" | "):
    cells = social_cells(res, sep)
    return [res.company, res.website, res.country,
            sep.join(res.emails), sep.join(res.phones)] \
        + [cells[c] for c in SOCIAL_COLUMNS] \
        + [sep.join(res.pages), res.status]


CSV_HEADER = ["Company Name", "Website", "Country", "Emails", "Phone Numbers"] \
    + SOCIAL_COLUMNS + ["Pages Scraped", "Status"]


def write_xlsx(path, results):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Scraped"
    ws.append(CSV_HEADER)

    for res in results:
        cells = social_cells(res, "\n")
        ws.append([
            res.company, res.website, res.country,
            "\n".join(res.emails), "\n".join(res.phones),
        ] + [cells[c] for c in SOCIAL_COLUMNS] + [
            "\n".join(res.pages), res.status,
        ])

    widths = [34, 34, 12, 45, 30] + [28] * len(SOCIAL_COLUMNS) + [50, 14]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    ws2 = wb.create_sheet("Flat")
    ws2.append(["Company Name", "Website", "Country", "Type", "Value"])
    for res in results:
        for e in res.emails:
            ws2.append([res.company, res.website, res.country, "Email", e])
        for p in res.phones:
            ws2.append([res.company, res.website, res.country, "Phone", p])
        for label, urls in res.socials.items():
            for u in urls:
                ws2.append([res.company, res.website, res.country, label, u])
    for i, w in enumerate([34, 34, 12, 14, 70], start=1):
        ws2.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    wb.save(path)


# --------------------------------------------------------------------------
# main
# --------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description="Scrape contact info from company websites")
    ap.add_argument("--input", default="CompanyEmail.xlsx")
    ap.add_argument("--out", default="CompanyEmail_Scraped.xlsx")
    ap.add_argument("--workers", type=int, default=12)
    ap.add_argument("--pages", type=int, default=3, help="max pages per company")
    ap.add_argument("--timeout", type=float, default=8.0)
    ap.add_argument("--max-secs", type=float, default=40.0,
                    help="hard time cap per company")
    ap.add_argument("--start", type=int, default=0, help="skip first N rows")
    ap.add_argument("--limit", type=int, default=0, help="process only N rows")
    ap.add_argument("--renderers", type=int, default=2,
                    help="headless browser slots used as fallback")
    ap.add_argument("--js-limit", type=int, default=3,
                    help="max browser renders per company")
    ap.add_argument("--js", dest="js", action="store_true", default=True,
                    help="browser fallback on (default)")
    ap.add_argument("--no-js", dest="js", action="store_false",
                    help="disable headless-browser fallback")
    ap.add_argument("--guess", dest="guess", action="store_true", default=True,
                    help="probe /contact etc. when nothing found (default)")
    ap.add_argument("--no-guess", dest="guess", action="store_false")
    ap.add_argument("--resume", action="store_true",
                    help="append to the existing CSV and skip companies already in it")
    ap.add_argument("--save-every", type=int, default=25,
                    help="refresh the xlsx every N results (0 = only at the end)")
    args = ap.parse_args()

    if not os.path.exists(args.input):
        raise SystemExit(f"Input file not found: {args.input}")

    # silence noisy asyncio/playwright ResourceWarnings at interpreter shutdown
    sys.unraisablehook = lambda u: None

    rows = read_input(args.input)
    if args.start:
        rows = rows[args.start:]
    if args.limit:
        rows = rows[:args.limit]

    csv_path = os.path.splitext(args.out)[0] + ".csv"
    mode = "w"
    if args.resume and os.path.exists(csv_path):
        done_keys = set()
        with open(csv_path, newline="", encoding="utf-8-sig") as f:
            for rec in csv.reader(f):
                if rec and rec[0] and rec[0] != "Company Name":
                    done_keys.add(rec[0].strip().lower())
        if done_keys:
            before = len(rows)
            rows = [r for r in rows if (r[0] or "").strip().lower() not in done_keys]
            print(f"[i] resume: {before - len(rows)} already scraped, "
                  f"{len(rows)} left to do")
        mode = "a"
    if not rows:
        raise SystemExit("Nothing to do - every company is already scraped.")

    csv_file = open(csv_path, mode, newline="", encoding="utf-8-sig")
    csv_w = csv.writer(csv_file)
    if mode == "w":
        csv_w.writerow(CSV_HEADER)
        csv_file.flush()

    print(f"[i] {len(rows)} companies | {args.input} -> {args.out}")
    print(f"[i] workers={args.workers} pages={args.pages} timeout={args.timeout}s "
          f"js_fallback={args.js}")
    print(f"[i] each result is appended live to: {csv_path}")

    _tls = threading.local()

    def get_session():
        s = getattr(_tls, "session", None)
        if s is None:
            s = requests.Session()
            s.headers.update({"User-Agent": UA})
            _tls.session = s
        return s

    pool = RendererPool(args.renderers)

    results = [None] * len(rows)
    done = [0]
    lock = threading.Lock()
    t0 = time.time()

    def job(i, item):
        company, site, country = item
        try:
            return i, scrape_company(company, site, country, args,
                                     get_session(), pool)
        except Exception as ex:
            return i, Result(company=company, website=site or "", country=country,
                             status=f"ERROR: {type(ex).__name__}")

    try:
        with ThreadPoolExecutor(max_workers=args.workers) as p:
            futs = [p.submit(job, i, item) for i, item in enumerate(rows)]
            for fut in as_completed(futs):
                i, res = fut.result()
                results[i] = res
                with lock:
                    # save instantly - no waiting for the run to finish
                    csv_w.writerow(result_row(res, " | "))
                    csv_file.flush()
                    done[0] += 1
                    if res.status == "OK" or done[0] % 10 == 0 \
                            or done[0] == len(rows):
                        rate = done[0] / max(time.time() - t0, 0.1)
                        print(f"  [{done[0]}/{len(rows)}] {rate:.1f}/s | "
                              f"{res.status} | {res.company[:30]}", flush=True)
                    if args.save_every and done[0] % args.save_every == 0:
                        write_xlsx(args.out, [r for r in results if r])
    finally:
        pool.close()
        try:
            csv_file.close()
        except Exception:
            pass

    results = [r for r in results if r is not None]
    write_xlsx(args.out, results)

    ok = sum(1 for r in results if r.status == "OK")
    emails = sum(len(r.emails) for r in results)
    phones = sum(len(r.phones) for r in results)
    socs = sum(len(r.socials) for r in results)
    print(f"\n[done] {ok}/{len(results)} companies with data "
          f"({emails} emails, {phones} phones, {socs} social rows) "
          f"in {time.time() - t0:.0f}s")
    print(f"[out]  {csv_path}  (updated live)")
    print(f"[out]  {args.out}")


if __name__ == "__main__":
    main()
