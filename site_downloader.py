#!/usr/bin/env python3
"""
Download a website (pages + CSS/JS/images) so it can be opened offline.

Install:  pip install requests beautifulsoup4
Usage:    python site_downloader.py https://www.w3schools.com/python/ --depth 1
Then open: <output folder>/<domain>/.../index.html
""
#site downloader
import argparse
import hashlib
import os
import re
import time
from collections import deque
from urllib.parse import urljoin, urlparse, urldefrag

import requests
from bs4 import BeautifulSoup

session = requests.Session()
session.headers.update({"User-Agent": "Mozilla/5.0 (offline-site-downloader)"})

CSS_URL_RE = re.compile(r"url\(\s*['\"]?(?!data:)([^'\")]+)['\"]?\s*\)")
CSS_IMPORT_RE = re.compile(r"@import\s+['\"]([^'\"]+)['\"]")
SKIP_PREFIXES = ("mailto:", "javascript:", "tel:", "data:", "#")


def local_path(url, out_dir, is_page):
    """Map a URL to a file path on disk."""
    p = urlparse(url)
    path = p.path or "/"
    if path.endswith("/"):
        path += "index.html"
    root, ext = os.path.splitext(path)
    if is_page and ext.lower() not in (".html", ".htm"):
        path += ".html"
    if p.query:
        h = hashlib.md5(p.query.encode()).hexdigest()[:8]
        root, ext = os.path.splitext(path)
        path = f"{root}_{h}{ext}"
    full = os.path.join(out_dir, p.netloc, *path.lstrip("/").split("/"))
    return os.path.normpath(full)


def rel_link(target, current_file):
    rel = os.path.relpath(target, os.path.dirname(current_file))
    return rel.replace(os.sep, "/")


def save(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "wb") as f:
        f.write(data)


class Downloader:
    def __init__(self, start_url, out_dir, depth, delay, max_pages, all_hosts):
        self.start_url = start_url
        self.out_dir = out_dir
        self.depth = depth
        self.delay = delay
        self.max_pages = max_pages
        self.host = urlparse(start_url).netloc
        self.all_hosts = all_hosts
        self.assets_done = {}   # url -> local file (or None if failed)
        self.pages_seen = set()

    # ---------- assets ----------
    def get_asset(self, url, current_file):
        """Download an asset (once) and return a relative link to it."""
        url = urldefrag(url)[0]
        if url not in self.assets_done:
            self.assets_done[url] = self._fetch_asset(url)
        target = self.assets_done[url]
        return rel_link(target, current_file) if target else None

    def _fetch_asset(self, url):
        target = local_path(url, self.out_dir, is_page=False)
        try:
            r = session.get(url, timeout=20)
            r.raise_for_status()
        except requests.RequestException as e:
            print(f"   [skip] {url} ({e})")
            return None
        data = r.content
        is_css = target.lower().endswith(".css") or "text/css" in r.headers.get("Content-Type", "")
        if is_css:
            # reserve the path first so circular @imports don't loop forever
            self.assets_done[url] = target
            data = self.rewrite_css(r.text, url, target).encode("utf-8")
        save(target, data)
        print(f"   [asset] {url}")
        time.sleep(self.delay / 2)
        return target

    def rewrite_css(self, css, css_url, css_file):
        def repl(m):
            ref = m.group(1).strip()
            if ref.startswith(SKIP_PREFIXES):
                return m.group(0)
            new = self.get_asset(urljoin(css_url, ref), css_file)
            return m.group(0).replace(ref, new) if new else m.group(0)

        css = CSS_URL_RE.sub(repl, css)
        css = CSS_IMPORT_RE.sub(repl, css)
        return css

    # ---------- pages ----------
    def process_page(self, url, depth, queue):
        page_file = local_path(url, self.out_dir, is_page=True)
        try:
            r = session.get(url, timeout=20)
            r.raise_for_status()
        except requests.RequestException as e:
            print(f"[fail] {url} ({e})")
            return
        if "html" not in r.headers.get("Content-Type", "html"):
            save(local_path(url, self.out_dir, False), r.content)
            return

        print(f"[page] {url}  (depth {depth})")
        soup = BeautifulSoup(r.text, "html.parser")

        # asset tags
        for tag, attr in (("link", "href"), ("script", "src"), ("img", "src"),
                          ("source", "src"), ("video", "src"), ("audio", "src"),
                          ("video", "poster")):
            for el in soup.find_all(tag, attrs={attr: True}):
                ref = el[attr].strip()
                if ref.startswith(SKIP_PREFIXES) or not ref:
                    continue
                if tag == "link" and "stylesheet" not in (el.get("rel") or []) \
                        and "icon" not in " ".join(el.get("rel") or []):
                    continue
                new = self.get_asset(urljoin(url, ref), page_file)
                if new:
                    el[attr] = new
                for bad in ("integrity", "crossorigin"):
                    el.attrs.pop(bad, None)

        # srcset
        for el in soup.find_all(srcset=True):
            parts = []
            for item in el["srcset"].split(","):
                bits = item.strip().split()
                if not bits:
                    continue
                new = self.get_asset(urljoin(url, bits[0]), page_file)
                parts.append(" ".join([new or bits[0]] + bits[1:]))
            el["srcset"] = ", ".join(parts)

        # inline <style> blocks and style="" attributes
        for st in soup.find_all("style"):
            if st.string:
                st.string = self.rewrite_css(st.string, url, page_file)
        for el in soup.find_all(style=True):
            el["style"] = self.rewrite_css(el["style"], url, page_file)

        # links to other pages on the same site
        for a in soup.find_all("a", href=True):
            ref = a["href"].strip()
            if ref.startswith(SKIP_PREFIXES) or not ref:
                continue
            link = urldefrag(urljoin(url, ref))[0]
            if urlparse(link).netloc != self.host:
                continue
            if depth < self.depth:
                if link not in self.pages_seen:
                    queue.append((link, depth + 1))
                    self.pages_seen.add(link)
            # only rewrite links to pages that will actually exist locally
            if link in self.pages_seen:
                frag = urlparse(urljoin(url, ref)).fragment
                new = rel_link(local_path(link, self.out_dir, True), page_file)
                a["href"] = new + (f"#{frag}" if frag else "")

        save(page_file, str(soup).encode("utf-8"))
        time.sleep(self.delay)

    def run(self):
        queue = deque([(self.start_url, 0)])
        self.pages_seen.add(self.start_url)
        count = 0
        while queue and count < self.max_pages:
            url, depth = queue.popleft()
            self.process_page(url, depth, queue)
            count += 1
        start_file = local_path(self.start_url, self.out_dir, True)
        print(f"\nDone. {count} page(s) saved.\nOpen this file in your browser:\n  {os.path.abspath(start_file)}")


def main():
    ap = argparse.ArgumentParser(description="Download a website for offline use.")
    ap.add_argument("url", nargs="?", help="Start URL, e.g. https://www.w3schools.com/python/")
    ap.add_argument("-o", "--out", default="offline_site", help="Output folder")
    ap.add_argument("-d", "--depth", type=int, default=1,
                    help="How many link-levels to follow from the start page (0 = only that page)")
    ap.add_argument("--delay", type=float, default=1.0, help="Seconds to wait between requests")
    ap.add_argument("--max-pages", type=int, default=100, help="Safety limit on number of pages")
    args = ap.parse_args()

    url = args.url or input("Enter website URL: ").strip()
    if not url.startswith(("http://", "https://")):
        url = "https://" + url

    Downloader(url, args.out, args.depth, args.delay, args.max_pages, True).run()


if __name__ == "__main__":
    main()