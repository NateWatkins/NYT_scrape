#!/usr/bin/env python3
"""
NYT Article HTML Parser
-----------------------
Paste your article HTML into a file called 'article.html' in the same
directory as this script, then run:

    python parse_nyt.py

Or pipe HTML directly:

    python parse_nyt.py article.html

Requires: pip install beautifulsoup4
"""

import sys
from bs4 import BeautifulSoup


def extract_nyt_article(html: str) -> dict:
    """
    Parse NYT article HTML and return a dict with:
      - title
      - date
      - authors
      - body (list of paragraph strings)
    """
    soup = BeautifulSoup(html, "html.parser")

    # --- Title ---
    title = ""
    title_tag = soup.find("h1")
    if title_tag:
        title = title_tag.get_text(strip=True)

    # --- Date ---
    date = ""
    # NYT uses <time> tags with a datetime attribute
    time_tag = soup.find("time")
    if time_tag:
        date = time_tag.get("datetime", "") or time_tag.get_text(strip=True)

    # --- Authors ---
    authors = []
    # NYT author links sit inside elements with data-testid="byline"
    byline = soup.find(attrs={"data-testid": "byline"})
    if byline:
        # Each author is typically in an <a> or <span> inside the byline
        for tag in byline.find_all(["a", "span"]):
            text = tag.get_text(strip=True)
            if text and text not in authors:
                authors.append(text)
    # Fallback: look for rel="author"
    if not authors:
        for tag in soup.find_all(rel="author"):
            text = tag.get_text(strip=True)
            if text and text not in authors:
                authors.append(text)

    # --- Article Body ---
    paragraphs = []

    # Primary target: the article body section NYT marks with data-testid
    article_body = soup.find(attrs={"data-testid": "article-body"})

    # Fallback: look for common article container tags
    if not article_body:
        for selector in [
            {"name": "article"},
            {"attrs": {"itemprop": "articleBody"}},
            {"attrs": {"class": lambda c: c and "article-body" in " ".join(c)}},
        ]:
            if "name" in selector:
                article_body = soup.find(selector["name"])
            else:
                article_body = soup.find(**selector)
            if article_body:
                break

    if article_body:
        for p in article_body.find_all("p"):
            text = p.get_text(strip=True)
            # Skip empty paragraphs and common boilerplate fragments
            if text and len(text) > 20:
                paragraphs.append(text)
    else:
        # Last resort: grab ALL <p> tags and filter aggressively
        for p in soup.find_all("p"):
            text = p.get_text(strip=True)
            if text and len(text) > 40:
                paragraphs.append(text)

    return {
        "title": title,
        "date": date,
        "authors": authors,
        "body": paragraphs,
    }


def print_article(article: dict):
    """Pretty-print the parsed article to the terminal."""
    divider = "─" * 60

    print()
    print(divider)
    if article["title"]:
        print(f"  TITLE:   {article['title']}")
    if article["date"]:
        print(f"  DATE:    {article['date']}")
    if article["authors"]:
        print(f"  AUTHORS: {', '.join(article['authors'])}")
    print(divider)
    print()

    if not article["body"]:
        print("[No article body found — check that you copied the full page HTML]")
    else:
        for i, para in enumerate(article["body"], start=1):
            print(para)
            print()  # blank line between paragraphs

    print(divider)
    print(f"  {len(article['body'])} paragraph(s) extracted.")
    print(divider)
    print()


def main():
    # Determine HTML source: file argument or default 'article.html'
    if len(sys.argv) > 1:
        filepath = sys.argv[1]
    else:
        filepath = "article.html"

    try:
        with open(filepath, "r", encoding="utf-8") as f:
            html = f.read()
    except FileNotFoundError:
        print(f"\nError: Could not find '{filepath}'.")
        print("Save your copied HTML as 'article.html' in the same folder as this script,")
        print("or pass the filename as an argument:  python parse_nyt.py myfile.html\n")
        sys.exit(1)

    article = extract_nyt_article(html)
    print_article(article)


if __name__ == "__main__":
    main()