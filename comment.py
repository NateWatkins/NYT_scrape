#!/usr/bin/env python3
"""
NYT Comment HTML Parser
-----------------------
Paste your copied comment HTML into a file called 'comments.html'
in the same directory as this script, then run:

    python parse_nyt_comments.py

Or pass a filename directly:

    python parse_nyt_comments.py mycomments.html

Requires: pip install beautifulsoup4
"""

import sys
from bs4 import BeautifulSoup


def extract_nyt_comments(html: str) -> list:
    """
    Parse NYT comment HTML and return a list of comment dicts:
      - position   (order in feed)
      - name       (commenter display name)
      - location   (commenter location if shown)
      - date       (comment date string)
      - content    (comment body text)
      - is_reply   (True if this is a reply to another comment)
      - replies    (list of reply dicts with same fields)
    """
    soup = BeautifulSoup(html, "html.parser")
    comments = []

    # Top-level comment containers
    top_level = soup.find_all("div", attrs={"data-testid": "comment-container"})

    for container in top_level:
        comment = parse_comment_container(container, is_reply=False)
        if not comment:
            continue

        # Find replies inside this comment
        reply_containers = container.find_all(
            "div", attrs={"data-testid": "reply-comment-container"}
        )
        for reply_el in reply_containers:
            reply = parse_comment_container(reply_el, is_reply=True)
            if reply:
                comment["replies"].append(reply)

        comments.append(comment)

    return comments


def parse_comment_container(container, is_reply: bool) -> dict:
    """Extract fields from a single comment or reply container."""
    # Name — inside css-xrhnuy span
    name_el = container.find(class_="css-xrhnuy")
    name = name_el.get_text(strip=True) if name_el else "Unknown"

    # Date — from the aria-label on the hidden <a> tag
    # e.g. aria-label="alan commented December 24, 2025"
    label_el = container.find("a", class_="css-1dv1kvn")
    date = ""
    if label_el:
        aria = label_el.get("aria-label", "")
        if " commented " in aria:
            date = aria.split(" commented ")[-1].strip()

    # Location — inside user-header-subtitle, before the date link
    location = ""
    subtitle = container.find(attrs={"data-testid": "user-header-subtitle"})
    if subtitle:
        # Location is in the first <span> inside subtitle
        spans = subtitle.find_all("span", recursive=False)
        if spans:
            loc_text = spans[0].get_text(strip=True).rstrip("·").strip()
            if loc_text:
                location = loc_text

    # Content — the paragraph with the comment text
    content_el = container.find("p", class_="css-l9b0xo")
    content = content_el.get_text(strip=True) if content_el else ""

    if not content:
        return None

    return {
        "name": name,
        "location": location,
        "date": date,
        "content": content,
        "is_reply": is_reply,
        "replies": [],
    }


def print_comments(comments: list):
    """Pretty-print all comments and their replies to the terminal."""
    divider = "─" * 60
    thin = "·" * 60

    total = sum(1 + len(c["replies"]) for c in comments)

    print()
    print(divider)
    print(f"  {len(comments)} top-level comments  |  {total} total (including replies)")
    print(divider)

    for i, comment in enumerate(comments, start=1):
        print()
        # Header
        loc = f" · {comment['location']}" if comment["location"] else ""
        print(f"[{i}] {comment['name']}{loc}  —  {comment['date']}")
        print()
        print(comment["content"])

        # Replies
        if comment["replies"]:
            for reply in comment["replies"]:
                print()
                loc = f" · {reply['location']}" if reply["location"] else ""
                print(f"    ↳ {reply['name']}{loc}  —  {reply['date']}")
                print(f"    {reply['content']}")

        print()
        print(thin)

    print()
    print(divider)
    print(f"  Done. {len(comments)} comments parsed.")
    print(divider)
    print()


def main():
    if len(sys.argv) > 1:
        filepath = sys.argv[1]
    else:
        filepath = "comments.html"

    try:
        with open(filepath, "r", encoding="utf-8") as f:
            html = f.read()
    except FileNotFoundError:
        print(f"\nError: Could not find '{filepath}'.")
        print("Save your copied comment HTML as 'comments.html' in the same folder,")
        print("or pass the filename as an argument:  python parse_nyt_comments.py myfile.html\n")
        sys.exit(1)

    comments = extract_nyt_comments(html)

    if not comments:
        print("\n[No comments found — make sure you copied the rendered comment panel HTML]\n")
        sys.exit(1)

    print_comments(comments)


if __name__ == "__main__":
    main()