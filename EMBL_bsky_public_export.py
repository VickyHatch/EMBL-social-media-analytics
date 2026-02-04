#!/usr/bin/env python3
"""
Export public Bluesky posts (no login) since 2025-01-01 to Excel.

Columns:
- link
- post_text
- likes
- shares   (reposts)
- comments (replies)
- comment_text  (concatenated reply texts)
- month_posted  (YYYY-MM)
- type (native|repost)

Usage:
  python bsky_public_export.py
"""

import requests
import pandas as pd
from datetime import datetime, timezone
import time

# -------- Configuration --------
ACCOUNT_HANDLE = "embl.org"  # public handle to export
SINCE_DATE = datetime(2025, 1, 1, tzinfo=timezone.utc)  # inclusive
OUTFILE = "EMBL_bluesky_export.xlsx"

# Collect reply texts as well (via public thread endpoint)
FETCH_REPLY_TEXTS = True
MAX_REPLIES_PER_POST = 200  # cap to keep Excel cells reasonable

# Basic polite rate limiting (public endpoint is rate-limited)
SLEEP_BETWEEN_CALLS_SEC = 0.3
# --------------------------------

BASE = "https://public.api.bsky.app/xrpc"

def _iso_to_dt(s: str) -> datetime:
    # API returns e.g. "2025-03-10T12:34:56.789Z"
    return datetime.fromisoformat(s.replace("Z", "+00:00"))

def _item_is_repost(item: dict) -> bool:
    # getAuthorFeed returns list of {"post": {...}, "reason": {...?}}
    reason = item.get("reason")
    return isinstance(reason, dict) and reason.get("$type") == "app.bsky.feed.defs#reasonRepost"

def _post_text(post: dict, is_repost: bool) -> str:
    # For reposts, you may prefer to leave empty or include original text.
    if is_repost:
        # Show original text (since 'post' is the original in author feed)
        rec = (post or {}).get("record") or {}
        return rec.get("text", "")
    else:
        rec = (post or {}).get("record") or {}
        return rec.get("text", "")

def _post_link(post: dict, handle: str) -> str:
    # Build bsky.app link from AT URI rkey
    # post["uri"] like: at://did:plc:.../app.bsky.feed.post/<rkey>
    uri = (post or {}).get("uri", "")
    rkey = uri.split("/")[-1] if "/" in uri else ""
    return f"https://bsky.app/profile/{handle}/post/{rkey}" if rkey else ""

def _get_author_feed(actor: str, cursor: str | None = None, limit: int = 100) -> dict:
    params = {"actor": actor, "limit": limit}
    if cursor:
        params["cursor"] = cursor
    # include replies to count them and export texts if desired
    params["filter"] = "posts_with_replies"
    r = requests.get(f"{BASE}/app.bsky.feed.getAuthorFeed", params=params, timeout=30)
    r.raise_for_status()
    time.sleep(SLEEP_BETWEEN_CALLS_SEC)
    return r.json()

def _gather_reply_texts(post_uri: str, max_replies: int) -> list[str]:
    """Fetch reply texts via getPostThread (public)."""
    try:
        params = {"uri": post_uri, "depth": 2, "parentHeight": 0}
        r = requests.get(f"{BASE}/app.bsky.feed.getPostThread", params=params, timeout=30)
        r.raise_for_status()
        data = r.json()
    except Exception:
        return []

    collected: list[str] = []

    # The thread is a nested structure. We only want replies (not the root post text).
    def collect_children(node):
        if not isinstance(node, dict):
            return
        post = node.get("post") or {}
        # Each child is a "threadViewPost" node under 'replies'
        for child in (post.get("replies") or []):
            rec = ((child.get("post") or {}).get("record") or {})
            txt = rec.get("text")
            if txt:
                collected.append(txt)
                if len(collected) >= max_replies:
                    return
            # Also walk one more level (breadth-ish)
            for gchild in ((child.get("post") or {}).get("replies") or []):
                grec = ((gchild.get("post") or {}).get("record") or {})
                gtxt = grec.get("text")
                if gtxt:
                    collected.append(gtxt)
                    if len(collected) >= max_replies:
                        return

    # Root node can be under key "thread" or "post" depending on shape
    root = data.get("thread") or data.get("post") or data
    collect_children(root)
    time.sleep(SLEEP_BETWEEN_CALLS_SEC)
    return collected

def export_public_feed(actor_handle: str, since_dt: datetime, outfile: str):
    rows = []
    cursor = None
    stop = False

    while True:
        feed = _get_author_feed(actor_handle, cursor=cursor, limit=100)
        items = feed.get("feed", [])
        if not items:
            break

        for item in items:
            post = item.get("post") or {}
            created = post.get("indexedAt") or (post.get("record") or {}).get("createdAt")
            if not created:
                continue
            dt = _iso_to_dt(created)

            # If this post is older than SINCE_DATE, we can stop AFTER finishing page
            if dt < since_dt:
                stop = True
                continue

            is_repost = _item_is_repost(item)
            likes = int(post.get("likeCount") or 0)
            shares = int(post.get("repostCount") or 0)
            comments = int(post.get("replyCount") or 0)
            link = _post_link(post, actor_handle)
            text = _post_text(post, is_repost)

            comment_texts = []
            if FETCH_REPLY_TEXTS and comments > 0 and post.get("uri"):
                comment_texts = _gather_reply_texts(post["uri"], MAX_REPLIES_PER_POST)

            rows.append({
                "link": link,
                "post_text": text,
                "likes": likes,
                "shares": shares,
                "comments": comments,
                "comment_text": " || ".join(comment_texts),
                "month_posted": dt.strftime("%Y-%m"),
                "type": "repost" if is_repost else "native",
                "posted_at": dt.isoformat(),
            })

        cursor = feed.get("cursor")
        if stop or not cursor:
            break

    # Sort newest->oldest just in case
    rows.sort(key=lambda r: r["posted_at"], reverse=True)

    df = pd.DataFrame(rows, columns=[
        "link", "post_text", "likes", "shares", "comments", "comment_text", "month_posted", "type", "posted_at"
    ])
    # Keep 'posted_at' for reference but also write with desired columns first
    with pd.ExcelWriter(outfile, engine="openpyxl") as xl:
        df.to_excel(xl, index=False, sheet_name="bluesky")

    print(f"Wrote {len(rows)} rows to {outfile}")

if __name__ == "__main__":
    export_public_feed(ACCOUNT_HANDLE, SINCE_DATE, OUTFILE)
