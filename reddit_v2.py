"""
Reddit Comment Deletion Script v2
- Deletes directly from profile comments page (no permalink navigation)
- Uses shadow DOM interaction for shreddit-overflow-menu
"""
from playwright.sync_api import sync_playwright
from datetime import datetime, timezone, timedelta
from openpyxl import Workbook, load_workbook
from pathlib import Path
import time
import random
import traceback
import sys

sys.stdout.reconfigure(line_buffering=True)

# =============================
# CONFIG
# =============================
USERNAME = ""
DAYS_OLD = 7

DRY_RUN = False   # True = preview only, False = delete

EXCEL_FILE = "reddit_comments_audit.xlsx"
SHEET_NAME = "Comments"

HUMAN_SLEEP_DELETE = (3, 8)
HUMAN_SLEEP_DRYRUN = (2, 4)

RESTART_BACKOFF = 30  # seconds before restarting after failure

REFRESH_AFTER_DELETES = 30 # Refresh the comments page after this many deletes

CUTOFF = datetime.now(timezone.utc) - timedelta(days=DAYS_OLD)

# =============================
# HELPERS
# =============================
def human_ts(dt: datetime) -> str:
    return dt.astimezone(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")

def log_comment(mode, created, subreddit, body, permalink):
    print("=" * 80)
    print(f"[{mode}] {human_ts(created)} | r/{subreddit}")
    print(f"Permalink: {permalink}")
    print("Comment:")
    print(body[:500] + "..." if len(body) > 500 else body)
    print("=" * 80)


def delete_comment_direct(page, article_index: int) -> dict:
    """
    Delete a comment directly from the profile page by article index.
    1. Scroll the article into view
    2. Open overflow menu (in shadow DOM)
    3. Click Delete option
    4. Confirm deletion
    """
    # Step 1: Scroll and open overflow menu
    result = page.evaluate(f"""
        (articleIdx) => {{
            const articles = document.querySelectorAll('article');
            const article = articles[articleIdx];
            if (!article) return {{ success: false, error: 'Article not found' }};
            
            // Scroll into view
            article.scrollIntoView({{ behavior: 'instant', block: 'center' }});
            
            // Find overflow menu
            const overflowMenu = article.querySelector('shreddit-overflow-menu');
            if (!overflowMenu) return {{ success: false, error: 'No overflow menu' }};
            
            const shadowRoot = overflowMenu.shadowRoot;
            if (!shadowRoot) return {{ success: false, error: 'No shadow root' }};
            
            const button = shadowRoot.querySelector('button');
            if (!button) return {{ success: false, error: 'No button in shadow' }};
            
            // Trigger hover state and click
            article.dispatchEvent(new MouseEvent('mouseenter', {{ bubbles: true }}));
            button.click();
            
            return {{ success: true, step: 'menu_opened' }};
        }}
    """, article_index)
    
    if not result.get('success'):
        return result
    
    time.sleep(0.5)
    
    # Step 2: Click delete option
    result = page.evaluate(f"""
        (articleIdx) => {{
            const articles = document.querySelectorAll('article');
            const article = articles[articleIdx];
            if (!article) return {{ success: false, error: 'Article not found' }};
            
            const overflowMenu = article.querySelector('shreddit-overflow-menu');
            if (!overflowMenu) return {{ success: false, error: 'No overflow menu' }};
            
            const shadowRoot = overflowMenu.shadowRoot;
            if (!shadowRoot) return {{ success: false, error: 'No shadow root' }};
            
            const deleteLi = shadowRoot.querySelector('li.delete-comment-menu-button');
            if (!deleteLi) return {{ success: false, error: 'Delete option not found' }};
            
            const clickableDiv = deleteLi.querySelector('div');
            if (clickableDiv) {{
                clickableDiv.click();
                return {{ success: true, step: 'delete_clicked' }};
            }}
            
            deleteLi.click();
            return {{ success: true, step: 'delete_clicked' }};
        }}
    """, article_index)
    
    if not result.get('success'):
        return result
    
    time.sleep(0.5)
    
    # Step 3: Confirm deletion (modal button)
    try:
        # Wait for modal to appear and click confirm
        confirm_btn = page.locator("button").filter(has_text="Delete").last
        confirm_btn.wait_for(state="visible", timeout=3000)
        confirm_btn.click()
        time.sleep(0.5)
        return {"success": True, "step": "deleted"}
    except Exception as e:
        return {"success": False, "error": f"Confirm failed: {e}"}


def get_old_comments_from_page(page, cutoff_timestamp_ms: int) -> list:
    """Get list of old comments from the currently visible profile page."""
    return page.evaluate(f"""
        (cutoffTime) => {{
            const articles = document.querySelectorAll('article');
            const results = [];
            
            for (let i = 0; i < articles.length; i++) {{
                const article = articles[i];
                
                const timeEl = article.querySelector('time');
                if (!timeEl) continue;
                
                const datetime = timeEl.getAttribute('datetime');
                if (!datetime) continue;
                
                const timestamp = new Date(datetime).getTime();
                if (timestamp >= cutoffTime) continue;  // Skip recent comments
                
                const permalinkEl = article.querySelector('a[href*="/comments/"][href*="/comment/"]');
                if (!permalinkEl) continue;
                
                const permalink = permalinkEl.getAttribute('href');
                
                // Get subreddit
                const subredditEl = article.querySelector('a[href^="/r/"]');
                const subreddit = subredditEl?.textContent?.replace('r/', '') || 'unknown';
                
                // Get comment body
                const bodyEl = article.querySelector('div[id*="post-rtjson-content"]');
                const body = bodyEl?.textContent?.trim() || article.textContent?.slice(0, 200);
                
                results.push({{
                    index: i,
                    datetime,
                    permalink,
                    subreddit,
                    body
                }});
            }}
            
            return results;
        }}
    """, cutoff_timestamp_ms)


# =============================
# EXCEL SETUP (ONCE)
# =============================
if Path(EXCEL_FILE).exists():
    wb = load_workbook(EXCEL_FILE)
    ws = wb[SHEET_NAME]
else:
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_NAME
    ws.append([
        "Mode",
        "Comment",
        "Subreddit",
        "Timestamp (UTC)",
        "Permalink"
    ])
    wb.save(EXCEL_FILE)

# =============================
# MAIN LOOP (AUTO-RESTART)
# =============================
while True:
    try:
        print("\nStarting Reddit cleanup process...")
        print(f"Cutoff date: {human_ts(CUTOFF)}")
        print(f"Mode: {'DRY RUN' if DRY_RUN else 'LIVE DELETE'}")

        with sync_playwright() as p:
            print("Connecting to Chrome via CDP…")
            browser = p.chromium.connect_over_cdp(
                "http://localhost:9222",
                timeout=15000
            )

            context = browser.contexts[0]
            page = context.pages[0] if context.pages else context.new_page()

            # Only navigate if not already on the comments page
            current_url = page.url
            target_url = f"https://www.reddit.com/user/{USERNAME}/comments"
            if not current_url.startswith(target_url):
                print("Navigating to profile comments page...")
                page.goto(target_url, timeout=60000)
            else:
                print(f"Already on profile page: {current_url}")
            
            print("Waiting for comments to render…")
            page.wait_for_selector("article", timeout=60000)
            time.sleep(2)
            
            # Scroll down aggressively to load old comments
            print("Scrolling to load older comments...")
            for i in range(20):
                page.mouse.wheel(0, 5000)
                time.sleep(1)
                article_count = len(page.locator("article").all())
                print(f"  Scroll {i+1}/20: {article_count} articles loaded")
            time.sleep(2)

            seen_permalinks = set()
            deleted_count = 0
            deletes_since_refresh = 0
            consecutive_empty = 0
            
            cutoff_ts_ms = int(CUTOFF.timestamp() * 1000)
            
            while True:
                # Get old comments from current view
                old_comments = get_old_comments_from_page(page, cutoff_ts_ms)
                
                # Filter out already seen
                new_comments = [c for c in old_comments if c['permalink'] not in seen_permalinks]
                
                print(f"\nFound {len(old_comments)} old comments, {len(new_comments)} new")
                
                if len(new_comments) == 0:
                    consecutive_empty += 1
                    if consecutive_empty > 30:
                        # Did a lot of scrolling with no results - refresh and try again
                        print(f"\n🔄 No comments found after {consecutive_empty} scrolls, refreshing page...")
                        page.goto(
                            f"https://www.reddit.com/user/{USERNAME}/comments",
                            timeout=60000
                        )
                        page.wait_for_selector("article", timeout=60000)
                        time.sleep(2)
                        
                        # Scroll down to load old comments
                        print("Scrolling to load older comments...")
                        for i in range(20):
                            page.mouse.wheel(0, 5000)
                            time.sleep(1)
                        
                        consecutive_empty = 0
                        seen_permalinks.clear()
                        continue
                    
                    # Scroll to load more
                    print(f"Scrolling to load more... (attempt {consecutive_empty}/30)")
                    page.mouse.wheel(0, 5000)
                    time.sleep(3)
                    continue
                
                consecutive_empty = 0
                
                # Process the first old comment (delete changes indices, so process one at a time)
                comment = new_comments[0]
                permalink = comment['permalink']
                seen_permalinks.add(permalink)
                
                full_permalink = f"https://www.reddit.com{permalink}"
                created = datetime.fromisoformat(
                    comment['datetime'].replace("Z", "+00:00")
                )
                subreddit = comment['subreddit']
                body = comment['body']
                article_idx = comment['index']
                
                mode = "DRY_RUN" if DRY_RUN else "DELETED"
                
                # Log to Excel
                ws.append([
                    mode,
                    body[:1000] if body else "",
                    subreddit,
                    human_ts(created),
                    full_permalink
                ])
                wb.save(EXCEL_FILE)
                
                # Console log
                log_comment(mode, created, subreddit, body or "", full_permalink)
                
                if DRY_RUN:
                    time.sleep(random.uniform(*HUMAN_SLEEP_DRYRUN))
                    continue
                
                # ========== ACTUAL DELETE FLOW ==========
                result = delete_comment_direct(page, article_idx)
                
                if result.get('success'):
                    deleted_count += 1
                    deletes_since_refresh += 1
                    print(f"  ✓ Deleted successfully ({deletes_since_refresh}/{REFRESH_AFTER_DELETES} until refresh)")
                else:
                    print(f"  ✗ Failed: {result.get('error')} (no refresh counter increment)")
                
                time.sleep(random.uniform(*HUMAN_SLEEP_DELETE))
                
                # Refresh page after N successful deletes to keep DOM fresh
                if deletes_since_refresh >= REFRESH_AFTER_DELETES:
                    print(f"\n🔄 Refreshing page after {deletes_since_refresh} successful deletes...")
                    page.goto(
                        f"https://www.reddit.com/user/{USERNAME}/comments",
                        timeout=60000
                    )
                    page.wait_for_selector("article", timeout=60000)
                    time.sleep(2)
                    
                    # Scroll down to load old comments again
                    print("Scrolling to reload older comments...")
                    for i in range(20):
                        page.mouse.wheel(0, 5000)
                        time.sleep(1)
                    
                    deletes_since_refresh = 0
                    seen_permalinks.clear()  # Clear seen to re-scan fresh page
                    consecutive_empty = 0  # Reset empty counter
                
                print(f"\nTotal deleted so far: {deleted_count}")

    except Exception as fatal:
        print("\nFATAL ERROR — restarting process")
        print(traceback.format_exc())
        print(f"Retrying in {RESTART_BACKOFF} seconds...")
        time.sleep(RESTART_BACKOFF)
        continue
