# Reddit Comment Cleanup

A script to bulk delete Reddit comments older than a certain age using Playwright and Chrome DevTools Protocol, partially developed with help of LLM

## Prerequisites

- Python 3.7+
- Google Chrome installed

## Setup

1. **Create a virtual environment:**

   ```bash
   python -m venv venv
   ```

2. **Activate the virtual environment:**

   - On Linux/macOS:
     ```bash
     source venv/bin/activate
     ```
   - On Windows:
     ```bash
     .\venv\Scripts\activate
     ```

3. **Install dependencies:**

   ```bash
   pip install -r requirements.txt
   pip install playwright
   playwright install chromium
   ```

## Configuration

Open `reddit_v2.py` and update the configuration section at the top:

```python
USERNAME = "your_reddit_username"
DAYS_OLD = 7  # Delete comments older than this many days
DRY_RUN = True  # Set to False to actually delete comments
```

## Running the Script

### 1. Start Chrome in Debug Mode

You need to start Chrome with a remote debugging port enabled. Close all running instances of Chrome first.

**Linux:**
```bash
google-chrome --remote-debugging-port=9222 --user-data-dir="/tmp/chrome_dev_session"
```

**macOS:**
```bash
/Applications/Google\ Chrome.app/Contents/MacOS/Google\ Chrome --remote-debugging-port=9222 --user-data-dir="/tmp/chrome_dev_session"
```

**Windows:**
```powershell
"C:\Program Files\Google\Chrome\Application\chrome.exe" --remote-debugging-port=9222 --user-data-dir="C:\tmp\chrome_dev_session"
```

### 2. Login to Reddit

In the Chrome window that opens:
1. Go to [reddit.com](https://www.reddit.com)
2. Log in to your account.

### 3. Run the Script

With Chrome running and logged in, run the script from your terminal (make sure your venv is active):

```bash
python reddit_v2.py
```

The script will:
1. Connect to your open Chrome instance.
2. Navigate to your profile's comments.
3. Scroll through and identify comments older than `DAYS_OLD`.
4. Log them to `reddit_comments_audit.xlsx`.
5. If `DRY_RUN = False`, it will delete them one by one.

## Notes

- **Audit Log**: All processed comments are saved to `reddit_comments_audit.xlsx`.
- **Safety**: The script has built-in delays to behave like a human and avoid rate limits.
- **Stopping**: Press `Ctrl+C` in the terminal to stop the script at any time.

