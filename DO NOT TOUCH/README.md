# Content Upload Validator

A local web app for SEO QA of uploaded pages. Paste the URLs you've published and it
runs automated checks (title, meta, H1, images, links, canonical, schema, indexability,
sitemap) and produces a colour-coded Excel sheet — saved to your **Downloads** folder.

Everything runs **on your own machine**. No data is sent anywhere, no API key, no cost.

---

## First-time setup

You need **Python 3** installed once:
- **Windows:** https://www.python.org/downloads/ → run installer → **tick "Add Python to PATH"**.
- **Mac:** https://www.python.org/downloads/ (or it's often pre-installed).

## Running it

1. **Mac:** double-click **`start_mac.command`**
   **Windows:** double-click **`start_windows.bat`**
2. The first run installs a few small libraries automatically (one minute).
3. Your browser opens at `http://127.0.0.1:8000`.
4. Paste your URLs (one per line), optionally add the sitemap URL, click **Run validation**.
5. Review the on-screen results and click **Download Excel** (also auto-saved to Downloads).

Keep the little terminal/command window open while you use it. Close it (or Ctrl+C) to stop.

> **Mac note:** the first time, macOS may block the file. Right-click `start_mac.command`
> → **Open** → **Open** to allow it.

---

## What it checks

**Automated** (machine-validated from the live page):
Title length · Meta description length · H1 + heading hierarchy · Image alt text + next-gen
format (WebP/AVIF) · In-content links (broken + malformed-anchor detection) · Canonical ·
OG tags · Schema (raw HTML) · Live/200 · noindex · robots.txt · URL in sitemap.

**Human next-steps** (flagged for a person — the tool can't judge these):
Slug vs agreed · body formatting · taxonomy/author/date · mobile preview · GSC request-indexing.

---

## Per-site link scoping (for accurate link counts)

On sites without a semantic `<main>`/`<article>`, footer/nav links can inflate the link
count. To scope the link check to the real article body, add the site's CSS selector in
**`validator.py`** under `CONTENT_SELECTORS`, e.g.:

```python
CONTENT_SELECTORS = {
    "www.stpaul.org.hk": ".content-table-container",
}
```

Or paste a selector into the "Content CSS selector override" box in the app for a one-off run.

---

## Known limitations (by design)

- **Static fetch:** JavaScript-injected content (e.g. some schema) isn't seen — the schema
  cell says so. Confirm full schema with Google's Rich Results Test when it matters.
- **Length thresholds** are English-character based; Chinese (CJK) metas/titles may flag as
  "CHECK" even when fine. (Ask the tool owner to enable CJK-aware lengths if needed.)

## Command-line use (optional)

```bash
python3 validator.py urls.txt --sitemap https://site.com/sitemap.xml --out results.xlsx
```
