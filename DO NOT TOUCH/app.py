#!/usr/bin/env python3
"""
Content Upload Validator — local web app.
Run via the launcher (start_mac.command / start_windows.bat) or:  python3 app.py
Opens a browser UI at http://127.0.0.1:8000
"""
import html, datetime, threading, webbrowser, urllib.parse, uuid
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from pathlib import Path

from validator import (check_url, load_sitemap_urls, write_xlsx,
                       AUTO_ROWS, HUMAN_ROWS, CHECK_KEYS,
                       PASS, FAIL, WARN, MANUAL, CONTENT_SELECTORS)

HOST, PORT = "127.0.0.1", 8000
DOWNLOADS = Path.home() / "Downloads"
_files = {}   # token -> filesystem path of generated xlsx

STATUS_BG = {PASS: "#c6efce", FAIL: "#ffc7ce", WARN: "#ffeb9c", MANUAL: "#f2f2f2"}

CSS = """
* { box-sizing: border-box; font-family: -apple-system, Segoe UI, Roboto, Helvetica, Arial, sans-serif; }
body { margin: 0; background: #f4f6fa; color: #1f2733; }
header { background: #1f3864; color: #fff; padding: 18px 28px; }
header h1 { margin: 0; font-size: 20px; }
header p { margin: 4px 0 0; opacity: .8; font-size: 13px; }
.wrap { max-width: 1200px; margin: 24px auto; padding: 0 20px; }
.card { background: #fff; border-radius: 10px; box-shadow: 0 1px 4px rgba(0,0,0,.08); padding: 22px; margin-bottom: 22px; }
label { display:block; font-weight:600; margin: 14px 0 6px; font-size: 14px; }
textarea, input[type=text] { width:100%; padding:10px; border:1px solid #cdd5e0; border-radius:7px; font-size:14px; }
textarea { min-height: 120px; resize: vertical; font-family: ui-monospace, Menlo, Consolas, monospace; }
.hint { color:#6b7686; font-size:12px; margin-top:4px; }
button { background:#2e5496; color:#fff; border:0; padding:12px 22px; border-radius:8px; font-size:15px; font-weight:600; cursor:pointer; margin-top:18px; }
button:hover { background:#24447c; }
table { border-collapse: collapse; width:100%; font-size:13px; }
th, td { border:1px solid #d7dde6; padding:8px 10px; vertical-align:top; text-align:left; }
th { background:#2e5496; color:#fff; position:sticky; top:0; }
td.area { font-weight:600; color:#1f3864; white-space:nowrap; }
.band td { background:#1f3864; color:#fff; font-weight:700; }
.band.human td { background:#bf8f00; }
.detail { font-size:12px; color:#333; margin-top:3px; }
.summary td { font-weight:700; }
.dl { display:inline-block; background:#538135; color:#fff; padding:10px 18px; border-radius:8px; text-decoration:none; font-weight:600; }
.legend { font-size:12px; color:#444; margin:10px 0 0; }
.legend code { background:#eef1f6; padding:1px 5px; border-radius:4px; }
#spin { display:none; margin-top:16px; color:#2e5496; font-weight:600; }
.back { color:#2e5496; text-decoration:none; font-weight:600; }
"""

FORM = """<!doctype html><html><head><meta charset="utf-8"><title>Content Upload Validator</title>
<style>{css}</style></head><body>
<header><h1>Content Upload Validator</h1><p>Paste the URLs you've uploaded — get an automated SEO QA sheet. Runs locally, no data leaves your machine.</p></header>
<div class="wrap"><div class="card">
<form method="POST" action="/run" onsubmit="document.getElementById('spin').style.display='block';">
  <label>URLs to validate (one per line)</label>
  <textarea name="urls" placeholder="https://www.example.com/blog/my-new-article&#10;https://www.example.com/blog/another-article" required></textarea>
  <label>Sitemap URL <span class="hint">(optional — enables the “URL in sitemap” check)</span></label>
  <input type="text" name="sitemap" placeholder="https://www.example.com/sitemap.xml">
  <label>Content CSS selector override <span class="hint">(optional/advanced — scopes the link check to the article body, e.g. .content-table-container)</span></label>
  <input type="text" name="selector" placeholder="leave blank to auto-detect (&lt;main&gt;/&lt;article&gt;)">
  <button type="submit">Run validation</button>
  <div id="spin">⏳ Running… checking pages, links and images. This can take 10–60s for a few URLs.</div>
</form>
{known}
</div></div></body></html>"""

RESULTS = """<!doctype html><html><head><meta charset="utf-8"><title>Validation Results</title>
<style>{css}</style></head><body>
<header><h1>Validation Results</h1><p>{ts}</p></header>
<div class="wrap">
  <div class="card">
    <a class="dl" href="/download/{token}">⬇ Download Excel (.xlsx)</a>
    <span style="margin-left:14px"><a class="back" href="/">← Run another</a></span>
    <p class="legend">{count} URL(s) checked — each column header shows its full URL (click to open).</p>
  </div>
  <div class="card" style="overflow-x:auto">{table}</div>
</div></body></html>"""


def esc(s): return html.escape(str(s), quote=True)


def render_known_selectors():
    if not CONTENT_SELECTORS:
        return ""
    rows = "".join(f"<li><code>{esc(h)}</code> → <code>{esc(s)}</code></li>" for h, s in CONTENT_SELECTORS.items())
    return f'<p class="hint" style="margin-top:18px">Known per-site content selectors (auto-applied): <ul class="hint">{rows}</ul></p>'


def cell_html(status, detail):
    bg = STATUS_BG.get(status, "#ffffff")
    return f'<td style="background:{bg}"><b>{esc(status)}</b><div class="detail">{esc(detail)}</div></td>'


def render_table(urls, results):
    ncol = 2 + len(urls)
    head_cells = ""
    for i, u in enumerate(urls):
        head_cells += (f'<th style="min-width:200px;max-width:320px" title="{esc(u)}">'
                       f'<div style="font-weight:700">{i+1}.</div>'
                       f'<div style="font-weight:400;font-size:11px;word-break:break-all;opacity:.95">'
                       f'<a href="{esc(u)}" target="_blank" style="color:#cfe0ff;text-decoration:none">{esc(u)}</a></div></th>')
    head = f"<tr><th>Area</th><th>Checklist Item</th>{head_cells}</tr>"

    body = [f'<tr class="band"><td colspan="{ncol}">✅ AUTOMATED CHECKS — machine-validated</td></tr>']
    for key, area, label in AUTO_ROWS:
        cells = "".join(cell_html(*results[u].get(key, (WARN, "n/a"))) for u in urls)
        body.append(f'<tr><td class="area">{esc(area)}</td><td>{esc(label)}</td>{cells}</tr>')

    sm = ['<tr class="summary"><td></td><td>▶ Fails / warnings</td>']
    for u in urls:
        f = sum(1 for k in CHECK_KEYS if results[u].get(k, ("", ""))[0] == FAIL)
        w = sum(1 for k in CHECK_KEYS if results[u].get(k, ("", ""))[0] == WARN)
        bg = "#ffc7ce" if f else ("#ffeb9c" if w else "#c6efce")
        sm.append(f'<td style="background:{bg}">{f} fail / {w} check</td>')
    body.append("".join(sm) + "</tr>")

    body.append(f'<tr class="band human"><td colspan="{ncol}">👤 NEXT STEPS — HUMAN CHECKS (verify manually)</td></tr>')
    for key, area, label in HUMAN_ROWS:
        cells = ""
        for u in urls:
            if key in results[u]:
                cells += f'<td style="background:#fff2cc">👤 {esc(results[u][key][1])}</td>'
            else:
                cells += '<td style="background:#fff2cc">👤 to check</td>'
        body.append(f'<tr><td class="area">{esc(area)}</td><td>{esc(label)}</td>{cells}</tr>')

    return f"<table>{head}{''.join(body)}</table>"


def run_validation(urls, sitemap, selector):
    if selector:
        for u in urls:
            host = urllib.parse.urlparse(u).netloc
            CONTENT_SELECTORS[host] = selector
    sitemap_set = load_sitemap_urls(sitemap) if sitemap else None
    results = {u: check_url(u, sitemap_set) for u in urls}
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    out = DOWNLOADS / f"Upload_Validation_{stamp}.xlsx"
    write_xlsx(urls, results, str(out))
    token = uuid.uuid4().hex[:12]
    _files[token] = out
    return results, token


class Handler(BaseHTTPRequestHandler):
    def _send(self, body, ctype="text/html; charset=utf-8", code=200, raw=False, fname=None):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        if fname:
            self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
        data = body if raw else body.encode("utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        if self.path == "/" or self.path.startswith("/?"):
            self._send(FORM.format(css=CSS, known=render_known_selectors()))
        elif self.path.startswith("/download/"):
            token = self.path.rsplit("/", 1)[-1]
            path = _files.get(token)
            if path and Path(path).exists():
                self._send(Path(path).read_bytes(),
                           ctype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           raw=True, fname=Path(path).name)
            else:
                self._send("<p>File expired. <a href='/'>Run again</a></p>", code=404)
        else:
            self._send("<p>Not found. <a href='/'>Home</a></p>", code=404)

    def do_POST(self):
        if self.path != "/run":
            self._send("<p>Not found</p>", code=404); return
        length = int(self.headers.get("Content-Length", 0))
        form = urllib.parse.parse_qs(self.rfile.read(length).decode("utf-8"))
        raw_urls = form.get("urls", [""])[0]
        sitemap = form.get("sitemap", [""])[0].strip()
        selector = form.get("selector", [""])[0].strip()
        urls = [u.strip() for u in raw_urls.splitlines() if u.strip().startswith("http")]
        if not urls:
            self._send(FORM.format(css=CSS, known=render_known_selectors())); return
        results, token = run_validation(urls, sitemap, selector)
        ts = datetime.datetime.now().strftime("%d %b %Y, %H:%M") + f"  •  {len(urls)} URL(s)  •  saved to your Downloads"
        self._send(RESULTS.format(css=CSS, ts=ts, token=token, count=len(urls), table=render_table(urls, results)))

    def log_message(self, *a):
        pass


def main():
    global PORT
    for p in range(PORT, PORT + 20):
        try:
            httpd = ThreadingHTTPServer((HOST, p), Handler); PORT = p; break
        except OSError:
            continue
    else:
        print("No free port found"); return
    url = f"http://{HOST}:{PORT}/"
    threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    print("\n  Content Upload Validator is running.")
    print(f"  → Open in your browser:  {url}")
    print("  (Keep this window open while using the app. Press Ctrl+C to stop.)\n")
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n  Stopped. You can close this window.")


if __name__ == "__main__":
    main()
