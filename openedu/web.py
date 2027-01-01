"""Small, dependency-light local web interface. Run with python -m openedu.web."""
import argparse
from email.parser import BytesParser
from email.policy import default
from html import escape
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import secrets
from urllib.parse import urlsplit
from . import __version__
from .core import MAX_FILE, read_xlsx, compare, aggregate, workbook, comparison_report, demo

STYLE = """
*{box-sizing:border-box}body{margin:0;background:#f2f5f4;color:#172d32;font:16px/1.5 system-ui,sans-serif}
header{background:#123d43;color:white;padding:25px max(5vw,20px)}
.brand{font-size:21px;font-weight:750;letter-spacing:-.4px}header small{color:#bbd8d6;margin-left:12px}
main{max-width:1120px;margin:auto;padding:35px 20px 60px}h1{font-size:clamp(28px,4vw,42px);line-height:1.13;letter-spacing:-1px;margin:0 0 12px}
h2{font-size:23px;margin:0 0 10px}p{margin:0 0 16px}.muted{color:#526a6e}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,380px),1fr));gap:20px;margin-top:24px}
.panel{background:white;border:1px solid #d6e0de;border-radius:15px;padding:24px;min-width:0}
label{display:block;font-weight:650;margin:14px 0 5px}input:not([type=hidden]){display:block;width:100%;padding:10px;border:1px solid #98afad;border-radius:8px;font:inherit;color:inherit;background:white}
button,.button{background:#12636c;color:white;border:1px solid #12636c;border-radius:8px;padding:10px 15px;font:inherit;font-weight:650;cursor:pointer;text-decoration:none;display:inline-block}
.secondary{background:white;color:#12636c}.actions{display:flex;flex-wrap:wrap;gap:8px;margin-top:20px}
a{color:#12636c}button:focus-visible,a:focus-visible,input:focus-visible{outline:3px solid #e6a324;outline-offset:3px}
.metrics{display:grid;grid-template-columns:repeat(auto-fit,minmax(120px,1fr));gap:12px;margin:20px 0}
.metric{padding:18px;border:1px solid #d6e0de;border-radius:12px;background:#fff}.metric strong{display:block;font-size:30px}
.table{overflow:auto;margin:12px 0 24px}table{border-collapse:collapse;width:100%;background:white}th,td{text-align:left;padding:10px 13px;border-bottom:1px solid #d6e0de;white-space:pre-wrap;overflow-wrap:anywhere;max-width:350px}th{background:#dcebea}
.notice{background:#fff7e2;border:1px solid #e3cb91;padding:15px;border-radius:10px;margin:16px 0}
footer{color:#526a6e;margin-top:30px;font-size:13px}
"""


def page(content):
    return f"""<!doctype html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>OpenEdu Toolkit</title><style>{STYLE}</style></head><body>
<header><span class="brand">OpenEdu Toolkit</span><small>v{__version__}</small></header>
<main>{content}<footer>OpenEdu Toolkit · MIT License · Local processing, no cloud services</footer></main></body></html>"""


def esc(value):
    return escape("" if value is None else str(value))


def table(headers, rows, limit=100):
    head = "".join(f"<th scope='col'>{esc(c)}</th>" for c in headers)
    body = "".join("<tr>" + "".join(f"<td>{esc(v)}</td>" for v in row) + "</tr>" for row in rows[:limit])
    note = f"<p class='muted'>Showing {limit} of {len(rows)} rows. Export for the complete result.</p>" if len(rows) > limit else ""
    return f"<div class='table'><table><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table></div>{note}"


def home(token):
    hidden = f"<input type='hidden' name='token' value='{token}'>"
    return page(f"""
<h1>Reconcile spreadsheets.<br>Report with confidence.</h1>
<p class="muted">Compare school records, group statistics and export Excel reports on your own computer.</p>
<div class="panel"><h2>Try sample data</h2><p>Four fictional schools in two staffing snapshots. No names or personal information.</p>
<div class="actions"><a class="button secondary" href="/demo/before.xlsx">Before.xlsx</a>
<a class="button secondary" href="/demo/after.xlsx">After.xlsx</a>
<form method="post" action="/demo">{hidden}<button>Run sample comparison</button></form></div></div>
<div class="grid">
<section class="panel"><h2>Compare workbooks</h2><p class="muted">Detect added, removed and modified records using a unique identifier.</p>
<form method="post" action="/compare" enctype="multipart/form-data">{hidden}
<label for="before">Before workbook (.xlsx)</label><input id="before" name="before" type="file" accept=".xlsx" required>
<label for="after">After workbook (.xlsx)</label><input id="after" name="after" type="file" accept=".xlsx" required>
<label for="b-sheet">Before worksheet (optional)</label><input id="b-sheet" name="before_sheet" placeholder="First worksheet">
<label for="a-sheet">After worksheet (optional)</label><input id="a-sheet" name="after_sheet" placeholder="First worksheet">
<label for="key">Unique key column</label><input id="key" name="key" value="School ID" required>
<div class="actions"><button name="output" value="preview">Preview comparison</button><button class="secondary" name="output" value="xlsx">Export report</button></div>
</form></section>
<section class="panel"><h2>Group statistics</h2><p class="muted">Count records by district or another category and optionally sum a numeric field.</p>
<form method="post" action="/group" enctype="multipart/form-data">{hidden}
<label for="data">Workbook (.xlsx)</label><input id="data" name="data" type="file" accept=".xlsx" required>
<label for="sheet">Worksheet (optional)</label><input id="sheet" name="sheet" placeholder="First worksheet">
<label for="group">Group column</label><input id="group" name="group" value="District" required>
<label for="metric">Numeric column (optional)</label><input id="metric" name="metric" value="Staff FTE">
<div class="actions"><button name="output" value="preview">Preview statistics</button><button class="secondary" name="output" value="xlsx">Export report</button></div>
</form></section></div>
<p class="muted" style="margin-top:20px">Use a header row and up to 10,000 rows, 60 columns and 8 MB per workbook. Column names are case-sensitive. Formula cells use Excel's cached values.</p>""")


def comparison_page(result):
    metrics = "".join(f"<div class='metric'><span>{esc(k.title())}</span><strong>{v}</strong></div>" for k, v in result["counts"].items())
    notes = []
    for side in ("before_only", "after_only"):
        if result[side]:
            notes.append(f"{side.replace('_',' ').title()}: {', '.join(result[side])}")
    warning = f"<div class='notice'>{esc('; '.join(notes))}. Only shared columns were compared.</div>" if notes else ""
    return page(f"<a href='/'>← Back to tools</a><h1>Comparison results</h1>{metrics}{warning}"
                f"<h2>Changed cells</h2>{table(['Key','Column','Before','After'], result['changes'])}"
                f"<h2>Record status</h2>{table(['Key','Status'], result['records'])}"
                "<p>Return to the tool and choose Export report to save the complete workbook.</p>")


class Handler(BaseHTTPRequestHandler):
    server_version = "OpenEdu"
    def log_message(self, fmt, *args):
        # Do not log request content or paths.
        pass

    def send(self, body, content_type="text/html; charset=utf-8", status=200, filename=None):
        data = body.encode() if isinstance(body, str) else body
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Content-Security-Policy", "default-src 'none'; style-src 'unsafe-inline'; form-action 'self'; frame-ancestors 'none'; base-uri 'none'")
        if filename:
            self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
        self.end_headers()
        self.wfile.write(data)

    def download(self, data, filename):
        self.send(data, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", filename=filename)

    def valid_host(self):
        return self.headers.get("Host") in {
            f"127.0.0.1:{self.server.server_port}", f"localhost:{self.server.server_port}"
        }

    def do_GET(self):
        if not self.valid_host():
            return self.send("Invalid host", "text/plain", 403)
        path = urlsplit(self.path).path
        if path == "/":
            self.send(home(self.server.token))
        elif path in ("/demo/before.xlsx", "/demo/after.xlsx"):
            self.download(demo()[int("after" in path)], path.rsplit("/", 1)[-1])
        else:
            self.send("Not found", "text/plain", 404)

    def form(self):
        try:
            length = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            raise ValueError("Invalid request length.") from None
        if not 0 < length <= MAX_FILE * 2 + 65536:
            raise ValueError("Request is empty or too large.")
        typ = self.headers.get("Content-Type", "")
        raw = self.rfile.read(length)
        if typ.startswith("application/x-www-form-urlencoded"):
            from urllib.parse import parse_qs
            return {k: v[0] for k, v in parse_qs(raw.decode()).items()}
        if not typ.startswith("multipart/form-data"):
            raise ValueError("Invalid form encoding.")
        parsed = BytesParser(policy=default).parsebytes(b"Content-Type: " + typ.encode() + b"\r\n\r\n" + raw)
        fields = {}
        for part in parsed.iter_parts():
            name = part.get_param("name", header="content-disposition")
            if not name or name in fields:
                raise ValueError("Invalid or repeated form field.")
            payload = part.get_payload(decode=True) or b""
            fields[name] = payload if part.get_filename() is not None else payload.decode("utf-8")
        return fields

    def do_POST(self):
        if not self.valid_host():
            return self.send("Invalid host", "text/plain", 403)
        try:
            f = self.form()
            if f.get("token") != self.server.token:
                return self.send("Invalid form token. Reload the page.", "text/plain", 403)
            def load(name, sheet):
                data = f.get(name)
                if not isinstance(data, bytes):
                    raise ValueError("Select an XLSX workbook.")
                return read_xlsx(data, f.get(sheet, "").strip())
            if self.path == "/demo":
                before, after = map(read_xlsx, demo())
                self.send(comparison_page(compare(before, after, "School ID")))
            elif self.path == "/compare":
                before, after = load("before", "before_sheet"), load("after", "after_sheet")
                key = f.get("key", "").strip()
                result = compare(before, after, key)
                if f.get("output") == "xlsx":
                    self.download(comparison_report(before, after, key, result), "comparison-report.xlsx")
                else:
                    self.send(comparison_page(result))
            elif self.path == "/group":
                data = load("data", "sheet")
                headers, rows, totals = aggregate(data, f.get("group", "").strip(), f.get("metric", "").strip())
                if f.get("output") == "xlsx":
                    self.download(workbook([("Groups", headers, rows), ("Totals", headers, [totals])]), "statistics-report.xlsx")
                else:
                    self.send(page(f"<a href='/'>← Back to tools</a><h1>Grouped statistics</h1>"
                                   f"<h2>Grand total</h2>{table(headers,[totals])}<h2>Groups</h2>{table(headers,rows)}"))
            else:
                self.send("Not found", "text/plain", 404)
        except (ValueError, TypeError, AttributeError, UnicodeError) as exc:
            self.send(page(f"<a href='/'>← Back to tools</a><h1>Check your input</h1><p class='notice'>{esc(exc)}</p>"), status=400)


def make_server(port=8765):
    server = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    server.token = secrets.token_urlsafe(32)
    return server


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--port", type=int, default=8765)
    args = parser.parse_args()
    with make_server(args.port) as server:
        print(f"OpenEdu Toolkit: http://127.0.0.1:{server.server_port}", flush=True)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass


if __name__ == "__main__":
    main()
