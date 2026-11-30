"""IEEE Manuscript Compliance Checker - local web app.
Runs only on this computer (127.0.0.1). Never connects to the internet."""
import os, sys, json, uuid, threading, tempfile, webbrowser, traceback
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from email.parser import BytesParser
from email.policy import default
import checker, report

PORT = int(os.environ.get("PORT", "8765"))
OLLAMA = os.environ.get("OLLAMA_URL", "http://localhost:11434")
JOBS = {}
MAX_UPLOAD = 60 * 1024 * 1024
E = report.E

PAGE = """<!doctype html><html lang=en><head><meta charset=utf-8><meta name=viewport content="width=device-width,initial-scale=1"><title>Manuscript Compliance Checker</title><style>%s
label{display:block;font-weight:600;margin:16px 0 4px}input[type=file],select,input[type=number]{width:100%%;padding:10px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--ink);font:inherit}
.go{margin-top:20px;background:var(--info);color:#fff;border:0;padding:12px 22px;font-weight:600}.priv{margin-top:18px}.small{font-size:.88rem;color:var(--mut)}
</style></head><body><main>
<h1>Manuscript Compliance Checker</h1><p class=sub>Check your paper against IEEE conference format before you submit.</p>
<div class=scope><b>Private by design.</b> This page runs on your own computer. Your paper is read here and is never uploaded or sent to anyone &mdash; the program is blocked from connecting to the internet. It checks format, figures, tables, citations and references only; it does not judge your research.</div>
<form method=post action=/start enctype=multipart/form-data class=card>
<label>Your paper (.pdf or .docx)</label><input type=file name=paper accept=".pdf,.docx" required>
<label>Page limit (optional)</label><input type=number name=maxpages min=1 max=40 placeholder="e.g. 6">
<label>Local AI model for the reference-topic check</label>
<select name=model>%s</select>
<p class=small>%s</p>
<button class="btn go" type=submit>Check my paper</button></form>
</main></body></html>"""

JOBPAGE = """<!doctype html><html lang=en><head><meta charset=utf-8><meta name=viewport content="width=device-width,initial-scale=1"><title>Checking&hellip;</title><style>%s</style></head><body><main>
<h1>Checking your paper&hellip;</h1><p class=sub id=msg>Reading the file</p>
<div class=card><div style="height:10px;background:var(--line);border-radius:6px;overflow:hidden"><div id=bar style="height:100%%;width:5%%;background:var(--info);transition:width .4s"></div></div></div>
<p class=small>Everything happens on this computer.</p></main>
<script>
async function poll(){try{const r=await fetch('/status/%s');const j=await r.json();
if(j.state=='done'){document.open();document.write(await (await fetch('/result/%s')).text());document.close();return}
if(j.state=='error'){document.getElementById('msg').textContent='Sorry: '+j.error;document.getElementById('bar').style.background='#b3261e';return}
document.getElementById('msg').textContent=j.msg;document.getElementById('bar').style.width=Math.max(5,j.pct)+'%%'}catch(e){}
setTimeout(poll,800)}poll()</script></body></html>"""

def model_options():
    try:
        ms = checker.ollama_models(OLLAMA)
    except Exception:
        ms = []
    if ms:
        opts = "<option value=''>No model (basic word-overlap hint only)</option>" + "".join("<option value='%s'%s>%s</option>" % (E(m), " selected" if i == 0 else "", E(m)) for i, m in enumerate(ms))
        note = "Found %d model(s) running on this computer through Ollama. The model only sees your title, abstract and one reference at a time, and only on this machine." % len(ms)
    else:
        opts = "<option value=''>No local model found</option>"
        note = "No local model detected. All format checks still work. For a smarter reference-topic check, install Ollama (ollama.com), run <code>ollama pull mistral</code> or <code>ollama pull llama3.1</code>, then reload this page."
    return opts, note

def run_job(jid, path, opt):
    job = JOBS[jid]
    def prog(i, n): job.update(msg="Checking reference %d of %d with the local model" % (i, n), pct=30 + int(65 * i / max(n, 1)))
    try:
        job.update(msg="Reading and checking the paper", pct=10)
        r = checker.check(path, opt, prog)
        job.update(state="done", html=report.render(r), pct=100)
    except Exception as e:
        traceback.print_exc()
        job.update(state="error", error=str(e) or type(e).__name__)
    finally:
        try: os.remove(path)
        except OSError: pass

class H(BaseHTTPRequestHandler):
    def log_message(self, *a): pass
    def send(self, body, ctype="text/html; charset=utf-8", code=200):
        b = body.encode() if isinstance(body, str) else body
        self.send_response(code); self.send_header("Content-Type", ctype); self.send_header("Content-Length", str(len(b)))
        self.send_header("Cache-Control", "no-store"); self.end_headers(); self.wfile.write(b)
    def do_GET(self):
        p = self.path.split("?")[0]
        if p == "/":
            opts, note = model_options(); self.send(PAGE % (report.CSS, opts, note))
        elif p.startswith("/status/"):
            j = JOBS.get(p[8:]); self.send(json.dumps({k: j.get(k) for k in ("state", "msg", "pct", "error")}) if j else "{}", "application/json")
        elif p.startswith("/result/"):
            j = JOBS.get(p[8:]); self.send(j["html"] if j and j.get("html") else "Not ready", code=200 if j else 404)
        else: self.send("Not found", code=404)
    def do_POST(self):
        if self.path != "/start": return self.send("Not found", code=404)
        n = int(self.headers.get("Content-Length", 0))
        if n > MAX_UPLOAD: return self.send("File too large", code=413)
        raw = self.rfile.read(n)
        msg = BytesParser(policy=default).parsebytes(b"Content-Type: " + self.headers["Content-Type"].encode() + b"\r\n\r\n" + raw)
        fields = {}; data = None; fname = ""
        for part in msg.iter_parts():
            name = part.get_param("name", header="content-disposition")
            if name == "paper": data = part.get_payload(decode=True); fname = part.get_filename() or "paper"
            else: fields[name] = (part.get_payload(decode=True) or b"").decode("utf-8", "ignore").strip()
        ext = os.path.splitext(fname)[1].lower()
        if not data or ext not in (".pdf", ".docx"): return self.send("Please choose a .pdf or .docx file. <a href=/>Back</a>", code=400)
        fd, path = tempfile.mkstemp(suffix=ext); os.write(fd, data); os.close(fd)
        opt = dict(ollama=OLLAMA)
        if fields.get("model"): opt["model"] = fields["model"]
        if fields.get("maxpages", "").isdigit(): opt["max_pages"] = int(fields["maxpages"])
        jid = uuid.uuid4().hex[:12]; JOBS[jid] = dict(state="running", msg="Starting", pct=3)
        threading.Thread(target=run_job, args=(jid, path, dict(opt, name=fname)), daemon=True).start()
        self.send(JOBPAGE % (report.CSS, jid, jid))

def main():
    checker.lock_network()
    srv = ThreadingHTTPServer(("127.0.0.1", PORT), H)
    url = "http://127.0.0.1:%d/" % PORT
    print("Manuscript Compliance Checker is running at", url)
    print("Everything stays on this computer. Press Ctrl+C to stop.")
    if "--no-browser" not in sys.argv:
        try: webbrowser.open(url)
        except Exception: pass
    try: srv.serve_forever()
    except KeyboardInterrupt: print("\nStopped.")
if __name__ == "__main__": main()
