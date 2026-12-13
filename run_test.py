"""End-to-end: upload a 20-page textless scan through the server, tick every part, wait for the result."""
import http.cookiejar
import json
import time
import urllib.request

BASE = "http://127.0.0.1:8011"
cj = http.cookiejar.CookieJar()
op = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))
op.open(BASE + "/login", data=b"user=demo&password=demo")

raw = open("tmp_scan20.pdf", "rb").read()
b = "----X"
body = (f'--{b}\r\nContent-Disposition: form-data; name="current"; filename="tmp_scan20.pdf"\r\n'
        "Content-Type: application/pdf\r\n\r\n").encode() + raw + f"\r\n--{b}--\r\n".encode()
req = urllib.request.Request(BASE + "/api/jobs", data=body,
                             headers={"Content-Type": f"multipart/form-data; boundary={b}"})
jid = json.loads(op.open(req).read())["id"]
print("job", jid, flush=True)

jobs = lambda: json.loads(op.open(BASE + "/api/jobs").read())
for _ in range(300):
    j = [x for x in jobs() if x["id"] == jid][0]
    if j["status"] != "reading":
        break
    time.sleep(0.2)
print("scanned in ->", j["status"], "pages", j["pages"], "sections", [s["label"] for s in j["sections"]], flush=True)

body = json.dumps({"pages": list(range(1, j["pages"] + 1))}).encode()
req = urllib.request.Request(BASE + f"/api/jobs/{jid}/start", data=body, method="POST",
                             headers={"Content-Type": "application/json"})
op.open(req)
t0, last = time.time(), None
while time.time() - t0 < 600:
    j = [x for x in jobs() if x["id"] == jid][0]
    now = (j["status"], j.get("stage"), j.get("stage_done"), j.get("stage_total"))
    if now != last:
        print(round(time.time() - t0, 1), now, flush=True)
        last = now
    if j["status"] in ("done", "failed"):
        break
    time.sleep(1)
print("FINAL", j["status"], "checks", j.get("checks"), "exceptions", j.get("exceptions"),
      "ocr_pages", len(j.get("ocr_pages") or []), "seconds", j.get("seconds"), flush=True)
print("error:", j.get("error"), flush=True)
