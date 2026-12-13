"""Cancels a job mid-scan and mid-run against a live local server."""
import http.cookiejar
import json
import time
import urllib.error
import urllib.request

BASE = "http://127.0.0.1:8011"
cj = http.cookiejar.CookieJar()
op = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))
op.open(BASE + "/login", data=b"user=demo&password=demo")


def call(path, method="GET", body=None):
    req = urllib.request.Request(BASE + path, data=body, method=method)
    try:
        r = op.open(req)
        return r.status, r.read().decode()
    except urllib.error.HTTPError as e:
        return e.code, e.read().decode()


def upload(name="tmp_scan20.pdf"):
    raw = open(name, "rb").read()
    b = "----X"
    body = (f'--{b}\r\nContent-Disposition: form-data; name="current"; filename="{name}"\r\n'
            "Content-Type: application/pdf\r\n\r\n").encode() + raw + f"\r\n--{b}--\r\n".encode()
    req = urllib.request.Request(BASE + "/api/jobs", data=body,
                                 headers={"Content-Type": f"multipart/form-data; boundary={b}"})
    return json.loads(op.open(req).read())["id"]


def jobs():
    return json.loads(call("/api/jobs")[1])


def wait_gone(jid, seconds):
    t0 = time.time()
    while time.time() - t0 < seconds:
        if not any(j["id"] == jid for j in jobs()):
            return round(time.time() - t0, 2)
        time.sleep(0.1)
    return None


# 1. cancel while the PDF is still being scanned
jid = upload()
print("1 status while scanning:", jobs()[0]["status"])
code, body = call(f"/api/jobs/{jid}", "DELETE")
print("1 cancel ->", code, body)
gone = wait_gone(jid, 15)
print("1 removed after", gone, "s" if gone is not None else "NOT REMOVED")

# 2. cancel while the checks are running
jid = upload()
for _ in range(200):
    j = [x for x in jobs() if x["id"] == jid][0]
    if j["status"] == "choose":
        break
    time.sleep(0.1)
t0 = time.time()
code, _ = call(f"/api/jobs/{jid}/start", "POST", json.dumps({"pages": list(range(1, j["pages"] + 1))}).encode())
print("2 start ->", code, "pages", j["pages"])
for _ in range(200):
    j = [x for x in jobs() if x["id"] == jid][0]
    if j["status"] in ("running", "failed", "done"):
        break
    time.sleep(0.05)
print("2 first state:", j["status"], j.get("stage"), round(time.time() - t0, 2), "s",
      "error=" + str(j.get("error"))[:200])
