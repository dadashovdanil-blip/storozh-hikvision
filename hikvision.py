import json, re, warnings
import requests
from requests.auth import HTTPDigestAuth, HTTPBasicAuth
from urllib3.exceptions import InsecureRequestWarning
warnings.simplefilter("ignore", InsecureRequestWarning)

def api_call(ip, user, pwd, path, method="GET", body=None, timeout=10):
    last = None
    for scheme in ("http", "https"):
        url = f"{scheme}://{ip}{path}"
        for auth_cls in (HTTPDigestAuth, HTTPBasicAuth):
            try:
                kw = dict(auth=auth_cls(user, pwd), timeout=timeout, verify=False)
                if method == "GET": r = requests.get(url, **kw)
                elif method == "POST": r = requests.post(url, data=(body or "").encode(), headers={"Content-Type":"application/json"}, **kw)
                elif method == "PUT": r = requests.put(url, data=(body or "").encode(), headers={"Content-Type":"application/json"}, **kw)
                else: return None, f"Unknown method: {method}"
            except requests.RequestException as e:
                last = f"{type(e).__name__}: {str(e)[:80]}"
                break
            if r.status_code == 401: continue
            return r.status_code, r.text
    return None, f"Network error: {last}"

def short_error(text):
    try:
        d = json.loads(text)
        return " | ".join(f"{k}={d[k]}" for k in ("statusString","errorCode","subStatusCode") if d.get(k)) or text[:100]
    except Exception:
        return (text or "").strip()[:100]

def parse_xml(text, field):
    m = re.search(rf"<{field}>(.*?)</{field}>", text or "")
    return m.group(1) if m else ""
