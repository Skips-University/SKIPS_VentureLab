"""Password lock for the published HTML pages (GitHub Pages has no server-side login).

Each page is encrypted with AES-256-GCM. The key is derived from the password with PBKDF2-SHA256, 600,000 iterations.
The page ships only ciphertext plus a small unlock screen, and the browser decrypts it after the password is entered.
The password is never stored in the pages or the repo. It is read from the environment variable SKIPS_SITE_PASSWORD
or from _tools/.site_password, a local file listed in .gitignore.
A session key is kept in sessionStorage ("skips_key"), so users unlock once per browser tab session. "Lock" clears it.

Limits: this protects the HTML pages only. Files in the public repo (xlsx, docx, json) and git history are not
encrypted, and a short numeric password can be brute-forced offline by a determined attacker.
"""
import base64
import json
import os
from pathlib import Path

from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC

ITER = 600_000
ROOT = Path(__file__).resolve().parent.parent
B64 = lambda b: base64.b64encode(b).decode()


def load_password():
    pw = os.environ.get("SKIPS_SITE_PASSWORD")
    f = ROOT / "_tools" / ".site_password"
    if not pw and f.exists():
        pw = f.read_text(encoding="utf-8").strip()
    return pw or None


class Protector:
    def __init__(self, password):
        self.salt = os.urandom(16)
        self.key = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=self.salt, iterations=ITER).derive(password.encode())

    def wrap(self, html, title):
        iv = os.urandom(12)
        ct = AESGCM(self.key).encrypt(iv, html.encode("utf-8"), None)
        payload = json.dumps({"s": B64(self.salt), "iv": B64(iv), "c": B64(ct), "i": ITER})
        return LOCK.replace("__TITLE__", title).replace("/*__P__*/null", payload)


def protect_files(paths):
    pw = load_password()
    if not pw:
        if os.environ.get("SKIPS_ALLOW_UNPROTECTED") == "1":
            print("WARNING: no site password found – HTML pages left unprotected")
            return
        raise SystemExit("No site password: set SKIPS_SITE_PASSWORD or create _tools/.site_password "
                         "(or SKIPS_ALLOW_UNPROTECTED=1 for an unlocked local build).")
    pr = Protector(pw)
    for p in paths:
        p = Path(p)
        if not p.exists():
            continue
        html = p.read_text(encoding="utf-8")
        if 'id="skips-lock"' in html:
            continue  # already protected
        t = html.split("<title>", 1)[1].split("</title>", 1)[0] if "<title>" in html else "SKIPS"
        p.write_text(pr.wrap(html, t), encoding="utf-8")
        print("locked", p.name)


LOCK = r"""<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="robots" content="noindex,nofollow"><title>__TITLE__</title>
<style>
*{box-sizing:border-box}body{margin:0;min-height:100vh;display:grid;place-items:center;font:15px/1.55 "Inter","Segoe UI",system-ui,Arial,sans-serif;color:#172033;
background:radial-gradient(1200px 600px at 10% -10%,#24467f 0%,transparent 60%),radial-gradient(900px 500px at 110% 110%,#d9822b55 0%,transparent 55%),#13264a}
.box{width:min(420px,92vw);background:#fff;border-radius:20px;padding:34px 32px 28px;box-shadow:0 30px 80px #0006;text-align:center}
.mark{width:60px;height:60px;border-radius:16px;margin:0 auto 16px;display:grid;place-items:center;color:#fff;background:linear-gradient(135deg,#d9822b,#f2ad5b);box-shadow:0 8px 22px #d9822b66}
h1{font-size:19px;margin:0;line-height:1.3}p{color:#5d6a80;margin:6px 0 22px;font-size:14px}
label{display:block;text-align:left;font-size:13px;font-weight:600;color:#5d6a80;margin-bottom:6px}
input{width:100%;padding:13px 14px;border:1px solid #d5dbe6;border-radius:12px;font-size:20px;letter-spacing:.4em;text-align:center;background:#f6f8fb}
input:focus{outline:none;border-color:#1f4a8a;background:#fff;box-shadow:0 0 0 4px #1f4a8a1f}
button{margin-top:14px;width:100%;padding:13px;border:0;border-radius:12px;background:#1f4a8a;color:#fff;font:600 15px inherit;font-family:inherit;cursor:pointer;display:flex;gap:8px;justify-content:center;align-items:center}
button:hover{background:#183d74}button:disabled{opacity:.7;cursor:wait}
.err{color:#a52a2a;font-size:13.5px;min-height:20px;margin-top:10px}.foot{font-size:12px;color:#8a95a8;margin-top:14px}
.shake{animation:sh .35s}@keyframes sh{25%{transform:translateX(-6px)}75%{transform:translateX(6px)}}
#skips-lock{display:none}
</style></head><body>
<form class="box" id="skips-lock" autocomplete="off">
 <div class="mark"><svg width="28" height="28" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0 1 10 0v4"/></svg></div>
 <h1>SKIPS School of Entrepreneurship &amp; Venture Creation</h1>
 <p>Research dashboard · restricted access</p>
 <label for="pw">Password</label>
 <input id="pw" type="password" inputmode="numeric" autofocus aria-label="Password">
 <button id="go" type="submit"><svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0 1 9.9-1"/></svg><span>Unlock</span></button>
 <div class="err" id="err" role="alert"></div>
 <div class="foot">SKIPS University, Ahmedabad</div>
</form>
<noscript><div class="box">Please enable JavaScript to open this page.</div></noscript>
<script>
const P=/*__P__*/null;
const b=s=>Uint8Array.from(atob(s),c=>c.charCodeAt(0)),e=u=>btoa(String.fromCharCode(...new Uint8Array(u)));
async function dec(raw){const k=await crypto.subtle.importKey("raw",raw,"AES-GCM",false,["decrypt"]);return new TextDecoder().decode(await crypto.subtle.decrypt({name:"AES-GCM",iv:b(P.iv)},k,b(P.c)));}
function show(h){document.open();document.write(h);document.close();}
(async()=>{try{const st=JSON.parse(sessionStorage.getItem("skips_key")||"null");if(st&&st.s===P.s){show(await dec(b(st.k)));return;}}catch(x){}
 const f=document.getElementById("skips-lock");f.style.display="block";document.getElementById("pw").focus();
 f.onsubmit=async ev=>{ev.preventDefault();const btn=document.getElementById("go"),er=document.getElementById("err"),pw=document.getElementById("pw").value;
  if(!pw)return;btn.disabled=true;btn.querySelector("span").textContent="Checking…";er.textContent="";
  try{const base=await crypto.subtle.importKey("raw",new TextEncoder().encode(pw),"PBKDF2",false,["deriveBits"]);
   const bits=await crypto.subtle.deriveBits({name:"PBKDF2",salt:b(P.s),iterations:P.i,hash:"SHA-256"},base,256);
   const html=await dec(bits);try{sessionStorage.setItem("skips_key",JSON.stringify({s:P.s,k:e(bits)}));}catch(x){}show(html);}
  catch(x){er.textContent="Wrong password. Please try again.";f.classList.remove("shake");void f.offsetWidth;f.classList.add("shake");
   btn.disabled=false;btn.querySelector("span").textContent="Unlock";document.getElementById("pw").select();}};})();
</script></body></html>"""
