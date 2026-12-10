"""
Vercel function  GET /api/health  - tells the report page whether the Gemini chatbot is ready.

Returns {"ready": true/false, "model": "...", "problem": "..."}. Makes no paid request:
it only looks up the model, which also confirms that GEMINI_API_KEY works.

/api/health?models=1 also lists the chat models this key can use (best first), so you can pick
one for the GEMINI_MODEL environment variable.
"""
import json
import os
import re
from http.server import BaseHTTPRequestHandler

MODEL = os.environ.get("GEMINI_MODEL", "gemini-flash-latest")
SKIP_WORDS = ("image", "tts", "live", "embedding", "audio", "computer-use", "robotics", "learnlm", "gemma")


def candidate_models(client):
    """Same ranking as api/ask.py: *-latest aliases, then Flash by newest version, then Pro."""
    names = set()
    for m in client.models.list():
        nm = m.name.split("/", 1)[-1]
        if "generateContent" in (m.supported_actions or []) and nm.startswith("gemini") \
                and not any(w in nm for w in SKIP_WORDS):
            names.add(nm)

    def rank(nm):
        v = re.search(r"gemini-(\d+(?:\.\d+)?)", nm)
        return ("latest" not in nm, "flash" not in nm, -(float(v.group(1)) if v else 0),
                "preview" in nm or "exp" in nm, "lite" in nm, nm)
    return sorted(names, key=rank)


def check(list_models=False):
    key = os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY")
    if not key:
        return {"ready": False, "model": MODEL,
                "problem": "GEMINI_API_KEY is not set in Vercel (Project Settings → Environment Variables). Add it and redeploy."}
    try:
        from google import genai
        from google.genai import errors
    except ImportError:
        return {"ready": False, "model": MODEL, "problem": "google-genai is missing from requirements.txt."}
    client = genai.Client(api_key=key)
    out = {"ready": True, "model": MODEL, "problem": None}
    try:
        client.models.get(model=MODEL)
    except errors.ClientError as e:
        if e.code == 404:
            try:
                names = candidate_models(client)
            except Exception:
                names = []
            if names:
                out["model"] = names[0]      # the chatbot tries the listed models in this order
            else:
                out.update(ready=False, problem=f"model {MODEL} is not available and the key lists no other chat model.")
        else:
            out.update(ready=False, problem=f"Gemini rejected the request ({e.code}: {e.message}).")
    except Exception:
        pass   # temporary network/Google problem: let questions try
    if list_models and out["ready"]:
        try:
            out["models_for_this_key"] = candidate_models(client)
        except Exception as e:
            out["models_for_this_key"] = f"could not list models: {e}"
    return out


class handler(BaseHTTPRequestHandler):
    def do_GET(self):
        body = json.dumps(check("models=1" in self.path), indent=1).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)
