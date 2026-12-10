"""
Vercel function  GET /api/health  - tells the report page whether the Gemini chatbot is ready.

Returns {"ready": true/false, "model": "...", "problem": "..."}. Makes no paid request:
it only looks up the model, which also confirms that GEMINI_API_KEY works.
"""
import json
import os
from http.server import BaseHTTPRequestHandler

MODEL = os.environ.get("GEMINI_MODEL", "gemini-flash-latest")


def check():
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
    try:
        client.models.get(model=MODEL)
        return {"ready": True, "model": MODEL, "problem": None}
    except errors.ClientError as e:
        if e.code == 404:
            names = [m.name.split("/", 1)[-1] for m in client.models.list()
                     if "generateContent" in (m.supported_actions or [])]
            other = next((nm for want in ("flash-latest", "flash", "pro") for nm in names
                          if want in nm and not any(x in nm for x in ("image", "tts", "live", "embedding"))), None)
            if other:
                return {"ready": True, "model": other, "problem": None}
            return {"ready": False, "model": MODEL, "problem": f"model {MODEL} is not available; set GEMINI_MODEL in Vercel."}
        return {"ready": False, "model": MODEL, "problem": f"Gemini rejected the request ({e.code}: {e.message})."}
    except Exception:
        return {"ready": True, "model": MODEL, "problem": None}   # temporary network/Google problem: let questions try


class handler(BaseHTTPRequestHandler):
    def do_GET(self):
        body = json.dumps(check()).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)
