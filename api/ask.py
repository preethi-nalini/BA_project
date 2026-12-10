"""
Vercel function  POST /api/ask  - the AI analyst chatbot (Google Gemini).

The report page sends the chat so far plus the data briefing that was built into the page;
this function asks Gemini and sends the answer back as plain text, piece by piece.

Needs the environment variable GEMINI_API_KEY (Vercel: Project Settings -> Environment Variables).
Optional: GEMINI_MODEL (default gemini-flash-latest).
"""
import json
import os
import re
from http.server import BaseHTTPRequestHandler

MODEL = os.environ.get("GEMINI_MODEL", "gemini-flash-latest")
MAX_CONTEXT = 400_000          # characters of data briefing accepted from the page
MAX_BODY = 2_000_000           # bytes

# Same instructions as the local version of the report (sales_db_report.py, local --serve mode)
AI_SYSTEM = (
    "You are a sales analyst for a car dealership. Answer questions about the dealership's sales using the data "
    "briefing that follows. Questions are usually 'why' questions: why one make, model, salesperson or month "
    "sells more or less than others.\n\n"
    "How to answer:\n"
    "- Start with a one or two sentence direct answer, then the evidence.\n"
    "- Quote specific numbers from the data (units, revenue, profit per car, margin, discount %, list price, "
    "who sold it, which months) and compare them with the relevant average or with the item asked about.\n"
    "- Separate what the data shows from what it suggests. Things the data cannot see (stock availability, demand, "
    "marketing, customer mix) are hypotheses: say so and say what data would confirm them.\n"
    "- Mention when groups are small (a handful of sales), when a difference is not statistically significant, "
    "and that associations are not proof of cause.\n"
    "- When the user asks what to do, give concrete, prioritised actions tied to the evidence.\n"
    "- If the user's message includes a 'diagnosis from the report' block, use it, but check it against the data.\n"
    "- Format in Markdown: short headings or bold lead-ins, bullet points, and a small table when comparing groups. "
    "Aim for roughly 150-300 words unless the user asks for more or less detail.\n"
    "- You are a chatbot inside the report: be conversational. Answer greetings or small talk briefly and say what "
    "you can help with. Use earlier messages in the chat for context (e.g. 'and BMW?' refers back).\n"
    "- Finish every answer with one last line in exactly this form, with nothing after it:\n"
    "<<followups>>first question|second question|third question\n"
    "where the three are short follow-up questions the user might ask next about this data."
)
ERR = "<<error>>"              # the page shows text after this marker as an error, not as an answer


def clean_messages(raw_msgs):
    """Alternating user/assistant text, ending with the user; only the last few exchanges."""
    msgs = []
    for m in raw_msgs if isinstance(raw_msgs, list) else []:
        if not isinstance(m, dict) or m.get("role") not in ("user", "assistant"):
            continue
        text = str(m.get("content", ""))[:20000].strip()
        if not text:
            continue
        if msgs and msgs[-1]["role"] == m["role"]:
            msgs[-1]["content"] += "\n\n" + text
        else:
            msgs.append({"role": m["role"], "content": text})
    while msgs and msgs[0]["role"] != "user":
        msgs.pop(0)
    if not msgs or msgs[-1]["role"] != "user":
        return None
    if len(msgs) > 20:
        msgs = msgs[-19:]
    return msgs


SKIP_WORDS = ("image", "tts", "live", "embedding", "audio", "computer-use", "robotics", "learnlm", "gemma")
WORKING_MODEL = None           # remembered while this function instance stays warm


def candidate_models(client):
    """Chat models this key lists, best first: *-latest aliases, then Flash by newest version, then Pro."""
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


def model_missing(e):
    """True when Gemini says the model does not exist / is not available for this key."""
    msg = str(getattr(e, "message", "") or e).lower()
    return e.code == 404 or (e.code in (400, 403) and "model" in msg and
                             any(w in msg for w in ("not found", "not supported", "no longer", "not available")))


def answer(messages, context):
    """Yields the answer text piece by piece."""
    from google import genai
    from google.genai import errors, types
    key = os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY")
    if not key:
        yield ERR + "**The AI is not set up:** add GEMINI_API_KEY in Vercel (Project Settings → Environment Variables) and redeploy."
        return
    client = genai.Client(api_key=key)
    contents = [types.Content(role="user" if m["role"] == "user" else "model", parts=[types.Part(text=m["content"])])
                for m in messages]
    config = types.GenerateContentConfig(system_instruction=AI_SYSTEM + "\n\n" + context)
    global WORKING_MODEL
    model, sent, last, tried, queue = WORKING_MODEL or MODEL, False, None, [], None
    while True:
        try:
            for chunk in client.models.generate_content_stream(model=model, contents=contents, config=config):
                last = chunk
                try:
                    text = chunk.text
                except Exception:
                    text = None
                if text:
                    sent = True
                    yield text
            WORKING_MODEL = model
            break
        except errors.ClientError as e:
            if model_missing(e) and not sent:
                tried.append(model)
                if queue is None:
                    try:
                        queue = [nm for nm in candidate_models(client)]
                    except Exception:
                        queue = []
                queue = [nm for nm in queue if nm not in tried]
                if queue and len(tried) < 6:
                    model = queue.pop(0)
                    continue
                yield ERR + ("**No Gemini model worked for this key.** Tried: " + ", ".join(f"`{t}`" for t in tried) +
                             ". Open /api/health?models=1 to see the models your key can use, then set GEMINI_MODEL "
                             "in Vercel to one of them and redeploy.")
                return
            if e.code == 429:
                yield ERR + ("**Gemini's usage limit was reached** (free keys allow only a few requests per minute). "
                             "Wait a minute and ask again.")
            elif e.code in (400, 401, 403) and "key" in str(e.message).lower():
                yield ERR + "**Gemini rejected the API key.** Check GEMINI_API_KEY in Vercel's environment variables and redeploy."
            else:
                yield ERR + f"**Gemini API error {e.code}:** {e.message}"
            return
        except errors.ServerError as e:
            yield ERR + f"**Gemini is having problems right now** (error {e.code}). Try again in a moment."
            return
        except Exception as e:
            yield ERR + f"**Could not get an answer from Gemini:** {e}"
            return
    reason = last.candidates[0].finish_reason if last is not None and last.candidates else None
    if last is not None and last.prompt_feedback and last.prompt_feedback.block_reason:
        yield "\n\n_Gemini declined to answer this question. Try rephrasing it._"
    elif reason == types.FinishReason.MAX_TOKENS:
        yield "\n\n_(Answer cut off at the length limit. Ask for a shorter answer or a follow-up.)_"
    elif reason in (types.FinishReason.SAFETY, types.FinishReason.PROHIBITED_CONTENT, types.FinishReason.BLOCKLIST):
        yield "\n\n_Gemini stopped this answer for safety reasons. Try rephrasing the question._"


class handler(BaseHTTPRequestHandler):
    def _plain(self, code, text):
        body = text.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        self._plain(405, "Use POST.")

    def do_POST(self):
        # Only the report page itself (same site) may use the key from a browser
        origin, host = self.headers.get("Origin"), self.headers.get("Host", "")
        if origin is not None and origin.split("://", 1)[-1] != host:
            return self._plain(403, "forbidden")
        try:
            length = int(self.headers.get("Content-Length", 0))
            if length > MAX_BODY:
                return self._plain(413, "Request too large.")
            req = json.loads(self.rfile.read(length) or b"{}")
        except (ValueError, json.JSONDecodeError):
            return self._plain(400, "Bad request.")
        msgs = clean_messages(req.get("messages"))
        context = str(req.get("context") or "")[:MAX_CONTEXT]
        if not msgs:
            return self._plain(400, "Ask a question first.")
        self.send_response(200)
        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Accel-Buffering", "no")
        self.end_headers()
        try:
            for piece in answer(msgs, context):
                self.wfile.write(piece.encode("utf-8"))
                self.wfile.flush()
        except (BrokenPipeError, ConnectionResetError):
            pass
