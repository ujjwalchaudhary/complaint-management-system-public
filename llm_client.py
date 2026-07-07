# ══════════════════════════════════════════════════════════════════════════════
# llm_client.py — LLM integration layer for closure + future functions
#
# TO ENABLE LLM:
#   1. Set LLM_PROVIDER = "gemini"  (or "claude" / "openai" when ready)
#   2. Set your API key in environment:
#        set GEMINI_API_KEY=your_key_here        (Windows CMD)
#        $env:GEMINI_API_KEY="your_key_here"     (PowerShell)
#   3. Toggle which functions use LLM via the flags below
#
# CURRENT STATUS:  LLM_PROVIDER = "gemini"  →  pure Python, zero network delay
# ══════════════════════════════════════════════════════════════════════════════
import os
import re
import json
import urllib.request
import urllib.error
from datetime import datetime

from config import SKIP_LOG, CLOSURE_LOG
from utils import write_to_log
from parsers import (
    is_closure_email, extract_complaint_number, extract_closure_remark,
    extract_bank, extract_sol, extract_fault
)

# ── MASTER SWITCH ─────────────────────────────────────────────────────────────
# Options: "none" | "gemini" | "claude" | "openai"
LLM_PROVIDER = "gemini"

# ── PER-FUNCTION LLM FLAGS (only active when LLM_PROVIDER != "none") ──────────
USE_LLM_FOR_CLOSURE       = True   # closure detection + remark extraction
USE_LLM_FOR_FAULT         = False  # fault/nature extraction from email body
USE_LLM_FOR_BANK_SOL      = False  # bank name + SOL ID extraction
USE_LLM_FOR_CLASSIFICATION = False  # complaint vs noise classification

# ── PROVIDER CONFIGS ──────────────────────────────────────────────────────────
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "")
GEMINI_MODEL   = "gemini-2.5-flash"           # confirmed working 2026-06-23
GEMINI_URL_TEMPLATE = (
    "https://generativelanguage.googleapis.com/v1/models/"
    "{model}:generateContent?key={key}"
)

CLAUDE_API_KEY = os.environ.get("CLAUDE_API_KEY", "")
CLAUDE_MODEL   = "claude-haiku-4-5-20251001"  # fast + cheap for classification tasks
CLAUDE_URL     = "https://api.anthropic.com/v1/messages"

# Runtime flag — flipped to False if provider returns quota/auth error this session
_provider_available = True


# ══════════════════════════════════════════════════════════════════════════════
# PROMPTS
# ══════════════════════════════════════════════════════════════════════════════

CLOSURE_PROMPT = """You extract closure information from complaint resolution emails sent by field engineers or bank branch managers in India.

Return ONLY valid JSON, no explanation, no markdown:
{{
  "is_closure": true or false,
  "complaint_numbers": ["e.g. BOM-0615111562-RENTAL", "ICICI-042717767-CAMC"],
  "close_remark": "Concise summary of resolution. Max 2 sentences.",
  "confidence": "high / medium / low"
}}

Rules:
- is_closure = true if email confirms issue resolved, fixed, closed, attended, or completed
- Extract ALL complaint numbers in format PREFIX-DIGITS-SUFFIX (e.g. SBI-060613372-CMS)
- close_remark: what was physically done to fix the issue. If unknown write: Closure confirmed.
- confidence: high = explicit closure words, medium = implied, low = uncertain

Email Subject: {subject}
Email Body:
{body}"""

FAULT_PROMPT = """Extract the nature of fault/complaint from this surveillance system complaint email.
Return ONLY valid JSON:
{{
  "fault": "brief description of the problem, max 15 words",
  "confidence": "high / medium / low"
}}

Email Subject: {subject}
Email Body (first 500 chars):
{body}"""

BANK_SOL_PROMPT = """Extract bank name and SOL/branch ID from this complaint email.
Return ONLY valid JSON:
{{
  "bank": "full bank name e.g. ICICI BANK LTD.",
  "sol": "SOL or branch ID e.g. 4358 or SRE RO",
  "confidence": "high / medium / low"
}}

Email Subject: {subject}
Email Body (first 300 chars):
{body}"""

CLASSIFICATION_PROMPT = """Is this email a complaint about a surveillance/security system at a bank branch or ATM?
Return ONLY valid JSON:
{{
  "is_complaint": true or false,
  "confidence": "high / medium / low",
  "reason": "one line explanation"
}}

Email Subject: {subject}
Email Body (first 300 chars):
{body}"""


# ══════════════════════════════════════════════════════════════════════════════
# PROVIDER CALL LAYER
# ══════════════════════════════════════════════════════════════════════════════


# ── GEMINI FALLBACK MODEL LIST (tried in order if primary 404s) ───────────────
GEMINI_FALLBACK_MODELS = [
    "gemini-2.5-flash",        # confirmed working 2026-06-23
    "gemini-2.0-flash",
    "gemini-2.0-flash-lite",
    "gemini-2.5-pro",
    "gemini-1.5-pro-latest",
]

def _try_gemini_fallback_models(prompt: str) -> str | None:
    """On 404, try each known model name until one works. Updates GEMINI_MODEL."""
    global GEMINI_MODEL
    for model in GEMINI_FALLBACK_MODELS:
        if model == GEMINI_MODEL:
            continue   # already tried this one
        url = GEMINI_URL_TEMPLATE.format(model=model, key=GEMINI_API_KEY)
        payload = json.dumps({
            "contents": [{"parts": [{"text": prompt}]}],
            "generationConfig": {"temperature": 0.1, "maxOutputTokens": 512},
        }).encode("utf-8")
        req = urllib.request.Request(
            url, data=payload,
            headers={"Content-Type": "application/json"}, method="POST"
        )
        try:
            with urllib.request.urlopen(req, timeout=10) as resp:
                result = json.loads(resp.read().decode("utf-8"))
            text = (result.get("candidates", [{}])[0]
                          .get("content", {})
                          .get("parts", [{}])[0]
                          .get("text", ""))
            if text:
                print(f"  [GEMINI] Auto-switched to working model: {model}")
                write_to_log(SKIP_LOG,
                    f"GEMINI MODEL AUTO-SWITCH: '{GEMINI_MODEL}' → '{model}' (was 404)")
                GEMINI_MODEL = model   # use this model for rest of session
                return text
        except:
            continue
    return None


def _call_gemini(prompt: str) -> str | None:
    """Call Gemini API. Returns raw text response or None on failure."""
    global _provider_available
    if not GEMINI_API_KEY:
        return None

    payload = json.dumps({
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {"temperature": 0.1, "maxOutputTokens": 512},
    }).encode("utf-8")

    # Build URL fresh each call so env key changes are picked up
    url = GEMINI_URL_TEMPLATE.format(model=GEMINI_MODEL, key=GEMINI_API_KEY)
    req = urllib.request.Request(
        url, data=payload,
        headers={"Content-Type": "application/json"}, method="POST"
    )
    try:
        with urllib.request.urlopen(req, timeout=10) as resp:
            result = json.loads(resp.read().decode("utf-8"))
        return (result.get("candidates", [{}])[0]
                      .get("content", {})
                      .get("parts", [{}])[0]
                      .get("text", ""))

    except urllib.error.HTTPError as e:
        err = e.read().decode("utf-8", errors="ignore")
        if e.code in (401, 403):
            write_to_log(SKIP_LOG, f"GEMINI AUTH ERROR {e.code} — check GEMINI_API_KEY")
            _provider_available = False
        elif e.code == 404:
            # Try known fallback model names before disabling provider
            fallback = _try_gemini_fallback_models(prompt)
            if fallback is not None:
                return fallback
            write_to_log(SKIP_LOG,
                f"GEMINI MODEL NOT FOUND: '{GEMINI_MODEL}' — all fallbacks failed. "
                f"Check available models with: python llm_client.py")
            _provider_available = False
        elif e.code in (429, 503):
            write_to_log(SKIP_LOG, f"GEMINI QUOTA/OVERLOAD {e.code} — falling back to Python")
            _provider_available = False
        else:
            write_to_log(SKIP_LOG, f"GEMINI HTTP {e.code}: {err[:150]}")
        return None
    except (urllib.error.URLError, TimeoutError) as e:
        write_to_log(SKIP_LOG, f"GEMINI NETWORK ERROR: {e}")
        return None


def _call_claude(prompt: str) -> str | None:
    """Call Claude API. Returns raw text response or None on failure."""
    global _provider_available
    if not CLAUDE_API_KEY:
        return None

    payload = json.dumps({
        "model": CLAUDE_MODEL,
        "max_tokens": 512,
        "messages": [{"role": "user", "content": prompt}]
    }).encode("utf-8")

    req = urllib.request.Request(
        CLAUDE_URL, data=payload,
        headers={
            "Content-Type": "application/json",
            "x-api-key": CLAUDE_API_KEY,
            "anthropic-version": "2023-06-01"
        }, method="POST"
    )
    try:
        with urllib.request.urlopen(req, timeout=10) as resp:
            result = json.loads(resp.read().decode("utf-8"))
        return result.get("content", [{}])[0].get("text", "")

    except urllib.error.HTTPError as e:
        err = e.read().decode("utf-8", errors="ignore")
        if e.code in (401, 403):
            write_to_log(SKIP_LOG, f"CLAUDE AUTH ERROR {e.code} — check CLAUDE_API_KEY")
            _provider_available = False
        elif e.code == 529:
            write_to_log(SKIP_LOG, f"CLAUDE OVERLOADED — falling back to Python")
        else:
            write_to_log(SKIP_LOG, f"CLAUDE HTTP {e.code}: {err[:150]}")
        return None
    except (urllib.error.URLError, TimeoutError) as e:
        write_to_log(SKIP_LOG, f"CLAUDE NETWORK ERROR: {e}")
        return None


def _call_llm(prompt: str) -> str | None:
    """Route to the configured provider. Returns raw text or None."""
    global _provider_available
    if LLM_PROVIDER == "none" or not _provider_available:
        return None
    if LLM_PROVIDER == "gemini":
        return _call_gemini(prompt)
    if LLM_PROVIDER == "claude":
        return _call_claude(prompt)
    return None


def _parse_json_response(raw: str) -> dict | None:
    """Strip markdown fences and parse JSON safely."""
    if not raw:
        return None
    clean = re.sub(r"```json|```", "", raw).strip()
    try:
        return json.loads(clean)
    except json.JSONDecodeError:
        write_to_log(SKIP_LOG, f"LLM JSON PARSE FAIL: {clean[:150]}")
        return None


# ══════════════════════════════════════════════════════════════════════════════
# PUBLIC FUNCTIONS  (called from main.py / parsers)
# ══════════════════════════════════════════════════════════════════════════════

def extract_closure_info(subj: str, body: str) -> tuple[bool, str | None, str]:
    """Detect closure + extract complaint number and remark.

    Returns: (is_closure, comp_no, close_remark)
    """
    # ── LLM PATH ──────────────────────────────────────────────────────────────
    if LLM_PROVIDER != "none" and USE_LLM_FOR_CLOSURE and _provider_available:
        prompt = CLOSURE_PROMPT.format(subject=subj[:200], body=body[:2000])
        raw    = _call_llm(prompt)
        parsed = _parse_json_response(raw)

        if parsed and "is_closure" in parsed:
            is_closure  = bool(parsed.get("is_closure", False))
            comp_nos    = parsed.get("complaint_numbers", [])
            remark      = parsed.get("close_remark", "").strip() or "Closure confirmed."
            confidence  = parsed.get("confidence", "low")
            comp_no     = comp_nos[0] if comp_nos else None

            if confidence != "low" or comp_no:
                if not comp_no:
                    comp_no = extract_complaint_number(subj, body)
                write_to_log(CLOSURE_LOG,
                    f"LLM CLOSURE [{LLM_PROVIDER}|{confidence}]: "
                    f"is_closure={is_closure} comp={comp_no} remark={remark[:60]}")
                return is_closure, comp_no, remark

            write_to_log(SKIP_LOG,
                f"LLM LOW CONFIDENCE — Python fallback: {subj[:80]}")

    # ── PYTHON FALLBACK (always runs if LLM off or low confidence) ────────────
    is_closure = is_closure_email(subj, body)
    if not is_closure:
        return False, None, ""

    comp_no = extract_complaint_number(subj, body)
    remark  = extract_closure_remark(body) or "Closure confirmed."

    write_to_log(CLOSURE_LOG,
        f"PYTHON CLOSURE: is_closure={is_closure} comp={comp_no} remark={remark[:60]}")
    return is_closure, comp_no, remark


def extract_fault_llm(subj: str, body: str) -> str:
    """Extract nature of fault. LLM-enhanced when USE_LLM_FOR_FAULT = True.

    Returns: fault string
    """
    if LLM_PROVIDER != "none" and USE_LLM_FOR_FAULT and _provider_available:
        prompt = FAULT_PROMPT.format(subject=subj[:200], body=body[:500])
        raw    = _call_llm(prompt)
        parsed = _parse_json_response(raw)
        if parsed and parsed.get("confidence") != "low":
            fault = parsed.get("fault", "").strip()
            if fault:
                return fault

    # Python fallback
    return extract_fault(subj) or extract_fault(body) or "Not Mentioned"


def extract_bank_sol_llm(subj: str, body: str) -> tuple[str, str]:
    """Extract bank name and SOL ID. LLM-enhanced when USE_LLM_FOR_BANK_SOL = True.

    Returns: (bank, sol)
    """
    if LLM_PROVIDER != "none" and USE_LLM_FOR_BANK_SOL and _provider_available:
        prompt = BANK_SOL_PROMPT.format(subject=subj[:200], body=body[:300])
        raw    = _call_llm(prompt)
        parsed = _parse_json_response(raw)
        if parsed and parsed.get("confidence") != "low":
            bank = parsed.get("bank", "").strip()
            sol  = parsed.get("sol", "").strip()
            if bank or sol:
                return bank, sol

    # Python fallback
    return extract_bank(subj + "\n" + body), extract_sol(subj) or extract_sol(body)


def is_complaint_llm(subj: str, body: str) -> bool:
    """Classify email as complaint or noise. LLM-enhanced when USE_LLM_FOR_CLASSIFICATION = True.

    Returns: True if complaint
    """
    from parsers import is_likely_complaint
    if LLM_PROVIDER != "none" and USE_LLM_FOR_CLASSIFICATION and _provider_available:
        prompt = CLASSIFICATION_PROMPT.format(subject=subj[:200], body=body[:300])
        raw    = _call_llm(prompt)
        parsed = _parse_json_response(raw)
        if parsed and parsed.get("confidence") != "low":
            return bool(parsed.get("is_complaint", False))

    # Python fallback
    return is_likely_complaint(subj + " " + body)
