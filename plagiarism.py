import os
import re

import fitz  # PyMuPDF
import requests
from dotenv import load_dotenv

load_dotenv()

API_KEY = os.getenv("EDENAI_API_KEY") or os.getenv("EDEN_AI_API_KEY")
BASE_URL = "https://api.edenai.run/v2/text/plagia_detection"
DEFAULT_PROVIDER = os.getenv("EDENAI_PLAGIARISM_PROVIDER", "originalityai")
REQUEST_TIMEOUT_SECONDS = int(os.getenv("EDENAI_TIMEOUT_SECONDS", "90"))
MIN_WORD_COUNT = int(os.getenv("PLAGIARISM_MIN_WORDS", "50"))


def _headers():
    return {
        "Authorization": f"Bearer {API_KEY}",
        "Content-Type": "application/json",
        "Accept": "application/json",
    }


def _clean_text(text):
    text = (text or "").replace("\x00", " ")
    text = re.sub(r"(\w)-\s*\n\s*(\w)", r"\1\2", text)
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def _extract_pdf_text(pdf_path):
    page_text = []
    with fitz.open(pdf_path) as doc:
        for page in doc:
            text = _clean_text(page.get_text("text"))
            if text:
                page_text.append(text)
    return "\n\n".join(page_text).strip()


def _guess_title(text, fallback="Generated IEEE Paper"):
    for line in text.splitlines():
        candidate = _clean_text(line)
        if len(candidate.split()) >= 3:
            return candidate[:180]
    return fallback


def _pick_provider_payload(payload):
    if not isinstance(payload, dict):
        return {}

    if (
        "items" in payload
        or "sources" in payload
        or "plagiarism_score" in payload
        or "original_response" in payload
    ):
        return payload

    provider_payload = payload.get(DEFAULT_PROVIDER)
    if isinstance(provider_payload, dict):
        return provider_payload

    for value in payload.values():
        if isinstance(value, dict) and (
            "items" in value
            or "sources" in value
            or "plagiarism_score" in value
            or "original_response" in value
        ):
            return value

    return {}


def _coerce_float(value):
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        cleaned = value.strip().replace("%", "")
        try:
            return float(cleaned)
        except ValueError:
            return None
    return None


def _normalize_percent(value):
    numeric = _coerce_float(value)
    if numeric is None:
        return None
    if 0 <= numeric <= 1:
        numeric *= 100
    return round(numeric, 1)


def _first_present(source, keys):
    if not isinstance(source, dict):
        return None
    for key in keys:
        value = source.get(key)
        if value not in (None, "", [], {}):
            return value
    return None


def _normalize_source(source):
    if not isinstance(source, dict):
        return None

    percent = _normalize_percent(
        _first_present(source, ["percent", "score", "similarity", "plagiarism", "confidence"])
    )
    title = _first_present(source, ["title", "source", "name", "domain", "url"])
    url = _first_present(source, ["url", "link", "source_url"])
    snippet = _first_present(source, ["snippet", "text", "matched_text", "sentence"])

    if not any([title, url, percent is not None, snippet]):
        return None

    return {
        "title": title or "Matched source",
        "url": url,
        "percent": percent,
        "snippet": str(snippet)[:240] if snippet is not None else None,
    }


def _collect_sources(provider_payload):
    candidates = []

    for key in ("sources", "results", "matches", "items", "citations"):
        value = provider_payload.get(key)
        if isinstance(value, list):
            candidates.extend(value)

    for item in provider_payload.get("items") or []:
        if isinstance(item, dict):
            for key in ("sources", "results", "matches"):
                value = item.get(key)
                if isinstance(value, list):
                    candidates.extend(value)

    normalized = []
    seen = set()
    for source in candidates:
        entry = _normalize_source(source)
        if not entry:
            continue
        fingerprint = (entry.get("title"), entry.get("url"), entry.get("percent"))
        if fingerprint in seen:
            continue
        seen.add(fingerprint)
        normalized.append(entry)

    normalized.sort(key=lambda item: item.get("percent") or 0, reverse=True)
    return normalized


def _extract_overall_percent(provider_payload):
    candidates = [
        provider_payload.get("plagiarism_score"),
        provider_payload.get("plagiarism"),
        provider_payload.get("score"),
        provider_payload.get("percent"),
        provider_payload.get("similarity"),
    ]

    for item in provider_payload.get("items") or []:
        if isinstance(item, dict):
            candidates.extend(
                [
                    item.get("plagiarism_score"),
                    item.get("plagiarism"),
                    item.get("score"),
                    item.get("percent"),
                    item.get("similarity"),
                ]
            )

    for value in candidates:
        percent = _normalize_percent(value)
        if percent is not None:
            return percent
    return None


def _extract_status(provider_payload):
    status = provider_payload.get("status")
    if status:
        return str(status)

    for item in provider_payload.get("items") or []:
        if isinstance(item, dict) and item.get("status"):
            return str(item.get("status"))

    return "success"


def _extract_message(provider_payload):
    for key in ("message", "detail", "warning"):
        value = provider_payload.get(key)
        if isinstance(value, str) and value.strip():
            return value.strip()
    return None


def _build_verdict(percent):
    if percent is None:
        return "Completed"
    if percent < 10:
        return "Low Similarity"
    if percent < 25:
        return "Needs Review"
    return "High Similarity"


def scan_pdf_for_plagiarism(pdf_path):
    if not API_KEY:
        return {
            "error": (
                "EDENAI_API_KEY is not set. Add your Eden AI API key to the .env file "
                "and retry the plagiarism check."
            )
        }

    try:
        full_text = _extract_pdf_text(pdf_path)
    except Exception as exc:
        return {"error": f"PDF read error: {exc}"}

    word_count = len(full_text.split())
    if word_count < MIN_WORD_COUNT:
        return {"error": f"Document too short (under {MIN_WORD_COUNT} words)."}

    payload = {
        "providers": DEFAULT_PROVIDER,
        "text": full_text,
        "title": _guess_title(full_text),
    }

    try:
        response = requests.post(
            BASE_URL,
            headers=_headers(),
            json=payload,
            timeout=REQUEST_TIMEOUT_SECONDS,
        )
        response.raise_for_status()
        response_payload = response.json()
    except requests.HTTPError as exc:
        status_code = exc.response.status_code if exc.response is not None else "unknown"
        message = exc.response.text if exc.response is not None else str(exc)
        return {"error": f"Eden AI API error ({status_code}): {message}"}
    except requests.RequestException as exc:
        return {"error": f"Eden AI request failed: {exc}"}
    except ValueError as exc:
        return {"error": f"Invalid Eden AI response: {exc}"}

    provider_payload = _pick_provider_payload(response_payload)
    if not provider_payload:
        return {
            "error": "Eden AI did not return a recognizable plagiarism response.",
            "raw_response": response_payload,
        }

    status = _extract_status(provider_payload)
    if status.lower() not in {"success", "succeeded", "ok"}:
        message = _extract_message(provider_payload) or "Provider returned a non-success status."
        return {
            "error": f"Eden AI plagiarism check failed: {message}",
            "provider": f"Eden AI / {DEFAULT_PROVIDER}",
            "status": status,
        }

    plagiarism_percent = _extract_overall_percent(provider_payload)
    all_sources = _collect_sources(provider_payload)
    top_sources = all_sources[:5]
    message = _extract_message(provider_payload)

    result = {
        "provider": f"Eden AI / {DEFAULT_PROVIDER}",
        "status": status,
        "verdict": _build_verdict(plagiarism_percent),
        "word_count": word_count,
        "plagiarism_percent": f"{plagiarism_percent}%" if plagiarism_percent is not None else "N/A",
        "plagiarism_percent_value": plagiarism_percent,
        "source_count": len(all_sources),
        "top_sources": top_sources,
    }

    if message:
        result["message"] = message

    return result
