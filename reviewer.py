import json
import os
import time

import google.generativeai as genai
from dotenv import load_dotenv

# Load API key
load_dotenv()
GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY")
if GOOGLE_API_KEY:
    genai.configure(api_key=GOOGLE_API_KEY)


def _resolve_model_candidates():
    """
    Returns an ordered list of candidate Gemini models for generate_content.
    """
    preferred = [
        os.getenv("GEMINI_MODEL"),
        "gemini-2.5-flash",
    ]
    preferred = [m for m in preferred if m]

    try:
        discovered = []
        for model in genai.list_models():
            methods = getattr(model, "supported_generation_methods", []) or []
            if "generateContent" in methods and model.name.startswith("models/"):
                discovered.append(model.name.split("/", 1)[1])

        ordered = [m for m in preferred if m in discovered]
        ordered += [m for m in discovered if m.startswith("gemini-") and m not in ordered]
        if ordered:
            return ordered
    except Exception:
        pass

    return preferred


def _normalize_review_payload(payload):
    if not isinstance(payload, dict):
        payload = {}

    formatting_score = payload.get("formatting_score", "-")
    overall_score = payload.get("overall_score") or payload.get("content_score") or formatting_score
    summary = payload.get("overall_summary") or payload.get("summary") or []
    if isinstance(summary, str):
        summary = [summary]

    return {
        "formatting_score": formatting_score,
        "overall_score": overall_score,
        "content_score": overall_score,
        "decision": payload.get("decision", "Needs Review"),
        "overall_summary": summary,
        "formatting_issues": payload.get("formatting_issues", []) or [],
        "content_weaknesses": payload.get("content_weaknesses", []) or [],
        "suggestions": payload.get("suggestions", []) or [],
    }


def get_ai_review(pdf_path):
    """
    Upload the PDF to Gemini for a strict Senior Editor review.
    """
    print(f"[-] Uploading PDF to AI Reviewer: {pdf_path}")
    if not GOOGLE_API_KEY:
        return {
            "formatting_score": "-",
            "overall_score": "-",
            "content_score": "-",
            "decision": "AI Connection Error",
            "overall_summary": ["AI review could not start because the API key is missing."],
            "formatting_issues": ["GOOGLE_API_KEY is not set."],
            "content_weaknesses": ["Missing API key in environment."],
            "suggestions": ["Set GOOGLE_API_KEY in .env and retry."],
        }

    file_obj = None
    try:
        # 1. Upload file
        file_obj = genai.upload_file(path=pdf_path)

        # 2. Wait for processing
        deadline = time.time() + int(os.getenv("GEMINI_FILE_MAX_WAIT_SECONDS", "120"))
        while file_obj.state.name == "PROCESSING":
            if time.time() >= deadline:
                raise TimeoutError("Gemini file processing timed out.")
            time.sleep(1)
            file_obj = genai.get_file(file_obj.name)

        if file_obj.state.name == "FAILED":
            raise ValueError("AI file processing failed.")

        # 3. Prompt
        prompt = """
        You are an IEEE conference formatting and readiness reviewer.
        Review the attached PDF manuscript as one complete paper.

        PRIMARY TASK: FORMAT READINESS
        - Check whether the paper visually follows IEEE conference style: two-column body, title/authors,
          Abstract, Index Terms, section/subsection headings, figures/tables, citations, and references.
        - Do not reject or reduce the decision because mathematical symbols, formulas, Greek letters,
          operators, or equations are hard to read. Mention only if equation layout visibly breaks the page.
        - Treat content and formatting consistently. Do not give a harsh content judgment if the paper is
          otherwise well formatted. The decision should mainly reflect presentation and submission readiness.
        - If the paper is mostly IEEE-formatted with only minor issues, choose "Accept" or "Weak Accept",
          not "Reject".

        SECONDARY TASK: WHOLE-PAPER SUMMARY
        - Summarize the entire paper in 2-4 concise points.
        - You may mention major missing sections, but do not perform deep technical validation of formulas,
          math correctness, or research novelty.

        OUTPUT:
        Return a valid JSON object with the following structure (do NOT use Markdown):
        {
            "formatting_score": "X/10",
            "overall_score": "X/10",
            "decision": "Accept / Weak Accept / Reject",
            "overall_summary": ["Summary point 1", "Summary point 2"],
            "formatting_issues": ["Issue 1", "Issue 2"],
            "suggestions": ["Actionable Advice 1", "Actionable Advice 2"]
        }
        """

        # 4. Generate with model fallback
        response = None
        last_error = None
        for model_name in _resolve_model_candidates():
            try:
                print(f"[-] Trying Gemini model: {model_name}")
                model = genai.GenerativeModel(model_name=model_name)
                response = model.generate_content(
                    [file_obj, prompt],
                    generation_config={"response_mime_type": "application/json"},
                )
                break
            except Exception as model_error:
                last_error = model_error
                print(f"[!] Model failed ({model_name}): {model_error}")

        if response is None:
            raise RuntimeError(
                "No compatible Gemini model available for generateContent. "
                f"Last error: {last_error}"
            )

        # 5. Parse response
        try:
            return _normalize_review_payload(json.loads(response.text))
        except Exception:
            # Fallback if model returns non-JSON text unexpectedly
            return {
                "formatting_score": "-",
                "overall_score": "-",
                "content_score": "-",
                "decision": "Parsing Error",
                "overall_summary": ["The model returned text instead of the required JSON report."],
                "formatting_issues": ["Model did not return valid JSON."],
                "content_weaknesses": [str(response.text)[:500]],
                "suggestions": ["Retry analysis with the same PDF."],
            }

    except Exception as e:
        print(f"[!] AI Review Failed: {e}")
        return {
            "formatting_score": "-",
            "overall_score": "-",
            "content_score": "-",
            "decision": "AI Connection Error",
            "overall_summary": ["AI review failed before a paper summary could be generated."],
            "formatting_issues": ["Could not connect to Gemini API."],
            "content_weaknesses": [str(e)],
            "suggestions": ["Check your API key, model availability, and quota."],
        }
    finally:
        # Best effort cleanup of uploaded file in Gemini storage.
        if file_obj is not None:
            try:
                genai.delete_file(file_obj.name)
            except Exception:
                pass
