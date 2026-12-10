import os
import json
import time
from datetime import date
import requests

GEMINI_API_KEY = os.environ["GEMINI_API_KEY"]
BASE_URL = "https://generativelanguage.googleapis.com/v1beta"

CANDIDATE_TOOLS = [
    "Pilot (AI-Assisted Bookkeeping & Tax)",
    "FloQast (AI Accounting Close & Reconciliation)",
    "Docyt (AI Bookkeeping & Accounting Automation)",
    "Trullion (AI Lease Accounting & Audit)",
    "DataSnipper (Intelligent Audit & Excel Automation)"
]

PROMPT_TEMPLATE = """
You are an enterprise accounting software analyst. Return ONLY valid JSON (no markdown fences) matching this exact schema for the software "{tool_name}":
{{
  "id": "slug-format",
  "name": "Official Name",
  "category": "One concise accounting category",
  "target_firm_size": "Target firm size",
  "pricing_model": "Pricing model",
  "starting_price_usd": 0,
  "security_compliance": ["List known compliance standards or 'Unverified'"],
  "integrations": ["Key accounting ERPs/ledgers"],
  "summary": "One crisp sentence describing the core workflow.",
  "roi_metric": "Conservative operational benefit without exaggerated claims.",
  "is_pro_only": true,
  "last_verified": "{today}"
}}
If starting price is not publicly listed, set starting_price_usd to 0 and pricing_model to "Custom Quote".
"""

def save_tools(tools_list: list) -> None:
    with open("tools.json", "w", encoding="utf-8") as f:
        json.dump(tools_list, f, indent=2, ensure_ascii=False)

def pick_active_flash_model() -> str:
    resp = requests.get(f"{BASE_URL}/models?key={GEMINI_API_KEY}", timeout=20)
    resp.raise_for_status()
    models = resp.json().get("models", [])
    excluded = ("omni", "exp", "image", "audio", "tts", "thinking", "computer")
    candidates = [
        m["name"] for m in models
        if "flash" in m["name"].lower()
        and not any(bad in m["name"].lower() for bad in excluded)
        and "generateContent" in m.get("supportedGenerationMethods", [])
    ]
    if not candidates:
        raise RuntimeError(f"No standard flash model found. Available: {[m['name'] for m in models]}")
    lite = [c for c in candidates if "lite" in c.lower()]
    chosen = sorted(lite, reverse=True)[0] if lite else sorted(candidates, reverse=True)[0]
    print(f"Using active model: {chosen}")
    return chosen

def enrich_tool(model_name: str, tool_name: str) -> dict:
    url = f"{BASE_URL}/{model_name}:generateContent?key={GEMINI_API_KEY}"
    payload = {
        "contents": [{
            "parts": [{"text": PROMPT_TEMPLATE.format(tool_name=tool_name, today=str(date.today()))}]
        }],
        "generationConfig": {
            "temperature": 0.1,
            "responseMimeType": "application/json"
        }
    }
    retryable_codes = {429, 500, 502, 503, 504}
    for attempt in range(5):
        resp = requests.post(url, json=payload, timeout=35)
        if resp.status_code in retryable_codes:
            wait = 20 * (attempt + 1)
            print(f"HTTP {resp.status_code} on {tool_name} (attempt {attempt + 1}/5). Waiting {wait}s...")
            time.sleep(wait)
            continue
        resp.raise_for_status()
        raw_text = resp.json()["candidates"][0]["content"]["parts"][0]["text"]
        return json.loads(raw_text)
    raise RuntimeError(f"Exceeded retries on {tool_name} after repeated temporary errors")

def main():
    model_name = pick_active_flash_model()

    with open("tools.json", "r", encoding="utf-8") as f:
        existing = json.load(f)

    existing_names = {item["name"].lower() for item in existing}
    added_count = 0

    for candidate in CANDIDATE_TOOLS:
        try:
            enriched = enrich_tool(model_name, candidate)
        except Exception as exc:
            print(f"Skipped {candidate} due to error: {exc}")
            save_tools(existing)
            continue

        if enriched["name"].lower() not in existing_names:
            existing.append(enriched)
            existing_names.add(enriched["name"].lower())
            added_count += 1
            save_tools(existing)
            print(f"Added & saved: {enriched['name']}")
        time.sleep(12)

    save_tools(existing)
    print(f"Done. Added {added_count} new tools. Total: {len(existing)}")

if __name__ == "__main__":
    main()
