import os
import json
from datetime import date
import requests

GEMINI_API_KEY = os.environ["GEMINI_API_KEY"]
BASE_URL = "https://generativelanguage.googleapis.com/v1beta"

CANDIDATE_TOOLS = [
    "Blue Dot (VAT & Tax Compliance AI)",
    "Numeric (AI Accounting Close & Flux Analysis)",
    "Digits (AI Accounting & Financial Reporting)",
    "Pilot (AI-Assisted Bookkeeping & Tax)",
    "FloQast (AI Accounting Close & Reconciliation)"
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

def pick_active_flash_model() -> str:
    resp = requests.get(f"{BASE_URL}/models?key={GEMINI_API_KEY}", timeout=20)
    resp.raise_for_status()
    models = resp.json().get("models", [])
    flash_candidates = [
        m["name"] for m in models
        if "flash" in m["name"].lower()
        and "generateContent" in m.get("supportedGenerationMethods", [])
    ]
    if not flash_candidates:
        raise RuntimeError(f"No generateContent flash model found. Available: {[m['name'] for m in models]}")
    # Prefer newest non-lite/standard flash model if multiple exist
    flash_candidates.sort(reverse=True)
    chosen = flash_candidates[0]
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
    resp = requests.post(url, json=payload, timeout=30)
    resp.raise_for_status()
    raw_text = resp.json()["candidates"][0]["content"]["parts"][0]["text"]
    return json.loads(raw_text)

def main():
    model_name = pick_active_flash_model()

    with open("tools.json", "r", encoding="utf-8") as f:
        existing = json.load(f)

    existing_names = {item["name"].lower() for item in existing}

    for candidate in CANDIDATE_TOOLS:
        enriched = enrich_tool(model_name, candidate)
        if enriched["name"].lower() not in existing_names:
            existing.append(enriched)
            print(f"Added: {enriched['name']}")

    with open("tools.json", "w", encoding="utf-8") as f:
        json.dump(existing, f, indent=2, ensure_ascii=False)

if __name__ == "__main__":
    main()
