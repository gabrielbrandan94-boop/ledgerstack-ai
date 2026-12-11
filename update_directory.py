import os
import json
import csv
from datetime import datetime
from google import genai

client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])

PROMPT = """
You are a senior accounting technology analyst advising US CPA and bookkeeping firms.
Generate a JSON array of 15 verified, real-world AI software tools used in accounting, tax, audit, AP/AR, and month-end close in 2026.

Return ONLY valid JSON (no markdown fences) where each object has these exact keys:
- "slug": url-friendly lowercase identifier (e.g., "vic-ai")
- "name": official software name
- "category": one of ["Accounts Payable", "Month-End Close", "Tax Research & Prep", "Bookkeeping Automation", "Audit & Compliance", "FP&A & Advisory"]
- "starting_price_usd": integer monthly starting price in USD
- "pricing_model": concise billing structure (e.g., "Per entity + volume tier, ~$450/mo typical")
- "hidden_costs": onboarding, implementation, or seat minimum notes
- "summary": 2-sentence objective summary of what it automates for a CPA firm
- "integrations": array of ERP/accounting integrations (e.g., ["QuickBooks Online", "NetSuite", "Xero", "Sage Intacct"])
- "security_compliance": array of verified certifications (e.g., ["SOC 2 Type II", "ISO 27001", "GDPR"])
- "ai_data_privacy": explicit note on whether client financial data is excluded from LLM training
- "implementation_time": realistic setup duration (e.g., "1-2 weeks with chart-of-accounts mapping")
- "roi_metric": concrete time or cost reduction benchmark reported by firms
- "target_firm_size": e.g., "10-100 staff CPA firms"
- "is_pro_only": boolean (set false for the first 4 tools, true for the remaining 11 tools)
- "last_verified": today's date in YYYY-MM-DD format
"""

def main():
    today = datetime.utcnow().strftime("%Y-%m-%d")
    response = client.models.generate_content(
        model="gemini-3.5-flash-lite",
        contents=PROMPT
    )
    raw = response.text.strip().removeprefix("```json").removesuffix("```").strip()
    tools = json.loads(raw)

    for item in tools:
        item["last_verified"] = today

    # 1. Guardar JSON publico para la web
    with open("tools.json", "w", encoding="utf-8") as f:
        json.dump(tools, f, indent=2, ensure_ascii=False)

    # 2. Generar CSV Pro enriquecido (listo para subir/sincronizar en Drive)
    csv_fields = [
        "name", "category", "starting_price_usd", "pricing_model", "hidden_costs",
        "summary", "integrations", "security_compliance", "ai_data_privacy",
        "implementation_time", "roi_metric", "target_firm_size", "last_verified"
    ]
    with open("pro_database.csv", "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=csv_fields)
        writer.writeheader()
        for t in tools:
            row = {k: t.get(k, "") for k in csv_fields}
            row["integrations"] = ", ".join(t.get("integrations", []))
            row["security_compliance"] = ", ".join(t.get("security_compliance", []))
            writer.writerow(row)

    # 3. Actualizar sitemap.xml automaticamente
    base_url = "https://ledgerstack-ai.vercel.app"
    urls = [f"  <url><loc>{base_url}/</loc><lastmod>{today}</lastmod><priority>1.0</priority></url>"]
    for t in tools:
        urls.append(f"  <url><loc>{base_url}/?tool={t['slug']}</loc><lastmod>{today}</lastmod><priority>0.8</priority></url>")

    sitemap = '<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n' + "\n".join(urls) + "\n</urlset>\n"
    with open("sitemap.xml", "w", encoding="utf-8") as f:
        f.write(sitemap)

if __name__ == "__main__":
    main()
