import json
import os
from pydantic import BaseModel, Field
from pypdf import PdfReader


class ScenarioDrivers(BaseModel):
    rev_growth: float = Field(description="Annual revenue growth rate as decimal, e.g., 0.14 for 14%")
    ebitda_margin: float = Field(description="EBITDA margin as decimal, e.g., 0.22 for 22%")
    capex_pct_rev: float = Field(description="CapEx as % of revenue as decimal, e.g., 0.06 for 6%")
    rationale: str = Field(description="Concise 1-sentence justification citing management guidance")


class AIDealExtraction(BaseModel):
    bull: ScenarioDrivers
    base: ScenarioDrivers
    bear: ScenarioDrivers
    executive_summary: str = Field(description="3-sentence IB deal memo summary of growth trajectory and margin outlook")
    key_catalysts: list[str] = Field(description="3 bullet points on upside catalysts")
    key_risks: list[str] = Field(description="3 bullet points on downside risks")


def extract_pdf_text(uploaded_file, max_pages: int = 25) -> str:
    """Extract text from the first N pages of an uploaded earnings release or annual report PDF."""
    reader = PdfReader(uploaded_file)
    chunks = []
    for page in reader.pages[:max_pages]:
        txt = page.extract_text()
        if txt:
            chunks.append(txt)
    return "\n".join(chunks)[:35000]


def generate_ai_drivers(fin_data: dict, pdf_text: str = "", api_key: str = "") -> dict:
    """Use Gemini structured output to synthesize Bull/Base/Bear DCF drivers, with deterministic fallback."""
    d = fin_data["defaults"]
    key = api_key.strip() or os.getenv("GEMINI_API_KEY", "")

    if key:
        try:
            from google import genai
            from google.genai import types

            client = genai.Client(api_key=key)
            prompt = f"""
You are a Vice President in Investment Banking building a 5-year DCF model for {fin_data['name']} ({fin_data['ticker']}).
Historical Base Metrics:
- Historical Median Revenue Growth: {d['rev_growth']:.1%}
- Latest EBITDA Margin: {d['ebitda_margin']:.1%}
- Latest CapEx % of Revenue: {d['capex_pct']:.1%}
- Computed WACC: {fin_data['wacc']:.1%}

Management Report / Filing Excerpt:
{pdf_text if pdf_text else "No PDF uploaded. Infer realistic institutional Bull, Base, and Bear operating cases anchored on the historical metrics above."}

Return realistic Bull, Base, and Bear operating assumptions (as decimals) and a crisp IB deal memo summary.
"""
            response = client.models.generate_content(
                model="gemini-2.5-flash",
                contents=prompt,
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    response_schema=AIDealExtraction,
                    temperature=0.2,
                ),
            )
            parsed = json.loads(response.text)
            parsed["ai_powered"] = True
            return parsed
        except Exception as e:
            fallback_note = f"AI API fallback triggered ({e}); calibrated from historical financial ratios."
    else:
        fallback_note = "Calibrated directly from historical 3-statement ratios (add Gemini API key for PDF guidance extraction)."

    return {
        "ai_powered": False,
        "bull": {
            "rev_growth": round(min(d["rev_growth"] + 0.035, 0.35), 4),
            "ebitda_margin": round(min(d["ebitda_margin"] + 0.025, 0.60), 4),
            "capex_pct_rev": round(max(d["capex_pct"] - 0.005, 0.01), 4),
            "rationale": f"Operating leverage expansion and faster volume realization. ({fallback_note})",
        },
        "base": {
            "rev_growth": round(d["rev_growth"], 4),
            "ebitda_margin": round(d["ebitda_margin"], 4),
            "capex_pct_rev": round(d["capex_pct"], 4),
            "rationale": f"Continuation of trailing multi-year median growth and steady margins. ({fallback_note})",
        },
        "bear": {
            "rev_growth": round(max(d["rev_growth"] - 0.04, 0.02), 4),
            "ebitda_margin": round(max(d["ebitda_margin"] - 0.03, 0.04), 4),
            "capex_pct_rev": round(min(d["capex_pct"] + 0.01, 0.25), 4),
            "rationale": f"Input cost inflation and top-line demand deceleration. ({fallback_note})",
        },
        "executive_summary": (
            f"{fin_data['name']} ({fin_data['ticker']}) is modeled over a 5-year explicit DCF forecast anchored on "
            f"a {d['rev_growth']:.1%} Base revenue growth rate and {d['ebitda_margin']:.1%} EBITDA margin, discounted at a "
            f"CAPM-derived WACC of {fin_data['wacc']:.2%}."
        ),
        "key_catalysts": [
            "Operating margin expansion from fixed-cost absorption and product mix improvement",
            "Sustained free cash flow conversion enabling organic CapEx self-funding",
            "Multiple re-rating potential if ROE/ROIC outperforms sector peers",
        ],
        "key_risks": [
            "Raw material or wage inflation compressing EBITDA margins below Base assumptions",
            "Higher-for-longer interest rates elevating WACC and discounting terminal value",
            "Working capital lock-up during revenue scaling phases",
        ],
    }