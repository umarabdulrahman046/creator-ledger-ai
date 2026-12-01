# CreatorLedger AI

CreatorLedger AI is a **Bloomberg Terminal for Creators**: a three-pane
sponsorship deal cockpit for contract ingestion, audience-aware brand safety,
fair-rate valuation, risk redlines, negotiation scenarios, and financial
exports.

## Architecture

- **Cockpit UI (`app.py`)** combines a creator persona sidebar, a contract
  ingestion workspace, and a live intelligence report with verdict, risk, and
  counter-offer tabs.
- **Analysis layer** uses Google Gemini structured output (`DealAnalysis`,
  validated with Pydantic) when a Gemini API key is supplied. Without a key, a
  local rule-based analyzer extracts common contract terms for immediate demo
  and testing. Uploaded PDF, DOCX, and TXT files are extracted locally.
- **Pricing and safety layer** applies the configured CPM/engagement formula
  plus usage, exclusivity, and rush adjustments; it also calculates effective
  CPM, verdict bands, what-if negotiation value, and audience/category safety.
- **Risk analysis** scans perpetual and irrevocable clauses, FTC disclosures,
  payment delays, exclusivity, morality language, and creator-safe redlines.
- **Exports** generate an in-memory PDF intelligence report, Markdown deal
  brief, and CSV financial ledger.

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py --server.port 8501
```

Set your views, engagement, CPM, audience, and category in the sidebar. Choose
a sample offer, randomize a contract, paste deal text, or upload PDF, DOCX, or
TXT. An optional Gemini API key enables structured extraction; otherwise the
deterministic local analyzer is available. Pricing and tax figures are
estimates, not legal, tax, or financial advice.

## AI & Tools Disclosure

- Google Gemini dynamically discovers Gemini Flash models available to the
  user's API key and tries compatible models until one succeeds. It powers
  in-app structured contract analysis when the user provides an API key.
- Gemini assisted with system architecture planning.
- GitHub Copilot assisted with the Streamlit implementation and testing.
