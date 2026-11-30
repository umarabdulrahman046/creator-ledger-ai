# CreatorLedger AI

CreatorLedger AI is a creator-focused sponsorship contract, pricing, and FTC
disclosure review MVP. It turns a pasted brand offer into a risk audit, a
creator-specific fair-rate estimate, a milestone payout plan, and ready-to-send
counter-offer and export files.

## Architecture

- **Streamlit UI (`app.py`)** provides the dark fintech dashboard, creator
  metrics, sample deals, analysis tabs, editable counter-offer, and downloads.
- **Analysis layer** uses Google Gemini structured output (`DealAnalysis`,
  validated with Pydantic) when a Gemini API key is supplied. Without a key, a
  local rule-based analyzer extracts common contract terms for immediate demo
  and testing.
- **Pricing and safety layer** applies the configured CPM/engagement formula
  plus usage, exclusivity, and rush adjustments, then estimates payout fees,
  tax reserve, and deal safety.
- **Exports** generate a Markdown deal brief and CSV financial ledger directly
  in the browser; deal text and optional API key are handled within the app
  session.

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py --server.port 8501
```

Choose any of the three sample deals in the sidebar or paste a sponsorship
offer. An optional Gemini API key enables structured contract extraction;
without one, the deterministic local analyzer is available. Pricing and tax
figures are estimates, not legal, tax, or financial advice.

## AI & Tools Disclosure

- Google Gemini tries `gemini-3.1-flash`, then `gemini-3-flash`, and discovers
  an available Gemini Flash model if both preferred models return NOT_FOUND.
  It powers in-app structured contract analysis when the user provides an API
  key.
- Gemini assisted with system architecture planning.
- GitHub Copilot assisted with the Streamlit implementation and testing.
