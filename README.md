# CreatorLedger AI

CreatorLedger AI is a creator-focused sponsorship contract, pricing, and FTC
disclosure review MVP. It turns a pasted brand offer into a risk audit, a
creator-specific fair-rate estimate, a milestone payout plan, and ready-to-send
counter-offer and export files.

## Architecture

- **Streamlit UI (`app.py`)** provides the dark fintech dashboard, creator
  metrics, sample deals, fee-breakdown chart, severity-coded risk cards,
  editable counter-offer, and financial exports.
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
- **Contract uploads** extract text from PDF, DOCX (including table text), and
  TXT files, then populate the analysis input. The audit also pairs detected
  contract risks with creator-friendly clause redlines.

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py --server.port 8501
```

Choose any of the three sample deals in the sidebar, paste a sponsorship offer,
or upload a PDF, DOCX, or TXT contract. An optional Gemini API key enables
structured contract extraction; without one, the deterministic local analyzer
is available. Pricing and tax figures are estimates, not legal, tax, or
financial advice.

## AI & Tools Disclosure

- Google Gemini dynamically discovers Gemini Flash models available to the
  user's API key, filters out models that do not support content generation,
  and tries them until one succeeds. It powers in-app structured contract
  analysis when the user provides an API key.
- Gemini assisted with system architecture planning.
- GitHub Copilot assisted with the Streamlit implementation and testing.
