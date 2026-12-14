# Local AI Integration

The AI layer reuses the reference project's local Ollama integration and model setting: `qwen2.5:3b` at `http://localhost:11434/api/generate`.

## AI features
- Qualitative financial report narrative.
- Recommendations based on Python-generated findings.
- Financial question answering using calculated result context.

## Reliability controls
- Python calculates all numeric financial measures.
- AI context validation checks required KPI and summary fields.
- Branch and loan-category totals are reconciled against the approved portfolio KPIs before the report prompt is prepared.
- The prompt instructs the model not to invent figures, unsupported comparisons, or automated loan decisions.
- AI features require Ollama and the model to be running locally. The non-AI dashboard and report export remain available if Ollama is unavailable.
