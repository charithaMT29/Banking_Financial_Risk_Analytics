# Testing and Limitations

## Automated checks

The tests cover:
- Part 1 workbook sheet/column contract.
- KPI values for the supplied Part 1 dataset.
- Branch and loan-category reconciliation to approved-loan totals.
- Reporting-date exclusion of future-due instalments.
- Risk summary structure and key financial logic.

Run with `python -m pytest -q`.

## Limitations

- The workbook contains synthetic data and fictional customers/branches.
- Repayment history is a rolling extract (July–December 2025); it is not a complete loan lifetime history.
- Outstanding amount is unpaid instalment balance only, not outstanding loan principal.
- Some customer values were imputed during Part 1 cleaning; related segment analysis should be interpreted cautiously.
- Date-review records are retained as `Review Required`; they should not be treated as confirmed credit-risk cases.
- AI output is qualitative and may be imperfect. All financial figures originate from Python calculations.
- Ollama must be running locally for AI narrative, recommendations and Q&A. Core data analysis and downloadable reports do not require the model.
