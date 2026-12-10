# Cleanaway and EQT: a shadow independent expert's report

In August 2026 EQT Infrastructure agreed to buy Cleanaway Waste Management (ASX: CWY) for A$3.095 cash per share. Before the scheme booklet comes out, I built the report an independent expert would write, using only public information and the ASIC RG 111 framework.

- **Read the report:** [Cleanaway_Shadow_IER.pdf](Cleanaway_Shadow_IER.pdf)
- **Model:** [Cleanaway_Shadow_IER_Model.xlsx](Cleanaway_Shadow_IER_Model.xlsx)

## Conclusion

| | |
| --- | --- |
| Assessed value (control basis) | A$2.80 to A$3.50 per share |
| Scheme consideration | A$3.095 |
| Position in range | 42% of the way up |
| DCF base case | A$2.91 (WACC 7.6%, terminal growth 3.0%) |
| Implied EV / FY26 underlying EBIT | 19.6x |
| Premium to undisturbed price | 30.6% |
| Opinion | **Fair and reasonable** |

![Football field](charts/football_field.png)

## What's in the model

Ten tabs, every number linked back to a sourced input (blue = input, black = formula, yellow = judgement):

- **Historicals:** FY25 and FY26 statements, tied to the annual report
- **Forecast:** a 10-year driver-based forecast; FY27 lands inside every guidance item
- **WACC:** CAPM with an asset beta relevered at target gearing
- **DCF:** mid-year discounting, Gordon growth terminal value, sensitivity grid
- **Comps:** seven listed waste peers
- **Precedents:** comparable waste takeovers, on a pre-AASB 16 basis
- **LBO:** what EQT can afford to pay at a 10 to 12% IRR
- **Valuation Summary:** the football field

`build_model.py` regenerates the workbook with openpyxl. Recalculated in LibreOffice with zero formula errors.

## Limitations

Public data only, so there are no management forecasts. Lease interest is estimated. The beta is a judgement call: 0.55 instead of 0.50 takes about 25c off the DCF value. This is an independent learning exercise, not financial advice.

*Aneeq Mohamed, UNSW Economics (Econometrics and Finance), December 2026*
