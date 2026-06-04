# HELOC Trustee Config Generator

A Streamlit app that converts a monthly **Achieve / Freedom Financial HELOC** trustee Excel report into the downstream trustee-config JSON shape.

Supported deals (auto-detected from `Report!A1`):

| Deal             | Tranche layout            |
| ---------------- | ------------------------- |
| ACHM 2023-HE1    | A / B / C / **CE-I + CE-P** / FR / R |
| ACHM 2023-HE2    | A / B / C / **D** / **XS** / FR / R  |
| ACHM 2024-HE1    | A / B / C / **D Note** / **XS** / FR / R |
| ACHM 2024-HE2    | A / B / C / **D Note** / **XS** / FR / R |
| ACHM 2025-HE1    | A / B / C / **D Note** / **XS** / FR / R |
| FREED 2022-HE1   | A / B / C / **CE-I + CE-P** / FR / R *(experimental)* |

---

## Quickstart

```bash
pip3 install -r requirements.txt
python3 -m streamlit run heloc_trustee_config_app.py
```

Open <http://localhost:8501> (or whichever port Streamlit picks).

---

## How it works

1. **Upload** a monthly trustee report (`.xlsx`) from the sidebar.
2. Click **▶️ Create Config** — the app reads the workbook, builds the JSON, and shows a confirmation pop-up.
3. **Download** the JSON from the sidebar button.

The app expects the standard sheet names:

- `Report` — summary, tranches, OC, reserve, triggers, cumulative loss
- `Waterfall` — Priority of Payments, fees, CE Interest / Principal components
- `dv01_report` — cashflow detail, DPD buckets, pool balance roll
- `Net_WAC` — interest distribution + cumulative interest shortfalls

All extraction is **label-driven** so the parser tolerates row-position shifts between deal variants.

---

## Field mappings

| Config field                       | Source                                                                 |
| ---------------------------------- | ---------------------------------------------------------------------- |
| `distributionDate`                 | `Report!C10` (rolled to next business day)                             |
| `collectionPeriod`                 | Calendar month **before** the distribution month                       |
| `requiredOC`                       | `Report` "Required Overcollateralization Amount" → col C               |
| `endingOC`                         | `Report` "End of Period OC amount" → col H                             |
| `reserveFundRequiredAmount`        | `Report` "Reserve Requirement" → col L (within Reserve Account block)  |
| `endingReserveFundAmount`          | `Report` "Ending Balance" → col L (within Reserve Account block)       |
| `cumulativeNetDefaultAmount` / `Ratio` | `Report` "Cumulative Net Loss ($)" / "Cumulative Net Loss (%)"     |
| `amortizationEventTrigger`         | Constant `0.025` (deal-document defined)                               |
| `amortizationEventTriggerEvent`    | Derived from the Delinquency Trigger result                            |
| `tranches[A/B/C].interestPayment`  | `Waterfall` "Class X Noteholders Interest" → col F                     |
| `tranches[A/B/C].principalPayment` | `Waterfall` "Class X Noteholders Principal Distribution" → col F       |
| `tranches[CE-I].interestPayment`   | `Waterfall` "CE Interest Component" → "Interest Paid" col              |
| `tranches[CE-I].interestShortfall` | `Net_WAC` "Class CE/XS" → "Total Remaining Interest Shortfall" col F   |
| `tranches[CE-P].principalPayment`  | `Report` "Class CE" row → col G (Principal Distribution)               |
| `tranches[CE-P].principalWritedown`| `Report` "Class CE" row → col H (Realized Losses)                      |
| `tranches[XS].interestPayment`     | `Waterfall` "Class XS Payment Amount" → col F                          |
| `tranches[XS].interestShortfall`   | `Net_WAC` "Class XS" → "Total Remaining Interest Shortfall" col F      |
| `collateral.delinquent`            | Σ of 60–89, 90–119, 120+ DPD balances in `dv01_report`                 |
| `fees`                             | `Waterfall` priority-of-payments block (cols C/F)                      |

---

## Project structure

```
├── heloc_trustee_config_app.py   # Streamlit app — extraction + UI
├── requirements.txt              # streamlit, openpyxl, pandas
├── README.md                     # this file
└── .gitignore                    # blocks *.xlsx, secrets, local backups
```

---

## Security notes

- **Never commit `.xlsx` files** — `.gitignore` blocks them; trustee reports contain sensitive data
- Use a **private** repo for any deployment with shared secrets
