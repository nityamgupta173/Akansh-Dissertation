# HADP Unit Performance (FMS problem statement 2027)

This folder is separate from the dissertation. It answers the GDI/FMS case "HADP Unit Performance: assessing performance to maximise impact", using the dummy OTA dataset (86,674 units).

| File | What it is |
|---|---|
| `HADP_Unit_Performance_Model.xlsx` | The Excel submission in the company format. **Sheet1** reproduces `Format_Excel_Output_.xlsx`: GDI logo, candidate fields in row 2, and a blue band and bordered grid in B6:K568. The 16 output sections inside the grid are all live formulas. The calculation sheets follow: README, Inputs, Slide_Numbers, Portfolio, Patterns, Tiers, Reallocation, DQ, Activity, Peers, Top_Bottom and Data (about 2.1M formulas) |
| `HADP_Unit_Performance_OnePager.pptx` | Title slide, the one-page answer, and an end slide. Port the middle slide into the competition template |
| `HADP_Unit_Performance_OnePager.pdf` | PDF preview of the same deck |
| `src/` | Scripts that rebuild the model and the deck. Also holds the company format file and the exported slide figures |

Before submitting, fill in Sheet1 cells E2 (name), H2 (e-mail) and K2 (contact), using the same details as on the recruitment form.

## Rebuilding
```bash
python3 src/build_xlsx.py <HADP_Unit-wise_data.xlsx> model.xlsx src/Format_Excel_Output_.xlsx   # raw OTA export + company format → formula workbook
python3 <xlsx-skill>/scripts/recalc.py model.xlsx 600                                            # LibreOffice recalculation (~5 min)
python3 src/export_nums.py model.xlsx src/                                                       # writes nums.json + swaps.json
NODE_PATH=<dir with pptxgenjs>/node_modules node src/build_deck.js "$PWD/deck.pptx" <pptx-skill>/scripts/apply_theme.js
```

`src/output_sheet.py` builds Sheet1. `src/build_xlsx.py` builds every other sheet and calls it. `src/archetype.py` holds the activity-to-unit-type rules.
