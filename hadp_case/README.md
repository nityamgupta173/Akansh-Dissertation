# HADP Unit Performance (FMS problem statement 2027)

This folder is separate from the dissertation. It answers the GDI/FMS case "HADP Unit Performance: assessing performance to maximise impact", using the dummy OTA dataset (86,674 units).

| File | What it is |
|---|---|
| `HADP_Unit_Performance_OnePager.pptx` | Title slide, the one-page answer, and an end slide. Port the middle slide into the competition template |
| `HADP_Unit_Performance_OnePager.pdf` | PDF preview of the same deck |
| `HADP_Unit_Performance_Model.xlsx` | Excel model with live formulas (about 2.1M of them). Every slide number is linked in the sheet `Slide_Numbers` |
| `src/` | Scripts that rebuild the model and the deck |

## Rebuilding
```bash
python3 src/build_xlsx.py <HADP_Unit-wise_data.xlsx> model.xlsx      # raw OTA export → formula workbook
python3 <xlsx-skill>/scripts/recalc.py model.xlsx 600                 # LibreOffice recalculation (~4 min)
python3 src/export_nums.py model.xlsx src/                            # writes nums.json + swaps.json
NODE_PATH=<dir with pptxgenjs>/node_modules node src/build_deck.js "$PWD/deck.pptx" <pptx-skill>/scripts/apply_theme.js
```
