# Triune Takeoff — Style A (Final)

A Streamlit app to format raw mechanical/electrical takeoff spreadsheets into a **Triune-standard** export:
- Fixed column order
- Grouping: PRODUCT → BRAND → MODEL → TAG
- Subtotals: Model Total (peach, product/brand white), Product Total (green), Grand Total (blue)
- **No blank** rows after totals
- **All-left alignment**, thin borders, all black text
- **QTY**: comma format, and **gold highlight** on **detail rows only**
- No merged cells
- Preview first 200 rows
- Styled Excel + CSV downloads
- Optional **UNIT split** into a ZIP
- Optional filename scheme: `Takeoff_<ABBR>-<Project Name>.*` with customer checkboxes

## Run locally

```bash
pip install -r requirements.txt
streamlit run triune_app.py
```

## Deploy on Streamlit Cloud
1. Push this folder to GitHub
2. Create a new Streamlit app pointing to `triune_app.py`
3. Set Python version >= 3.10

## Customer Abbreviations
- Gustave Larson = GAL
- Southvac Systems = SS
- Midwest Mechanical Solutions = MMS
- Haldeman = HM
- Knape Associates = KA
- Knape Dallas = KAD
- Knape Houston = KAH
- Applied Product Solutions = APS

## Notes
- The app auto-detects your columns by name. Override mapping as needed in **"1) Column Mapping"**.
- If a **UNIT/UNITS** column exists, you can export per-unit styled files in a ZIP.
