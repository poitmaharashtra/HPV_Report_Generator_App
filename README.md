# HPV Vaccination Report Generator

## Upload these three Excel files
1. Daily HPV report
2. Cumulative HPV report
3. Master Template Excel

## Master Template format
- First worksheet is used.
- Column A: district name.
- Column B: target population.
- District data starts at Excel row 4.
- This matches the layout of the current Master Google Sheet template.

## District alias
Ahmednagar and Ahilyanagar are matched as the same district. The PDF always displays **Ahilyanagar**.

## Report calculations
- Vaccinated Today comes from the Daily file.
- If a district is missing from the Daily file, its value is zero.
- Every Master Template district must be present in the Cumulative file; otherwise the app shows an error.
- Coverage = Cumulative Vaccinated / Target.
- State Total is calculated from all districts.
- Districts are sorted from lowest to highest coverage.

## Run on your computer
Install Python 3.10+ and run:

```bash
pip install -r requirements.txt
streamlit run app.py
```

Open the local URL shown in the terminal.

## Privacy
Uploads are processed in memory by the app and are not saved to Google Drive. If hosted online, files still pass through the hosting provider while being processed. Use private, access-controlled hosting for confidential programme data. Do not use a public app link for non-public data.
