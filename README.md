# VRFB Comparison Report Builder (Nafion 117 reference included)

Run locally:

```powershell
python -m venv .venv
.venv\\Scripts\\Activate.ps1
pip install -r requirements.txt
streamlit run app.py
```

Upload a raw Arbin `.xlsx` workbook. The app detects charge/discharge step IDs using current polarity and calculates capacity and energy by trapezoidal integration.

Nafion 117 reference values and cycle-wise standard deviations are embedded in `processor.py`, transcribed from the supplied screenshots. The app plots the uploaded sample against Nafion 117 by default. The efficiency error bars use the 15 individual SD values for EE, CE and VE; discharge-capacity error bars use the 15 capacity SD values.

**Error-bar provenance:** Nafion discharge-capacity, EE, CE and VE error bars use the cycle-specific SD values supplied in the reference tables. The raw uploaded sample is a single series, so its SD/error bars are not invented. To show sample error bars, provide replicate test data and calculate per-cycle SD from replicates. The CE cycle-14 negative SD entry in the screenshot appears inconsistent with its positive SD; the code uses the positive value 0.40 symmetrically and should be checked against the source workbook.

Validate the processing calculations against the lab's approved Excel macro before using generated reports as controlled records.
