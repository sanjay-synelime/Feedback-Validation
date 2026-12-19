# Feedback Validation Tool
Requires Python 3.10+.
Open a terminal in this folder and run:

    python -m pip install -r requirements.txt
    python -m streamlit run app.py

Upload the feedback workbook and changes workbook. Results are generated automatically. Download the Excel report using the button.

Retain: matches NAN key and characteristic, then compares PREVIOUS_VALUE to CURR_VALUE. Additional changes: parses characteristic-value pairs from NIQ comments, skips Okay as Placed. Case and outer whitespace are ignored; IN: prefix and trailing numeric characteristic IDs are removed. Missing keys, missing characteristics, unparsed comments and conflicting current values are flagged. Client feedback is not used. Additional comments are assumed to use comma or newline separators; unusual formats require manual review. Input workbooks are not modified.

Use only on an approved company device and in accordance with company data policies. No source workbooks are bundled.
# Feedback-Validation
