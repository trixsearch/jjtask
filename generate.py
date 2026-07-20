"""
generate.py
-----------
Reads test.json, fills every placeholder in COMPANY_SUPPORT.docx,
and writes the result to  output_<beneficiary_name>.docx

Usage:
    python3 generate.py                        # uses test.json
    python3 generate.py path/to/custom.json    # uses a different json file
"""

import json
import re
import sys
import os
from docx import Document
from docx.oxml.ns import qn


# ── 1. Load config ────────────────────────────────────────────────────────────

json_file    = sys.argv[1] if len(sys.argv) > 1 else "test.json"
template     = "COMPANY_SUPPORT.docx"

with open(json_file) as f:
    cfg = json.load(f)


# ── 2. Build the placeholder → replacement map ────────────────────────────────

name   = cfg["beneficiary_name"]
gender = cfg.get("gender", "her").lower().strip()

replacements = {
    # Pronouns (derived from gender)
    "BENEFICIARY_INDIVIDUAL__HIS_OR_HER": "his"  if gender == "his" else "her",
    "BENEFICIARY_INDIVIDUAL__HIM_OR_HER": "him"  if gender == "his" else "her",
    "BENEFICIARY_INDIVIDUAL__HE_OR_SHE":  "he"   if gender == "his" else "she",

    # LCA / client chain
    "CURRENT_LCA__CLIENT_NAME":  cfg["client_name"],
    "CURRENT_LCA__VENDOR_NAMES": cfg["vendor_names"],
    "CURRENT_LCA__SALARY":       cfg["salary"],
    "CURRENT_LCA__SOC_CODE":     cfg["soc_code"],

    # Job
    "adddvfq":         cfg["job_title"],
    "OCCUPATION_NAME": cfg["occupation_name"],

    # Company
    "COMPANY_PROFILE":   cfg["company_profile"],
    "TEST ORGANIZATION": cfg["petitioner_name"],

    # Education
    "Silicon Valley University": cfg["university_name"],
    "Master of Science":         cfg["degree_name"],
    "Computer Science":          cfg["degree_field"],
    "Bachelors":                 cfg["min_degree"],

    # Work location
    "a, s, f, Alaska, United States, 12345": cfg["work_location"],

    # Pay
    "Yearly": cfg["pay_basis"],
    "Year":   cfg["pay_period"],

    # Signatory
    "Ajitha Robin": cfg["signatory_name"],
    "Test Manager": cfg["signatory_title"],

    # Date
    "April 08, 2026": cfg["letter_date"],
}

# Titled beneficiary name: "Ms. Jane Doe" or "Mr. John Doe"
mr_or_ms    = "Mr." if gender == "his" else "Ms."
titled_name = f"{mr_or_ms} {name}"

# Regex matches "BENEFICIARY_INDIVIDUAL__MR_OR_MS" + optional trailing name
_BENE_RE = re.compile(
    r"BENEFICIARY_INDIVIDUAL__MR_OR_MS(?:\s+[A-Za-z][A-Za-z\s\.]*)?",
    re.IGNORECASE,
)


# ── 3. Apply replacements to a text string ────────────────────────────────────

def fill(text: str) -> str:
    text = _BENE_RE.sub(titled_name, text)
    for old, new in replacements.items():
        if old in text:
            text = text.replace(old, new)
    return text


# ── 4. Walk every <w:t> node in the document XML ─────────────────────────────
#
#  Why raw XML walk instead of doc.paragraphs?
#  The template has one paragraph whose <w:t> node contains embedded <w:p> XML
#  as raw text (body child [58]).  Iterating doc.paragraphs misses that block.
#  Walking every <w:t> in the body covers paragraphs, tables, text boxes,
#  headers, footers, and that embedded-XML paragraph — all in one pass.

doc = Document(template)

for elem in doc.element.body.iter():
    if elem.tag == qn("w:t") and elem.text:
        filled = fill(elem.text)
        if filled != elem.text:
            elem.text = filled

# ── 5. Save ───────────────────────────────────────────────────────────────────

safe_name   = name.replace(" ", "_")
output_file = f"output_{safe_name}.docx"
doc.save(output_file)
print(f"Done -> {output_file}")
