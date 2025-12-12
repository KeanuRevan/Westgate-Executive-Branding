import re

address_pattern = re.compile(r"""
(
    # Street addresses (common worldwide patterns)
    \d{1,6}\s+[A-Za-z0-9.,'’\-\s]+
    (?:Street|St|Avenue|Ave|Road|Rd|Boulevard|Blvd|Lane|Ln|Drive|Dr|
       Court|Ct|Square|Sq|Trail|Trl|Parkway|Pkwy|Circle|Cir|
       Way|Place|Pl|Terrace|Ter|Highway|Hwy|Close|Crescent|Cres|Row|Alley|Ally)\b

  | # US ZIP (12345 or 12345-6789)
    \b\d{5}(?:-\d{4})?\b

  | # Canada postal (K1A 0B1)
    \b[ABCEGHJ-NPRSTVXY]\d[ABCEGHJ-NPRSTV-Z][ -]?\d[ABCEGHJ-NPRSTV-Z]\d\b

  | # UK postcodes (SW1A 1AA)
    \b[A-Z]{1,2}\d[A-Z\d]?\s?\d[A-Z]{2}\b

  | # Australia (e.g., 2000, 4006)
    \b\d{4}\b

  | # General Europe (NL 1234 AB, DE 12345, FR 75008, etc.)
    \b\d{4,5}(?:\s?[A-Z]{2})?\b

  | # India PIN codes (6 digits)
    \b\d{6}\b
)
""", re.VERBOSE | re.IGNORECASE)

text = """
Send mail to 123 Main St, Halifax, NS B3H 4R2.
Or reach us at 1600 Pennsylvania Avenue, Washington, DC 20500.
London office: 10 Downing St, SW1A 2AA.
at Southlake, TX 76092
"""

cleaned = re.sub(address_pattern, "", text)
print(cleaned)
