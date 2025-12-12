import re

phone_pattern = re.compile(r"""
(
    # International format e.g. +1 123 456 7890 or +44 20 1234 5678
    (\+\d{1,3}[\s-]?)? 

    # Optional parentheses for area code
    (\(?\d{1,4}\)?[\s.-]?)?

    # Main number parts
    (\d{1,4}[\s.-]?){2,4}

    # Optional extension e.g., x123 or ext123
    (\s*(ext|x|extension)\s*\d{1,5})?
)
""", re.VERBOSE)

# Example usage
text = """
Call me at (123) 456-7890 or 123-456-7890.
International: +1 123 456 7890, +44 20 1234 5678.
Extensions: 123-456-7890 x123, 123-456-7890 ext123
Simple: 1234567890
Hello: 782 234 6039
beep: 234.654.9038
"""

cleaned = re.sub(phone_pattern, "", text)
print(cleaned.strip())
