import re

# Regex to match emails
email_pattern = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")

def remove_emails(text):
    return email_pattern.sub("", text)

# Test cases
emails = [
    "valid.email@example.com",  # Removed
    ".invalid@example.com",     # Removed
    "invalid.@example.com.",    # Removed
    "another.valid+email@example.co.uk",  # Removed
    "aaron_thomas@icloud.pm",
    "dan.targetman@gmail.com"        # Removed
]

for email in emails:
    print(f"Before: {email}")
    print(f"After:  {remove_emails(email)}\n")