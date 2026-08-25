import re

from . import config


def classify_email(subject: str, body: str) -> bool:
    text = f"{subject}\n{body}"
    has_token = re.search(config.DOCKET_TOKEN_PATTERN, text, re.IGNORECASE) is not None
    has_keyword = any(keyword in text.lower() for keyword in config.CONTEXT_KEYWORDS)
    return has_token and has_keyword
