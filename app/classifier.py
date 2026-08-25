import re

from . import config

_TOKEN_RE = re.compile(config.DOCKET_TOKEN_PATTERN, re.IGNORECASE)


def classify_email(subject: str, body: str) -> bool:
    text = f"{subject}\n{body}"
    has_token = _TOKEN_RE.search(text) is not None
    has_keyword = any(keyword in text.lower() for keyword in config.CONTEXT_KEYWORDS)
    return has_token and has_keyword
