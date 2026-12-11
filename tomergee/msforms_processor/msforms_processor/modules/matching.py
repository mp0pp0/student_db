import re
from collections import Counter


def name_words(value):
    text = re.sub(r"[^\w]+", " ", "" if value is None else str(value), flags=re.UNICODE)
    return Counter(word.casefold() for word in text.split() if word)


def matching_name(value):
    text = "" if value is None else str(value).strip()
    return re.sub(r"\s*\([^)]*\)\s*$", "", text).strip()


def normalize_classname(value):
    if value is None:
        return ""
    return re.sub(r"[_\s]+", "", str(value)).casefold()


def extract_classname(filename: str):
    match = re.search(r"(?<![A-Za-z0-9])(\d{1,2}[A-Z]\d)[_ ]([A-Za-z]+\d+)_(\w+)", filename, re.IGNORECASE)
    if not match:
        return None
    return f"{match.group(1)}{match.group(2)}_{match.group(3)}"


def extract_quiz_name(filename: str) -> str:
    name = filename.rsplit(".", 1)[0]
    return name.split("(", 1)[0].strip()
