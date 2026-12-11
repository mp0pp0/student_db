from __future__ import annotations

import re
from collections import Counter
from typing import Any


def remove_parenthetical_suffix(value: Any) -> str:
    return re.sub(r"\s*\([^)]*\)\s*$", "", str(value or "")).strip()


def name_word_counter(value: Any) -> Counter[str]:
    text = remove_parenthetical_suffix(value)
    return Counter(re.findall(r"[A-Za-z0-9]+", text.casefold()))


def normalize_classname(value: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(value or "").strip().casefold())


def match_name_to_school_id(name: Any, master_records: list[dict[str, Any]]) -> str | None:
    counter = name_word_counter(name)
    matches: set[str] = set()
    for record in master_records:
        master_name = f"{record.get('Forename', '')} {record.get('Surname', '')}"
        if counter == name_word_counter(master_name):
            school_id = record.get("school_id")
            if school_id is not None:
                matches.add(str(school_id).strip())
    return next(iter(matches)) if len(matches) == 1 else None
