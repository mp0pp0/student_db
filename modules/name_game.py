"""Students for the name game: each with a name and a photo, filtered by teacher and class."""

from __future__ import annotations

import json
import sqlite3
from typing import Any

ALL_CLASSES = "*"


def teachers(connection: sqlite3.Connection) -> list[str]:
    rows = connection.execute(
        "SELECT DISTINCT UPPER(TRIM(teachers_name)) FROM markbook_rows WHERE status != 'DELETE' ORDER BY 1"
    )
    return [name for (name,) in rows if name]


def classes(connection: sqlite3.Connection, teacher: str) -> list[str]:
    rows = connection.execute(
        "SELECT DISTINCT classname FROM markbook_rows "
        "WHERE status != 'DELETE' AND UPPER(TRIM(teachers_name))=? ORDER BY classname",
        (teacher.strip().upper(),),
    )
    return [name for (name,) in rows if name]


def students(
    connection: sqlite3.Connection, teacher: str, classname: str = ALL_CLASSES, require_photo: bool = True
) -> tuple[list[dict[str, Any]], int]:
    """(cards, number left out for having no name or no photo).

    With require_photo False every student is included.

    One card per student, however many of the teacher's classes they are in.
    ALL_CLASSES takes students from every one of those classes.
    """
    query = (
        "SELECT id, school_id, classname, row_data_json, length(image_data) FROM markbook_rows "
        "WHERE status != 'DELETE' AND UPPER(TRIM(teachers_name))=?"
    )
    values = [teacher.strip().upper()]
    if classname != ALL_CLASSES:
        query += " AND classname=?"
        values.append(classname)

    found: dict[str, dict[str, Any]] = {}
    for row_id, school_id, row_class, payload, image_size in connection.execute(query + " ORDER BY id", values):
        data = json.loads(payload)
        card = found.setdefault(
            str(school_id), {"school_id": str(school_id), "forename": "", "surname": "", "classes": set(), "photo": None}
        )
        card["forename"] = str(data.get("Forename") or "").strip() or card["forename"]
        card["surname"] = str(data.get("Surname") or "").strip() or card["surname"]
        card["classes"].add(row_class)
        if image_size:
            card["photo"] = row_id  # the latest row that has one

    cards = [
        {**card, "classes": ", ".join(sorted(card["classes"]))}
        for card in found.values()
        if not require_photo or (card["photo"] is not None and (card["forename"] or card["surname"]))
    ]
    cards.sort(key=lambda c: (c["classes"], c["surname"].casefold(), c["forename"].casefold()))
    return cards, len(found) - len(cards)
