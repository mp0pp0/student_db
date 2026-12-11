from datetime import datetime

import openpyxl
from dateutil import parser as date_parser


def actual_datetime(value):
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.replace(tzinfo=None)
    if isinstance(value, (int, float)):
        try:
            parsed = openpyxl.utils.datetime.from_excel(value)
            return parsed.replace(tzinfo=None) if isinstance(parsed, datetime) else None
        except (TypeError, ValueError, OverflowError):
            return None
    text = str(value).strip()
    if not text:
        return None
    try:
        return date_parser.parse(text).replace(tzinfo=None)
    except (ValueError, OverflowError, TypeError):
        return None


def choose_submission(responses):
    timestamped = []
    unreadable = []
    for response in responses:
        timestamp = actual_datetime(response.get("Completion time"))
        if timestamp is None:
            unreadable.append(response)
        else:
            timestamped.append((timestamp, response))

    if timestamped:
        latest = max(timestamp for timestamp, _ in timestamped)
        latest_responses = [response for timestamp, response in timestamped if timestamp == latest]
        if unreadable:
            return None, "Ambiguous latest submission: missing or unreadable Completion time prevents determining the latest submission"
        if len(latest_responses) != 1:
            return None, "Ambiguous latest submission: Completion time is tied"
        return latest_responses[0], None
    if unreadable:
        return None, "Ambiguous latest submission: Completion time is missing or unreadable"
    return None, "Ambiguous latest submission: no usable submissions"
