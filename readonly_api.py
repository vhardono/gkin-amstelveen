"""Helpers for the read-only portal API used by Muse reminders.

The API itself lives in app.py. This module stays dependency-free so the
auth and row-matching logic can be unit-tested without importing the
whole Flask application.
"""

import hmac
from datetime import date


def extract_api_token(authorization_header, x_api_token_header):
    """Return the presented token from Authorization or X-API-Token."""
    if x_api_token_header:
        return x_api_token_header.strip()
    if authorization_header:
        parts = authorization_header.strip().split(None, 1)
        if len(parts) == 2 and parts[0].lower() == "bearer":
            return parts[1].strip()
    return ""


def is_valid_api_token(presented, expected):
    """Constant-time token check. No expected token means API disabled."""
    if not expected or not presented:
        return False
    return hmac.compare_digest(presented, expected)


def _parse_date(value):
    if not value:
        return None
    try:
        return date.fromisoformat(str(value)[:10])
    except ValueError:
        return None


def row_applies_to_date(row, service_date):
    """Whether a mededelingen editor row applies to a service date.

    A row applies when its event date is the service date, or when the
    service date falls inside its first/last date window. Rows without
    any dates are treated as applying (they are usually standing items),
    so reminder matching never silently drops them.
    """
    # The first/last window is when the announcement runs; event_date is
    # when the event itself happened (e.g. date of death for an
    # overlijdensbericht announced the following Sundays). Either match
    # counts, so a row inside its announcement window applies even when
    # its event date is in the past.
    first_date = _parse_date(row.get("first_date"))
    last_date = _parse_date(row.get("last_date"))
    if first_date is not None or last_date is not None:
        if first_date is not None and service_date < first_date:
            pass
        elif last_date is not None and service_date > last_date:
            pass
        else:
            return True

    event_date = _parse_date(row.get("event_date"))
    if event_date is not None:
        return event_date == service_date

    return first_date is None and last_date is None


# Fields that are safe/useful to expose through the read-only API.
# Local filesystem paths (image_path, images[].path) are deliberately
# excluded.
ROW_FIELDS = (
    "row_index",
    "category",
    "type",
    "nl",
    "id",
    "nl_title",
    "nl_body",
    "id_title",
    "id_body",
    "voorlezen_nl",
    "voorlezen_id",
    "first_date",
    "last_date",
    "event_date",
    "source",
    "status",
    "image_url",
    "image_name",
)


def sanitize_row(row, service_date):
    """Return a read-only API view of one mededelingen editor row."""
    clean = {field: row.get(field, "") for field in ROW_FIELDS}
    clean["has_image"] = bool(row.get("image_url") or row.get("images"))
    clean["applies_to_service"] = row_applies_to_date(row, service_date)
    return clean
