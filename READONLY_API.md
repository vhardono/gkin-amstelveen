# Read-only API for Muse reminders

Lets Muse check, before sending a reminder, whether a checklist item is
already ticked and whether a mededeling has already been inserted in the
portal — so reminders only cover what is still outstanding. The API is
read-only: it cannot change ticks, rows, or anything else.

## Endpoint

```
GET /api/readonly/service/<YYYY-MM-DD>
Authorization: Bearer <MUSE_READONLY_API_TOKEN>
```

Response:

```json
{
  "service_date": "2026-12-20",
  "checklist": {"sun1": true, "fri2": false},
  "mededelingen": [
    {
      "row_index": 3,
      "category": "regionale",
      "type": "flyer",
      "nl_title": "...",
      "first_date": "2026-12-13",
      "last_date": "2026-12-20",
      "event_date": "",
      "status": "...",
      "has_image": true,
      "applies_to_service": true
    }
  ],
  "mededelingen_applicable_count": 1,
  "mededelingen_error": null
}
```

`applies_to_service` is true when the row's event date is the service
date, when the service date falls inside its first/last date window, or
when the row has no dates (standing item). All rows for the year are
returned, so callers can also match items inserted for a future date.

## Setup

1. Generate a long random token, for example:
   `python3 -c "import secrets; print(secrets.token_urlsafe(32))"`
2. Set it as the `MUSE_READONLY_API_TOKEN` environment variable in the
   deployment (Fly/Railway). When the variable is unset, the endpoint
   returns `503` and is effectively disabled.
3. Give the same token to Muse through the secure credential flow —
   never paste it in chat, commit it, or put it in the repo.
4. Deploy.

To rotate the token, change the environment variable and give Muse the
new value; the old token stops working immediately.

## Checklist API hardening

The existing `/api/checklist/...` endpoints previously had no login
check. They now require either a normal portal session or (for reads
only) the read-only token. Writes always require a portal session, so
the read-only token can never change ticks.

Deployed via GitHub Actions on push to main.
