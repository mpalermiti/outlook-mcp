"""What a meeting email is: an invitation, an answer or a cancellation, and to what.

An invitation reads like any other mail: a subject and a few lines from someone. Graph
says more on its ``eventMessage`` type, and a ``$select`` on messages reaches that only
through a cast. The mail reads pass it on as ``meeting``, so an invitation to a weekly
series isn't answered as a note about one evening.
"""

from __future__ import annotations

from typing import Any

_CAST = "microsoft.graph.eventMessage/"
# Added to a message `$select`. Graph takes it from a listing, a `$search` and a single
# read, and it says nothing on ordinary mail (tests/test_live_meeting_mail.py).
MEETING_SELECT = f"{_CAST}meetingMessageType,{_CAST}type"

INVITATION = "invitation"
SERIES = "series"

_WHAT = {
    "meetingRequest": INVITATION,
    "meetingCancelled": "cancellation",
    "meetingAccepted": "accepted",
    "meetingTenativelyAccepted": "tentative",  # Graph's spelling, live
    "meetingTentativelyAccepted": "tentative",  # and on one page of its documentation
    "meetingDeclined": "declined",
}
_OF = {
    "singleInstance": "one_meeting",
    "seriesMaster": SERIES,
    "occurrence": "one_day_of_series",
    "exception": "one_day_of_series",
}


def meeting_of(odata_type: Any, message_type: Any, event_type: Any) -> dict | None:
    """``{"what", "of"}`` for a meeting email, else ``None``.

    Read from Graph's types only, never the subject, which the sender chooses. ``of`` is
    left out when Graph didn't say, or the read didn't ask.
    """
    what = _WHAT.get(message_type) if isinstance(message_type, str) else None
    if what is None and str(odata_type or "").lower().endswith("eventmessagerequest"):
        what = INVITATION
    if what is None:
        return None
    of = _OF.get(event_type) if isinstance(event_type, str) else None
    return {"what": what, "of": of} if of else {"what": what}


def meeting_of_row(row: dict, *, yours: bool = False) -> dict | None:
    """``meeting_of`` for a message as Graph's JSON gives it. ``yours``: the owner sent it,
    so an invitation is theirs to change or cancel, not to answer."""
    found = meeting_of(row.get("@odata.type"), row.get("meetingMessageType"), row.get("type"))
    return {**found, "yours": True} if found and yours else found
