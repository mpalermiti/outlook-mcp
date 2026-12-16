"""``rest_of_series``: what answering one occurrence does to the others, in words.

What Outlook.com does is measured (the module's docstring, and
``test_live_intent_answer_times.py``). The tools that say it and the runner that allows
for it are tested with each tool; these hold the words, the read and the stored check.
"""

from __future__ import annotations

import pytest

from outlook_mcp.errors import GraphAPIError
from outlook_mcp.intents import rest_of_series
from outlook_mcp.intents.says import PROMPT_WIDTH, display_width


def item(n: int, read: str | None = None, action="tentative", kind="occurrence", master=None):
    event = {"id": f"AAMkEvent{n:03d}", "series_master_id": master, "type": kind}
    return {"event": event, "action": action, **({rest_of_series.KEY: read} if read else {})}


def series(read: str, n: int, first: int = 0) -> list[dict]:
    """Two occurrences of each of ``n`` series that read this way."""
    return [
        item(10 * m + day, read, master=f"AAMkSeries{m}")
        for m in range(first, first + n)
        for day in (1, 2)
    ]


@pytest.mark.parametrize(
    ("items", "line"),
    [
        ([], None),
        (series("answered", 2), None),
        (series("unanswered", 1), "Outlook marks the rest of the series tentative"),
        (series("unread", 1), "Outlook may mark the rest of the series tentative"),
        (
            series("unanswered", 2) + series("answered", 1, 5),
            "Outlook marks the rest of 2 series tentative",
        ),
        (series("unread", 20), "Outlook may mark the rest of 20 series tentative"),
        (
            series("unanswered", 1) + series("unread", 1, 5),
            "Outlook marks the rest of 1 or 2 series tentative",
        ),
        (
            series("unanswered", 10) + series("unread", 10, 50),
            "Outlook marks the rest of 10 to 20 series tentative",
        ),
        # One whose series isn't named is one of its own.
        ([item(1, "unread"), item(2, "unread")], "Outlook may mark the rest of 2 series tentative"),
    ],
)
def test_the_line_counts_series_not_occurrences(items, line):
    said = rest_of_series.lines(items)
    assert said == ([] if line is None else [line])
    assert all(display_width(words) <= PROMPT_WIDTH for words in said)


async def test_each_series_is_read_once_and_only_so_many():
    """Three series by five occurrences, two read: what Graph calls an answer, and anything
    else, a failure and what was never asked, not known."""
    asked = []

    async def get_many(reads, *, ids):
        asked.append((reads, ids))
        return [{"responseStatus": {"response": "none"}}, GraphAPIError(503, "Busy", "later")]

    rows = [
        {"type": "occurrence", "seriesMasterId": "a/b"},
        {"type": "exception", "seriesMasterId": "a/b"},
        {"type": "singleInstance", "seriesMasterId": None},
        {"type": "occurrence", "seriesMasterId": None},
        {"type": "occurrence", "seriesMasterId": "second"},
        {"type": "occurrence", "seriesMasterId": "third"},
    ]
    found = await rest_of_series.read(get_many, rows, 2)
    assert found == {"a/b": "unanswered", "second": "unread", "third": "unread"}
    query = {"$select": "responseStatus"}
    assert asked == [([("/me/events/a%2Fb", query), ("/me/events/second", query)], False)]
    for nothing_to_ask, most in ((rows, 0), (rows, -1), (rows[2:4], 5)):
        await rest_of_series.read(get_many, nothing_to_ask, most)
    assert len(asked) == 1


@pytest.mark.parametrize(
    ("response", "reads_as"),
    [
        ("none", "unanswered"),
        ("notResponded", "unanswered"),
        ("accepted", "answered"),
        ("tentativelyAccepted", "answered"),
        ("declined", "answered"),
        ("organizer", "unread"),
        ("someday", "unread"),
        (None, "unread"),
    ],
)
async def test_only_a_known_answer_says_what_a_series_reads_as(response, reads_as):
    async def get_many(reads, *, ids):
        return [{"responseStatus": {"response": response}} if response else {}]

    row = {"type": "occurrence", "seriesMasterId": "one"}
    assert await rest_of_series.read(get_many, [row], 1) == {"one": reads_as}


@pytest.mark.parametrize("action", ["accept", "tentative", "propose_time"])
def test_an_occurrence_answered_so_must_say_what_its_series_read_as(action):
    rest_of_series.check([item(1, "unread", action), item(2, None, action, "singleInstance")])
    for wrong in (
        item(1, None, action),
        item(1, None, action, "exception"),
        item(1, "unread", action, "seriesMaster"),
        item(1, "unread", "decline"),
    ):
        with pytest.raises(ValueError, match="says what its series read as"):
            rest_of_series.check([wrong])
    with pytest.raises(ValueError, match="answered or it is not"):
        rest_of_series.check(
            [item(1, "unread", action, master="m"), item(2, "answered", action, master="m")]
        )
