"""``outlook_save_contact``: add a contact, or update the one with that address (§12.6).

**Never a duplicate.** The address is looked up among the contacts first (Q3,
§2.6). No match: one is created. One match: that contact is updated. Two or more:
``candidates``, one per contact, and nothing is written; a ``choose`` suggestion
names each by its contact id, which ``person`` also takes.

**Who.** ``person`` is an address or a contact id; ``from_message_id`` saves the
sender of that message, under the name they gave. A name is not taken: resolving
one is ``outlook_find``'s job, and its reads cost more than this tool's ceiling of
10. Saving runs without approval, which is why a saved contact raises a person's
rank but never makes them known (§2.2, D4).

**Fields.** ``fields`` holds the agent's values under fixed names (``FIELDS``). An
update writes only those that differ from what the contact holds, with ``If-Match``
on the etag it read; ``""`` clears a field. Each change comes back before (someone
else's words: whoever saved the contact typed them) and after (the agent's).

**Receipt** (§6.1): ``created`` with the new contact's etag, or ``updated`` with the
old values of the changed fields under ``was.others_wrote``, in Graph's names
(§6.2.1). The three phone fields sit together under ``phones``, keyed by Graph's
names (``mobilePhone``, ``businessPhones``, ``homePhones``), holding only those
changed.
"""

from __future__ import annotations

from datetime import datetime, timezone
from typing import Any
from urllib.parse import quote

from outlook_mcp.intents import budget, private, receipts
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.envelope import build_next, others_wrote, section, suggestion
from outlook_mcp.intents.people import is_valid_address
from outlook_mcp.intents.transport import IntentGraph
from outlook_mcp.permissions import CATEGORY_CONTACTS_WRITE
from outlook_mcp.validation import has_control_characters, validate_birthday, validate_graph_id

TOOL = "outlook_save_contact"

# The agent's names for the fields it may set, and Graph's for each.
FIELDS = {
    "given_name": "givenName",
    "surname": "surname",
    "company": "companyName",
    "job_title": "jobTitle",
    "mobile_phone": "mobilePhone",
    "business_phone": "businessPhones",
    "home_phone": "homePhones",
    "birthday": "birthday",
    "notes": "personalNotes",
}
# Graph's list-valued phone fields: one number replaces the list.
_LISTS = frozenset({"businessPhones", "homePhones"})
_PHONES = frozenset({"mobilePhone", "businessPhones", "homePhones"})
_CAPS = {"notes": 2_000, "mobile_phone": 40, "business_phone": 40, "home_phone": 40}
FIELD_MAX = 255
CONTACT_SELECT = (
    "id,displayName,emailAddresses,givenName,surname,companyName,jobTitle,mobilePhone,"
    "businessPhones,homePhones,birthday,personalNotes"
)
ID_MIN = 32  # a contact id is long; a shorter word is never one
CANDIDATES = 5


def _check_fields(fields: object) -> dict[str, str]:
    """``fields``, each name known and each value one line of text (notes may break lines)."""
    if fields is None:
        return {}
    if not isinstance(fields, dict):
        raise ValueError("fields must be an object of field names and text values.")
    unknown = sorted(str(k) for k in fields if k not in FIELDS)
    if unknown:
        raise ValueError(
            f"fields has names this tool doesn't set: {', '.join(unknown)}. "
            f"It sets: {', '.join(FIELDS)}."
        )
    checked: dict[str, str] = {}
    for key, value in fields.items():
        if not isinstance(value, str):
            raise ValueError(f"fields.{key} must be text.")
        text = value.strip()
        limit = _CAPS.get(key, FIELD_MAX)
        if len(text) > limit:
            raise ValueError(f"fields.{key} is {len(text)} characters; at most {limit}.")
        multiline_ok = key == "notes"
        if has_control_characters(text.replace("\n", "") if multiline_ok else text) or (
            not multiline_ok and any(c in text for c in "\r\n\t")
        ):
            raise ValueError(f"fields.{key} must be one line with no control characters.")
        if key == "birthday" and text:
            validate_birthday(text)
        checked[key] = text
    return checked


def _graph_value(key: str, text: str) -> Any:
    """The agent's value as Graph takes it: ``None`` clears a field."""
    graph_key = FIELDS[key]
    if not text:
        return [] if graph_key in _LISTS else None
    if key == "birthday":
        return validate_birthday(text).strftime("%Y-%m-%dT%H:%M:%SZ")
    return [text] if graph_key in _LISTS else text


def _shown(key: str, value: Any) -> str | None:
    """A contact's stored value for ``key`` as one line: the first number of a list, a
    birthday's date. ``None`` when empty."""
    if isinstance(value, list):
        value = next((v for v in value if isinstance(v, str) and v), None)
    if not isinstance(value, str) or not value:
        return None
    return value[:10] if key == "birthday" else value


def _split(name: str) -> tuple[str, str | None]:
    """A display name as given name and surname: the last word is the surname."""
    given, _, surname = name.strip().rpartition(" ")
    return (given, surname) if given else (surname, None)


def _person(contact: dict, address: str | None) -> dict:
    """A contact as a person item (§2.4): its address, its id, its name as stored."""
    emails = contact.get("emailAddresses") or []
    first = next(
        (str(e.get("address")).lower() for e in emails if is_valid_address(str(e.get("address")))),
        None,
    )
    shown = address or first
    return {
        "kind": "person",
        "id": f"person:{shown}" if shown else f"person:{contact.get('id')}",
        "address": shown,
        "contact_id": contact.get("id"),
        "why": [],
        "warnings": [],
        "others_wrote": others_wrote(name=contact.get("displayName")),
    }


async def save_contact(
    graph_client: Any,
    *,
    person: str | None = None,
    from_message_id: str | None = None,
    fields: dict | None = None,
    config: Any,
    signed_in: str | None = None,
    loaded_tools: frozenset[str] = frozenset(),
    now: datetime | None = None,
) -> dict:
    """Save ``person`` (an address or a contact id) or a message's sender as a contact.

    ``signed_in`` is the saved sign-in the receipt names; ``loaded_tools`` the tools
    ``next`` may name; ``now`` is fixed by tests.
    """
    private.gate(config, CATEGORY_CONTACTS_WRITE, TOOL)
    moment = now or datetime.now(timezone.utc)

    # Every argument is checked before any request goes out.
    if (person is None) == (from_message_id is None):
        raise ValueError("Pass person (an address or a contact id), or from_message_id: one.")
    changes = _check_fields(fields)
    address = contact_id = None
    if person is not None:
        given = person.strip() if isinstance(person, str) else ""
        if is_valid_address(given):
            address = given.lower()
        else:
            try:
                contact_id = validate_graph_id(given) if len(given) >= ID_MIN else None
            except ValueError:
                contact_id = None
            if contact_id is None:
                raise ValueError(
                    "person is an address or a contact id. To find someone by name, call "
                    'outlook_find(kind="person") first.'
                )
    else:
        validate_graph_id(from_message_id)  # type: ignore[arg-type]

    spent = RequestBudget(budget.CEILINGS[TOOL])
    sender_name: str | None = None
    async with IntentGraph(graph_client.credential, spent) as graph:
        if from_message_id is not None:
            row = await graph.get(
                f"/me/messages/{quote(from_message_id, safe='')}", {"$select": "id,from"}
            )
            email = ((row.get("from") or {}).get("emailAddress")) or {}
            found = str(email.get("address") or "").strip()
            if not is_valid_address(found):
                raise ValueError("That message's sender has no address that can be saved.")
            address = found.lower()
            name = email.get("name")
            sender_name = name.strip() if isinstance(name, str) and name.strip() else None
            if sender_name and sender_name.lower() == address:
                sender_name = None

        if contact_id is not None:
            existing = [
                await graph.get(
                    f"/me/contacts/{quote(contact_id, safe='')}", {"$select": CONTACT_SELECT}
                )
            ]
        else:
            literal = str(address).replace("'", "''")
            body = await graph.get(
                "/me/contacts",
                {
                    "$filter": f"emailAddresses/any(a:a/address eq '{literal}')",
                    "$select": CONTACT_SELECT,
                    "$top": CANDIDATES,
                },
            )
            existing = [c for c in body.get("value") or [] if isinstance(c.get("id"), str)]

        if len(existing) > 1:
            return _candidates(existing, address, changes, moment, spent, loaded_tools)
        if existing:
            return await _update(graph, existing[0], address, changes, moment, spent, signed_in)
        return await _create(graph, address, sender_name, changes, moment, spent, signed_in)


def _candidates(existing, address, changes, moment, spent, loaded_tools) -> dict:
    items = [_person(c, address) for c in existing]
    offers = [
        suggestion("choose", TOOL, {"person": c["id"]}, ["fields"] if changes else [])
        for c in existing
    ]
    return private.answer(
        TOOL,
        "candidates",
        now=moment,
        understood={"address": address, "contacts_with_it": len(existing), "changed": False},
        sections=[section("candidates", items, cap=CANDIDATES, total=len(items))],
        graph_requests=spent.spent,
        next=build_next(offers, loaded_tools | {TOOL}),
    )


async def _create(graph, address, sender_name, changes, moment, spent, signed_in) -> dict:
    """A new contact with the address, the fields passed and, failing a name among
    them, the name its sender gave."""
    given, surname = changes.get("given_name") or None, changes.get("surname") or None
    shown_name = " ".join(n for n in (given, surname) if n) or sender_name
    email = {"address": address, "name": shown_name} if shown_name else {"address": address}
    body: dict[str, Any] = {"emailAddresses": [email]}
    for key, text in changes.items():
        if text:
            body[FIELDS[key]] = _graph_value(key, text)
    named_by_sender = sender_name is not None and not (given or surname)
    if named_by_sender:
        first, last = _split(sender_name)
        body["givenName"] = first
        if last:
            body["surname"] = last
        body["displayName"] = sender_name
    reply = await graph.write("POST", "/me/contacts", body)
    new_id = reply.get("id") if isinstance(reply.get("id"), str) else None
    ops = []
    if new_id:
        try:
            ops = [
                receipts.created(
                    "contact", new_id, etag_after=private.etag(reply.get("@odata.etag"))
                )
            ]
        except ValueError:
            ops = []
    item = {
        "kind": "person",
        "id": f"person:{address}",
        "address": address,
        "contact_id": new_id,
        "created": True,
        "before": {},
        "after": {"agent_wrote": private.agent_wrote(**{k: v for k, v in changes.items() if v})},
        "why": [],
        "warnings": [],
        "others_wrote": others_wrote(name=sender_name if named_by_sender else None),
    }
    return private.answer(
        TOOL,
        "done",
        now=moment,
        understood={"address": address, "created": True, "changed": True},
        sections=[section("contact", [item], cap=1)],
        graph_requests=spent.spent,
        receipt=private.receipt_for(TOOL, ops, signed_in=signed_in, now=moment),
    )


async def _update(graph, current, address, changes, moment, spent, signed_in) -> dict:
    """Write the fields that differ, with If-Match on the etag read; keep the old values."""
    patch: dict[str, Any] = {}
    was: dict[str, Any] = {}
    before: dict[str, str | None] = {}
    after: dict[str, str | None] = {}
    for key, text in changes.items():
        graph_key = FIELDS[key]
        old = _shown(key, current.get(graph_key))
        if old == (text or None):
            continue
        patch[graph_key] = _graph_value(key, text)
        stored = current.get(graph_key)
        if graph_key in _PHONES:
            was.setdefault("phones", {})[graph_key] = stored
        else:
            was[graph_key] = stored
        before[key] = old
        after[key] = text or None

    contact_id = current["id"]
    shown = _person(current, address)
    item: dict[str, Any] = {
        **shown,
        "created": False,
        "before": {"others_wrote": others_wrote(**before)} if before else {},
        "after": {"agent_wrote": private.agent_wrote(**after)} if after else {},
    }
    ops: list[dict] = []
    if patch:
        reply = await graph.write(
            "PATCH",
            f"/me/contacts/{quote(contact_id, safe='')}",
            patch,
            if_match=private.etag(current.get("@odata.etag")),
        )
        after_etag = private.etag(reply.get("@odata.etag"))
        if after_etag:
            try:
                ops = [
                    receipts.updated(
                        "contact", contact_id, was={"others_wrote": was}, etag_after=after_etag
                    )
                ]
            except ValueError:
                ops = []
    return private.answer(
        TOOL,
        "done",
        now=moment,
        understood={"address": shown["address"], "created": False, "changed": bool(patch)},
        sections=[section("contact", [item], cap=1)],
        graph_requests=spent.spent,
        receipt=private.receipt_for(TOOL, ops, signed_in=signed_in, now=moment),
    )
