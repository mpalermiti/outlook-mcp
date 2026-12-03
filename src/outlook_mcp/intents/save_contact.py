"""``outlook_save_contact``: add a contact, or update the one with that address (§12.6).

**One contact per address.** The address is looked up among the contacts first (Q3,
§2.6). No match: one is created. One match: that contact is updated rather than a
second added. Two or more: ``candidates``, one per contact, and nothing is written;
a ``choose`` suggestion names each by its contact id, which ``person`` also takes.
The lookup can miss a contact made a moment ago (#259), so this is not idempotent.

**Who.** ``person`` is an address or a contact id; ``from_message_id`` saves the
sender of that message. A name is not taken: resolving one is ``outlook_find``'s
job, and its reads cost more than this tool's ceiling of 10. Saving runs without
approval, which is why a saved contact raises a person's rank but never makes them
known (§2.2, D4).

**The sender's name is their words** (review of #298, S2). It is checked as §2.5
checks a name elsewhere: one line of plain text, at most 64 characters, against the
sent table for ``lookalike_name``, and for ``mixed_script_name`` and
``name_contains_other_address``. A name that fails is left out of the contact, and
the answer says so (``understood.sender_name_kept``) with the warnings. A sender
whose domain failed Microsoft's check is saved, with ``sender_failed``: an exact
reference is acted on, and the warning travels. Mail from the user is refused.

**Fields.** ``fields`` holds the agent's values under fixed names (``FIELDS``). An
update writes only those that differ from what the contact holds, with ``If-Match``
on the etag it read (a contact read without one is not changed); ``""`` clears a
field, and one phone number replaces that list. Each change comes back before
(someone else's words: whoever saved the contact typed them), every number of a
list included, and after (the agent's).

**Receipt** (§6.1): ``created`` with the new contact's etag, or ``updated`` with the
old values of the changed fields under ``was.others_wrote``, in Graph's names
(§6.2.1): a birthday as its date, YYYY-MM-DD (Graph stores it at 11:59 UTC); the
three phone fields together under ``phones``, keyed by Graph's names
(``mobilePhone``, ``businessPhones``, ``homePhones``), holding only those changed.
An update's op is built before its PATCH, so a change whose receipt can't be made
is never written (``receipt_unmade``).
"""

from __future__ import annotations

from datetime import datetime, timezone
from typing import Any
from urllib.parse import quote

from outlook_mcp import sender_auth
from outlook_mcp.intents import budget, private, receipts, shapes
from outlook_mcp.intents.budget import RequestBudget
from outlook_mcp.intents.envelope import (
    build_next,
    others_wrote,
    section,
    sender_auth_result,
    suggestion,
    warn,
)
from outlook_mcp.intents.people import is_valid_address, person_warnings, sender_of
from outlook_mcp.intents.resolver import Lookup, open_lookup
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
# The longest sender's name saved, as §1.3 caps a display name.
NAME_MAX = 64
# §2.5's warnings that say a name is not to be trusted: such a name is not saved.
_UNTRUSTED_NAME = frozenset({"lookalike_name", "mixed_script_name", "name_contains_other_address"})
MESSAGE_SELECT = "id,from,internetMessageHeaders,parentFolderId"
NO_READ_ETAG = (
    "Graph returned this contact without its version (etag), so the change can't be "
    "pinned to the contact as read. Nothing was written."
)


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
    """A contact's stored value for ``key`` as one line: every number of a list, a
    birthday's date. ``None`` when empty."""
    if isinstance(value, list):
        value = ", ".join(v for v in value if isinstance(v, str) and v)
    if not isinstance(value, str) or not value:
        return None
    return value[:10] if key == "birthday" else value


def _kept(graph_key: str, value: Any) -> Any:
    """A stored value as the receipt keeps it: a birthday as its date (Graph stores
    YYYY-MM-DDT11:59:00Z, and the date is all a birthday holds); the rest as read."""
    if graph_key == "birthday" and isinstance(value, str):
        return value[:10]
    return value


def address_filter(address: str) -> str:
    """Q3 (§2.6): the contacts holding ``address``, its quotes doubled."""
    literal = address.replace("'", "''")
    return f"emailAddresses/any(a:a/address eq '{literal}')"


def _plain_name(name: str, address: str) -> bool:
    """A sender's name fit to save: one line of plain text, short, not the address."""
    try:
        shapes.check_plain(name, "name", NAME_MAX)
    except ValueError:
        return False
    return name.casefold() != address


def _headers(row: dict) -> list[tuple[str, str]]:
    return [
        (h["name"], h["value"])
        for h in row.get("internetMessageHeaders") or []
        if isinstance(h, dict)
        and isinstance(h.get("name"), str)
        and isinstance(h.get("value"), str)
    ]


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

    account = private.require_account(signed_in)

    spent = RequestBudget(budget.CEILINGS[TOOL])
    sender: dict | None = None
    async with open_lookup(
        graph_client, spent, now=moment, zone="UTC", signed_in=account
    ) as lookup:
        if from_message_id is not None:
            sender = await _sender(lookup, from_message_id, account)
            address = sender["address"]

        if contact_id is not None:
            existing = [
                await lookup.graph.get(
                    f"/me/contacts/{quote(contact_id, safe='')}", {"$select": CONTACT_SELECT}
                )
            ]
        else:
            body = await lookup.graph.get(
                "/me/contacts",
                {
                    "$filter": address_filter(str(address)),
                    "$select": CONTACT_SELECT,
                    "$top": CANDIDATES,
                },
            )
            existing = [c for c in body.get("value") or [] if isinstance(c.get("id"), str)]

        if len(existing) > 1:
            return _candidates(existing, address, changes, moment, spent, loaded_tools)
        if existing:
            return await _update(
                lookup, existing[0], address, changes, moment, spent, account, sender
            )
        return await _create(lookup, address, sender, changes, moment, spent, account)


async def _sender(lookup: Lookup, message_id: str, account: str) -> dict:
    """A message's sender: the address, the name if it is fit to save, the warnings.

    The name is the sender's own words, checked as §2.5 checks a name: plain and
    short, and against the sent table. The sender check of the message travels as
    ``sender_failed``. Mail from the user is refused.
    """
    row = await lookup.graph.get(
        f"/me/messages/{quote(message_id, safe='')}", {"$select": MESSAGE_SELECT}
    )
    address, name = sender_of(row)
    if not address or not is_valid_address(address):
        raise ValueError("That message's sender has no address that can be saved.")
    address = address.lower()
    table = await lookup.sent_table()
    if address in table.me or address == account.strip().lower():
        raise ValueError(
            "That message is from you, so it has no sender to save. Nothing was written."
        )
    name = name.strip() if isinstance(name, str) and name.strip() else None
    found = person_warnings(
        address, name, table, written=table.get(address) is not None, contacts=[]
    )
    headers = _headers(row)
    if headers:
        verdict = sender_auth_result(sender_auth.sender_authentication(headers, address))
        if verdict["result"] == "failed":
            found.append(warn("sender_failed"))
    kept = (
        name is not None
        and _plain_name(name, address)
        and not {w["code"] for w in found} & _UNTRUSTED_NAME
    )
    return {
        "address": address,
        "name": name if kept else None,
        "named": name is not None,
        "warnings": found,
    }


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


async def _create(lookup, address, sender, changes, moment, spent, account) -> dict:
    """A new contact with the address, the fields passed and, failing a name among
    them, the name its sender gave, when that name passed its checks."""
    given, surname = changes.get("given_name") or None, changes.get("surname") or None
    sender_name = sender["name"] if sender else None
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
    reply = await lookup.graph.write("POST", "/me/contacts", body)
    new_id = reply.get("id") if isinstance(reply.get("id"), str) else None
    ops, missing = [], []
    try:
        if new_id is None:
            raise ValueError("no id")
        ops = [
            receipts.created("contact", new_id, etag_after=private.etag(reply.get("@odata.etag")))
        ]
    except ValueError:
        missing.append(private.NO_ID)
    item = {
        "kind": "person",
        "id": f"person:{address}",
        "address": address,
        "contact_id": new_id,
        "created": True,
        "before": {},
        "after": {"agent_wrote": private.agent_wrote(**{k: v for k, v in changes.items() if v})},
        "why": [],
        "warnings": list(sender["warnings"]) if sender else [],
        "others_wrote": others_wrote(name=sender_name if named_by_sender else None),
    }
    understood = {"address": address, "created": True, "changed": True}
    if sender is not None:
        understood["sender_name_kept"] = sender["name"] is not None or not sender["named"]
    return private.answer(
        TOOL,
        "done",
        now=moment,
        understood=understood,
        sections=[section("contact", [item], cap=1)],
        graph_requests=spent.spent,
        ops=ops,
        signed_in=account,
        missing=missing,
    )


async def _update(lookup, current, address, changes, moment, spent, account, sender) -> dict:
    """Write the fields that differ, with If-Match on the etag read; keep the old values.

    The receipt's op is built before the PATCH: a change it can't keep is not written.
    """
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
        stored = _kept(graph_key, current.get(graph_key))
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
        "warnings": list(sender["warnings"]) if sender else [],
    }
    ops: list[dict] = []
    missing: list[str] = []
    if patch:
        read_etag = private.etag(current.get("@odata.etag"))
        if read_etag is None:
            raise ValueError(NO_READ_ETAG)
        private.prepare(
            lambda: receipts.updated(
                "contact", contact_id, was={"others_wrote": was}, etag_after=read_etag
            )
        )
        reply = await lookup.graph.write(
            "PATCH", f"/me/contacts/{quote(contact_id, safe='')}", patch, if_match=read_etag
        )
        after_etag = private.etag(reply.get("@odata.etag"))
        if after_etag is None:
            missing.append(private.NO_ETAG)
        else:
            ops = [
                receipts.updated(
                    "contact", contact_id, was={"others_wrote": was}, etag_after=after_etag
                )
            ]
    understood = {"address": shown["address"], "created": False, "changed": bool(patch)}
    if sender is not None:
        # An update never writes the sender's name; it says whether it would have passed.
        understood["sender_name_kept"] = sender["name"] is not None or not sender["named"]
    return private.answer(
        TOOL,
        "done",
        now=moment,
        understood=understood,
        sections=[section("contact", [item], cap=1)],
        graph_requests=spent.spent,
        ops=ops,
        signed_in=account,
        missing=missing,
    )
