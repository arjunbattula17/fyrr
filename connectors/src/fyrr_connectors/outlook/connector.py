"""Outlook messages in one visible folder."""

import hashlib
import re
from collections.abc import Callable, Iterator
from dataclasses import dataclass, replace
from datetime import datetime
from functools import partial
from typing import Self
from urllib.parse import quote, urlsplit

from .. import _mail
from .._files import require_documents
from .._graph import pages
from .._graph_access import GraphSnapshot
from .._html import text
from .._item_scan import ItemError
from .._profiles import Principal
from .._snapshot import Document, Grant
from ..arrow import Section, Upsert
from ..connector import ContentBatcher
from .attachments import attach
from .config import MAIL_ID, Scope, Settings

_PREFER = 'IdType="ImmutableId", outlook.body-content-type="text"'
# PidTagSensitivity, PidTagAttributeHidden, PidTagMessageClass and PidLidPrivate.
# Every message must have a class, so a message without flags still gets a collection.
# It is not at an end of the filter: a scan must stop if Graph applies only the first
# or the last condition.
_SENSITIVITY = "Integer 0x0036"
_HIDDEN = "Boolean 0x10F4"
_CLASS = "String 0x001A"
_PRIVATE = "Boolean {00062008-0000-0000-C000-000000000046} Id 0x8506"
_PARAMS = {
    "$select": "id,parentFolderId,isDraft,changeKey,subject,body,webLink,"
    "from,toRecipients,ccRecipients,sentDateTime,receivedDateTime",
    "$expand": "singleValueExtendedProperties($filter="
    f"id eq '{_SENSITIVITY}' or id eq '{_HIDDEN}' or id eq '{_CLASS}' or id eq '{_PRIVATE}')",
    "$top": "25",
}


@dataclass(frozen=True)
class _Message(Document):
    change_key: str
    attach: Callable[[Upsert, int], Upsert] | None = None

    def upsert(self, readers: tuple[str, ...], limit: int) -> Upsert:
        row = super().upsert(readers, limit)
        revision = hashlib.sha256((row.source_revision + self.change_key).encode()).hexdigest()
        return replace(row, source_revision=revision)


def _visible(item: dict) -> bool | None:
    if not isinstance(item.get("isDraft"), bool | None):
        raise ValueError("outlook_draft_invalid")
    if item.get("isDraft"):
        return False
    if "singleValueExtendedProperties" not in item:
        return None
    props = item["singleValueExtendedProperties"]
    if not isinstance(props, list) or "singleValueExtendedProperties@odata.nextLink" in item:
        raise ValueError("outlook_visibility_invalid")
    # An unset extended property has no entry in the expanded collection, but
    # PidTagMessageClass must be present to prove the filter was evaluated.
    visible = True
    unknown = None in (item.get("isDraft"), item.get("parentFolderId"))
    has_class = False
    for prop in props:
        if not isinstance(prop, dict) or "error" in prop:
            raise ValueError("outlook_visibility_invalid")
        if None in (prop.get("id"), prop.get("value")):
            unknown = True
            continue
        match prop:
            case {"id": str(key), "value": str(value)}:
                key, value = key.lower(), value.lower()
            case _:
                raise ValueError("outlook_visibility_invalid")
        if key in (_CLASS.lower(), "string 0x1a"):
            if not value.strip():
                raise ValueError("outlook_visibility_invalid")
            has_class = True
        elif key in (_SENSITIVITY.lower(), "integer 0x36") and value in ("0", "1", "2", "3"):
            visible &= value == "0"
        elif key in (_HIDDEN.lower(), _PRIVATE.lower()) and value in ("true", "false"):
            visible &= value == "false"
        else:
            raise ValueError("outlook_visibility_invalid")
    if not has_class and not unknown:
        raise ValueError("outlook_visibility_invalid")
    return None if visible and unknown else visible


def _timestamp(raw: str) -> datetime:
    if not re.search(r"(?:Z|[+-](?:[01][0-9]|2[0-3]):?[0-5][0-9])$", raw):
        raise ValueError
    return datetime.fromisoformat(raw)


def _header(item: dict, name: str) -> _mail.Header:
    if name == "Date":
        sent = item.get("sentDateTime")
        return _timestamp(sent) if isinstance(sent, str) else None
    recipients = [item.get("from")] if name == "From" else item.get(name.lower() + "Recipients", [])
    if not isinstance(recipients, list) or len(recipients) > _mail.MAX_MAILBOXES:
        return None
    people = []
    for recipient in recipients:
        match recipient:
            case {"emailAddress": {"address": str(address)} as person}:
                display = person.get("name")
                if isinstance(display, str | None) and (
                    parsed := _mail.mailbox(address, display or "")
                ):
                    people.append(parsed)
    return people


def _optional(value, kind):
    if value is not None and not isinstance(value, kind):
        raise ValueError("outlook_message_invalid")
    return value


def _message(item: dict, mailbox: str) -> _Message:
    key = _optional(item.get("changeKey"), str)
    link = _optional(item.get("webLink"), str)
    subject = _optional(item.get("subject"), str)
    received = _optional(item.get("receivedDateTime"), str)
    body = _optional(item.get("body"), dict) or {}
    content = _optional(body.get("content"), str)
    kind = body.get("contentType")
    if kind not in (None, "text", "html") or (key is not None and not key.strip()):
        raise ValueError("outlook_message_invalid")
    if link is not None:
        url = urlsplit(link)
        if url.scheme != "https" or not url.hostname or url.username is not None:
            raise ValueError("outlook_message_invalid")
    updated = None
    if received is not None:
        try:
            updated = _timestamp(received)
        except ValueError:
            raise ValueError("outlook_timestamp_invalid") from None
        if updated.tzinfo is None:
            raise ValueError("outlook_timestamp_invalid")
    root = f"outlook:{mailbox}:{item['id']}"
    header = partial(_header, item)
    unreadable = content is not None and kind is None
    if key is None or link is None or updated is None or unreadable:
        content = "\0"
    elif content is None:
        content = "\n".join(_mail.headers(header))
    else:
        content = _mail.render(text(content) if kind == "html" else content, header)
    return _Message(
        change_key=key or "",
        root_id=root,
        source_type="outlook-message",
        source_uri=link or root,
        title=subject if subject and subject.strip() else "(No subject)",
        text=content,
        updated_at=updated,
    )


class Outlook(GraphSnapshot[Scope]):
    Settings = Settings
    Scope = Scope

    _as_reader: str | None = None
    _misses: dict[str, set[str | None]] | None = None
    _first_grants: dict[str, Grant] | None = None

    def _delegate(self, profile: Principal) -> Self:
        delegate = super()._delegate(profile)
        delegate._as_reader = self._reader(profile)
        delegate._misses = self._misses
        return delegate

    def _confirmed_access(self) -> tuple[set[str], dict[str, Grant]]:
        if self.context.scope.include_attachments:
            self._misses = {}
        try:
            return super()._confirmed_access()
        finally:
            self._misses = self._first_grants = None

    def _checked_access(self) -> dict[str, Grant]:
        current = super()._checked_access()
        if self._misses is None:
            return current
        if self._first_grants is None:
            self._first_grants = current
            return current
        # A failed attachment may be a reader's only message. Exclude that proof
        # from both passes before comparing readers, leaving listing failures alone.
        for root, missed in self._misses.items():
            for grants in (self._first_grants, current):
                if None in missed:  # The primary could not prove the message.
                    grants.pop(root, None)
                elif grant := grants.get(root):
                    readers = tuple(r for r in grant.readers if r not in missed)
                    grants[root] = replace(grant, readers=readers)
        return current

    def _document_change(self, doc, *, legacy=False):
        row = super()._document_change(doc, legacy=legacy)
        if not isinstance(doc, _Message) or not doc.attach or row.sections[0].text == "\0":
            return row
        limits = self.context.limits
        try:
            candidate = doc.attach(row, limits.document_max_bytes)
        except ValueError as error:
            if not isinstance(error, ItemError) and (
                getattr(error, "status", None) not in (403, 404)
                or getattr(error, "transient", False)
            ):
                raise
            # Keep the listed root, but never prove access with an incomplete read.
            if self._misses is not None:
                self._misses.setdefault(row.root_id, set()).add(self._as_reader)
            return replace(
                row, sections=[Section(text="\0")], source_revision="invalid:" + row.source_revision
            )
        if candidate is not row:
            # Even text that fits can push the whole message over the commit budget.
            batcher = ContentBatcher(limits)
            encoded = batcher.encode(candidate)
            if batcher.oversized(encoded) or not self._fits_preparation(encoded):
                return row
        return candidate

    def documents(self) -> Iterator[Document]:
        scope = self.context.scope
        mailbox = scope.mailbox_id.lower()
        path = f"/v1.0/users/{mailbox}/mailFolders/{quote(scope.folder_id, safe='')}"
        params = _PARAMS
        if scope.include_attachments:
            require_documents()
            params = _PARAMS | {"$select": _PARAMS["$select"] + ",hasAttachments"}
        with self._client(Prefer=_PREFER) as api:
            folder = api.get(path, params={"$select": "id,isHidden"})
            if (
                not isinstance(folder, dict)
                or "error" in folder
                or folder.get("id") != scope.folder_id
                or not isinstance(folder.get("isHidden"), bool)
            ):
                raise ValueError("outlook_folder_invalid")
            if folder["isHidden"]:
                return
            proven = unclear = False
            textless: list[Document] | None = []
            for item in pages(api, path + "/messages", params=params):
                identity = item.get("id")
                if (
                    item.keys() & {"error", "@removed"}
                    or not isinstance(identity, str)
                    or not re.fullmatch(MAIL_ID, identity)
                ):
                    raise ValueError("outlook_message_invalid")
                if item.get("parentFolderId") not in (None, scope.folder_id):
                    raise ValueError("outlook_folder_mismatch")
                visible = _visible(item)
                unclear = unclear or visible is None
                proven = proven or (visible is not None and not item.get("isDraft"))
                body = item.get("body")
                if (
                    textless is not None
                    and isinstance(body, dict)
                    and body.get("content") is not None
                ):
                    yield from textless
                    textless = None
                if not visible:
                    continue
                message = _message(item, mailbox)
                if (
                    scope.include_attachments
                    and _optional(item.get("hasAttachments"), bool) is not False
                ):
                    # Reconciliation needs only IDs. Read files on content and proof passes.
                    message = replace(message, attach=partial(attach, api, path, item))
                if textless is None:
                    yield message
                else:
                    textless.append(message)
            if unclear and not proven:
                raise ValueError("outlook_visibility_invalid")
            if textless:
                raise ValueError("outlook_message_invalid")
