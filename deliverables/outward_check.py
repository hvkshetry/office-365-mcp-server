#!/usr/bin/env python3
"""office-mcp's outward deliverable check (deliverables/guard.js, DELIVERABLE_GUARD_RULE).

Decides the bytes a mail send / reply / send_draft or a files upload is about to send with the monorepo's own
``house_standards.deliverable_provenance.check_documents`` (every kind gate on every document, as its OUTWARD_RULE)
and, for mail carrying a house-numbered deliverable, the send_guard confirm token's preview receipt
(``skills/whatsapp-send/scripts/send_guard.py``). Both are loaded by their path from the monorepo checkout named on
the command line (stdlib only, so nothing is vendored or copied here); an absent module refuses (fail closed).

Usage: ``python3 -I outward_check.py <monorepo root>``, one JSON request on stdin::

    {"channel": "mail" | "files", "operation": "...", "purpose": "review" | "issue",
     "documents": [{"name": "<the name it leaves with>", "b64": "<its bytes>", "path": "<its absolute local path>",
                    "inherited": true (an inline attachment Graph carried over from the thread),
                    "reference": true (a link attachment: no bytes, decided by its name)}],
     "confirm": "<send_guard token>" | null, "body": "<the mail body sent>" | null, "recipients": ["..."]}

prints one JSON verdict ``{"ok", "refusals", "deliverable", "documents"}`` and exits 0 (1 when refused)."""

from __future__ import annotations

import base64
import hashlib
import importlib.util
import json
import re
import sys
from pathlib import Path

PROVENANCE_RELPATH = "libs/engineering-utils/src/engineering_utils/house_standards/deliverable_provenance.py"
SEND_GUARD_RELPATH = "skills/whatsapp-send/scripts/send_guard.py"
#: The provenance module's own load_by_path name, so the kind gates it loads as siblings resolve the same way.
PROVENANCE_MODULE = "_house_standards_deliverable_provenance"
SEND_GUARD_MODULE = "_office_mcp_send_guard"
PURPOSES = ("review", "issue")

GATE_UNAVAILABLE = "OFFICE_DELIVERABLE_GATE_UNAVAILABLE"
CONFIRM_REQUIRED = "OFFICE_SEND_GUARD_CONFIRM_REQUIRED"
RECEIPT_MISSING = "OFFICE_SEND_GUARD_RECEIPT_MISSING"
RECEIPT_INVALID = "OFFICE_SEND_GUARD_RECEIPT_INVALID"
RECIPIENT_NOT_PREVIEWED = "OFFICE_SEND_GUARD_RECIPIENT_NOT_PREVIEWED"
INHERITED_DELIVERABLE = "OFFICE_INHERITED_DELIVERABLE"
SEND_DRAFT_DELIVERABLE = "OFFICE_SEND_DRAFT_DELIVERABLE"
REFERENCE_NUMBERED = "OFFICE_DRAFT_ATTACHMENT_UNVERIFIABLE"
TOKEN_MISMATCH = "OFFICE_SEND_GUARD_TOKEN_MISMATCH"
#: send_guard's own code for bytes that moved after the preview (send_guard.SEND_CONTENT_MOVED).
CONTENT_MOVED = "SEND_CONTENT_MOVED_SINCE_PREVIEW"


class Refused(Exception):
    pass


def load(root: Path, relpath: str, name: str):
    """A monorepo module by its path (stdlib only), or None when this checkout does not hold it."""
    if name in sys.modules:
        return sys.modules[name]
    path = root / relpath
    if not path.is_file():
        return None
    spec = importlib.util.spec_from_file_location(name, path)
    if spec is None:
        return None
    module = importlib.util.module_from_spec(spec)
    sys.modules[name] = module
    spec.loader.exec_module(module)
    return module


def _bundles(records) -> list[str]:
    """Every /control-narrative bundle a preview receipt's control_documents name (members nested at any depth)."""
    out: list[str] = []
    for record in records or ():
        if isinstance(record, dict):
            if record.get("bundle"):
                out.append(str(record["bundle"]))
            out += _bundles(record.get("members"))
    return list(dict.fromkeys(out))


def deliverable_files(report: dict) -> set[str]:
    """The top-level documents (their display path) that are, or hold at any depth, a document declaring a house
    identity or carrying a build receipt, or that a kind gate took as its own (a /control-narrative bundle or member):
    what the send_guard token must then bind."""
    out: set[str] = set()
    for record in report.get("documents") or ():
        if record.get("identities") or record.get("receipt"):
            out.add(str(record.get("file")).split("!", 1)[0])
        for gated in ((record.get("report") or {}).get("documents") or ()) if "kind_gate" in record else ():
            members = gated.get("members") or ()
            if gated.get("status") in ("bundle", "bundle_member") \
                    or any(m.get("status") in ("bundle", "bundle_member") for m in members):
                out.add(str(gated.get("path") or gated.get("file")).split("!", 1)[0])
    return out


def _summary(report: dict) -> list[dict]:
    return [{"file": r.get("file"), "status": r.get("status"), "identities": r.get("identities") or []}
            for r in report.get("documents") or () if "status" in r]


def _addresses(values) -> set[str]:
    return {str(v).strip().lower() for v in values or () if isinstance(v, str) and str(v).strip()}


def check_receipt(sg, receipt: dict | None, *, confirm: str, sent: list[tuple[str, str]], body, recipients) -> None:
    """The confirm token's preview receipt binds exactly these attachments (name and sha256), every recipient and,
    where office-mcp holds the body it sends (send, reply), the token recomputed from the receipt and this body."""
    if receipt is None:
        raise Refused(f"{RECEIPT_MISSING}: no send_guard preview receipt for token {confirm}; run send_guard.py "
                      "preview on this mail and confirm, then send with sendGuardConfirm")
    if receipt.get("schema") != sg.RECEIPT_SCHEMA or receipt.get("channel") != "mail" \
            or receipt.get("confirm") != confirm:
        raise Refused(f"{RECEIPT_INVALID}: the receipt for token {confirm} is not a mail preview receipt "
                      f"({sg.RECEIPT_SCHEMA}); preview the mail again")
    held = [*(receipt.get("deliverable_refusals") or ()), *(receipt.get("control_refusals") or ())]
    if held:
        raise Refused(f"{RECEIPT_INVALID}: the preview for token {confirm} recorded refusals: {'; '.join(held)}")
    try:
        previewed = sorted((str(a["file_name"]), str(a["sha256"])) for a in receipt.get("attachments") or ())
    except (KeyError, TypeError) as exc:
        raise Refused(f"{RECEIPT_INVALID}: the receipt for token {confirm} lists an attachment without its name or "
                      f"sha256 ({exc})") from exc
    if previewed != sorted(sent):
        was, now = dict(previewed), dict(sent)
        moved = [f"attachment changed after the preview: {n}" for n in sorted(set(was) & set(now)) if was[n] != now[n]]
        moved += [f"attachment not previewed: {n}" for n in sorted(set(now) - set(was))]
        moved += [f"previewed attachment not sent: {n}" for n in sorted(set(was) - set(now))]
        if not moved:
            moved = [f"attachments were {previewed}, now {sorted(sent)}"]
        raise Refused(f"{CONTENT_MOVED}: {'; '.join(moved)}; these are not the bytes the preview checked; preview "
                      "again and show the owner the new content")
    extra = sorted(_addresses(recipients) - _addresses(receipt.get("recipients")))
    if extra:
        raise Refused(f"{RECIPIENT_NOT_PREVIEWED}: {', '.join(extra)} would receive this mail but the preview for "
                      f"token {confirm} did not name them; preview with every to, cc, bcc and reply-all address")
    if body is not None:
        expected = sg.token(",".join(receipt.get("recipients") or ()), body, receipt.get("attachments") or (),
                            sg.guard_digest(receipt))
        if expected != confirm:
            raise Refused(f"{TOKEN_MISMATCH}: token {confirm} does not match this body and its own preview receipt "
                          "(the body sent is not the text previewed, or the receipt was changed); preview the exact "
                          "body and confirm again")


def decide(root: Path, request: dict) -> dict:
    channel = request.get("channel")
    if channel not in ("mail", "files"):
        raise Refused(f"{GATE_UNAVAILABLE}: unknown channel {channel!r}")
    purpose = request.get("purpose") or "issue"
    if purpose not in PURPOSES:
        raise Refused(f"{GATE_UNAVAILABLE}: controlPurpose must be one of {PURPOSES}, not {purpose!r}")
    documents, references = [], []
    for index, doc in enumerate(request.get("documents") or ()):
        name = str(doc.get("name") or "")
        if not name or "/" in name or "\\" in name or name in (".", ".."):
            raise Refused(f"{GATE_UNAVAILABLE}: a document without a usable file name ({name!r})")
        if doc.get("reference"):
            references.append(name)
            continue
        inherited = bool(doc.get("inherited"))
        local = doc.get("path")
        if local is not None and (inherited or not isinstance(local, str) or not Path(local).is_absolute()
                                  or Path(local).name != name):
            raise Refused(f"{GATE_UNAVAILABLE}: {name}: its local path {local!r} is not an absolute path of that name")
        # an inherited attachment is shown by its place in the reply (two inline images are often both image001.png)
        display = Path(local) if local else Path(f"inline-{index}") / name if inherited else Path(name)
        documents.append({"name": name, "display": display, "inherited": inherited,
                          "data": base64.b64decode(doc.get("b64") or "", validate=True)})
    if not documents and not references:
        return {"ok": True, "refusals": [], "deliverable": False, "documents": []}
    own = [d for d in documents if not d["inherited"]]
    names = [d["name"] for d in own]
    if len(set(names)) != len(names):
        raise Refused(f"SEND_ATTACHMENT_NAME_REPEATED: two attachments are named "
                      f"{sorted({n for n in names if names.count(n) > 1})}")
    prov = load(root, PROVENANCE_RELPATH, PROVENANCE_MODULE)
    if prov is None:
        raise Refused(f"{GATE_UNAVAILABLE}: {root / PROVENANCE_RELPATH} is not in the monorepo checkout; nothing "
                      "leaves unchecked")
    numbered_links = [f"{REFERENCE_NUMBERED}: {n} is a link attachment declaring {', '.join(ids)}; its bytes are not "
                      "checked here: attach the receipted file itself" for n in references
                      if (ids := prov.house_identities(n))]
    if numbered_links:
        raise Refused("; ".join(numbered_links))
    if not documents:
        return {"ok": True, "refusals": [], "deliverable": False, "documents": []}
    confirm = request.get("confirm") or None
    sg = receipt = None
    if channel == "mail" and confirm is not None:
        if not isinstance(confirm, str) or not re.fullmatch(r"[0-9a-f]{12}", confirm):
            raise Refused(f"SEND_TOKEN_MALFORMED: {confirm!r} is not a send_guard preview token")
        sg = load(root, SEND_GUARD_RELPATH, SEND_GUARD_MODULE)
        if sg is None:
            raise Refused(f"{GATE_UNAVAILABLE}: {root / SEND_GUARD_RELPATH} is not in the monorepo checkout")
        receipt = sg.load_receipt(confirm)
    bundles = _bundles(receipt.get("control_documents")) if receipt else []
    project_ref = receipt.get("project_ref") if receipt else None
    report = prov.check_documents([(d["display"], d["data"], d["name"]) for d in documents], purpose=purpose,
                                  bundles=bundles, project_ref=project_ref, every_kind=True)
    tops = deliverable_files(report)
    verdict = {"ok": False, "refusals": list(report.get("refusals") or ()), "deliverable": bool(tops),
               "documents": _summary(report)}
    if verdict["refusals"]:
        return verdict
    if channel == "mail" and tops:
        if request.get("operation") == "send_draft":
            raise Refused(f"{SEND_DRAFT_DELIVERABLE}: the draft carries a house-numbered deliverable "
                          f"({', '.join(sorted(Path(t).name for t in tops))}); a draft's body is not the text office-mcp "
                          "holds, so no send_guard token binds it: send it with mail send or reply and sendGuardConfirm")
        inherited = sorted(d["name"] for d in documents if d["inherited"] and str(d["display"]) in tops)
        if inherited:
            raise Refused(f"{INHERITED_DELIVERABLE}: {', '.join(inherited)} came with the thread into this reply and is a "
                          "house-numbered deliverable; attach it yourself under a send_guard token, or reply without "
                          "attachments")
        numbered = sorted(d["name"] for d in own if str(d["display"]) in tops)
        if numbered:
            if confirm is None:
                raise Refused(f"{CONFIRM_REQUIRED}: {', '.join(numbered)} is a house-numbered deliverable; run "
                              "send_guard.py preview and confirm on this mail and pass its token as sendGuardConfirm")
            sent = [(d["name"], hashlib.sha256(d["data"]).hexdigest()) for d in own]
            check_receipt(sg, receipt, confirm=confirm, sent=sent, body=request.get("body"),
                          recipients=request.get("recipients"))
    verdict["ok"] = True
    return verdict


def main(argv=None) -> int:
    argv = sys.argv[1:] if argv is None else argv
    try:
        if len(argv) != 1:
            raise Refused(f"{GATE_UNAVAILABLE}: usage: outward_check.py <monorepo root>")
        request = json.loads(sys.stdin.read())
        if not isinstance(request, dict):
            raise Refused(f"{GATE_UNAVAILABLE}: the request is not a JSON object")
        verdict = decide(Path(argv[0]), request)
    except Refused as exc:
        verdict = {"ok": False, "refusals": [str(exc)], "deliverable": None, "documents": []}
    except Exception as exc:  # fail closed, named
        verdict = {"ok": False, "refusals": [f"{GATE_UNAVAILABLE}: {type(exc).__name__}: {exc}"],
                   "deliverable": None, "documents": []}
    print(json.dumps(verdict, ensure_ascii=False))
    return 0 if verdict["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
