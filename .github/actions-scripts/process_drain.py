"""
process_drain.py — runs inside GitHub Action

Reads drain.json (this repo), processes each completion against beast.xlsx
(in karaemilie/hiveBrain), writes beast back, clears drain.json.

After successful processing, calls the worker's /clear-uids endpoint to
remove processed items from KV (F9: prevents ghost re-injection).

Also processes drain.json's `pendingClear` field if present — that's how
Claude (chat-side) signals "please clear these uids from KV." Chat writes
the uids to that field; Action does the network call (Claude container
can't reach workers.dev).

MVP scope: ZONES + MAINTENANCE auto-process. SPIN_WHEEL/TASKS/COURAGE
completions stay queued for Claude.
"""

import os
import sys
import json
import time
import base64
import urllib.request
import urllib.error
import io
from datetime import datetime
from zoneinfo import ZoneInfo

from openpyxl import load_workbook

# ─── CONFIG ──────────────────────────────────────────────────────
TOKEN = os.environ.get("CROSS_REPO_TOKEN", "")
if not TOKEN:
    print("❌ FATAL: CROSS_REPO_TOKEN env var not set")
    sys.exit(1)

BEAST_REPO = "karaemilie/hiveBrain"
BEAST_FILE = "masterHiveBrain.xlsx"
BEAST_BRANCH = "main"

DRAIN_PATH = "drain.json"  # in current repo (checkout)

WORKER_URL = "https://chaos-lotus-kv.theodidact.workers.dev"

# Sources this MVP handles automatically. All others stay queued for Claude.
# COURAGE stays manual: it routes a parent task to COMPLETED via the sacred
# process_completions pipeline, which does not live in the Action's world.
AUTO_SOURCES = {"ZONES", "MAINTENANCE", "SPIN_WHEEL"}


# ─── ALASKA STAMP ────────────────────────────────────────────────
def alaska_stamp_date():
    """Return today's date in Alaska time (with 3am pivot)."""
    now_ak = datetime.now(ZoneInfo("America/Anchorage"))
    if now_ak.hour < 3:
        from datetime import timedelta
        return (now_ak - timedelta(days=1)).replace(hour=0, minute=0, second=0, microsecond=0, tzinfo=None)
    return now_ak.replace(hour=0, minute=0, second=0, microsecond=0, tzinfo=None)


# ─── GITHUB API ──────────────────────────────────────────────────
def gh(method, path, body=None):
    url = f"https://api.github.com{path}"
    headers = {
        "Authorization": f"Bearer {TOKEN}",
        "Accept": "application/vnd.github+json",
        "User-Agent": "process-drain-action",
    }
    data = json.dumps(body).encode() if body else None
    if data:
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=data, headers=headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            return resp.status, json.loads(resp.read().decode())
    except urllib.error.HTTPError as e:
        try:
            body = json.loads(e.read().decode())
        except Exception:
            body = {"error": "could not parse"}
        return e.code, body


def call_worker_clear_uids(uids):
    """Call worker POST /clear-uids to remove specific items from KV.

    Returns (status, response_dict). Best-effort — caller decides if a
    failure here is fatal (usually not — beast state is already correct,
    KV mismatch is recoverable).
    """
    if not uids:
        return 0, {"note": "no uids to clear"}
    body = json.dumps({"uids": list(uids)}).encode()
    req = urllib.request.Request(
        f"{WORKER_URL}/clear-uids",
        data=body,
        headers={
            "Content-Type": "application/json",
            "User-Agent": "process-drain-action",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            return resp.status, json.loads(resp.read().decode())
    except urllib.error.HTTPError as e:
        try:
            return e.code, json.loads(e.read().decode())
        except Exception:
            return e.code, {"error": "could not parse"}
    except Exception as e:
        return 0, {"error": str(e)}


# ─── LOAD/SAVE BEAST ─────────────────────────────────────────────
def load_beast():
    status, meta = gh("GET", f"/repos/{BEAST_REPO}/contents/{BEAST_FILE}?ref={BEAST_BRANCH}")
    if status != 200:
        raise RuntimeError(f"load_beast failed: HTTP {status} — {meta}")
    return base64.b64decode(meta["content"]), meta["sha"]


def save_beast(beast_bytes, sha, commit_msg):
    body = {
        "message": commit_msg,
        "content": base64.b64encode(beast_bytes).decode(),
        "branch": BEAST_BRANCH,
        "sha": sha,
    }
    status, result = gh("PUT", f"/repos/{BEAST_REPO}/contents/{BEAST_FILE}", body)
    if status not in (200, 201):
        raise RuntimeError(f"save_beast failed: HTTP {status} — {result}")
    return result


class _AuditAbort(Exception):
    """Raised inside the retry apply_fn when process_completions reports an ID
    audit problem. Not a 409, so it aborts the save without retrying; caught by
    finalize_task_completions to leave the items queued rather than save a bad
    Beast."""
    pass


class BeastDeferred(Exception):
    """Raised when save_beast_with_retry exhausts its 409 budget under heavy
    concurrent load. This is NOT a real error: because the worker only clears
    drain.json AFTER successful processing, an exhausted run leaves its items
    IN the drain, so the next run reprocesses them (self-heal). main() catches
    this and exits 0 so it does NOT send a false-alarm 'All jobs failed' email
    for a condition that self-corrects. Genuine errors (auth, corruption,
    non-409) still raise RuntimeError and exit 1 — those need a human."""
    pass


def save_beast_with_retry(apply_fn, commit_msg, max_attempts=8):
    """Save the Beast with SHA-409 retry — the Beast analogue of the existing
    state.json retry. On 409, RELOAD the Beast fresh (new bytes + new sha),
    RE-APPLY all of this run's mutations via apply_fn (every processor keys by
    ID/ZID/SID/MID — never by row — so re-applying is idempotent), then retry.

    Under a heavy completion flood many runs fire concurrently and race for the
    Beast sha. If we exhaust the (now 8) attempts we raise BeastDeferred (NOT
    RuntimeError): the items stay queued in drain.json and the next run sweeps
    them, so no data is lost and no scary failure email fires. Jittered backoff
    spreads retries so concurrent runs don't keep colliding in lockstep.

    apply_fn signature: apply_fn(wb, stamp) -> None  (mutates wb in place)
    Returns (github commit result dict, final wb) on success.
    """
    import random
    attempt = 0
    while True:
        attempt += 1
        beast_bytes, beast_sha = load_beast()
        wb = load_workbook(io.BytesIO(beast_bytes))
        stamp = alaska_stamp_date()
        apply_fn(wb, stamp)
        buf = io.BytesIO(); wb.save(buf)
        body = {
            "message": commit_msg,
            "content": base64.b64encode(buf.getvalue()).decode(),
            "branch": BEAST_BRANCH,
            "sha": beast_sha,
        }
        status, result = gh("PUT", f"/repos/{BEAST_REPO}/contents/{BEAST_FILE}", body)
        if status in (200, 201):
            if attempt > 1:
                print(f"   ✅ Beast saved on attempt {attempt} (after 409 retry)")
            return result, wb
        if status == 409 and attempt < max_attempts:
            # jittered backoff: base grows with attempt, plus random spread so
            # concurrent runs stop colliding in lockstep.
            delay = 0.4 * attempt + random.uniform(0, 0.6)
            print(f"   ⚠️  Beast 409 conflict — reloading + re-applying ({attempt}/{max_attempts}, wait {delay:.1f}s)")
            time.sleep(delay)
            continue
        if status == 409:
            # Exhausted the budget under flood — defer, do NOT crash. Items stay
            # in drain (worker only clears after success) → next run reprocesses.
            print(f"   ⏸️  Beast still 409 after {attempt} attempts — DEFERRING this run's "
                  f"completions to the next run (items remain in drain, self-heal). No data lost.")
            raise BeastDeferred(f"409 after {attempt} attempts")
        # a non-409 error is a REAL problem self-heal won't fix → crash loud.
        raise RuntimeError(f"save_beast_with_retry failed: HTTP {status} after {attempt} attempt(s) — {result}")


# ─── ZONE PROCESSING ─────────────────────────────────────────────
def _uid_tail_int(uid, prefix):
    """Extract the trailing integer id from a uid, tolerant of how many
    colon-segments sit between the prefix and the id.

    Canonical forms are 2-part (ZONES:9, MAINTENANCE:4, SPIN:7), but an older
    front-end emitted 3-part ZONES:{floor}:{row} (e.g. 'ZONES:Personal:82').
    Taking the LAST segment as the id handles both without choking, so a
    format drift can never again silently jam the drain. Returns int or None.
    """
    if not uid or not uid.startswith(prefix + ":"):
        return None
    last = uid.split(":")[-1]
    try:
        return int(last)
    except (TypeError, ValueError):
        return None


def process_zone_completion(wb, comp, stamp):
    """Stamp a ZONES sheet cell. Returns (ok, message)."""
    floor = comp.get("floor")
    # ID-BASED: uid = ZONES:{zid}. Find the row whose ZID column == zid.
    # Tolerant parse: accepts canonical ZONES:{zid} AND legacy ZONES:{floor}:{row}
    # (in which case the trailing segment is the row, NOT a zid — so if a bare
    # 'zid' field isn't supplied we still try, then fall back to row-match).
    uid = comp.get("uid", "")
    zid = comp.get("zid")
    if zid is None:
        zid = _uid_tail_int(uid, "ZONES")
    if zid is None:
        return False, f"  ⚠️  malformed ZONE entry {uid!r}: no resolvable ZID"

    ws = wb["ZONES"]
    header = {c.value: i + 1 for i, c in enumerate(ws[1])}
    if "Completed" not in header or "ZID" not in header:
        return False, "  ❌ ZONES sheet missing Completed or ZID column"
    completed_col = header["Completed"]
    zid_col = header["ZID"]

    # Find the row by ZID (NOT by row number — rows shift, IDs don't)
    target_row = None
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, zid_col).value == zid:
            target_row = r
            break

    # LEGACY FALLBACK: a 3-part ZONES:{floor}:{row} uid's tail is a ROW, not a
    # ZID. If the ZID lookup missed AND the uid had 3 parts, try matching the
    # literal sheet row (and verify the floor name) so old drain entries clear.
    if target_row is None and uid.count(":") == 2:
        parts = uid.split(":")
        legacy_floor, legacy_row = parts[1], parts[2]
        try:
            lr = int(legacy_row)
            if 2 <= lr <= ws.max_row:
                row_floor = ws.cell(lr, header.get("Floor", 1)).value
                if row_floor == legacy_floor or floor == legacy_floor:
                    target_row = lr
        except (TypeError, ValueError):
            pass

    if target_row is None:
        return False, f"  ⚠️  ZID/row from {uid!r} not found in ZONES — SKIP"

    actual_floor = ws.cell(target_row, header["Floor"]).value
    actual_zone = ws.cell(target_row, header["Zone"]).value

    existing = ws.cell(target_row, completed_col).value
    if existing is not None:
        return True, f"  ⏭️  {actual_floor}/{actual_zone} (row {target_row}) already stamped — skip"

    ws.cell(target_row, completed_col).value = stamp

    # LOG the zone completion into the COMPLETED sheet so zones have a history
    # trail (for "what did I actually get done?" audits + verifying zones are
    # advancing). Non-fatal: a logging failure must NOT block the stamp. Uses
    # the ZONE-{zid} id convention (mirrors SPIN-{sid}). These rows get cleared
    # in the periodic COMPLETED trim like everything else.
    try:
        if "COMPLETED" in wb.sheetnames:
            cws = wb["COMPLETED"]
            chdr = {c.value: i + 1 for i, c in enumerate(cws[1])}
            log_row = cws.max_row + 1
            def _put(col, val):
                if col in chdr:
                    cws.cell(log_row, chdr[col]).value = val
            _put("ID", f"ZONE-{zid}")
            _put("Task", f"🧹 Zone: {actual_floor} / {actual_zone}")
            _put("Category", "Zone")
            _put("Completed Date", stamp)
    except Exception as _log_err:  # noqa: BLE001 — logging is best-effort only
        return True, (f"  ✅ {actual_floor}/{actual_zone} (row {target_row}) "
                      f"stamped {stamp.date()} (⚠️ log skipped: {_log_err})")

    return True, f"  ✅ {actual_floor}/{actual_zone} (row {target_row}) stamped {stamp.date()}"


def process_maintenance_completion(wb, comp, stamp):
    """Stamp a MAINTENANCE sheet row.

    MAINTENANCE schema: col 1=Order, col 2=Task, col 3=Completed.
    uid format: MAINTENANCE:{row}
    """
    # ID-BASED: uid = MAINTENANCE:{mid}. Find row whose MID column == mid.
    uid = comp.get("uid", "")
    mid = comp.get("mid")
    if mid is None:
        mid = _uid_tail_int(uid, "MAINTENANCE")
    if mid is None:
        return False, f"  ⚠️  malformed MAINTENANCE entry {uid!r}: no resolvable MID"

    ws = wb["MAINTENANCE"]
    header = {c.value: i + 1 for i, c in enumerate(ws[1])}
    if "Completed" not in header or "MID" not in header:
        return False, "  ❌ MAINTENANCE sheet missing Completed or MID column"
    completed_col = header["Completed"]
    mid_col = header["MID"]
    task_col = header.get("Task", 2)

    target_row = None
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, mid_col).value == mid:
            target_row = r
            break
    if target_row is None:
        return False, f"  ⚠️  MID {mid} not found in MAINTENANCE — SKIP"

    actual_task = ws.cell(target_row, task_col).value
    existing = ws.cell(target_row, completed_col).value
    if existing is not None:
        return True, f"  ⏭️  MAINTENANCE '{actual_task}' (MID {mid}) already stamped — skip"

    ws.cell(target_row, completed_col).value = stamp
    return True, f"  ✅ MAINTENANCE '{actual_task}' (MID {mid}) stamped {stamp.date()}"


def _log_spin_to_completed(wb, label, sid, stamp, id_prefix="SPIN", note="✅ Completed via spin wheel"):
    """Append a finished spin task to the COMPLETED sheet so it shows up in
    'what did I do today'. Spin rows are minimal (Task/Source/TaskRow/SID), so
    we fill only the columns we have, by HEADER NAME (never positional):
      • ID            → f"SPIN-{sid}"  (namespaced: cannot collide with the
                        integer TASKS/COMPLETED ID space, so the ID audit stays clean)
      • Task          → the spin label
      • Category      → "Spin"   (so day-reports can group/identify spin wins)
      • Completed Date → Alaska stamp
      • Notes         → provenance breadcrumb
    Returns a log line, or None if COMPLETED sheet is absent.
    """
    if "COMPLETED" not in wb.sheetnames:
        return None
    wsc = wb["COMPLETED"]
    Hc = {c.value: i + 1 for i, c in enumerate(wsc[1])}

    # DEDUPE GUARD: if this SID is already logged with the SAME completion date,
    # don't append a second row. Without this, a completion that arrives via two
    # paths — e.g. a stranded retry-queue item that finally flushes PLUS a manual
    # re-mark of the same task — logs twice (the SPIN-27 / SPIN-150 double-logs).
    # Keyed on ID + Completed Date so the same task completed again on a LATER
    # day still logs (legitimately), but a same-day duplicate is skipped.
    _id = f"{id_prefix}-{sid}"
    id_col = Hc.get("ID")
    date_col = Hc.get("Completed Date")
    if id_col and date_col:
        stamp_d = stamp.date() if hasattr(stamp, "date") else stamp
        for r in range(2, wsc.max_row + 1):
            if wsc.cell(r, id_col).value == _id:
                ev = wsc.cell(r, date_col).value
                ev_d = ev.date() if hasattr(ev, "date") else ev
                if ev_d == stamp_d:
                    return f"  ⏭️  {_id} already logged {stamp_d} — skipping duplicate"

    nr = wsc.max_row + 1

    def put(col, val):
        if col in Hc:
            wsc.cell(nr, Hc[col]).value = val

    put("ID", _id)
    put("Task", label)
    put("Category", "Spin")
    put("Completed Date", stamp)
    put("Notes", note)
    return f"  📝 logged to COMPLETED: '{label}' ({_id})"


_ISO_IN_UID = __import__("re").compile(r"\d{4}-\d{2}-\d{2}T[\d:.]+Z?")


def _plus_add_key(comp):
    """Stable id for a + task that never made it onto the sheet.

    Do NOT rsplit the uid on ':' to find the timestamp — the timestamp itself
    contains colons, so that returns '00.000Z' and every orphan collapses onto
    the same key. Match the ISO stamp explicitly instead.
    """
    at = comp.get("_addedAt") or ""
    if not at:
        mt = _ISO_IN_UID.search(comp.get("uid", "") or "")
        at = mt.group(0) if mt else ""
    digits = "".join(ch for ch in str(at) if ch.isdigit())[:14]
    return digits or "unknown"


def _already_logged_today(wb, label, stamp):
    """Has this exact label already been logged to COMPLETED on this date?

    The SPIN-{sid} dedupe inside _log_spin_to_completed can't protect a PLUS_ADD
    replay: on a second pass the sheet row is gone, so the same task logs under
    ADD-{ts} instead of SPIN-{sid} and slips past an ID-keyed check. Overlapping
    Action runs are routine here, so guard on label+date as well.
    """
    if "COMPLETED" not in wb.sheetnames or not label:
        return False
    wsc = wb["COMPLETED"]
    Hc = {c.value: i + 1 for i, c in enumerate(wsc[1])}
    tcol, dcol = Hc.get("Task"), Hc.get("Completed Date")
    if not tcol or not dcol:
        return False
    want = str(label).strip().lower()
    sd = stamp.date() if hasattr(stamp, "date") else stamp
    for r in range(2, wsc.max_row + 1):
        v = wsc.cell(r, tcol).value
        if v and str(v).strip().lower() == want:
            ev = wsc.cell(r, dcol).value
            ev = ev.date() if hasattr(ev, "date") else ev
            if ev == sd:
                return True
    return False


def process_plus_add_completions(wb, comps, stamp=None):
    """Finalize completions still carrying their front-end PLUS_ADD identity.

    THE STRANDING BUG. A '+' add is filed to SPIN WHEEL by process_adds() with a
    fresh SID, but the front-end list keeps the ORIGINAL uid
    (PLUS_ADD:{label}:{addedAt}). So when the user ticks it off, the payload
    arrives as source="PLUS_ADD" with no sid: it fails the SPIN_WHEEL source
    gate, fails the SPIN:/SPIN_WHEEL: uid-prefix fallback, lands in
    other_completions and queues in drain.json forever — the task keeps
    reappearing at the bottom of the list and never reaches COMPLETED.

    There is no SID to match on, so resolve by LABEL. That is safe here because
    process_adds() de-dups the sheet on lowercased label, so a label maps to at
    most one PLUS_ADD row.

    NEVER STRAND: if the row can't be resolved (the add never landed, or another
    run already deleted it), still log the win from the drain payload and clear
    the uid. A missing row must not cost the user a completion.
    """
    if not comps:
        return [], []
    msgs = []
    processed = []

    ws = wb["SPIN WHEEL"] if "SPIN WHEEL" in wb.sheetnames else None
    label_to_row, row_to_sid = {}, {}
    if ws is not None:
        header = {c.value: i + 1 for i, c in enumerate(ws[1])}
        task_col = header.get("Task", 1)
        sid_col = header.get("SID")
        for r in range(2, ws.max_row + 1):
            v = ws.cell(r, task_col).value
            if v:
                label_to_row.setdefault(str(v).strip().lower(), r)
                if sid_col:
                    row_to_sid[r] = ws.cell(r, sid_col).value

    resolved, orphans = [], []
    for comp in comps:
        label = (comp.get("label") or "").strip()
        uid = comp.get("uid", "")
        if not label:
            msgs.append(f"  ⏭️  PLUS_ADD {uid!r} has no label — clearing")
            processed.append(uid)
            continue
        row = label_to_row.get(label.lower())
        if row is None:
            orphans.append((uid, label, comp))
        else:
            resolved.append((row, row_to_sid.get(row), uid, label))

    # rows first, DESCENDING — deletes shift everything below up by one
    for row, sid, uid, label in sorted(resolved, key=lambda x: -x[0]):
        if stamp is not None and _already_logged_today(wb, label, stamp):
            msgs.append(f"  ⏭️  '{label}' already in COMPLETED today — deleting row only")
        elif stamp is not None:
            line = _log_spin_to_completed(
                wb, label, sid if sid is not None else _plus_add_key({"uid": uid}),
                stamp, id_prefix="SPIN" if sid is not None else "ADD",
                note="✅ Completed via + quick-add")
            if line:
                msgs.append(line)
        ws.delete_rows(row, 1)
        msgs.append(f"  ✅ PLUS_ADD '{label}' → COMPLETED, SPIN WHEEL row {row} deleted")
        processed.append(uid)
        # THE SECOND HALF OF THE STRANDING BUG. A '+' task has TWO identities:
        # the front-end list holds PLUS_ADD:{label}:{addedAt}, but process_adds()
        # seeded state.json under the canonical SPIN_WHEEL:{sid}. Returning only
        # the PLUS_ADD uid clears drain.json and writes the Beast, but the state
        # removal matches nothing — so the task keeps showing on the wheel AND in
        # the box even though it is fully completed. Emit BOTH uid forms so the
        # refill actually removes it.
        if sid is not None:
            processed.append(f"SPIN_WHEEL:{sid}")
            processed.append(f"SPIN:{sid}")

    for uid, label, comp in orphans:
        if stamp is not None and _already_logged_today(wb, label, stamp):
            msgs.append(f"  ⏭️  '{label}' already in COMPLETED today — clearing uid only")
            processed.append(uid)
            continue
        if stamp is not None:
            line = _log_spin_to_completed(
                wb, label, _plus_add_key(comp), stamp, id_prefix="ADD",
                note="✅ Completed via + quick-add (no sheet row)")
            if line:
                msgs.append(line)
        msgs.append(f"  ✅ PLUS_ADD '{label}' → COMPLETED (never reached the sheet) — clearing uid")
        processed.append(uid)

    return processed, msgs


def process_spin_wheel_completions(wb, comps, stamp=None):
    """Log each completed spin task to COMPLETED, then delete its SPIN WHEEL row.

    uid format: SPIN_WHEEL:{row}. Deletes shift everything below up by one,
    so we MUST delete in descending row order or later deletes hit the wrong
    rows. Returns (processed_uids, messages).

    stamp: Alaska completion date (datetime). If None, completions are still
    deleted but NOT logged (caller should always pass it).
    """
    if "SPIN WHEEL" not in wb.sheetnames:
        return [], ["  ❌ SPIN WHEEL sheet not found — skipping all spin completions"]

    ws = wb["SPIN WHEEL"]
    header = {c.value: i + 1 for i, c in enumerate(ws[1])}
    if "SID" not in header:
        return [], ["  ❌ SPIN WHEEL missing SID column — cannot ID-match"]
    sid_col = header["SID"]
    task_col = header.get("Task", 1)
    processed = []
    msgs = []

    # ID-BASED: uid = SPIN:{sid}. Resolve each SID to its CURRENT row, then
    # delete by descending row so shifts don't corrupt remaining deletes.
    # We resolve rows fresh (not from drain) so prior deletes in THIS batch
    # are already reflected by re-scanning each time.
    targets = []  # (sid, uid, label)
    for comp in comps:
        uid = comp.get("uid", "")
        sid = comp.get("sid")
        if sid is None:
            # The front-end emits source 'SPIN_WHEEL' with uid 'SPIN_WHEEL:{sid}'.
            # Older notes/contract sometimes say 'SPIN:{sid}'. Accept BOTH prefixes
            # so a naming drift can't silently strand a spin completion.
            sid = _uid_tail_int(uid, "SPIN_WHEEL")
            if sid is None:
                sid = _uid_tail_int(uid, "SPIN")
        if sid is None:
            msgs.append(f"  ⚠️  malformed SPIN entry {uid!r}: no resolvable SID")
            continue
        targets.append((sid, uid, comp.get("label", "?")))

    # Resolve all SIDs to rows FIRST (before any deletes), then delete descending.
    sid_to_row = {}
    for r in range(2, ws.max_row + 1):
        v = ws.cell(r, sid_col).value
        if v is not None:
            sid_to_row[v] = r

    resolved = []
    for sid, uid, label in targets:
        row = sid_to_row.get(sid)
        if row is None:
            # SID already absent from the sheet (e.g. an overlapping Action run
            # deleted the row first, or it shifted out). Previously this branch
            # cleared the uid as "done" but NEVER logged the win — so a spin
            # completion that resolved here vanished with no COMPLETED record
            # (the 'posykin handle' disappearance). We DON'T have the sheet row
            # anymore, but the drain payload carried the label, so log from that
            # before clearing. Without this, any racing/already-gone spin loses
            # its win silently.
            if stamp is not None and label and label != "?":
                logline = _log_spin_to_completed(wb, label, sid, stamp)
                if logline:
                    msgs.append(logline + " (from payload — row already gone)")
            msgs.append(f"  ⏭️  SID {sid} not found (already gone?) — logged from payload, clearing uid")
            processed.append(uid)  # already absent = effectively done
            continue
        resolved.append((row, sid, uid, label))

    for row, sid, uid, label in sorted(resolved, key=lambda x: x[0], reverse=True):
        actual = ws.cell(row, task_col).value
        # 1. log to COMPLETED first (so a delete failure can't lose the win)
        if stamp is not None:
            logline = _log_spin_to_completed(wb, actual or label, sid, stamp)
            if logline:
                msgs.append(logline)
        # 2. then delete the SPIN WHEEL row
        ws.delete_rows(row, 1)
        msgs.append(f"  ✅ SPIN deleted SID {sid} ('{actual or label}')")
        processed.append(uid)

    return processed, msgs


def _next_task_id(wb):
    """Next free TASKS ID = max over TASKS ∪ COMPLETED + 1 — the same rule the
    canonical process_completions engine uses. (Max over TASKS alone can hand
    out an ID a completed task already owns once the newest IDs are done.)"""
    ids = []
    for sheet in ("TASKS", "COMPLETED"):
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        H = {c.value: i + 1 for i, c in enumerate(ws[1])}
        col = H.get("ID", 1)
        for r in range(2, ws.max_row + 1):
            v = ws.cell(r, col).value
            if isinstance(v, (int, float)):
                ids.append(int(v))
    return (max(ids) + 1) if ids else 10001


RECUR_TYPES = {"none": "None", "interval from completion": "Interval from completion",
               "weekly": "Weekly", "monthly": "Monthly", "yearly": "Yearly",
               "interval+weekday": "Interval+Weekday"}


def process_newtask(wb, add):
    """➕ NEW TASK (Box v35): a brand-new real task filed from the Box's long-
    press ＋ sheet — no Claude thread needed.

    Payload rides /add with a `newtask` block:
      {"label", "start": "YYYY-MM-DD", "category", "aw",
       "recType": one of RECUR_TYPES (or None), "recValue": e.g. "2 weeks"}
    Appends a TASKS row (ID = next free over TASKS ∪ COMPLETED, Task, AW,
    Category, Start Date, Recurring Type/Value, Notes breadcrumb). Idempotent:
    a label already on TASKS is not duplicated.

    Returns (ok, wheel_item_or_None, msgs). If the start date is today or
    earlier AND it's a Daily-Ten weight (AW 3-7), a TASKS wheel item is
    returned so it shows on the wheel right away; otherwise the normal
    refill / day-anchored sweep picks it up on its Start Date.
    """
    nt = add.get("newtask") or {}
    label = (nt.get("label") or add.get("label") or "").strip()
    if not label:
        return True, None, ["  ⏭️  newtask with empty label — clearing"]
    if "TASKS" not in wb.sheetnames:
        return False, None, ["  ❌ TASKS sheet not found — cannot add task"]
    ws = wb["TASKS"]
    H = {c.value: i + 1 for i, c in enumerate(ws[1])}
    need = ["ID", "Task", "Anchor Weight", "Category", "Start Date"]
    if any(k not in H for k in need):
        return False, None, [f"  ❌ TASKS missing one of {need} — cannot add task"]
    msgs = []
    today = alaska_stamp_date()
    try:
        y, m, d = [int(x) for x in str(nt.get("start", "")).split("-")]
        start_dt = datetime(y, m, d)
    except Exception:
        start_dt = today
        msgs.append(f"  ⚠️  newtask '{label}': bad start {nt.get('start')!r} → today")
    try:
        aw = int(nt.get("aw"))
        if not 1 <= aw <= 8:
            raise ValueError
    except Exception:
        aw = 4
        msgs.append(f"  ⚠️  newtask '{label}': bad AW {nt.get('aw')!r} → 4")
    category = (nt.get("category") or "").strip() or "Personal"
    rtype = RECUR_TYPES.get(str(nt.get("recType") or "none").strip().lower(), "None")
    rval = (str(nt.get("recValue") or "").strip() or None) if rtype != "None" else None
    if rtype != "None" and not rval:
        msgs.append(f"  ⚠️  newtask '{label}': {rtype} with no value → filed as non-recurring")
        rtype = "None"

    existing = {str(ws.cell(r, H["Task"]).value).strip().lower()
                for r in range(2, ws.max_row + 1) if ws.cell(r, H["Task"]).value}
    if label.lower() in existing:
        return True, None, msgs + [f"  ⏭️  newtask '{label}': already on TASKS — not duplicating"]

    new_id = _next_task_id(wb)
    r = ws.max_row + 1
    ws.cell(r, H["ID"]).value = new_id
    ws.cell(r, H["Task"]).value = label
    ws.cell(r, H["Anchor Weight"]).value = aw
    ws.cell(r, H["Category"]).value = category
    ws.cell(r, H["Start Date"]).value = start_dt
    if "Recurring Type" in H:
        ws.cell(r, H["Recurring Type"]).value = rtype
    if "Recurring Value" in H and rval:
        ws.cell(r, H["Recurring Value"]).value = rval
    if "Notes" in H:
        ws.cell(r, H["Notes"]).value = f"➕ Added from the Box {today.date().isoformat()}"
    rec_txt = f" · repeats {rtype}: {rval}" if rtype != "None" else ""
    msgs.append(f"  ✅ NEW TASK ID {new_id} '{label}' · AW{aw} · {category} · starts {start_dt.date().isoformat()}{rec_txt}")

    item = None
    if start_dt.date() <= today.date() and 3 <= aw <= 7:
        shown = f"✨ {label}" if rtype != "None" and not label.startswith("✨") else label
        item = {"source": "TASKS", "id": new_id, "label": shown, "aw": aw,
                "cat": category, "uid": f"TASKS:{new_id}"}
    return True, item, msgs


def _promote_key(add):
    """Drain identity key — same shape as a plain add so the drain rewrite
    (which keys on PLUS_ADD:{label}:{_addedAt}) drops it once handled."""
    return f"PLUS_ADD:{(add.get('label') or '').strip()}:{add.get('_addedAt', '')}"


def process_promote(wb, add):
    """📅 PROMOTE (Box v28): a spin task becomes a REAL Beast task.

    The Box POSTs a normal /add payload with an extra `promote` block:
      {"fromUid": "SPIN:337", "sid": 337, "label": ..., "start": "YYYY-MM-DD",
       "category": "Home", "aw": 4}
    We append a TASKS row (ID = max+1, Task, Anchor Weight, Category, Start
    Date, Recurring Type=None, Notes breadcrumb) and delete the SPIN WHEEL row
    (by SID, label fallback). NO spin row is created, NO wheel item seeded.

    Returns (ok, synthetic_completion_or_None, messages). The synthetic
    completion ({"source":"SPIN_WHEEL","uid":"SPIN_WHEEL:{sid}"}) rides the
    normal refill + /clear-uids path so the wheel slot is removed and refilled
    exactly as if the task had been completed — without touching COMPLETED.
    Idempotent: if the label already sits on TASKS, the spin row is still
    deleted (if present) and the op is treated as done.
    """
    pr = add.get("promote") or {}
    label = (pr.get("label") or add.get("label") or "").strip()
    msgs = []
    if not label:
        return True, None, ["  ⏭️  promote with empty label — clearing"]
    if "TASKS" not in wb.sheetnames:
        return False, None, ["  ❌ TASKS sheet not found — cannot promote"]

    # --- parse fields ---
    try:
        y, m, d = [int(x) for x in str(pr.get("start", "")).split("-")]
        start_dt = datetime(y, m, d)
    except Exception:
        start_dt = alaska_stamp_date()
        msgs.append(f"  ⚠️  promote '{label}': bad start {pr.get('start')!r} → using today")
    try:
        aw = int(pr.get("aw"))
        if not 1 <= aw <= 8:
            raise ValueError
    except Exception:
        aw = 4
        msgs.append(f"  ⚠️  promote '{label}': bad AW {pr.get('aw')!r} → 4")
    category = (pr.get("category") or "").strip() or "Personal"
    sid = pr.get("sid")
    if sid is None:
        tail = _uid_tail_int(pr.get("fromUid") or "", "SPIN")
        if tail is None:
            tail = _uid_tail_int(pr.get("fromUid") or "", "SPIN_WHEEL")
        sid = tail

    # --- TASKS row (skip if the label is already a real task) ---
    ws = wb["TASKS"]
    H = {c.value: i + 1 for i, c in enumerate(ws[1])}
    need = ["ID", "Task", "Anchor Weight", "Category", "Start Date"]
    if any(k not in H for k in need):
        return False, None, [f"  ❌ TASKS missing one of {need} — cannot promote"]
    existing = {str(ws.cell(r, H["Task"]).value).strip().lower()
                for r in range(2, ws.max_row + 1) if ws.cell(r, H["Task"]).value}
    if label.lower() in existing:
        msgs.append(f"  ⏭️  promote '{label}': already on TASKS — not duplicating")
    else:
        new_id = _next_task_id(wb)   # TASKS ∪ COMPLETED, like the engine
        r = ws.max_row + 1
        ws.cell(r, H["ID"]).value = new_id
        ws.cell(r, H["Task"]).value = label
        ws.cell(r, H["Anchor Weight"]).value = aw
        ws.cell(r, H["Category"]).value = category
        ws.cell(r, H["Start Date"]).value = start_dt
        if "Recurring Type" in H:
            ws.cell(r, H["Recurring Type"]).value = "None"
        if "Notes" in H:
            ws.cell(r, H["Notes"]).value = f"📅 Promoted from spin wheel {alaska_stamp_date().date().isoformat()}"
        msgs.append(f"  ✅ PROMOTE '{label}' → TASKS ID {new_id} · AW{aw} · {category} · starts {start_dt.date().isoformat()}")

    # --- delete the SPIN WHEEL row (by SID, else label) ---
    if "SPIN WHEEL" in wb.sheetnames:
        sw = wb["SPIN WHEEL"]
        SH = {c.value: i + 1 for i, c in enumerate(sw[1])}
        task_col, sid_col = SH.get("Task", 1), SH.get("SID")
        hit = None
        if sid is not None and sid_col:
            for rr in range(2, sw.max_row + 1):
                v = sw.cell(rr, sid_col).value
                if isinstance(v, (int, float)) and int(v) == int(sid):
                    hit = rr; break
        if hit is None:
            # label fallback matches the ORIGINAL spin label (v28e lets the Box
            # rename the task on promote; the sheet still has the old text)
            orig = (pr.get("origLabel") or label).strip().lower()
            for rr in range(2, sw.max_row + 1):
                v = sw.cell(rr, task_col).value
                if v and str(v).strip().lower() == orig:
                    hit = rr
                    if sid is None and sid_col and isinstance(sw.cell(rr, sid_col).value, (int, float)):
                        sid = int(sw.cell(rr, sid_col).value)
                    break
        if hit is not None:
            sw.delete_rows(hit, 1)
            msgs.append(f"  🗑️  SPIN WHEEL row {hit} (SID {sid}) removed")
        else:
            msgs.append(f"  ⏭️  no SPIN WHEEL row for SID {sid} / '{label}' (already gone)")

    synth = None
    if sid is not None:
        synth = {"source": "SPIN_WHEEL", "sid": int(sid), "row": int(sid),
                 "label": label, "uid": f"SPIN_WHEEL:{int(sid)}", "_promoted": True}
    return True, synth, msgs


def process_reschedule(wb, add):
    """📅 RESCHEDULE (Box v28b): move a REAL task's Start Date from the Box.

    Payload rides /add with a `reschedule` block:
      {"uid": "TASKS:11762" | "COURAGE:11762:0", "id": 11762, "label": ...,
       "start": "YYYY-MM-DD"}
    Overwrites Start Date on the TASKS row (by ID, label fallback). Due Date is
    never touched (financial-only). Returns (ok, synthetic_completion, msgs);
    the synthetic completion pulls the item off the wheel + refills its slot
    via the normal rail. Idempotent: rewriting the same date is a no-op.
    """
    rs = add.get("reschedule") or {}
    label = (rs.get("label") or add.get("label") or "").strip()
    uid = str(rs.get("uid") or "")
    if "TASKS" not in wb.sheetnames:
        return False, None, ["  ❌ TASKS sheet not found — cannot reschedule"]
    try:
        y, m, d = [int(x) for x in str(rs.get("start", "")).split("-")]
        start_dt = datetime(y, m, d)
    except Exception:
        return True, None, [f"  ⏭️  reschedule '{label}': bad start {rs.get('start')!r} — clearing"]
    tid = rs.get("id")
    if tid is None:
        for pfx in ("TASKS", "COURAGE"):
            t = _uid_tail_int(uid, pfx) if not uid.startswith("COURAGE:") else None
            if t is not None:
                tid = t; break
        if tid is None and uid.startswith("COURAGE:"):
            try:
                tid = int(uid.split(":")[1])
            except Exception:
                tid = None

    ws = wb["TASKS"]
    H = {c.value: i + 1 for i, c in enumerate(ws[1])}
    if "ID" not in H or "Start Date" not in H or "Task" not in H:
        return False, None, ["  ❌ TASKS missing ID/Task/Start Date — cannot reschedule"]
    hit = None
    if tid is not None:
        for r in range(2, ws.max_row + 1):
            v = ws.cell(r, H["ID"]).value
            if isinstance(v, (int, float)) and int(v) == int(tid):
                hit = r; break
    if hit is None and label:
        for r in range(2, ws.max_row + 1):
            v = ws.cell(r, H["Task"]).value
            if v and str(v).strip().lower() == label.lower():
                hit = r
                v2 = ws.cell(r, H["ID"]).value
                if isinstance(v2, (int, float)):
                    tid = int(v2)
                break
    if hit is None:
        return True, None, [f"  ⏭️  reschedule: no TASKS row for id {tid} / '{label}' — clearing"]
    old = ws.cell(hit, H["Start Date"]).value
    ws.cell(hit, H["Start Date"]).value = start_dt
    msgs = [f"  📅 RESCHEDULE ID {tid} '{ws.cell(hit, H['Task']).value}': start {getattr(old, 'date', lambda: old)()} → {start_dt.date().isoformat()}"]
    synth = None
    if tid is not None:
        import re as _re
        su = uid if _re.match(r"^(TASKS|COURAGE):\d+", uid) else f"TASKS:{int(tid)}"
        synth = {"source": "COURAGE" if su.startswith("COURAGE:") else "TASKS",
                 "id": int(tid), "parentId": int(tid), "label": label,
                 "uid": su, "_rescheduled": True}
    return True, synth, msgs


def process_adds(wb, adds):
    """Append each PLUS_ADD from the front end to the SPIN WHEEL sheet as a new
    one-off spin row. Per the 2026-06-14 design decision: everything added from
    a front-end app becomes a SPIN item — no classification, no Claude triage.

    Each new row gets a fresh SID (max existing + 1, incrementing across this
    batch). Returns (processed_add_keys, new_spin_items, messages) where:
      • processed_add_keys = the drain-add identity keys we handled (so they're
        dropped from drain.json)
      • new_spin_items = list of dicts for state.json/wheel refill seeding so the
        new item shows on the wheel immediately: {source,row(SID),label,uid,...}
      • messages = human-readable log lines
    """
    promoted = []   # synthetic SPIN completions for refill + clear-uids
    if not adds:
        return [], [], [], promoted
    if "SPIN WHEEL" not in wb.sheetnames:
        return [], [], ["  ❌ SPIN WHEEL sheet not found — cannot file adds"], promoted

    ws = wb["SPIN WHEEL"]
    header = {c.value: i + 1 for i, c in enumerate(ws[1])}
    task_col = header.get("Task", 1)
    src_col = header.get("Source")
    sid_col = header.get("SID")
    if sid_col is None:
        return [], [], ["  ❌ SPIN WHEEL missing SID column — cannot file adds"], promoted

    # Next SID = max existing + 1
    existing_sids = [ws.cell(r, sid_col).value for r in range(2, ws.max_row + 1)
                     if isinstance(ws.cell(r, sid_col).value, (int, float))]
    next_sid = (max(existing_sids) + 1) if existing_sids else 1

    processed_keys = []
    new_items = []
    msgs = []

    # De-dup guard: don't add a label that already sits on the SPIN WHEEL sheet
    existing_labels = {str(ws.cell(r, task_col).value).strip().lower()
                       for r in range(2, ws.max_row + 1)
                       if ws.cell(r, task_col).value}

    for add in adds:
        label = (add.get("label") or "").strip()
        added_at = add.get("_addedAt", "")
        # identity key matches how the front-end/worker keys a PLUS_ADD uid
        key = f"PLUS_ADD:{label}:{added_at}"
        # 📅 PROMOTE rides the /add rail but is NOT a spin add — handle it
        # BEFORE the SPIN-WHEEL dedup guard (the label is, by definition,
        # already on the SPIN WHEEL sheet).
        if isinstance(add.get("promote"), dict):
            ok, synth, pmsgs = process_promote(wb, add)
            msgs.extend(pmsgs)
            if ok:
                processed_keys.append(key)
                if synth:
                    promoted.append(synth)
            continue
        # ➕ NEW TASK from the Box sheet — straight onto TASKS (not a spin add)
        if isinstance(add.get("newtask"), dict):
            ok, item, nmsgs = process_newtask(wb, add)
            msgs.extend(nmsgs)
            if ok:
                processed_keys.append(key)
                if item:
                    new_items.append(item)
            continue
        # 📅 RESCHEDULE: real task, new Start Date — same rail, same guard order
        if isinstance(add.get("reschedule"), dict):
            ok, synth, rmsgs = process_reschedule(wb, add)
            msgs.extend(rmsgs)
            if ok:
                processed_keys.append(key)
                if synth:
                    promoted.append(synth)
            continue
        if not label:
            msgs.append("  ⏭️  add with empty label — skipping")
            processed_keys.append(key)  # drop it from drain regardless
            continue
        if label.lower() in existing_labels:
            msgs.append(f"  ⏭️  '{label}' already on SPIN WHEEL — skip dup, clearing from drain")
            processed_keys.append(key)
            continue

        sid = next_sid
        next_sid += 1
        new_row = ws.max_row + 1
        ws.cell(new_row, task_col).value = label
        if src_col:
            ws.cell(new_row, src_col).value = "PLUS_ADD"
        ws.cell(new_row, sid_col).value = sid
        existing_labels.add(label.lower())

        # Wheel item so it shows immediately (uid uses canonical SPIN form)
        new_items.append({
            "source": "SPIN_WHEEL",
            "row": sid,           # SID is the stable key (front-end calls it row in spin uid)
            "sid": sid,
            "label": label,
            "uid": f"SPIN_WHEEL:{sid}",
        })
        processed_keys.append(key)
        msgs.append(f"  ✅ ADD filed → SPIN WHEEL SID {sid}: '{label}'")

    return processed_keys, new_items, msgs, promoted


# ─── ➡️ DASH MAILBOX (12/03) ────────────────────────────────────────
# Box can forward any row (task, zone, maintenance, spin, baby step) to Dump & Dash.
# The two home-screen apps can't see each other's storage, so they meet here: a
# tiny PUBLIC file, dash_inbox.json, in this repo. Box sends /add {toDash:{...}};
# Dash reads the file (raw, token-free) and pulls items onto its own local list.
#   • a forwarded item leaves the mailbox when ANY completion of its uid shows up
#     (Dash replays Box's exact /complete payload, or Box/wheel finished it), or
#     on /add {dashDone:{key}} (baby steps: Box-local, so Dash reports them here
#     and Box crosses them off when it next reads the file).
#   • /add {dashRecall:{key}} takes an item back out without completing it.
# Nothing here touches the Beast.
DASH_INBOX_PATH = "dash_inbox.json"

def _is_dash_add(a):
    return isinstance(a, dict) and any(isinstance(a.get(k), dict) for k in ("toDash", "dashDone", "dashRecall"))

def _dash_add_key(a):
    """Same identity key the worker uses for /add entries (see PLUS_ADD clearing)."""
    return f"PLUS_ADD:{(a.get('label') or '').strip()}:{a.get('_addedAt', '')}"

def process_dash_mailbox(dash_adds, completions, moved_uids=()):
    """Apply forward/done/recall ops + completion pruning to dash_inbox.json.
    moved_uids: rows the Box promoted (spin → real task) or rescheduled this run —
    they leave the mailbox too (and their baby steps), so Dash never finishes a
    stale copy. Returns (ok, messages). Commits via the contents API with SHA-retry."""
    import base64
    msgs = []
    done_uids = {c.get("uid") for c in completions if c.get("uid")}
    moved = {u for u in moved_uids if u}
    if not dash_adds and not done_uids and not moved:
        return True, msgs
    now = datetime.now(ZoneInfo("UTC"))
    for attempt in range(5):
        status, meta = gh("GET", f"/repos/karaemilie/chaos-lotus-state/contents/{DASH_INBOX_PATH}?ref=main")
        if status == 200:
            box = json.loads(base64.b64decode(meta["content"]) or b"{}")
            sha = meta["sha"]
        elif status == 404:
            box, sha = {}, None
        else:
            return False, [f"  ❌ dash mailbox read failed HTTP {status}"]
        items = [i for i in box.get("items", []) if isinstance(i, dict) and i.get("key")]
        done = [d for d in box.get("done", []) if isinstance(d, dict)]
        before = json.dumps([items, done], sort_keys=True)
        keys = {i["key"] for i in items}
        for a in dash_adds:
            if isinstance(a.get("toDash"), dict):
                t = a["toDash"]; k = t.get("key")
                sent = a.get("_addedAt") or ""
                stale = any(d.get("key") == k and (d.get("at") or "") >= sent.replace("Z", "+00:00") for d in done)
                if k and k not in keys and not stale and (t.get("label") or "").strip():
                    items.append({"key": k, "uid": t.get("uid"), "label": t["label"].strip(),
                                  "kind": t.get("kind"), "icon": t.get("icon") or "", "payload": t.get("payload"), "micro": t.get("micro"),
                                  "parent": t.get("parent"), "next": t.get("next") if isinstance(t.get("next"), list) else [],
                                  "parentPayload": t.get("parentPayload") if isinstance(t.get("parentPayload"), dict) else None,
                                  "sentAt": a.get("_addedAt") or now.isoformat()})
                    keys.add(k); msgs.append(f"  ➡️  to Dash: {t['label'][:50]}")
            elif isinstance(a.get("dashDone"), dict):
                k = a["dashDone"].get("key")
                hit = [i for i in items if i["key"] == k]
                items = [i for i in items if i["key"] != k]
                if k:
                    d = {"key": k, "at": now.isoformat()}
                    if hit and hit[0].get("micro"): d["micro"] = hit[0]["micro"]
                    elif isinstance(a["dashDone"].get("micro"), dict): d["micro"] = a["dashDone"]["micro"]
                    done.append(d); msgs.append(f"  ✅ Dash finished {k}")
            elif isinstance(a.get("dashRecall"), dict):
                k = a["dashRecall"].get("key")
                items = [i for i in items if i["key"] != k]; msgs.append(f"  ↩️  recalled from Dash: {k}")
        if done_uids:
            gone = [i for i in items if (i.get("uid") and i["uid"] in done_uids)
                    or (isinstance(i.get("micro"), dict) and i["micro"].get("k") in done_uids)]   # parent done → its steps go too
            if gone:
                items = [i for i in items if i not in gone]
                for i in gone:
                    done.append({"key": i["key"], "at": now.isoformat()})
                msgs.append(f"  🧹 mailbox: {len(gone)} forwarded item(s) completed")
        if moved:
            mv = [i for i in items if (i.get("uid") in moved) or (isinstance(i.get("micro"), dict) and i["micro"].get("k") in moved)]
            if mv:
                items = [i for i in items if i not in mv]
                msgs.append(f"  📅 mailbox: {len(mv)} forwarded item(s) moved/promoted in the Box — pulled back")
        # keep 'done' receipts 3 days (Box picks up baby-step ticks from them)
        cutoff = now.timestamp() - 3 * 86400
        def _ts(d):
            try: return datetime.fromisoformat(d["at"].replace("Z", "+00:00")).timestamp()
            except Exception: return 0
        done = [d for d in done if _ts(d) >= cutoff][-300:]
        if json.dumps([items, done], sort_keys=True) == before:
            return True, msgs
        body = {"message": f"📮 dash mailbox: {len(items)} waiting",
                "content": base64.b64encode(json.dumps({"items": items, "done": done, "updated": now.isoformat()}, indent=2).encode()).decode(),
                "branch": "main"}
        if sha: body["sha"] = sha
        st, _ = gh("PUT", f"/repos/karaemilie/chaos-lotus-state/contents/{DASH_INBOX_PATH}", body)
        if st in (200, 201):
            return True, msgs
        if st not in (409, 422):
            return False, msgs + [f"  ❌ dash mailbox save HTTP {st}"]
        msgs = []   # SHA raced another run — re-read and replay
    return False, ["  ❌ dash mailbox: gave up after SHA conflicts"]


def load_state_json():
    """Load state.json from THIS repo (chaos-lotus-state) via github API.
    Returns (state_dict, sha) or (None, None) if missing."""
    status, meta = gh("GET", "/repos/karaemilie/chaos-lotus-state/contents/state.json?ref=main")
    if status != 200:
        return None, None
    import base64
    return json.loads(base64.b64decode(meta["content"])), meta["sha"]


def save_state_json(state, sha, commit_msg):
    """Save state.json back to chaos-lotus-state repo, with SHA-conflict retry.

    Rapid completions trigger overlapping Action runs whose state.json writes
    race: the second writer's `sha` goes stale, GitHub returns 409 Conflict,
    and without a retry that write (INCLUDING its version bump) is silently
    lost — leaving the live state at a stale version, so front-ends that gate
    on `version` never see the update and keep showing completed items (ghosts).

    On conflict we re-fetch the current state, replay our task-set + a version
    bump ON TOP of whatever landed meanwhile, and retry — up to 4 times.
    """
    import base64

    def _put(body_state, body_sha):
        body = {
            "message": commit_msg,
            "content": base64.b64encode(json.dumps(body_state, indent=2, default=str).encode()).decode(),
            "branch": "main",
        }
        if body_sha:
            body["sha"] = body_sha
        return gh("PUT", "/repos/karaemilie/chaos-lotus-state/contents/state.json", body)

    status, result = _put(state, sha)
    attempts = 0
    while status == 409 and attempts < 4:
        attempts += 1
        print(f"   ⚠️  state.json 409 conflict — reloading + retrying ({attempts}/4)")
        fresh, fresh_sha = load_state_json()
        if fresh is None:
            break
        # Replay our intended task-set on top of fresh, bump version from fresh
        # so it always strictly increases past whatever just landed.
        merged = dict(fresh)
        merged["tasks"] = state.get("tasks", fresh.get("tasks", []))
        merged["version"] = fresh.get("version", 0) + 1
        merged["updated"] = state.get("updated")
        merged["buckets"] = state.get("buckets", fresh.get("buckets"))
        state = merged
        status, result = _put(state, fresh_sha)
    return status, result


def auto_reset_exhausted_floors(wb, floors):
    """Clear Completed dates for every zone on each exhausted floor, AND for
    MAINTENANCE if 'Maintenance' is flagged. Returns dict {floor: cleared_count}.

    This is the 'last mile' that makes floor-cycle resets fully hands-off: when
    refill_zone / refill_maintenance detect a wrapped (exhausted) floor, instead
    of only flagging resetNeeded for a human/Claude, the Action clears the cycle
    itself in the same run. Caller is responsible for committing the Beast after.
    """
    if not floors:
        return {}
    cleared = {}
    floors = set(floors)

    # ZONES floors
    if "ZONES" in wb.sheetnames:
        ws = wb["ZONES"]
        H = {c.value: i + 1 for i, c in enumerate(ws[1])}
        fcol, ccol = H.get("Floor"), H.get("Completed")
        if fcol and ccol:
            for r in range(2, ws.max_row + 1):
                fl = ws.cell(r, fcol).value
                if fl in floors and ws.cell(r, ccol).value is not None:
                    ws.cell(r, ccol).value = None
                    cleared[fl] = cleared.get(fl, 0) + 1

    # MAINTENANCE pseudo-floor
    if "Maintenance" in floors and "MAINTENANCE" in wb.sheetnames:
        ws = wb["MAINTENANCE"]
        H = {c.value: i + 1 for i, c in enumerate(ws[1])}
        ccol = H.get("Completed")
        if ccol:
            n = 0
            for r in range(2, ws.max_row + 1):
                if ws.cell(r, ccol).value is not None:
                    ws.cell(r, ccol).value = None
                    n += 1
            if n:
                cleared["Maintenance"] = n

    return cleared


def apply_refills(wb, processed_completions, today, pending_uids=None):
    """For each processed completion, remove it from state.json and add a fresh
    item in the same category. Returns (refill_summary, ok).

    processed_completions: list of the drain completion dicts that were
    successfully stamped/deleted this run.
    pending_uids: uids of completions still queued for Claude's engine (tapped
    but not yet finalized) — excluded from refill so they don't resurface.
    """
    pending_uids = pending_uids or set()
    try:
        import chaos_kv_refill as refill
    except ImportError:
        print("   ⚠️  chaos_kv_refill not importable — skipping refill")
        return [], False, []

    state, sha = load_state_json()
    if state is None:
        print("   ⚠️  state.json not loadable — skipping refill")
        return [], False, []

    tasks = state.get("tasks", [])
    completed_uids = {c.get("uid") for c in processed_completions}

    # IDEMPOTENCY GUARD (prevents over-fill from overlapping/queued Action runs):
    # When taps fire fast, multiple runs can each see the same completion in the
    # drain (the worker keeps appending; clears lag). Without this, every run
    # refills for every completion it sees → the wheel balloons (45 vs 42).
    # Fix: a completion only earns a refill if its item was ACTUALLY on the wheel
    # at the start of THIS run. If a prior run already removed it, it's already
    # been refilled — skip. We capture the pre-removal uid set to decide this.
    uids_before = {t.get("uid") for t in tasks}

    # CANONICAL UID MATCH (fixes the "completed spin item reappears" bug):
    # The front-end/worker emit spin completions as 'SPIN_WHEEL:{sid}', but the
    # wheel slot in state.json is stored as 'SPIN:{sid}' (documented prefix
    # drift). A raw string compare ('SPIN:474' != 'SPIN_WHEEL:474') then FAILS
    # to remove the just-completed slot — the sheet row is deleted and COMPLETED
    # is written, but the wheel still shows the item, so it gets served again.
    # Normalize both sides to (SOURCE_ROOT, tail) so the prefix variant can't
    # strand a completed slot. SPIN_WHEEL and SPIN collapse to the same root.
    def _canon_uid(u):
        if not u:
            return u
        parts = str(u).split(":")
        root = parts[0]
        if root in ("SPIN", "SPIN_WHEEL"):
            root = "SPIN"  # collapse the drift
        return ":".join([root] + parts[1:])

    completed_canon = {_canon_uid(u) for u in completed_uids}

    # 1. Remove completed items from the wheel (canonical match)
    tasks = [t for t in tasks if _canon_uid(t.get("uid")) not in completed_canon]

    # Only these completions get a refill: their item was present before removal.
    # (Spin/zone/maint matched by uid; tasks/courage matched by uid too.)
    refillable_uids = {u for u in completed_uids if u in uids_before}

    # 2. For each completion, compute a replacement (skip spin — by design).
    #    CRITICAL: exclude the just-completed uids AND their parent-task ids from
    #    eligibility, so a task you just finished can't immediately reappear.
    on_wheel = {t.get("uid") for t in tasks}
    # Build exclusion set covering all uid shapes a completed task could match:
    # its own uid, plus the cross-source forms (a completed COURAGE:123:0 must
    # also block TASKS:123, and vice-versa).
    just_done = set(completed_uids)
    for c in processed_completions:
        pid = c.get("parentId") or c.get("id")
        if pid is not None:
            just_done.add(f"TASKS:{pid}")
            just_done.add(f"COURAGE:{pid}:0")
    exclude = on_wheel | just_done | set(pending_uids)
    summary = []
    reset_floors = []  # floors whose Completed dates need a Claude-side reset
    for comp in processed_completions:
        # Idempotency: skip refill if this completion's item wasn't on the wheel
        # at the start of this run (a prior overlapping run already handled it).
        if comp.get("uid") not in refillable_uids:
            continue
        src = comp.get("source")
        # TRUE on-wheel TASKS count (recomputed each iteration as refills are
        # appended) — NOT the exclude set, which is polluted with just-completed
        # task uids. The cap-guard must measure the actual wheel so a batch of
        # completions can each refill instead of being blocked after the first.
        real_task_count = sum(1 for t in tasks if t.get("source") == "TASKS")
        new_item = refill.refill_for(src, wb, comp, exclude, today, wheel_task_count=real_task_count)
        if new_item:
            # Catch a floor-wrap reset signal (strip it before storing on wheel)
            rf_floor = new_item.pop("_resetFloor", None)
            if rf_floor:
                reset_floors.append(rf_floor)
            # DEDUP SPECIALS: never allow two Frogs or two Business items on the
            # wheel. Under rapid taps, overlapping runs could each add a special,
            # and an extra special inflates the TASKS count past the cap-guard's
            # headroom — silently blocking later daily-ten refills (the "41 short"
            # bug). If a special of this type is already present, skip the add.
            sp = new_item.get("specialZone")
            if sp and any(t.get("specialZone") == sp for t in tasks):
                summary.append(f"{src}: (skipped dup {sp})")
                continue
            tasks.append(new_item)
            exclude.add(new_item["uid"])
            pid2 = new_item.get("parentId") or new_item.get("id")
            if pid2 is not None:
                exclude.add(f"TASKS:{pid2}")
                exclude.add(f"COURAGE:{pid2}:0")
            summary.append(f"{src}: +{new_item['label'][:40]}")
        elif src != "SPIN_WHEEL":
            summary.append(f"{src}: (none eligible)")

    # 2b. SAFETY SWEEP: dedupe any specials that slipped in from a prior run
    # (keep the first of each specialZone). Belt-and-suspenders against the
    # cap-guard-inflation bug.
    seen_special = set()
    deduped = []
    for t in tasks:
        sp = t.get("specialZone")
        if sp:
            if sp in seen_special:
                continue  # drop the duplicate special
            seen_special.add(sp)
        deduped.append(t)
    tasks = deduped

    # 2c. DAY-ANCHORED SWEEP: force every recurring TASKS task whose Start == today
    # onto the wheel, so day-specific rhythm tasks (Monday trash, Saturday
    # redistribute, etc.) reliably surface ON their day instead of only competing
    # in the refill pool. Bumps the least-urgent one-time filler to hold the cap;
    # if the wheel is all-recurring with no filler, adds anyway (temporary
    # over-cap, self-correcting). Runs once per cycle on the final assembled list.
    try:
        import chaos_kv_refill as _refill
        # TRUE calendar date in Alaska — NOT the `today` passed in, which comes
        # from alaska_stamp_date() and has a 3am pivot (before 3am it returns
        # YESTERDAY, correct for completion STAMPS but wrong for the sweep, which
        # must match tasks' real Start dates). A task dated 8/31 completed at 1am
        # on 8/31 was invisible to the sweep because stamp-date said 8/30.
        sweep_today = datetime.now(ZoneInfo("America/Anchorage")).date()
        # IDs finalized this cycle — extract numeric task id from every completed
        # uid shape (TASKS:123, COURAGE:123:0) so the sweep won't re-add a task
        # you just completed even if its regenerated instance is dated today.
        just_completed_ids = set()
        for _u in completed_uids:
            _parts = str(_u).split(":")
            if _parts and _parts[0] in ("TASKS", "COURAGE") and len(_parts) > 1:
                just_completed_ids.add(_parts[1])
        sweep = _refill.force_due_today_recurring(
            wb, tasks, sweep_today, exclude_ids=just_completed_ids
        )
        # BREADCRUMB: stash the sweep result on the module so the receipt writer
        # can surface it in last_sync.json (Action stdout isn't fetchable). Records
        # what the sweep saw + did every cycle, so we can diagnose without logs.
        globals()["_LAST_SWEEP"] = {
            "added": sweep["added"], "bumped": sweep["bumped"],
            "today": str(sweep_today), "stampToday": str(today), "ran": True,
        }
        if sweep["added"]:
            summary.append(
                f"📌 Day-anchored: +{len(sweep['added'])} due-today recurring"
                + (f", -{len(sweep['bumped'])} filler bumped" if sweep["bumped"] else "")
            )
    except Exception as _sweep_err:  # non-fatal: never block the drain on the sweep
        globals()["_LAST_SWEEP"] = {"ran": False, "error": str(_sweep_err), "today": str(today)}
        print(f"   ⚠️  day-anchored sweep skipped: {_sweep_err}")

    # 3. Write state.json back with bumped version
    state["tasks"] = tasks
    state["version"] = state.get("version", 0) + 1
    state["updated"] = datetime.now(ZoneInfo("UTC")).isoformat()
    counts = {}
    for t in tasks:
        counts[t.get("source", "?")] = counts.get(t.get("source", "?"), 0) + 1
    state["buckets"] = counts

    status, result = save_state_json(
        state, sha,
        f"🔄 Auto-refill: -{len(completed_uids)} done, +{len([s for s in summary if s.startswith(('ZONES','MAINTENANCE','TASKS','COURAGE')) and '+' in s])} fresh"
    )
    if status in (200, 201):
        print(f"   ✅ state.json refilled → version {state['version']}")
        return summary, True, reset_floors
    else:
        print(f"   ⚠️  state.json save failed: HTTP {status}")
        return summary, False, reset_floors


def finalize_task_completions(comps):
    """Finalize TASKS + COURAGE completions in the Beast via the canonical
    process_completions engine (single source of truth — co-located in this
    repo, so the Action always runs the current version).

    COURAGE:{parentId}:0 and TASKS:{id} both resolve to a TASKS row by ID;
    completing a courage item completes its parent task. Returns
    (results_dict_or_None, ok).
    """
    if not comps:
        return None, True
    try:
        import process_completions as pcmod
    except ImportError:
        print("   ⚠️  process_completions engine not importable — leaving TASKS/COURAGE queued")
        return None, False

    # Resolve each uid to a parent TASKS id
    ids = []
    for c in comps:
        uid = c.get("uid", "")
        if c.get("source") == "TASKS":
            tid = c.get("id")
            if tid is None and uid.startswith("TASKS:"):
                try: tid = int(uid.split(":")[1])
                except (IndexError, ValueError): tid = None
            if tid is not None: ids.append(tid)
        elif c.get("source") == "COURAGE":
            pid = c.get("parentId")
            if pid is None and uid.startswith("COURAGE:"):
                try: pid = int(uid.split(":")[1])
                except (IndexError, ValueError): pid = None
            if pid is not None: ids.append(pid)
    if not ids:
        return None, True

    print(f"\n📜 Finalizing {len(ids)} TASKS/COURAGE completion(s) via engine: {ids}")

    # Run the engine inside the retry's apply_fn so a SHA-409 conflict (the
    # worker/refill commits to the Beast repo between our checkout and our PUT —
    # common when several completions land in the same minute) RELOADS the Beast
    # and RE-APPLIES idempotently instead of crashing the step. process_completions
    # keys by ID, so re-applying is safe. Previously this path used the plain
    # save_beast() with no retry, so a same-minute completion flood could 409 →
    # RuntimeError → step fail → drain never cleared → completions stranded.
    captured = {"results": None, "audit_failed": False}

    def _apply(wb, _stamp):
        results = pcmod.process_completions(wb, ids)
        captured["results"] = results
        if results.get("audit"):
            captured["audit_failed"] = True
            raise _AuditAbort(f"audit problems: {results['audit']}")

    try:
        save_beast_with_retry(
            _apply,
            f"🤖 Auto-finalize: {len(ids)} TASKS/COURAGE → COMPLETED",
        )
    except _AuditAbort:
        results = captured["results"] or {}
        print(f"   🔴 AUDIT PROBLEMS: {results.get('audit')} — NOT saving, leaving queued")
        return results, False
    except BeastDeferred:
        # Exhausted 409 budget under flood — items stay in drain, next run sweeps.
        print("   ⏸️  TASKS/COURAGE finalize deferred (Beast 409 flood) — items remain queued, self-heal next run")
        return captured["results"], False

    results = captured["results"] or {}
    for tid, name in results.get("completed", []):
        print(f"   ✅ {name[:45]} → COMPLETED")
    for nid, name, nxt in results.get("recurred", []):
        print(f"   🔄 recurring next: {name[:35]} → {nxt}")
    for uid_, name in results.get("unlocked", []):
        print(f"   🔓 unlocked next-in-seq: {name[:40]}")
    if results.get("errors"):
        print(f"   ⚠️  errors: {results['errors']}")
    print("   🐝 Beast updated with finalized completions")
    return results, True


def write_sync_receipt(processed_uids, processed_details, remaining_completions, remaining_adds):
    """Write a token-free verification breadcrumb to the PUBLIC state repo.

    Chat-side Claude can read this via raw.githubusercontent.com with no token,
    so it can confirm 'did my tap file correctly?' without ever touching the
    private Beast. The Beast stays private; only this summary is public.

    Committed by the workflow yaml alongside drain.json.
    """
    receipt = {
        "lastRun": datetime.now(ZoneInfo("UTC")).isoformat(),
        "lastRunAlaska": datetime.now(ZoneInfo("America/Anchorage")).strftime("%Y-%m-%d %H:%M %Z"),
        "processedCount": len(processed_uids),
        "processed": processed_details,   # list of {uid, result} human-readable
        "remainingForClaude": {
            "completions": len(remaining_completions),
            "adds": len(remaining_adds),
        },
        # DIAGNOSTIC BREADCRUMB: what the day-anchored sweep saw/did this run.
        # Lets chat-side Claude verify the sweep without the (unfetchable) Action
        # logs. {ran, added, bumped, today} on success; {ran:false, error} on skip.
        "daySweep": globals().get("_LAST_SWEEP", {"ran": None, "note": "apply_refills not reached this run"}),
    }
    with open("last_sync.json", "w") as f:
        json.dump(receipt, f, indent=2)
    print(f"\n🧾 Sync receipt written: {len(processed_uids)} processed, "
          f"{len(remaining_completions)} completions + {len(remaining_adds)} adds left for Claude")


# ─── MAIN ────────────────────────────────────────────────────────
def main():
    # 1. Read drain.json from local checkout
    try:
        with open(DRAIN_PATH, "r") as f:
            drain = json.load(f)
    except FileNotFoundError:
        print(f"⚠️  {DRAIN_PATH} not found — nothing to process")
        return

    completions = drain.get("completions", [])
    adds = drain.get("adds", [])
    # ➡️ Dash mailbox ops ride /add but are NOT spin adds — peel them off first
    dash_adds = [a for a in adds if _is_dash_add(a)]
    adds = [a for a in adds if not _is_dash_add(a)]
    dash_ok = True
    moved_uids = []
    for a in adds:
        if isinstance(a.get("promote"), dict): moved_uids.append(a["promote"].get("fromUid"))
        if isinstance(a.get("reschedule"), dict): moved_uids.append(a["reschedule"].get("uid"))
    if dash_adds or completions or moved_uids:
        try:
            dash_ok, dmsgs = process_dash_mailbox(dash_adds, completions, moved_uids)
            for m in dmsgs: print(m)
        except Exception as e:
            dash_ok = False
            print(f"  ⚠️  dash mailbox error: {e}")
    pending_clear_from_chat = drain.get("pendingClear", [])
    print(f"📥 Drain has {len(completions)} completions + {len(adds)} adds + {len(pending_clear_from_chat)} pendingClear uids")

    if not completions and not adds and not pending_clear_from_chat:
        if dash_adds:
            # only mailbox ops this run: drop them from the drain once filed
            if dash_ok:
                drain["adds"] = []
                drain["processedAt"] = datetime.now(ZoneInfo("UTC")).isoformat()
                with open(DRAIN_PATH, "w") as f:
                    json.dump(drain, f, indent=2)
                print(f"📮 Filed {len(dash_adds)} Dash mailbox op(s); drain cleared")
                st, res = call_worker_clear_uids([_dash_add_key(a) for a in dash_adds])
                print(f"   🧹 worker /clear-uids for mailbox ops: {st} {res}")
            return
        print("✨ Drain is empty — exiting cleanly")
        return

    # 2. Partition by auto-handleable vs manual
    auto_zones = [c for c in completions if c.get("source") == "ZONES"]
    auto_maintenance = [c for c in completions if c.get("source") == "MAINTENANCE"]

    # A spin completion is anything whose SOURCE is SPIN_WHEEL *or* whose UID is a
    # spin uid (SPIN:{sid} / SPIN_WHEEL:{sid}). Routing on uid-prefix as a fallback
    # closes the PLUS_ADD stranding bug: a +added petal that reached the wheel
    # carrying its sheet provenance ("PLUS_ADD") as source would otherwise fail the
    # source=="SPIN_WHEEL" gate, fall into other_completions, never delete its row,
    # and resurface forever on every refill (the "condition leather" loop).
    def _is_spin(c):
        if c.get("source") == "SPIN_WHEEL":
            return True
        uid = c.get("uid", "") or ""
        return uid.startswith("SPIN:") or uid.startswith("SPIN_WHEEL:")

    auto_spin = [c for c in completions if _is_spin(c)]

    # A '+' task keeps its PLUS_ADD uid in the front-end even after process_adds()
    # gives it a SPIN WHEEL row, so its completion has no SID and matches neither
    # gate above. Route it to its own label-based handler instead of stranding it.
    def _is_plus_add(c):
        if _is_spin(c):
            return False
        return (c.get("source") == "PLUS_ADD"
                or (c.get("uid", "") or "").startswith("PLUS_ADD:"))

    auto_plus = [c for c in completions if _is_plus_add(c)]
    # Everything that is neither an auto source NOR a spin-uid completion is left
    # for Claude. (Spin items are excluded even when their source tag is wrong.)
    other_completions = [c for c in completions
                         if c.get("source") not in AUTO_SOURCES
                         and not _is_spin(c) and not _is_plus_add(c)]

    print(f"🔧 Auto-processable: {len(auto_zones)} ZONES, {len(auto_maintenance)} MAINTENANCE, {len(auto_spin)} SPIN_WHEEL, {len(auto_plus)} PLUS_ADD, {len(adds)} ADDS→SPIN")
    print(f"⏸️  Leaving for Claude: {len(other_completions)} other completions")

    if pending_clear_from_chat:
        print(f"📞 Chat-side pendingClear: {len(pending_clear_from_chat)} uid(s) to clear from KV")

    # 3. Load beast if we have ANY beast-touching work: auto completions OR adds
    #    (adds get appended to the SPIN WHEEL sheet).
    wb = None
    beast_sha = None
    if auto_zones or auto_maintenance or auto_spin or auto_plus or adds:
        print(f"\n📂 Loading beast from {BEAST_REPO}/{BEAST_FILE}...")
        beast_bytes, beast_sha = load_beast()
        print(f"   {len(beast_bytes)} bytes, SHA {beast_sha[:12]}")
        wb = load_workbook(io.BytesIO(beast_bytes))
    stamp = alaska_stamp_date() if wb else None
    if wb:
        print(f"   Stamp date (Alaska): {stamp.date()}")

    # 4a. Process ZONE completions
    processed_uids = []
    processed_details = []  # human-readable lines for the public receipt
    processed_comps = []    # the actual completion dicts that succeeded (for refill)
    if auto_zones and wb:
        print(f"\n🏠 Processing {len(auto_zones)} ZONE completions:")
        for comp in auto_zones:
            ok, msg = process_zone_completion(wb, comp, stamp)
            print(msg)
            if ok:
                processed_uids.append(comp.get("uid"))
                processed_details.append({"uid": comp.get("uid"), "result": msg.strip()})
                processed_comps.append(comp)

    # 4b. Process MAINTENANCE completions
    if auto_maintenance and wb:
        print(f"\n🔧 Processing {len(auto_maintenance)} MAINTENANCE completions:")
        for comp in auto_maintenance:
            ok, msg = process_maintenance_completion(wb, comp, stamp)
            print(msg)
            if ok:
                processed_uids.append(comp.get("uid"))
                processed_details.append({"uid": comp.get("uid"), "result": msg.strip()})
                processed_comps.append(comp)

    # 4c. Process SPIN_WHEEL completions (ID-based SID delete)
    if auto_spin and wb:
        print(f"\n🎡 Processing {len(auto_spin)} SPIN_WHEEL completions:")
        spin_uids, spin_msgs = process_spin_wheel_completions(wb, auto_spin, stamp=stamp)
        for m in spin_msgs:
            print(m)
        processed_uids.extend(spin_uids)
        for u, m in zip(spin_uids, [x for x in spin_msgs if x.strip().startswith("✅")]):
            processed_details.append({"uid": u, "result": m.strip()})
        # track spin comps for refill bookkeeping (refill itself skips spin)
        for comp in auto_spin:
            if comp.get("uid") in spin_uids:
                processed_comps.append(comp)

    # 4c-bis. Process PLUS_ADD completions (label-based; see the stranding note)
    if auto_plus and wb:
        print(f"\n➕ Processing {len(auto_plus)} PLUS_ADD completions:")
        plus_uids, plus_msgs = process_plus_add_completions(wb, auto_plus, stamp=stamp)
        for m in plus_msgs:
            print(m)
        processed_uids.extend(plus_uids)
        for comp in auto_plus:
            if comp.get("uid") in plus_uids:
                processed_details.append({"uid": comp.get("uid"),
                                          "result": f"PLUS_ADD '{comp.get('label')}' → COMPLETED"})
                processed_comps.append(comp)

    # 4d. Process ADDS → append to SPIN WHEEL sheet (front-end adds become spin items)
    new_spin_items = []
    processed_add_keys = []
    if adds and wb:
        print(f"\n➕ Processing {len(adds)} ADD(s) → SPIN WHEEL:")
        processed_add_keys, new_spin_items, add_msgs, promoted_comps = process_adds(wb, adds)
        for m in add_msgs:
            print(m)
        # 📅 promoted spin tasks: their wheel slot is removed + refilled and
        # their SPIN uid cleared from KV, exactly like a completed spin item.
        for pc in promoted_comps:
            processed_comps.append(pc)
            if pc.get("uid") not in processed_uids:
                processed_uids.append(pc["uid"])
            processed_details.append({"uid": pc.get("uid"),
                                      "result": (f"RESCHEDULED '{pc.get('label')}'" if pc.get("_rescheduled")
                                                 else f"PROMOTED '{pc.get('label')}' → TASKS")})

    beast_dirty = bool(processed_uids) or bool(processed_add_keys)
    if not beast_dirty:
        print("\n⏭️  No auto-completions or adds applied this run")
    else:
        # 5. Save beast — via SHA-409 retry. The replay closure re-applies EVERY
        # mutation this run made (zones/maint/spin completions + adds) onto a
        # FRESH Beast if a concurrent run bumped the sha. All processors key by
        # ID/ZID/SID/MID (never row), so replaying onto a changed Beast is safe
        # + idempotent. This closes the drop where a 409 used to crash the run
        # after the drain moved on, losing a completion's stamp entirely.
        print(f"\n💾 Saving beast back to github (with 409-retry)...")
        commit_msg = f"🤖 Auto-process: {len(processed_uids)} completion(s) + {len(processed_add_keys)} add(s)"

        def _replay_mutations(_wb, _stamp):
            # Re-apply zone completions
            for _c in auto_zones:
                if _c.get("uid") in processed_uids:
                    process_zone_completion(_wb, _c, _stamp)
            # Re-apply maintenance completions
            for _c in auto_maintenance:
                if _c.get("uid") in processed_uids:
                    process_maintenance_completion(_wb, _c, _stamp)
            # Re-apply spin deletions AND logging. MUST pass _stamp — without it,
            # _log_spin_to_completed is gated off and the replayed (= actually
            # saved) Beast loses the COMPLETED record even though the first in-
            # memory pass logged it. This was the silent spin-win disappearance
            # (posykin, ultravine): fixed in the first copy, dropped in the replay.
            _spin_to_apply = [_c for _c in auto_spin if _c.get("uid") in processed_uids]
            if _spin_to_apply:
                process_spin_wheel_completions(_wb, _spin_to_apply, stamp=_stamp)
            # Re-apply adds (process_adds dedupes by label, so replaying is safe)
            if adds:
                process_adds(_wb, adds)

        result, wb = save_beast_with_retry(_replay_mutations, commit_msg)
        print(f"   Committed: {result['commit']['sha'][:12]}")

    # Uids of everything still queued for Claude (TASKS/COURAGE not finalized) —
    # exclude these from refill so a tapped-but-unprocessed task can't resurface.
    all_reset_floors = []  # floors that wrapped and need a Claude-side reset
    pending_queue_uids = {c.get("uid") for c in other_completions}
    # also block their parent-id cross-forms
    for c in other_completions:
        pid = c.get("parentId") or c.get("id")
        if pid is not None:
            pending_queue_uids.add(f"TASKS:{pid}")
            pending_queue_uids.add(f"COURAGE:{pid}:0")

    # 5b+5c MERGED: refill ZONES/MAINT/SPIN *and* TASKS/COURAGE in ONE state
    # read-modify-write. Previously these were two separate apply_refills calls,
    # each independently loading + saving state.json. In a batch run (mixed zone
    # + task completions) they raced: the 2nd call loaded state BEFORE the 1st
    # saved, so its write clobbered the 1st's removals/refills — leaving a
    # completed zone stuck on the wheel (zombie) AND dropping refills (wheel
    # short of target). One combined call = one atomic state cycle = no race.
    tc_comps = [c for c in other_completions if c.get("source") in ("TASKS", "COURAGE")]
    refill_only = [c for c in tc_comps if not c.get("_refilled")]

    # Ensure we have a workbook for the TASKS/COURAGE refill eligibility lookups.
    wb_refill = wb
    if wb_refill is None and refill_only:
        try:
            rb_bytes, _ = load_beast()
            wb_refill = load_workbook(io.BytesIO(rb_bytes))
        except Exception as e:
            print(f"   ⚠️  couldn't load beast for refill: {e}")
            wb_refill = None

    # Combined completion set for a single refill pass. processed_comps =
    # ZONES/MAINT/SPIN that auto-processed; refill_only = TASKS/COURAGE.
    all_refill_comps = list(processed_comps) + list(refill_only)
    if all_refill_comps and (wb_refill is not None or wb is not None):
        print(f"\n🔄 Refilling wheel ({len(processed_comps)} zone/maint/spin + {len(refill_only)} task/courage)...")
        today_ak = alaska_stamp_date().date()
        # pending = TASKS/COURAGE not yet finalized this run (none here, since
        # we refill them now) — keep empty so their refills aren't excluded.
        combined_summary, refill_ok, combined_resets = apply_refills(
            wb_refill if wb_refill is not None else wb,
            all_refill_comps, today_ak, pending_uids=set(),
        )
        all_reset_floors += combined_resets
        for line in combined_summary:
            print(f"   {line}")

    # 5a-RESET: AUTO-RESET exhausted floors (the 'last mile' — fully hands-off).
    # refill_zone/refill_maintenance set _resetFloor when a floor wraps (every
    # zone done). Rather than only flagging resetNeeded for a human, clear the
    # floor's Completed dates HERE, commit the Beast, and re-seed that floor's
    # fresh zones onto the wheel so they appear immediately.
    auto_resolved_floors = []
    if all_reset_floors and (wb_refill is not None or wb is not None):
        reset_wb = wb_refill if wb_refill is not None else wb
        cleared = auto_reset_exhausted_floors(reset_wb, set(all_reset_floors))
        if cleared:
            print(f"\n♻️  AUTO-RESET exhausted floor(s): {cleared}")
            # Second Beast commit carrying the cleared cycle.
            try:
                buf = io.BytesIO(); reset_wb.save(buf)
                # re-read current sha to avoid conflict with the earlier save
                _b, cur_sha = load_beast()
                rmsg = "♻️ Auto-reset exhausted floor(s): " + ", ".join(
                    f"{k}(-{v})" for k, v in cleared.items())
                rres = save_beast(buf.getvalue(), cur_sha, rmsg)
                print(f"   Committed reset: {rres['commit']['sha'][:12]}")
                auto_resolved_floors = list(cleared.keys())
                # Re-seed the freshly-reset zones onto the wheel right away.
                try:
                    import chaos_kv_refill as _rf
                    state2, sha2 = load_state_json()
                    if state2 is not None:
                        on_wheel2 = {t.get("uid") for t in state2.get("tasks", [])}
                        added2 = 0
                        for fl in cleared:
                            if fl == "Maintenance":
                                continue
                            seeded = _rf.refill_zone(
                                reset_wb, {"uid": "", "source": "ZONES", "floor": fl},
                                on_wheel2)
                            if seeded:
                                seeded.pop("_resetFloor", None)
                                if seeded["uid"] not in on_wheel2:
                                    state2["tasks"].append(seeded)
                                    on_wheel2.add(seeded["uid"])
                                    added2 += 1
                        if added2:
                            state2["version"] = state2.get("version", 0) + 1
                            state2["updated"] = datetime.now(ZoneInfo("UTC")).isoformat()
                            counts2 = {}
                            for t in state2["tasks"]:
                                counts2[t.get("source", "?")] = counts2.get(t.get("source", "?"), 0) + 1
                            state2["buckets"] = counts2
                            save_state_json(state2, sha2,
                                            f"♻️ Seed {added2} reset-floor zone(s) onto wheel")
                            print(f"   🪷 Seeded {added2} fresh zone(s) post-reset")
                except Exception as e:
                    print(f"   ⚠️  post-reset reseed skipped: {e}")
            except Exception as e:
                print(f"   ⚠️  auto-reset Beast commit failed ({e}); leaving resetNeeded flag")
                auto_resolved_floors = []

    # Now finalize ALL pending TASKS/COURAGE in the Beast (including any from
    # prior runs that were refilled but not yet finalized).
    fin_results, fin_ok = finalize_task_completions(tc_comps)
    if fin_ok and tc_comps:
        # mark these uids as fully processed so they're cleared + removed from drain
        for c in tc_comps:
            u = c.get("uid")
            if u and u not in processed_uids:
                processed_uids.append(u)

    # 6. Determine what to clear from KV:
    #    - everything we just processed (completions)
    #    - every ADD we filed to the SPIN WHEEL sheet (so KV stops re-mirroring
    #      it — otherwise a filed add lingers as a ghost and can re-fire)
    #    - everything chat-side flagged via drain.json's `pendingClear` field
    dash_clear = [_dash_add_key(a) for a in dash_adds] if (dash_adds and dash_ok) else []
    all_clear_uids = list(set(processed_uids) | set(processed_add_keys) | set(pending_clear_from_chat) | set(dash_clear))

    if all_clear_uids:
        print(f"\n🧹 Calling worker /clear-uids for {len(all_clear_uids)} uid(s):")
        for u in all_clear_uids:
            print(f"   - {u}")
        clear_status, clear_result = call_worker_clear_uids(all_clear_uids)
        print(f"   Status: {clear_status}")
        if clear_status == 200:
            print(f"   ✅ Removed: {clear_result.get('removed')} | Remaining: {clear_result.get('remaining')}")
        else:
            print(f"   ⚠️  Worker /clear-uids non-200: {clear_result}")
            print(f"   Beast state is still correct; KV may have ghosts until next run.")

    # 7. Rewrite drain.json — remove processed items, drop pendingClear field.
    #    TASKS/COURAGE that we refilled this run get a `_refilled` flag so the
    #    next run won't refill them again (they stay queued for Claude's engine).
    refilled_uids = {c.get("uid") for c in refill_only}
    new_completions = []
    for c in completions:
        if c.get("uid") in processed_uids:
            continue  # fully done — drop
        if c.get("uid") in refilled_uids:
            c = {**c, "_refilled": True}  # mark so we don't double-refill
        new_completions.append(c)

    # ADDS: drop the ones we filed into the SPIN WHEEL sheet (matched by identity
    # key PLUS_ADD:{label}:{_addedAt}). Anything not processed stays queued.
    processed_add_set = set(processed_add_keys)
    new_adds = []
    for a in adds:
        key = f"PLUS_ADD:{(a.get('label') or '').strip()}:{a.get('_addedAt','')}"
        if key in processed_add_set:
            continue  # filed → drop
        new_adds.append(a)

    if dash_adds and not dash_ok:
        new_adds.extend(dash_adds)   # mailbox save failed — keep them queued for the next run
    new_drain = {
        **drain,
        "completions": new_completions,
        "adds": new_adds,
        "processedAt": datetime.now(ZoneInfo("UTC")).isoformat(),
    }
    if processed_uids:
        new_drain["lastAutoProcessed"] = processed_uids
    # Floors that wrapped this run. Any we AUTO-RESET above are recorded as
    # resolved; only floors we couldn't auto-clear stay flagged for fallback.
    still_need = [f for f in set(all_reset_floors) if f not in set(auto_resolved_floors)]
    if still_need:
        existing = set(new_drain.get("resetNeeded", []))
        new_drain["resetNeeded"] = sorted(existing | set(still_need))
        print(f"   🔄 Flagged floors for Claude-side reset: {new_drain['resetNeeded']}")
    if auto_resolved_floors:
        new_drain["autoReset"] = sorted(set(auto_resolved_floors))
        # clear any stale resetNeeded entries we just handled
        if "resetNeeded" in new_drain:
            new_drain["resetNeeded"] = sorted(
                set(new_drain["resetNeeded"]) - set(auto_resolved_floors))
            if not new_drain["resetNeeded"]:
                new_drain.pop("resetNeeded", None)
        print(f"   ♻️  Auto-reset floors this run: {new_drain['autoReset']}")
    # Remove pendingClear field once we've acted on it
    new_drain.pop("pendingClear", None)

    with open(DRAIN_PATH, "w") as f:
        json.dump(new_drain, f, indent=2)
    print(f"\n🧹 Drain rewritten: {len(new_completions)} completions remaining, {len(new_adds)} adds remaining")
    print(f"   (workflow yaml will commit drain.json change)")

    # 7b. Seed newly-filed spin adds into state.json so they appear on the wheel
    #     immediately (without waiting for a full re-seed). Best-effort.
    if new_spin_items:
        try:
            state, sha = load_state_json()
            if state is not None:
                on_wheel = {t.get("uid") for t in state.get("tasks", [])}
                added = 0
                for item in new_spin_items:
                    if item["uid"] not in on_wheel:
                        state.setdefault("tasks", []).append(item)
                        added += 1
                if added:
                    state["version"] = state.get("version", 0) + 1
                    state["updated"] = datetime.now(ZoneInfo("UTC")).isoformat()
                    counts = {}
                    for t in state["tasks"]:
                        counts[t.get("source", "?")] = counts.get(t.get("source", "?"), 0) + 1
                    state["buckets"] = counts
                    st, _ = save_state_json(state, sha, f"➕ Seed {added} new spin add(s) onto wheel")
                    print(f"   🪷 Seeded {added} new spin add(s) onto wheel (state save HTTP {st})")
        except Exception as e:
            print(f"   ⚠️  could not seed new spin adds into state.json: {e}")

    # 8. Write public sync receipt (token-free verification for chat-side Claude)
    write_sync_receipt(processed_uids, processed_details, new_completions, new_adds)


if __name__ == "__main__":
    try:
        main()
    except BeastDeferred as e:
        # Expected under heavy concurrent load — items stay in drain, next run
        # reprocesses them. Exit 0 so GitHub does NOT email "All jobs failed"
        # for a self-correcting condition.
        print(f"\n⏸️  Run deferred (no data lost, will self-heal next run): {e}")
        sys.exit(0)
