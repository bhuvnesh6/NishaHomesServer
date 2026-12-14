"""
Read-only Watchdog API.
  POST /api/public/v1/data   (header: X-API-Key)
  GET  /api/public/v1/docs
Business collections are only READ. The single write is to "watchdogState",
this module's own bookkeeping, used to work out updated_at reliably
(most CRM edits do not stamp a timestamp).

.env:
  WATCHDOG_API_KEY=...     (separate from PUBLIC_API_KEY)
  WATCHDOG_HASH_SALT=...   (never change it, or every phone_hash changes)
"""
import base64
import hashlib
import hmac
import json
import math
import os
import re
import threading
import time
from datetime import datetime, timedelta, timezone

from flask import jsonify, request, send_file
from pymongo import UpdateOne

API_KEY = (os.getenv("WATCHDOG_API_KEY") or "").strip()
HASH_SALT = (os.getenv("WATCHDOG_HASH_SALT") or "").strip()
CACHE_SECONDS = 600
ACTIVITY_DAYS = 90
LEAD_COLLECTIONS = ("Leads", "RentalLeads", "sellingLeads", "agentLeads")
PHONE_RE = re.compile(r"(?<!\d)(?:\+?91[\s-]?|0)?[6-9]\d{4}[\s-]?\d{5}(?!\d)")

_cache = {}                 # dataset -> (built_monotonic, server_time, rows)
_lock = threading.Lock()


# ---------------- small helpers ----------------
def _t(v):
    """Clean a free-text value and hide any phone number typed inside it."""
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return None
    s = str(v).strip()
    return PHONE_RE.sub("[phone hidden]", s) if s else None


def _iso(dt):
    return dt.isoformat(timespec="milliseconds") + "Z" if isinstance(dt, datetime) else None


def _latest(*values):
    dates = [v for v in values if isinstance(v, datetime)]
    return max(dates) if dates else None


def _p10(raw):
    d = re.sub(r"\D", "", re.sub(r"\.0+$", "", str(raw or "")))
    return d[-10:] if len(d) >= 10 else ""


def _phone(raw):
    p = _p10(raw)
    if not p:
        return {"phone_masked": None, "phone_hash": None}
    digest = hmac.new(HASH_SALT.encode(), p.encode(), hashlib.sha256).hexdigest()
    return {"phone_masked": "******" + p[-4:], "phone_hash": digest[:32]}


def _parse_since(value):
    if not value:
        return None
    dt = datetime.fromisoformat(str(value).strip().replace("Z", "+00:00"))
    if dt.tzinfo:
        dt = dt.astimezone(timezone.utc).replace(tzinfo=None)
    return dt


# ---------------- dataset builders: return [(row, source_time)] ----------------
def _users(db):
    by_number, members = {}, []
    for m in db["teamAssign"].find({}, {"password": 0, "Leads": 0, "tasks": 0}):
        uid = str(m["_id"])
        members.append((uid, m))
        by_number[m.get("Employee number")] = (uid, m.get("Employee name"))
    return members, by_number


def _leads(db, g):
    _, by_number = _users(db)
    ends = {}
    for e in db["endData"].find({}, {
            "Number": 1, "Status": 1, "Call Status": 1, "Interest Level": 1,
            "Next Call Date": 1, "Next Follow-up Timeline": 1,
            "lastCallAt": 1, "lastUpdatedAt": 1}):
        ends[_p10(e.get("Number"))] = e

    out = []
    for coll in LEAD_COLLECTIONS:
        for d in db[coll].find({}, {
                "AICallTranscript": 0, "AICallHistory": 0, "followupHistory": 0,
                "AssignmentHistory": 0}):
            p = _p10(d.get("Phone Number"))
            e = ends.get(p, {}) if p else {}
            created = g["parse_created_at_str"](d.get("Created At")) or d.get("DateObj")
            activity = _latest(
                e.get("lastCallAt"), d.get("lastUserMsgAtUTC"), d.get("AssignedAt"),
                d.get("AICallLastAt"), d.get("IVRCallLastAt"),
                d.get("lastFollowupAt"), d.get("SiteVisitDoneAt"))
            uid, uname = by_number.get(d.get("AssignToNumber"), (None, None))
            row = {
                "lead_id": str(d["_id"]),
                "collection": coll,
                "lead_type": _t(d.get("LeadType")),
                "created_at": _iso(created),
                "source": _t(d.get("Lead Source") or d.get("Source") or d.get("source")),
                "status": _t(e.get("Status")),
                "stage": _t(d.get("Stage")),
                "call_status": _t(e.get("Call Status")),
                "interest_level": _t(e.get("Interest Level")),
                "assigned_to_id": uid,
                "assigned_to": uname or _t(d.get("AssignTo")),
                "location": _t(d.get("Location Interested In") or d.get("Property Location")),
                "property_type": _t(d.get("Property Type")),
                "budget": _t(d.get("Budget Range") or d.get("Expected Price")),
                "follow_up_date": _t(e.get("Next Call Date")),
                "follow_up_timeline": _t(e.get("Next Follow-up Timeline")),
                "last_activity_at": _iso(activity),
                **_phone(d.get("Phone Number")),
            }
            out.append((row, _latest(e.get("lastUpdatedAt"), activity, created)))
    return out


def _inventory(db, g):
    out = []
    for d in db["projects"].find({}, {"embedding": 0}):
        if d.get("dealerName") or d.get("dealerPhone"):
            flag = "dealer"
        elif d.get("ownerRole") == "partner":
            flag = "partner"
        else:
            flag = "staff_upload"
        area = d.get("superArea") or d.get("carpetArea")
        row = {
            "inventory_id": str(d["_id"]),
            "kind": d.get("kind") or "inventory",
            "location": _t(d.get("location")),
            "property_type": _t(d.get("propertyType") or d.get("category")),
            "configuration": _t(d.get("configuration")),
            "size": _t(area),
            "size_unit": _t(d.get("areaUnit") or "sqft") if area else None,
            "price": _t(d.get("budget") or d.get("startingPrice")),
            "status": _t(d.get("status")),
            "stage": _t(d.get("stage")),
            "owner_dealer_flag": flag,
            "created_at": _iso(d.get("createdAt")),
        }
        out.append((row, _latest(d.get("lastUpdatedAt"), d.get("reviewedAt"), d.get("createdAt"))))
    return out


def _owner_leads(db, g):
    out = []
    for d in db["OwnerLeads"].find({}, {"History": 0}):
        row = {
            "owner_lead_id": str(d["_id"]),
            "location": _t(d.get("Locations")),
            "city": _t(d.get("City")),
            "property_type": _t(d.get("Properties")),
            "price_expectation": _t(d.get("Expected Price")),
            "status": _t(d.get("Status") or "New"),
            "created_at": _iso(d.get("createdAt")),
            **_phone(d.get("Phone Number")),
        }
        out.append((row, _latest(d.get("updatedAt"), d.get("createdAt"))))
    return out


def _team(db, g):
    members, _ = _users(db)
    cfg = db["roundRobinSettings"].find_one({"_id": "config"}) or {}
    order = {n: i for i, n in enumerate(cfg.get("employees") or [], 1)}
    out = []
    for uid, m in members:
        row = {
            "user_id": uid,
            "name": _t(m.get("Employee name")),
            "role": _t(m.get("roll")),
            "active": m.get("Active", True) is not False,
            "round_robin_order": order.get(m.get("Employee number")),
            "round_robin_enabled": bool(cfg.get("enabled")),
        }
        out.append((row, None))
    return out


def _activity(db, g):
    _, by_number = _users(db)
    cutoff = datetime.utcnow() - timedelta(days=ACTIVITY_DAYS)

    def row(aid, kind, at, number, lead_id, status, detail):
        uid, uname = by_number.get(number, (None, None))
        return ({"activity_id": aid, "type": kind, "at": _iso(at), "user_id": uid,
                 "user_name": uname, "lead_id": lead_id, "status": _t(status),
                 "detail": _t(detail)}, at)

    out = []
    for a in db["activityLog"].find({"created_at": {"$gte": cutoff}}):
        extra = a.get("extra") or {}
        out.append(row(a.get("activity_id") or str(a["_id"]), a.get("activity_type"),
                       a.get("created_at"), a.get("caller_number"), a.get("lead_id"),
                       a.get("status"), extra.get("detail") or extra.get("callStatus")))
    # assignment history (includes round robin, which activityLog does not record)
    for coll in LEAD_COLLECTIONS:
        for d in db[coll].find({"AssignmentHistory.at": {"$gte": cutoff}}, {"AssignmentHistory": 1}):
            for i, h in enumerate(d.get("AssignmentHistory") or []):
                if isinstance(h.get("at"), datetime) and h["at"] >= cutoff:
                    out.append(row(f"{d['_id']}-a{i}", "ASSIGNMENT", h["at"], h.get("toNumber"),
                                   str(d["_id"]), "assigned", "Assigned by " + str(h.get("by"))))
    return out


DATASETS = {
    "leads": (_leads, "lead_id"),
    "inventory": (_inventory, "inventory_id"),
    "owner_leads": (_owner_leads, "owner_lead_id"),
    "team": (_team, "user_id"),
    "activity": (_activity, "activity_id"),
}


# ---------------- change detection ----------------
def _build(db, g, name):
    """Returns (server_time, rows) with updated_at set, sorted by (updated_at, id)."""
    builder, id_key = DATASETS[name]
    started = datetime.utcnow()
    built = builder(db, g)

    if name == "activity":              # log entries never change
        rows = [{**r, "updated_at": _iso(src or started)} for r, src in built]
    else:
        state_coll = db["watchdogState"]
        state = {s["_id"]: s for s in state_coll.find({"dataset": name})}
        first_run = not state
        rows, ops = [], []
        for r, src in built:
            key = f"{name}:{r[id_key]}"
            digest = hashlib.sha256(json.dumps(r, sort_keys=True, default=str).encode()).hexdigest()
            old = state.get(key)
            if old and old["hash"] == digest:
                stamp = old["updated_at"]
            else:
                now = datetime.utcnow()
                stamp = (src or now) if first_run else now
                ops.append(UpdateOne({"_id": key}, {"$set": {
                    "dataset": name, "hash": digest, "updated_at": stamp}}, upsert=True))
            rows.append({**r, "updated_at": _iso(stamp)})
        for i in range(0, len(ops), 1000):
            state_coll.bulk_write(ops[i:i + 1000], ordered=False)

    rows.sort(key=lambda r: (r["updated_at"], r[id_key]))
    return started, rows


def _snapshot(db, g, name, fresh):
    with _lock:
        hit = _cache.get(name)
        if not fresh and hit and time.monotonic() - hit[0] < CACHE_SECONDS:
            return hit[1], hit[2]
        server_time, rows = _build(db, g, name)
        _cache[name] = (time.monotonic(), server_time, rows)
        return server_time, rows


def _matches(row, filters):
    for field, wanted in filters.items():
        have = str(row.get(field) if row.get(field) is not None else "").lower()
        options = wanted if isinstance(wanted, list) else [wanted]
        if have not in [str(o).lower() for o in options]:
            return False
    return True


# ---------------- routes ----------------
def register(g):
    app, db = g["app"], g["db"]

    def fail(message, code):
        return jsonify({"success": False, "message": message}), code

    @app.route("/api/public/v1/data", methods=["POST"])
    def watchdog_data():
        if not API_KEY or not HASH_SALT:
            return fail("API not configured on server", 503)
        given = request.headers.get("X-API-Key", "")
        if not hmac.compare_digest(given.encode(), API_KEY.encode()):
            return fail("Invalid or missing API key", 401)

        body = request.get_json(silent=True)
        if not isinstance(body, dict):
            return fail("Send a JSON object", 400)
        name = body.get("dataset")
        if not isinstance(name, str) or name not in DATASETS:
            return fail("dataset must be one of: " + ", ".join(DATASETS), 400)
        filters = body.get("filters") or {}
        if not isinstance(filters, dict):
            return fail("filters must be an object", 400)
        try:
            since = _parse_since(body.get("updated_since"))
            limit = max(1, min(int(body.get("limit", 200)), 500))
            after = None
            if body.get("cursor"):
                after = tuple(json.loads(base64.urlsafe_b64decode(body["cursor"])))
                if len(after) != 2 or not all(isinstance(x, str) for x in after):
                    raise ValueError
        except (ValueError, TypeError):
            return fail("Invalid updated_since, limit or cursor", 400)

        id_key = DATASETS[name][1]
        server_time, rows = _snapshot(db, g, name, fresh=after is None)

        if rows:
            unknown = [f for f in filters if f not in rows[0]]
            if unknown:
                return fail("Unknown filter field(s): " + ", ".join(unknown), 400)
        since_s = _iso(since)
        picked = [r for r in rows
                  if (not since_s or r["updated_at"] >= since_s)
                  and (not after or (r["updated_at"], r[id_key]) > after)
                  and _matches(r, filters)]
        page = picked[:limit]
        more = len(picked) > limit
        cursor = None
        if more:
            last = page[-1]
            cursor = base64.urlsafe_b64encode(
                json.dumps([last["updated_at"], last[id_key]]).encode()).decode()

        response = jsonify({"success": True, "dataset": name, "server_time": _iso(server_time),
                            "count": len(page), "has_more": more, "next_cursor": cursor,
                            "data": page})
        response.headers["Cache-Control"] = "no-store"
        return response

    @app.route("/api/public/v1/docs", methods=["GET"])
    def watchdog_docs():
        return send_file(os.path.join(app.root_path, "templates", "api_docs.html"))