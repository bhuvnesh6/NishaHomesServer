from flask import Flask, render_template, request, redirect, flash, jsonify, send_from_directory, send_file, Response
from pymongo import MongoClient, ReturnDocument
from pymongo.errors import DuplicateKeyError
from dotenv import load_dotenv
import pandas as pd
import os
import math
from flask_cors import CORS
from bson import ObjectId
from werkzeug.utils import secure_filename
import time
from datetime import datetime
from img_to_text import extract_text_from_image
#from video_to_audio import extract_audio_from_video
from make_contact import create_contact
import tempfile
#import cv2
import os
import time
from flask import session
import random
import requests
from datetime import timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import io
import calendar
import re
import json
import fitz  # PyMuPDF — pip install pymupdf
import secrets
# NEW: Cloudinary (used for Inventory / project image & video uploads)
import cloudinary
import cloudinary.uploader
import cloudinary.api
import cloudinary.utils
from supabase import create_client
import subprocess
import shutil
# NEW: branding overlay for images
from PIL import Image, ImageDraw, ImageFont

import wp
import threading
import socket

# Load env

load_dotenv()

# Persistent data folder (mounted from the VPS by docker -v). Falls back to the old behaviour if not set.
DATA_DIR = (os.getenv("DATA_DIR") or "").strip()

# NEW: Cloudinary config - reads from .env
cloudinary.config(
    cloud_name=os.getenv("CLOUDINARY_CLOUD_NAME"),
    api_key=os.getenv("CLOUDINARY_API_KEY"),
    api_secret=os.getenv("CLOUDINARY_API_SECRET"),
    secure=True
)

# NEW: Supabase Storage config - reads from .env
SUPABASE_URL = os.getenv("SUPABASE_URL")
SUPABASE_SERVICE_ROLE_KEY = os.getenv("SUPABASE_SERVICE_ROLE_KEY")
SUPABASE_PDF_BUCKET = "NishaHomes1"  # must exist + be set Public in the Supabase dashboard

supabase = None
if SUPABASE_URL and SUPABASE_SERVICE_ROLE_KEY:
    supabase = create_client(SUPABASE_URL, SUPABASE_SERVICE_ROLE_KEY)
else:
    print("[startup] Supabase not configured — SUPABASE_URL / SUPABASE_SERVICE_ROLE_KEY missing in .env")



# NEW: Supabase Storage config #2 - used for photo/video media (separate
# project/quota from the PDF bucket above). Reads from .env.
SUPABASE_URL2 = os.getenv("SUPABASE_URL2")
SUPABASE_SERVICE_ROLE_KEY2 = os.getenv("SUPABASE_SERVICE_ROLE_KEY2")
SUPABASE_MEDIA_BUCKET = "NishaHomes1"  # must exist + be set Public in the Supabase dashboard
MAX_MEDIA_UPLOAD_BYTES = 50 * 1024 * 1024  # Supabase Storage free-tier hard cap


supabase2 = None
if SUPABASE_URL2 and SUPABASE_SERVICE_ROLE_KEY2:
    supabase2 = create_client(SUPABASE_URL2, SUPABASE_SERVICE_ROLE_KEY2)
else:
    print("[startup] Supabase (media) not configured — SUPABASE_URL2 / SUPABASE_SERVICE_ROLE_KEY2 missing in .env")


app = Flask(__name__)

from pymongo.errors import PyMongoError

@app.errorhandler(PyMongoError)
def handle_mongo_error(e):
    app.logger.error("Mongo error: %s", e)
    return jsonify({"success": False, "error": "Database is slow, please retry"}), 503

app.permanent_session_lifetime = timedelta(days=10)
app.secret_key = os.getenv("FLASK_SECRET_KEY", "supersecretkey")

CORS(app)

try:
    from flask_compress import Compress
    Compress(app)          # gzip JSON + HTML, typically 5-10x smaller
except ImportError:
    print("[startup] flask-compress not installed - responses are not gzipped")


# Upload folder
UPLOAD_FOLDER = os.path.join(DATA_DIR, "uploads") if DATA_DIR else "uploads"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER

# NEW: temp folder where inventory photos/videos are parked on the server
# first, then pushed to Cloudinary in the background and deleted.
PENDING_MEDIA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "pending_media")
os.makedirs(PENDING_MEDIA_DIR, exist_ok=True)

# Mongo Config
MONGO_URI = os.getenv("MONGO_URI")
DB_NAME = os.getenv("DB_NAME")

# PERF: tuned connection pool + fail-fast timeouts instead of Mongo defaults.
# maxPoolSize raised a bit above default so concurrent requests aren't
# queued waiting for a free connection; timeouts prevent a slow/unreachable
# Mongo from hanging every request indefinitely.
client = MongoClient(
    MONGO_URI,
    serverSelectionTimeoutMS=30000,
    connectTimeoutMS=20000,
    socketTimeoutMS=120000,
    maxPoolSize=50,
    retryReads=True,
    compressors="zlib",
)
db = client[DB_NAME]
dai_collection = db["DAI"]
# CHANGED: was db["project"] - now uses "projects" per the Inventory feature
projects_collection = db["projects"]
# NEW: Central Daily Activity Record (Caller Activity Tracking Module).
# Every tracked activity (Calling, WhatsApp, Square Yards Listing/Claim,
# Nisha Homes Portal Listing, Manual CRM Lead Addition) funnels into this
# one collection via log_activity() below.
activity_collection = db["activityLog"]

# -----------------------------------------------------------------
# DIAGNOSTIC: prints, on startup, which Mongo DB this process is
# actually connected to. Check `docker logs <container>` right after
# the container starts. If MONGO_URI/DB_NAME show as None/empty, or
# the host doesn't match your real DB, your .env is not being loaded
# inside the container (missing env_file / --env-file, or excluded by
# .dockerignore) and the app has silently fallen back to a default
# local Mongo connection instead of your intended database — that
# alone explains "works on localhost, admin missing on VPS": the VPS
# container may be pointed at a different Mongo than you think.
# -----------------------------------------------------------------
print(f"[startup] DB_NAME env var = {DB_NAME!r}")
print(f"[startup] MONGO_URI is set = {bool(MONGO_URI)}")
try:
    print(f"[startup] teamAssign doc count in this DB = {db['teamAssign'].count_documents({})}")
    print(f"[startup] roles present = {sorted(set(db['teamAssign'].distinct('roll')))}")
except Exception as _diag_err:
    print(f"[startup] Could NOT query teamAssign - Mongo connection problem: {_diag_err}")


# =====================================================================
# PERF: INDEXES
# Every field these APIs filter/sort on gets an index here. create_index()
# is idempotent — safe to call on every boot, it's a no-op if the index
# already exists. Without these, Mongo does a full COLLSCAN on every
# query below, which is the single biggest cost in this app as data grows.
# =====================================================================
def ensure_indexes():
    try:
        for coll_name in ["Leads", "RentalLeads", "sellingLeads", "agentLeads"]:
            coll = db[coll_name]
            coll.create_index("Phone Number")
            coll.create_index("Date")
            coll.create_index("Created At")
            coll.create_index("LeadType")
            coll.create_index("AssignToNumber")
            coll.create_index("DateObj")  # NEW indexed range-query field, see backfill_date_obj()

        db["endData"].create_index("Number")  # NOT unique — legacy data may have dupes; keep it that way
        db["endData"].create_index("Call Status")
        db["endData"].create_index("Interest Level")
        db["endData"].create_index("LeadId")     # used by the chunked lead loader

        db["callLogs"].create_index("DateOnly")
        db["callLogs"].create_index("CreatedAt")
        db["callLogs"].create_index("Number")
        db["callLogs"].create_index("CalledBy")

        db["teamAssign"].create_index("Employee number")
        db["teamAssign"].create_index("roll")

        projects_collection.create_index([("ownerNumber", 1), ("status", 1)])
        projects_collection.create_index("kind")
        projects_collection.create_index("status")
        projects_collection.create_index("uniqueId")
        projects_collection.create_index("createdAt")

        db["requirements"].create_index("submittedByNumber")
        db["requirements"].create_index("broadcastTo")
        db["requirements"].create_index("status")
        db["requirements"].create_index("createdAt")

        db["DAI"].create_index("leadId")

        activity_collection.create_index([("caller_number", 1), ("start_time", 1)])
        activity_collection.create_index("activity_type")
        activity_collection.create_index("date_only")

        # ---- PERF: extra indexes for the slow endpoints ----
        for _cn in ["Leads", "RentalLeads", "sellingLeads", "agentLeads"]:
            _c = db[_cn]
            _c.create_index([("DateObj", -1), ("_id", -1)])          # leads-chunk paging
            _c.create_index([("AssignToNumber", 1), ("AssignedAt", -1)])  # assigned leads
            _c.create_index("lastUserMsgAtUTC")                      # inbox
        db["callLogs"].create_index([("CalledByNumber", 1), ("CreatedAt", -1)])
        db["callLogs"].create_index([("CalledBy", 1), ("CreatedAt", -1)])
        db["callLogs"].create_index([("Number", 1), ("CreatedAt", -1)])
        db["endData"].create_index("Customer Response")
        db["endData"].create_index("Status")
        projects_collection.create_index([("status", 1), ("createdAt", -1)])
        activity_collection.create_index("start_time")

        print("[startup] Indexes ensured.")
    except Exception as idx_err:
        print(f"[startup] Index creation warning (non-fatal): {idx_err}")


ensure_indexes()


# =====================================================================
# PERF: SIMPLE IN-MEMORY TTL CACHE
# For read-heavy, rarely-changing data (settings, etc). Not distributed —
# fine for a single-process deployment; if you scale to multiple workers
# behind a load balancer, swap this for Redis.
# =====================================================================
_cache_store = {}

def cached(key, ttl_seconds, compute_fn):
    now = time.time()
    hit = _cache_store.get(key)
    if hit and (now - hit[0]) < ttl_seconds:
        return hit[1]
    value = compute_fn()
    _cache_store[key] = (now, value)
    return value

def invalidate_cache(key):
    _cache_store.pop(key, None)


# PERF: stale-while-revalidate. Users get the cached answer INSTANTLY, even if it
# is a bit old; the refresh happens in a background thread. Only the very first
# call (cold cache) ever waits for the DB.
_swr_refreshing = set()
_swr_lock = threading.Lock()

def cached_swr(key, ttl_seconds, compute_fn, max_stale_seconds=900):
    now = time.time()
    hit = _cache_store.get(key)
    if hit:
        age = now - hit[0]
        if age < ttl_seconds:
            return hit[1]
        if age < max_stale_seconds:
            with _swr_lock:
                start_refresh = key not in _swr_refreshing
                if start_refresh:
                    _swr_refreshing.add(key)
            if start_refresh:
                def _bg():
                    try:
                        _cache_store[key] = (time.time(), compute_fn())
                    except Exception as e:
                        print(f"[cache] background refresh failed for {key}: {e}")
                    finally:
                        with _swr_lock:
                            _swr_refreshing.discard(key)
                threading.Thread(target=_bg, daemon=True, name="swr-refresh").start()
            return hit[1]
    value = compute_fn()
    _cache_store[key] = (time.time(), value)
    return value


# Helper function
def serialize_doc(doc):
    doc["_id"] = str(doc["_id"])

    for key, value in doc.items():
        if isinstance(value, float) and math.isnan(value):
            doc[key] = None
        elif isinstance(value, datetime):
            doc[key] = format_ist(value)

    return doc

def format_ist(dt):
    """Formats a UTC datetime into IST 'hh:mm AM/PM . dd/mm/yyyy'"""
    if not isinstance(dt, datetime):
        return "-"
    ist = dt + timedelta(hours=5, minutes=30)
    return ist.strftime("%I:%M %p . %d/%m/%Y")


def log_activity(activity_type, source_platform, caller_number=None, caller_name=None,
                  customer_id=None, customer_name=None, mobile=None,
                  property_id=None, property_name=None, lead_id=None,
                  start_time=None, end_time=None, duration_seconds=None,
                  status=None, extra=None):
    """
    Central Daily Activity Record writer — see the Caller Activity
    Tracking Module brief. activity_type is one of: CALLING | WHATSAPP |
    SQUARE_YARDS_LISTING | NISHA_HOMES_LISTING | SQUARE_YARDS_LEAD_CLAIM | CRM.
    Never raises — a tracking failure should never break the calling request.
    """
    now = datetime.utcnow()
    st = start_time or now
    doc = {
        "activity_id": secrets.token_hex(10),
        "caller_number": caller_number,
        "caller_name": caller_name or "Unknown",
        "activity_type": activity_type,
        "source_platform": source_platform,
        "customer_id": customer_id,
        "customer_name": customer_name,
        "mobile": mobile,
        "property_id": property_id,
        "property_name": property_name,
        "lead_id": lead_id,
        "start_time": st,
        "end_time": end_time,
        "duration_seconds": duration_seconds,
        "status": status,
        "extra": extra or {},
        "date_only": st.strftime("%Y-%m-%d"),
        "created_at": now,
        "updated_at": now
    }
    try:
        activity_collection.insert_one(doc)
    except Exception as e:
        print(f"[activity] log_activity failed ({activity_type}): {e}")

def track_user_action(activity_type, source_platform, detail="", extra=None, **kw):
    """Logs an action for the CURRENTLY LOGGED-IN user (admin / emp / partner).
    Never raises. kw = customer_name, mobile, lead_id, property_id, property_name, status ..."""
    try:
        ex = dict(extra or {})
        if detail:
            ex["detail"] = detail
        ex["role"] = session.get("role")
        log_activity(
            activity_type, source_platform,
            caller_number=session.get("employee_number"),
            caller_name=session.get("employee_name") or "Unknown",
            extra=ex, **kw
        )
    except Exception as e:
        print(f"[activity] track_user_action failed ({activity_type}): {e}")


def get_collection_data(collection_name, projection=None):
    """PERF: optional projection param — pass only the fields you need to
    cut document transfer size for endpoints that don't need full docs."""
    collection = db[collection_name]
    if projection:
        data = list(collection.find({}, projection))
    else:
        data = list(collection.find())
    return [serialize_doc(doc) for doc in data]


@app.after_request
def add_cors_headers(response):
    response.headers["Access-Control-Allow-Origin"] = "*"
    response.headers["Access-Control-Allow-Headers"] = "Content-Type"
    response.headers["Access-Control-Allow-Methods"] = "GET,POST,PUT,DELETE,OPTIONS"
    return response


# -----------------------------------------------------------------
# NEW: PARTNER ACCESS LOCK
# Partners (roll == "partner" in teamAssign) may ONLY reach the
# inventory dashboard, the projects API, uploaded media, and logout.
# Everything else (leads, team, exports, admin/emp dashboards, etc.)
# redirects them straight back to /inventory.
# -----------------------------------------------------------------
PARTNER_ALLOWED_PATHS = {"/inventory", "/logout", "/add-inventory"}
PARTNER_ALLOWED_PREFIXES = ("/api/projects", "/api/ai", "/uploads", "/static")

# Paths that never need a session check (public / webhook / static)
SESSION_CHECK_SKIP_PREFIXES = ("/static", "/webhook/", "/activity-reports", "/api/public", "/view/", "/logout")


def _force_logout_response(reason):
    """Ends the session and returns the right response for API vs page requests."""
    session.clear()
    print(f"[session] forced logout: {reason}")
    if request.path.startswith("/api/"):
        return jsonify({"success": False, "message": "Your session has ended. Please log in again.",
                        "logout": True}), 401
    return redirect("/")


@app.before_request
def restrict_partner_access():
    if request.method == "OPTIONS":
        return  # let CORS preflight through untouched

    # ---------- 1) LIVE SESSION VALIDATION ----------
    # Deleted / deactivated / password-reset users are logged out instantly,
    # even if their browser still holds a valid cookie.
    if session.get("user_id") and not request.path.startswith(SESSION_CHECK_SKIP_PREFIXES):
        try:
            _uid = session["user_id"]
            # PERF: cached 10s per user -> no Mongo round-trip on every API call.
            # (deleted/deactivated users are still logged out within 10 seconds)
            member = cached(
                f"sess_member:{_uid}", 10,
                lambda: db["teamAssign"].find_one(
                    {"_id": ObjectId(_uid)},
                    {"roll": 1, "Active": 1, "password": 1, "Employee name": 1, "Employee number": 1}
                )
            )
        except Exception as e:
            # Invalid id format -> bad session. Mongo down -> fail open (don't log everyone out).
            if isinstance(e, (ValueError, TypeError)) or e.__class__.__name__ == "InvalidId":
                return _force_logout_response("invalid session id")
            print(f"[session] validation skipped (DB error): {e}")
            member = "DB_ERROR"

        if member != "DB_ERROR":
            if not member:
                return _force_logout_response("user deleted by admin")

            if member.get("Active", True) is False:
                return _force_logout_response("user deactivated by admin")

            # password changed / reset -> old sessions die (only if session was created with fingerprint)
            import hashlib
            fp_saved = session.get("pw_fp")
            if fp_saved:
                fp_now = hashlib.sha256(str(member.get("password") or "").encode("utf-8")).hexdigest()[:16]
                if fp_saved != fp_now:
                    return _force_logout_response("password changed")

            # keep role / name in sync instantly (e.g. admin demoted to emp)
            new_role = (member.get("roll") or "").strip().lower()
            if new_role not in ("admin", "emp", "partner"):
                return _force_logout_response("invalid role")
            session["role"] = new_role
            session["employee_name"] = member.get("Employee name")
            session["employee_number"] = member.get("Employee number")

    # ---------- 2) PARTNER ACCESS LOCK (unchanged) ----------
    if session.get("role") == "partner":
        path = request.path
        if path in PARTNER_ALLOWED_PATHS:
            return
        if path.startswith(PARTNER_ALLOWED_PREFIXES):
            return
        return redirect("/inventory")


@app.route("/api/session-ping", methods=["GET"])
def session_ping():
    """Lightweight endpoint the frontend polls so idle open tabs get kicked out fast.
    The before_request above already returns 401 + logout:true if the user is gone."""
    if not session.get("user_id"):
        return jsonify({"success": False, "logout": True}), 401
    return jsonify({"success": True}), 200


def parse_lead_date(date_str):
    """Leads store Date as DD-MM-YYYY. Defensive about other formats too."""
    if not date_str:
        return None
    date_str = str(date_str).strip()
    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(date_str, fmt)
        except ValueError:
            continue
    return None


# NEW: only show leads dated from July 2026 up to "now". Any lead whose
# Date field is missing or doesn't parse in any known format is dropped
# entirely (never shown as "undated") — same rule applies automatically
# to any new lead added going forward, as long as its Date field parses
# and isn't in the future.
JULY_2026_START = datetime(2026, 7, 1)

def filter_by_july_range(docs):
    """Legacy in-Python filter — kept for any code path still using it.
    Prefer get_filtered_leads() below, which pushes the range filter down
    into Mongo using the indexed DateObj field instead of scanning +
    parsing every document in Python."""
    now = datetime.utcnow()
    kept = []
    for d in docs:
        parsed = parse_lead_date(d.get("Date"))
        if not parsed:
            parsed = parse_created_at_str(d.get("Created At"))
        if not parsed:
            continue
        if JULY_2026_START <= parsed <= now:
            kept.append(d)
    return kept


# Heavy per-lead fields the list pages never read (they have their own popup APIs)
LEAD_LIST_EXCLUDE = {
    "AICallTranscript": 0, "AICallHistory": 0, "followupHistory": 0,
    "AssignmentHistory": 0, "TeamChatSummary": 0, "AICallRequirementsRaw": 0,
}

def _compute_filtered_leads(collection_name):
    now = datetime.utcnow()
    coll = db[collection_name]

    fast_docs = list(coll.find(
        {"DateObj": {"$gte": JULY_2026_START, "$lte": now}},
        LEAD_LIST_EXCLUDE
    ))

    # legacy docs not yet backfilled (empty after backfill_date_obj has run once)
    legacy_docs = list(coll.find({"DateObj": {"$exists": False}}, LEAD_LIST_EXCLUDE))
    kept_legacy = []
    for d in legacy_docs:
        parsed = parse_lead_date(d.get("Date")) or parse_created_at_str(d.get("Created At"))
        if parsed and JULY_2026_START <= parsed <= now:
            kept_legacy.append(d)

    return [serialize_doc(d) for d in (fast_docs + kept_legacy)]


def get_filtered_leads(collection_name, ttl=15):
    """PERF: stale-while-revalidate cache (instant responses)."""
    return cached_swr(f"filtered_leads:{collection_name}", ttl,
                      lambda: _compute_filtered_leads(collection_name))


def _leads_json_bytes(collection_name, ttl=15):
    """PERF: the finished JSON is cached, so jsonify() of thousands of
    leads is NOT repeated on every request."""
    def _compute():
        return json.dumps(_compute_filtered_leads(collection_name), default=str).encode("utf-8")
    return cached_swr(f"filtered_leads_json:{collection_name}", ttl, _compute)


def leads_json_response(collection_name):
    return Response(_leads_json_bytes(collection_name), mimetype="application/json")


def backfill_date_obj(collection_name):
    """Adds the indexed DateObj to every doc that has none. Bulk writes.
    Unparseable dates get DateObj=None so they are never re-scanned
    (they were always hidden from the lists anyway). Safe to re-run."""
    from pymongo import UpdateOne
    coll = db[collection_name]
    ops, scanned, updated = [], 0, 0
    for d in coll.find({"DateObj": {"$exists": False}}, {"Date": 1, "Created At": 1}):
        scanned += 1
        parsed = parse_lead_date(d.get("Date")) or parse_created_at_str(d.get("Created At"))
        if parsed:
            updated += 1
        ops.append(UpdateOne({"_id": d["_id"]}, {"$set": {"DateObj": parsed}}))
        if len(ops) >= 1000:
            coll.bulk_write(ops, ordered=False)
            ops = []
    if ops:
        coll.bulk_write(ops, ordered=False)
    return {"scanned": scanned, "updated": updated}


@app.route("/api/admin/backfill-date-obj", methods=["POST"])
def api_backfill_date_obj():
    """Admin-triggered one-time migration across all 4 lead collections.
    Safe to re-run — it only touches docs still missing DateObj."""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    try:
        results = {}
        for coll_name in ["Leads", "RentalLeads", "sellingLeads", "agentLeads"]:
            results[coll_name] = backfill_date_obj(coll_name)
        return jsonify({"success": True, "results": results}), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


# NEW: ONE-TIME migration, run from the terminal (docker exec) instead of
# a browser route — no session/auth needed since it's only reachable by
# whoever has shell access to the container. Re-fits every EXISTING
# project/inventory banner into the 1080x1080 WhatsApp square (no
# cropping — same fit_to_whatsapp_square() logic new banners use).
# Safe to re-run — docs already fixed are flagged "squareFitted": True
# and get skipped on the next run.
def run_resize_banners_to_square():
    results = {"scanned": 0, "resized": 0, "skipped_no_banner": 0, "failed": []}

    docs = list(projects_collection.find({"squareFitted": {"$ne": True}}))
    results["scanned"] = len(docs)
    print(f"[resize-banners] {len(docs)} doc(s) to check...")

    for doc in docs:
        banner_url = doc.get("bannerUrl") or doc.get("img")
        if not banner_url:
            results["skipped_no_banner"] += 1
            continue

        try:
            resp = requests.get(banner_url, timeout=30)
            resp.raise_for_status()

            content_type = resp.headers.get("Content-Type", "")
            content_len = len(resp.content)
            print(f"[resize-banners] fetched {banner_url} — "
                  f"content-type={content_type!r} bytes={content_len}")

            if "video" in content_type:
                print(f"[resize-banners] SKIP (bannerUrl is a video, not an image): {doc.get('name', doc['_id'])}")
                results["failed"].append({
                    "id": str(doc["_id"]),
                    "error": f"bannerUrl points to a video ({content_type}), not an image"
                })
                continue

            if content_len < 100:
                print(f"[resize-banners] SKIP (empty/near-empty response, first 200 bytes: {resp.content[:200]!r})")
                results["failed"].append({
                    "id": str(doc["_id"]),
                    "error": f"downloaded {content_len} bytes — likely not a real image"
                })
                continue

            squared = fit_to_whatsapp_square(resp.content)

            folder = "projects" if doc.get("kind") == "project" else "inventory"
            new_url, new_object_path = upload_media_to_supabase(
                squared, folder=folder, resource_type="image", ext="jpg"
            )

            update_fields = {"bannerUrl": new_url, "squareFitted": True}

            # Keep img / mediaUrls[0] in sync if they pointed at the same banner
            if doc.get("img") == banner_url:
                update_fields["img"] = new_url
            media_urls = doc.get("mediaUrls") or []
            if media_urls and media_urls[0] == banner_url:
                media_urls[0] = new_url
                update_fields["mediaUrls"] = media_urls

            projects_collection.update_one({"_id": doc["_id"]}, {"$set": update_fields})
            # NOTE: the old (pre-square) banner object is intentionally left
            # in Supabase Storage rather than auto-deleted — we don't have
            # a reliably-tracked object path for bannerUrl on old docs, and
            # a wrong delete would be irreversible. Clean those up manually
            # from the Supabase dashboard if you want to reclaim space.
            results["resized"] += 1
            print(f"[resize-banners] OK: {doc.get('name', doc['_id'])}")

        except Exception as doc_err:
            results["failed"].append({"id": str(doc["_id"]), "error": str(doc_err)})
            print(f"[resize-banners] FAILED: {doc.get('name', doc['_id'])} — {doc_err}")
            continue

    invalidate_cache("inventory_dashboard_stats")
    print(f"[resize-banners] DONE — {results}")
    return results


def get_date_range(period):
    """Returns (start_date, end_date) for the given export period, or (None, None) for 'all'."""
    now = datetime.utcnow()

    if period == "this_month":
        start = datetime(now.year, now.month, 1)
        return start, now

    if period == "last_month":
        # last month + current month combined
        first_of_this_month = datetime(now.year, now.month, 1)
        last_month_end = first_of_this_month - timedelta(days=1)
        start = datetime(last_month_end.year, last_month_end.month, 1)
        return start, now

    if period == "last_3_months":
        # current month + previous 2 months (3 months total, inclusive)
        month = now.month - 2
        year = now.year
        while month <= 0:
            month += 12
            year -= 1
        start = datetime(year, month, 1)
        return start, now

    return None, None  # "all"


# =============================
# DASHBOARD PERIOD FILTER (Today / This Month / Last Month / Last 3 Months / Lifetime)
# Uses the "Created At" field written by /add-lead (format "%Y-%m-%d %H:%M:%S").
# =============================
def get_dashboard_period_range(period):
    """Returns (start_datetime, end_datetime) for the dashboard period filter,
    or (None, None) for 'lifetime' (meaning: no filtering, include everything —
    even leads that have no 'Created At' field at all)."""
    now = datetime.utcnow()

    if period == "today":
        start = datetime(now.year, now.month, now.day)
        return start, now

    if period == "this_month":
        start = datetime(now.year, now.month, 1)
        return start, now

    if period == "last_month":
        first_of_this_month = datetime(now.year, now.month, 1)
        last_month_end = first_of_this_month - timedelta(seconds=1)
        start = datetime(last_month_end.year, last_month_end.month, 1)
        return start, last_month_end

    if period == "last_3_months":
        month = now.month - 2
        year = now.year
        while month <= 0:
            month += 12
            year -= 1
        start = datetime(year, month, 1)
        return start, now

    return None, None  # "lifetime"


def parse_created_at_str(s):
    """Parses the 'Created At' field written by /add-lead: 'YYYY-MM-DD HH:MM:SS'."""
    if not s:
        return None
    try:
        return datetime.strptime(str(s).strip(), "%Y-%m-%d %H:%M:%S")
    except ValueError:
        return None

# =============================
# AI PROPERTY AUTOFILL (Sanjivani LLM)
# =============================
# ---- CHAT / TEXT GENERATION now runs on OpenRouter ----
# LLM_API_KEY keeps its old name on purpose: every existing guard
# (`if not LLM_API_KEY`, MISTRAL_API_KEY2/3, FOLLOWUP_MISTRAL_KEY ...) now
# automatically points at the OpenRouter key.
LLM_API_KEY = os.getenv("OPENROUTER_API_KEY")
LLM_CHAT_URL = "https://openrouter.ai/api/v1/chat/completions"
LLM_CHAT_MODEL = os.getenv("OPENROUTER_CHAT_MODEL", "openai/gpt-4o-mini")

# ---- EMBEDDINGS stay on the old endpoint (so existing vectors + Atlas index keep working) ----
EMBED_API_KEY = os.getenv("LLM_API_KEY")   # the OLD key, now used for embeddings only
LLM_EMBED_URL = "https://llm.sanjivanitechno.com/v1/embeddings"
LLM_EMBED_MODEL = "bge-small-en-v1.5"

# Kept for backward compatibility with code below that still references
# these names — all point at the same new key/model now.
MISTRAL_API_KEY = LLM_API_KEY
MISTRAL_API_URL = LLM_CHAT_URL


def _extract_json_from_llm(raw_content):
    """Strips ```json fences (if the model adds them) before parsing."""
    if raw_content is None:
        return None
    text = raw_content.strip()
    if text.startswith("```"):
        text = text.strip("`")
        if text.lower().startswith("json"):
            text = text[4:]
        text = text.strip()
    return json.loads(text)


def call_llm_chat(system_prompt, user_content, temperature=0.3, timeout=60, model=None):
    """
    Shared chat-completion caller — now backed by OpenRouter
    (OpenAI-compatible /api/v1/chat/completions). Used by the WhatsApp AI
    agent, AI lead scoring, follow-up messages, intent classification,
    inventory autofill and AI-call requirement extraction.
    Returns the raw text content of the model's reply. Raises on HTTP errors.
    Retries once on rate-limit (429) / 5xx from OpenRouter.
    """
    if not LLM_API_KEY:
        raise RuntimeError("OPENROUTER_API_KEY not configured in .env")

    payload = {
        "model": model or LLM_CHAT_MODEL,
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_content}
        ],
        "temperature": temperature
    }
    headers = {
        "Authorization": f"Bearer {LLM_API_KEY}",
        "Content-Type": "application/json",
        "HTTP-Referer": "https://nishahomes.com",
        "X-Title": "Nisha Homes CRM"
    }

    resp = None
    for attempt in (1, 2):
        resp = requests.post(LLM_CHAT_URL, headers=headers, json=payload, timeout=timeout)
        if resp.status_code in (429, 500, 502, 503, 504) and attempt == 1:
            print(f"[llm] OpenRouter returned {resp.status_code}, retrying once...")
            time.sleep(2)
            continue
        break

    resp.raise_for_status()
    return resp.json()["choices"][0]["message"]["content"]

# Schema for the PARTNER "Add Inventory" form (Image 1)
INVENTORY_FIELDS_SCHEMA = {
    "listingBasis": "Individual property | Project",
    "dealType": "For Sale | For Rent",
    "propertyType": "Apartment | Villa | Plot | Independent House | Commercial | Farmhouse",
    "propertyTitle": "short catchy listing title",
    "locality": "locality / landmark",
    "configuration": "e.g. 2 BHK",
    "furnishing": "Unfurnished | Semi-furnished | Fully furnished",
    "areaUnit": "sqft",
    "carpetArea": "number only, as string",
    "superArea": "number only, as string",
    "floor": "e.g. 3 of 5",
    "bathrooms": "number only, as string",
    "facing": "East | West | North | South | North-East | North-West | South-East | South-West",
    "parking": "number of parking spots, as string",
    "possession": "Ready to move | Under construction",
    "price": "number only, no currency symbol, as string",
    "quickNotes": "short internal note, 1 sentence",
    "description": "polished 3-5 sentence marketing description"
}

# Schema for the ADMIN "Add Project" form (Image 2)
PROJECT_FIELDS_SCHEMA = {
    "name": "project name",
    "location": "location, e.g. Sidon, Himachal Pradesh",
    "propertyType": "Apartment | Villa | Plot | Independent House | Commercial",
    "possession": "New launch | Ready to move | Under construction",
    "configuration": "e.g. Studio / 1 BHK / 2 BHK",
    "startingPrice": "e.g. 70 Lakhs onwards",
    "description": "3-5 sentence project note / marketing description"
}


def extract_text_from_pdf(pdf_path):
    """
    Text-extracts a PDF. Tries the fast direct-text path first (works for
    brochures/typed PDFs). Any page with no extractable text is assumed
    scanned/image-only, so it's rasterized and sent through the existing
    extract_text_from_image() OCR helper instead.
    """
    text_chunks = []
    try:
        doc = fitz.open(pdf_path)
        for page in doc:
            page_text = page.get_text().strip()
            if page_text:
                text_chunks.append(page_text)
                continue

            # Scanned page — rasterize and OCR it
            pix = page.get_pixmap(dpi=200)
            tmp_img = tempfile.NamedTemporaryFile(delete=False, suffix=".png")
            tmp_img.close()
            pix.save(tmp_img.name)
            try:
                ocr_text = extract_text_from_image(tmp_img.name)
                if ocr_text:
                    text_chunks.append(ocr_text)
            except Exception as ocr_err:
                print(f"[pdf-extract] OCR fallback failed: {ocr_err}")
            finally:
                os.remove(tmp_img.name)
        doc.close()
    except Exception as e:
        print(f"[pdf-extract] failed: {e}")
    return "\n".join(text_chunks)


def call_mistral_generate(extracted_text, schema):
    """Sends extracted OCR/PDF text to the LLM and asks it to fill the given field schema, returning parsed JSON."""
    if not LLM_API_KEY:
        raise RuntimeError("LLM_API_KEY not configured in .env")

    system_prompt = (
        "You are a real-estate data-entry assistant. Given raw text extracted "
        "from property photos and/or a brochure PDF (may be messy OCR output), "
        "fill in the JSON fields described below as best you can infer. "
        "Return ONLY a valid JSON object — no markdown fences, no commentary. "
        "If a field cannot be determined from the text, return an empty string for it. "
        f"Fields and guidance: {json.dumps(schema)}"
    )

    content = call_llm_chat(
        system_prompt,
        extracted_text[:12000] or "No text could be extracted.",
        temperature=0.3,
        timeout=60
    )
    return _extract_json_from_llm(content)

# Kept as an alias so downstream code referencing MISTRAL_API_KEY2 keeps working.
# All quotas now share the single LLM_API_KEY from the new provider.
MISTRAL_API_KEY2 = LLM_API_KEY


def classify_lead_intent(lead_snapshot: dict, call_log: dict):
    """
    Uses MISTRAL_API_KEY2 to classify a lead's buying intent as Hot / Warm / Cold,
    based on the lead's stored details plus the call log just submitted.
    Returns {"intent": "Hot"|"Warm"|"Cold", "reason": "..."} or None on failure.
    """
    if not LLM_API_KEY:
        print("[intent] LLM_API_KEY not configured — skipping intent classification")
        return None

    context = {
        "lead": {
            "name": lead_snapshot.get("name"),
            "location": lead_snapshot.get("location"),
            "property": lead_snapshot.get("property"),
            "budget": lead_snapshot.get("budget"),
            "timeline": lead_snapshot.get("timeline"),
            "note": lead_snapshot.get("note"),
        },
        "latest_call_log": {
            "callStatus": call_log.get("callStatus"),
            "customerResponse": call_log.get("customerResponse"),
            "interestLevel": call_log.get("interestLevel"),
            "objection": call_log.get("objection"),
            "followupTimeline": call_log.get("followupTimeline"),
            "callPriority": call_log.get("callPriority"),
            "callerRemarks": call_log.get("callerRemarks"),
        }
    }

    system_prompt = (
        "You are a real-estate CRM assistant. Given a lead's profile and the "
        "latest call log recorded by a sales agent, classify the lead's buying "
        "intent as exactly one of: Hot, Warm, Cold. "
        "Hot = ready to move soon, strong interest, budget matches, no major objection. "
        "Warm = interested but hesitant, budget mismatch, or comparing options. "
        "Cold = not interested, wrong number, unreachable repeatedly, or explicitly declined. "
        "Return ONLY a valid JSON object with keys 'intent' and 'reason' "
        "(reason: max one short sentence). No markdown, no commentary."
    )

    try:
        content = call_llm_chat(system_prompt, json.dumps(context), temperature=0.2, timeout=30)
        result = _extract_json_from_llm(content)
        intent = str(result.get("intent", "")).strip().capitalize()
        if intent not in ("Hot", "Warm", "Cold"):
            intent = "Warm"
        return {"intent": intent, "reason": result.get("reason", "")}
    except Exception as e:
        print(f"[intent] classification failed: {e}")
        return None

# =============================
# NEW: BRANDING OVERLAY (images only)
# =============================
# Replace these near the top of app.py
FONT_DIR = os.path.join(os.path.dirname(__file__), "fonts")
FONT_BOLD = os.path.join(FONT_DIR, "DejaVuSans-Bold.ttf")
FONT_REG  = os.path.join(FONT_DIR, "DejaVuSans.ttf")
BRAND_ORANGE = (237, 128, 73)
BRAND_NAVY_SOLID = (16, 19, 28)   # solid, not the old semi-transparent tuple
BRAND_GOLD = (196, 164, 92)       # NEW: champagne-gold accent for brand name + hairlines

BRAND_CONTACT_NUMBER = "91 73035 15710"   # <-- change this ONE line if the number is different
BRAND_WEBSITE = "nishahomes.com"           # <-- change this ONE line if the website changes
BRAND_NAME = "NISHA HOMES"

# NEW: WhatsApp chat-bubble preview is a 1:1 square. Every banner (branded
# or not) gets fit into this square — WITHOUT cropping — by scaling it
# down to fit and padding the empty space, never by cutting the photo.
WHATSAPP_SQUARE_SIZE = 1080

def generate_unique_id():
    """Short, URL-safe id used for the public /view/<id> page."""
    return secrets.token_urlsafe(8).replace("_", "").replace("-", "")[:10]

_SYSTEM_FONT_FALLBACKS = {
    "bold": [
        FONT_BOLD,
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
    ],
    "regular": [
        FONT_REG,
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
    ],
}


def upload_pdf_to_supabase(pdf_file, folder):
    """
    Uploads a PDF file (Werkzeug FileStorage from request.files) to Supabase
    Storage and returns its public URL. `folder` groups files, e.g.
    "inventory" or "projects" — purely cosmetic path organization.
    Raises RuntimeError if Supabase isn't configured.
    """
    if not supabase:
        raise RuntimeError("Supabase not configured — check SUPABASE_URL / SUPABASE_SERVICE_ROLE_KEY in .env")

    file_bytes = pdf_file.read()
    object_path = f"{folder}/{secrets.token_hex(8)}.pdf"

    supabase.storage.from_(SUPABASE_PDF_BUCKET).upload(
        object_path,
        file_bytes,
        {"content-type": "application/pdf"}
    )

    return supabase.storage.from_(SUPABASE_PDF_BUCKET).get_public_url(object_path)


_IMAGE_CONTENT_TYPES = {
    "jpg": "image/jpeg", "jpeg": "image/jpeg", "png": "image/png",
    "webp": "image/webp", "gif": "image/gif"
}
_VIDEO_CONTENT_TYPES = {
    "mp4": "video/mp4", "mov": "video/quicktime", "avi": "video/x-msvideo",
    "webm": "video/webm", "mkv": "video/x-matroska"
}


def _to_bytes(data):
    """Some of our image/video builders return io.BytesIO, others return
    raw bytes. Normalize to bytes before handing off to Supabase."""
    if hasattr(data, "read"):
        return data.read()
    return data

def upload_media_to_cloudinary(file_data, folder, resource_type="image", ext="jpg", max_retries=2):
    """
    Uploads a photo/video to Cloudinary. Returns (secure_url, public_id).
    `ext` is accepted only so old call sites keep working — Cloudinary
    detects the format itself and puts it in the returned URL.
    PDFs do NOT go through here — they still use upload_pdf_to_supabase().
    """
    if not (os.getenv("CLOUDINARY_CLOUD_NAME") and os.getenv("CLOUDINARY_API_KEY") and os.getenv("CLOUDINARY_API_SECRET")):
        raise RuntimeError("Cloudinary not configured — check CLOUDINARY_CLOUD_NAME / CLOUDINARY_API_KEY / CLOUDINARY_API_SECRET in .env")

    file_bytes = _to_bytes(file_data)

    if len(file_bytes) > MAX_MEDIA_UPLOAD_BYTES:
        raise ValueError(f"File too large ({len(file_bytes)/1024/1024:.1f}MB, limit is 50MB)")

    cld_type = "video" if resource_type == "video" else "image"
    cld_folder = f"nishahomes/{folder}"

    last_err = None
    for attempt in range(1, max_retries + 2):
        try:
            buf = io.BytesIO(file_bytes)
            if cld_type == "video" and len(file_bytes) > 20 * 1024 * 1024:
                # chunked upload for bigger videos
                result = cloudinary.uploader.upload_large(
                    buf, resource_type="video", folder=cld_folder, chunk_size=6_000_000
                )
            else:
                result = cloudinary.uploader.upload(
                    buf, resource_type=cld_type, folder=cld_folder
                )
            return result["secure_url"], result["public_id"]
        except Exception as e:
            last_err = e
            print(f"[media] cloudinary upload attempt {attempt} failed ({cld_folder}): {e}")
            time.sleep(1.5 * attempt)

    raise last_err


# Backward-compatible alias: every existing call to upload_media_to_supabase()
# (upload_inventory, upload_project_v2, upload_raw_then_brand, resize-banners...)
# now goes to Cloudinary without touching those functions.
upload_media_to_supabase = upload_media_to_cloudinary



def upload_raw_then_brand(raw_bytes, folder, resource_type, ext, brand_fn=None):
    """
    Uploads the ORIGINAL file to Supabase first. Only if brand_fn is given
    (branding was requested), builds the branded version from the same
    in-memory bytes, uploads it as a separate object, deletes the raw
    object, and returns the branded URL/path instead.

    If branding fails, the raw upload is left in place and used as the
    result — a branding crash never costs the upload itself.

    Returns: (public_url, object_path, was_branded: bool)
    """
    raw_url, raw_path = upload_media_to_supabase(
        raw_bytes, folder=folder, resource_type=resource_type, ext=ext
    )

    if not brand_fn:
        return raw_url, raw_path, False

    try:
        branded_bytes = _to_bytes(brand_fn(raw_bytes))
        branded_url, branded_path = upload_media_to_supabase(
            branded_bytes, folder=folder, resource_type=resource_type, ext=ext
        )
    except Exception as brand_err:
        print(f"[branding] failed for {raw_path}, keeping unbranded upload: {brand_err}")
        return raw_url, raw_path, False

    delete_media_from_supabase(raw_path)
    return branded_url, branded_path, True


# Old Supabase object paths look like "inventory/ab12cd.jpg" (they end in a
# file extension). Cloudinary public_ids never end in an extension. That's how
# we tell which storage an already-saved listing's media lives in.
_LEGACY_SUPABASE_PATH_RE = re.compile(r"\.[A-Za-z0-9]{2,5}$")


def delete_media_file(object_path):
    """Best-effort delete — never raises, so a failed cleanup never breaks
    the main request. Handles BOTH storages:
      - old listings (Supabase path, has an extension) -> deleted from Supabase
      - new listings (Cloudinary public_id)            -> deleted from Cloudinary
    """
    if not object_path:
        return

    # ---- legacy Supabase file ----
    if _LEGACY_SUPABASE_PATH_RE.search(object_path):
        if not supabase2:
            return
        try:
            supabase2.storage.from_(SUPABASE_MEDIA_BUCKET).remove([object_path])
        except Exception as e:
            print("[media] Supabase delete failed:", e)
        return

    # ---- Cloudinary file (type isn't stored, so try image then video) ----
    for rtype in ("image", "video"):
        try:
            res = cloudinary.uploader.destroy(object_path, resource_type=rtype, invalidate=True)
            if (res or {}).get("result") == "ok":
                return
        except Exception as e:
            print(f"[media] Cloudinary delete ({rtype}) failed for {object_path}: {e}")


# Backward-compatible alias for existing calls (delete_project, update_project,
# upload_raw_then_brand).
delete_media_from_supabase = delete_media_file

def _font(weight, size):
    """Robust font loader. Tries your bundled fonts, then common Linux
    system fonts, and only as an absolute last resort falls back to PIL's
    built-in font — kept at a REQUESTED size instead of the old tiny
    default, which is what made your text invisible."""
    for path in _SYSTEM_FONT_FALLBACKS.get(weight, []):
        try:
            return ImageFont.truetype(path, size)
        except Exception:
            continue
    try:
        return ImageFont.load_default(size=size)   # Pillow >= 10.1
    except TypeError:
        return ImageFont.load_default()


def _format_price_display(price_str):
    """Formats price for the big headline. Pure numbers get comma
    grouping + ₹; free-text prices (e.g. '85 Lakhs') are shown as-is
    with a ₹ prefix if missing."""
    if not price_str:
        return ""
    s = str(price_str).strip()
    cleaned = re.sub(r"[^\d]", "", s)
    if cleaned and cleaned == s.replace(",", ""):
        return f"₹{int(cleaned):,}"
    return s if s.startswith("₹") else f"₹{s}"


def _indian_price_words(price_str):
    """Pure numeric prices get a '2 Crore 12 Lakh' style breakdown line,
    like your reference image. Free-text prices return None (line skipped)."""
    if not price_str:
        return None
    cleaned = re.sub(r"[^\d]", "", str(price_str))
    if not cleaned or not cleaned.isdigit() or int(cleaned) < 100000:
        return None
    n = int(cleaned)
    crore, rem = divmod(n, 10000000)
    lakh, _ = divmod(rem, 100000)
    parts = []
    if crore: parts.append(f"{crore} Crore")
    if lakh: parts.append(f"{lakh} Lakh")
    return " ".join(parts) or None


def build_banner_image(image_bytes, fields):
    """
    Returns branded JPEG bytes styled after the gold+navy reference design:
    navy top bar (gold brand name + tagline, phone top-right) -> thin gold
    hairline -> the ORIGINAL, UNCROPPED photo with an orange deal-type pill
    -> navy info panel (title / location / price / config) -> thin gold
    hairline -> navy contact bar (phone + website, stacked).

    Title/locality/config lines are wrapped and truncated using REAL pixel
    measurement (draw.textlength). panel_h is measured from the actual
    content instead of a fixed ratio, so nothing gets clipped or painted
    over by the contact bar below it.
    """
    CONTACT_NUMBER = "+91 73035 15710"   # fixed branding contact number

    img = Image.open(io.BytesIO(image_bytes)).convert("RGB")

    TARGET_W = 1080
    if img.width != TARGET_W:
        new_h = int(img.height * (TARGET_W / img.width))
        img = img.resize((TARGET_W, new_h), Image.LANCZOS)
    W, H = img.size

    # Top/contact bars are taller than before — each now carries TWO lines
    # (brand name + tagline on top, phone + website on the bottom) instead
    # of one, to match the reference layout.
    top_bar_h = int(W * 0.135)
    contact_h = int(W * 0.145)
    pad_x = int(W * 0.045)
    panel_pad_top = int(W * 0.09)
    panel_pad_bottom = int(W * 0.035)
    max_text_w = W - (pad_x * 2)

    f_title = _font("bold", int(W * 0.052))
    f_meta  = _font("regular", int(W * 0.030))
    f_price = _font("bold", int(W * 0.062))
    f_words = _font("regular", int(W * 0.026))

    dummy = ImageDraw.Draw(Image.new("RGB", (1, 1)))  # for pre-measuring text before the canvas exists

    def _ellipsize(text, font, max_w):
        if not text:
            return text
        if dummy.textlength(text, font=font) <= max_w:
            return text
        while text and dummy.textlength(text + "…", font=font) > max_w:
            text = text[:-1]
        return text + "…"

    def _wrap_title(text, font, max_w, max_lines):
        words = (text or "").split()
        if not words:
            return [""]
        lines, current, i = [], "", 0
        while i < len(words):
            trial = (current + " " + words[i]).strip()
            if dummy.textlength(trial, font=font) <= max_w or not current:
                current = trial
                i += 1
            else:
                lines.append(current)
                current = ""
                if len(lines) == max_lines:
                    break
        if current and len(lines) < max_lines:
            lines.append(current)
            i = len(words)
        if i < len(words) and lines:
            last = lines[-1]
            while last and dummy.textlength(last + "…", font=font) > max_w:
                last = last[:-1]
            lines[-1] = last + "…"
        return lines

    # ---- Pre-compute every line of panel text BEFORE we know panel_h ----
    title_lines = _wrap_title(fields.get("propertyTitle") or "", f_title, max_text_w, 2)
    locality_line = _ellipsize("📍 " + (fields.get("locality") or ""), f_meta, max_text_w)
    price_line = _format_price_display(fields.get("price"))
    words_line = _indian_price_words(fields.get("price"))
    sub_line = _ellipsize(" · ".join(filter(None, [
        fields.get("configuration"),
        fields.get("superArea") and f'{fields["superArea"]} sq.ft'
    ])), f_meta, max_text_w)

    # ---- Measure the exact height the content needs, size panel_h to fit ----
    content_h = len(title_lines) * int(f_title.size * 1.22)
    content_h += int(W * 0.02)
    content_h += int(f_meta.size * 1.6)
    content_h += int(f_price.size * 1.05)
    if words_line:
        content_h += int(f_words.size * 1.5)
    else:
        content_h += int(W * 0.01)
    if sub_line:
        content_h += int(f_meta.size * 1.2)

    panel_h = max(int(W * 0.28), content_h + panel_pad_top + panel_pad_bottom)
    total_H = top_bar_h + H + panel_h + contact_h

    canvas = Image.new("RGB", (W, total_H), BRAND_NAVY_SOLID)
    canvas.paste(img, (0, top_bar_h))
    draw = ImageDraw.Draw(canvas, "RGBA")

    # ---------- TOP BAR (navy, gold brand name, phone top-right) ----------
    draw.rectangle([0, 0, W, top_bar_h], fill=BRAND_NAVY_SOLID)

    f_brand    = _font("bold", int(top_bar_h * 0.30))
    f_tag      = _font("regular", int(top_bar_h * 0.16))
    f_topphone = _font("bold", int(top_bar_h * 0.20))

    brand_x = int(W * 0.035)
    draw.text((brand_x, top_bar_h * 0.20), "NISHA HOMES", font=f_brand, fill=BRAND_GOLD)
    draw.text((brand_x, top_bar_h * 0.58), "Your Trusted Real Estate Advisor", font=f_tag, fill=(220, 222, 228))

    phone_label = "\u260E  " + CONTACT_NUMBER
    phone_w = draw.textlength(phone_label, font=f_topphone)
    draw.text((W - phone_w - int(W * 0.035), top_bar_h * 0.42), phone_label, font=f_topphone, fill="white")

    # thin gold hairline separating the top bar from the photo
    draw.line([(0, top_bar_h - 1), (W, top_bar_h - 1)], fill=(*BRAND_GOLD, 220), width=3)

    # ---------- DEAL-TYPE PILL (orange bg, white text — overlaid on photo) ----------
    deal = (fields.get("dealType") or "For Sale").upper()
    f_pill = _font("bold", int(W * 0.032))
    pill_pad_x = int(W * 0.03)
    pill_h = int(W * 0.06)
    pill_w = draw.textlength(deal, font=f_pill) + pill_pad_x * 2
    px, py = int(W * 0.035), top_bar_h + int(W * 0.03)
    draw.rounded_rectangle([px, py, px + pill_w, py + pill_h], radius=pill_h // 2, fill=(*BRAND_ORANGE, 255))
    draw.text((px + pill_pad_x, py + pill_h * 0.20), deal, font=f_pill, fill="white")

    # ---------- INFO PANEL (height = panel_h measured above) ----------
    panel_top = top_bar_h + H
    draw.rectangle([0, panel_top, W, panel_top + panel_h], fill=BRAND_NAVY_SOLID)

    y = panel_top + panel_pad_top
    for line in title_lines:
        draw.text((pad_x, y), line, font=f_title, fill="white")
        y += int(f_title.size * 1.22)

    y += int(W * 0.02)
    draw.text((pad_x, y), locality_line, font=f_meta, fill=(210, 214, 224))
    y += int(f_meta.size * 1.6)

    draw.text((pad_x, y), price_line, font=f_price, fill=BRAND_ORANGE)
    y += int(f_price.size * 1.05)

    if words_line:
        draw.text((pad_x, y), f"({words_line})", font=f_words, fill=(180, 186, 198))
        y += int(f_words.size * 1.5)
    else:
        y += int(W * 0.01)

    if sub_line:
        draw.text((pad_x, y), sub_line, font=f_meta, fill=(210, 214, 224))

    # ---------- DIVIDER + CONTACT BAR (navy, gold hairline, phone/website stacked) ----------
    divider_y = panel_top + panel_h
    draw.line([(0, divider_y - 1), (W, divider_y - 1)], fill=(*BRAND_GOLD, 220), width=3)
    draw.rectangle([0, divider_y, W, divider_y + contact_h], fill=BRAND_NAVY_SOLID)

    f_contact = _font("bold", int(W * 0.036))
    f_web     = _font("regular", int(W * 0.028))

    contact_y = divider_y + int(contact_h * 0.22)
    draw.text((pad_x, contact_y), "\u260E  " + CONTACT_NUMBER, font=f_contact, fill="white")
    draw.text((pad_x, contact_y + int(f_contact.size * 1.5)), BRAND_WEBSITE, font=f_web, fill=BRAND_GOLD)

    out = io.BytesIO()
    canvas.save(out, format="JPEG", quality=92)
    out.seek(0)
    return out


def build_simple_branded_image(image_bytes):
    """
    Light branding for every photo EXCEPT the banner: small corner badges
    (logo top-left, contact+website bottom-left) instead of full-width
    strips — nothing gets cropped or covers the photo. Canvas size is
    NEVER changed.
    """
    img = Image.open(io.BytesIO(image_bytes)).convert("RGB")
    W, H = img.size
    draw = ImageDraw.Draw(img, "RGBA")

    margin = 10   # distance of badge from the edges (top/left)
    pad = 10      # padding inside each badge around the text

    # ---- TOP-LEFT: brand name badge ----
    f_logo = _font("bold", max(int(W * 0.022), 13))
    logo_w = draw.textlength(BRAND_NAME, font=f_logo)
    logo_h = f_logo.size

    bx, by = margin, margin
    badge_w = logo_w + pad * 2
    badge_h = logo_h + pad * 2
    draw.rounded_rectangle(
        [bx, by, bx + badge_w, by + badge_h],
        radius=8, fill=(*BRAND_ORANGE, 235)
    )
    draw.text((bx + pad, by + pad - 2), BRAND_NAME, font=f_logo, fill="white")

    # ---- BOTTOM-LEFT: contact + website badge ----
    f_contact = _font("regular", max(int(W * 0.017), 11))
    contact_text = f"{BRAND_CONTACT_NUMBER}  |  {BRAND_WEBSITE}"
    contact_w = draw.textlength(contact_text, font=f_contact)
    contact_h = f_contact.size

    cbadge_w = contact_w + pad * 2
    cbadge_h = contact_h + pad * 2
    cx = margin
    cy = H - margin - cbadge_h
    draw.rounded_rectangle(
        [cx, cy, cx + cbadge_w, cy + cbadge_h],
        radius=8, fill=(*BRAND_NAVY_SOLID, 210)
    )
    draw.text((cx + pad, cy + pad - 2), contact_text, font=f_contact, fill="white")

    out = io.BytesIO()
    img.save(out, format="JPEG", quality=92)
    out.seek(0)
    return out


def fit_to_whatsapp_square(image_bytes, size=WHATSAPP_SQUARE_SIZE, bg_color=BRAND_NAVY_SOLID):
    """
    Fits ANY image (a full branded banner OR a plain unbranded photo) into
    a size x size (default 1080x1080) square for WhatsApp's chat-bubble
    preview — WITHOUT cropping anything. The image is scaled down (never
    upscaled) to fit entirely inside the square, keeping its aspect ratio,
    then centered on a solid background so nothing gets cut off, just
    letterboxed top/bottom or left/right as needed.
    """
    img = Image.open(io.BytesIO(image_bytes)).convert("RGB")
    w, h = img.size

    scale = min(size / w, size / h)
    scale = min(scale, 1.0)  # never blow up a smaller image, just pad it
    new_w, new_h = max(1, round(w * scale)), max(1, round(h * scale))
    if (new_w, new_h) != (w, h):
        img = img.resize((new_w, new_h), Image.LANCZOS)

    canvas = Image.new("RGB", (size, size), bg_color)
    paste_x = (size - new_w) // 2
    paste_y = (size - new_h) // 2
    canvas.paste(img, (paste_x, paste_y))

    out = io.BytesIO()
    canvas.save(out, format="JPEG", quality=92)
    out.seek(0)
    return out


def _resolve_video_font_path():
    """Same fallback chain used elsewhere, but actually checked for video branding."""
    for path in _SYSTEM_FONT_FALLBACKS["bold"]:
        if os.path.exists(path):
            return path
    return None


def _ffmpeg_escape_text(text):
    """Escapes characters that break ffmpeg's drawtext filter syntax."""
    return (text or "").replace("\\", "\\\\").replace(":", "\\:").replace("'", "\u2019").replace(",", "\\,")


def build_simple_branded_video(video_bytes):
    """
    Light branding burned into a video via ffmpeg. Frame size unchanged.

    Margins and font sizes are computed as a PERCENTAGE of the video's own
    width/height (read via ffprobe) instead of fixed pixel offsets — so a
    portrait 720p clip and a landscape 4K clip both get proportionally
    correct, non-clipped branding instead of one fixed pixel value that
    only looks right on one resolution.

    - Top-left badge (brand name): nudged in from the corner, not flush
      against the edge.
    - Bottom-left badge (name + number): kept close to the left edge, but
      with extra bottom clearance so descenders/text are never cut off.
    - Font sizes are ~20% smaller than the previous version.
    """
    if not shutil.which("ffmpeg") or not shutil.which("ffprobe"):
        raise RuntimeError("ffmpeg/ffprobe not installed on this server — cannot brand video")

    font_path = _resolve_video_font_path()
    if not font_path:
        raise RuntimeError(
            "No usable font file found on server for video branding "
            "(checked bundled fonts + DejaVu/Liberation system paths). "
            "Install fonts, e.g. `apt-get install -y fonts-dejavu-core`."
        )

    tmp_in = tempfile.NamedTemporaryFile(delete=False, suffix=".mp4")
    tmp_in.write(video_bytes); tmp_in.close()
    tmp_out = tempfile.NamedTemporaryFile(delete=False, suffix=".mp4")
    tmp_out.close()

    try:
        # Read the video's REAL dimensions so every margin below scales
        # with its actual resolution/aspect ratio.
        src_w, src_h = _get_video_dimensions(tmp_in.name)

        # ---- Top-left brand-name badge: pushed in a bit from the corner ----
        top_margin_x = max(14, int(src_w * 0.045))
        top_margin_y = max(10, int(src_h * 0.03))

        # ---- Bottom-left contact badge: close to the edge, but with real
        # breathing room at the bottom so text never gets clipped ----
        bottom_margin_x = max(10, int(src_w * 0.025))
        bottom_margin_y = max(24, int(src_h * 0.065))

        # Font sizes: ~20% smaller than the previous 0.026 / 0.020 of height
        name_font_expr = f"main_h*{0.026 * 0.8:.4f}"
        contact_font_expr = f"main_h*{0.020 * 0.8:.4f}"

        name_esc = _ffmpeg_escape_text(BRAND_NAME)
        contact_esc = _ffmpeg_escape_text(f"{BRAND_CONTACT_NUMBER} | {BRAND_WEBSITE}")

        # box=1 + boxborderw draws a background box sized to the text itself
        # (plus the given border/padding), instead of a full-width bar — so
        # it never covers the whole frame and can't get cropped on any
        # screen size. The bottom badge's y is measured from its own text
        # height (th) plus bottom_margin_y, so it stays fully on-screen
        # regardless of resolution.
        vf = (
            f"drawtext=fontfile='{font_path}':text='{name_esc}':"
            f"x={top_margin_x}:y={top_margin_y}:fontsize={name_font_expr}:fontcolor=white:"
            f"box=1:boxcolor=0xED8049@0.9:boxborderw=8,"
            f"drawtext=fontfile='{font_path}':text='{contact_esc}':"
            f"x={bottom_margin_x}:y=h-th-{bottom_margin_y}:fontsize={contact_font_expr}:fontcolor=white:"
            f"box=1:boxcolor=0x10131C@0.85:boxborderw=8"
        )

        cmd = ["ffmpeg", "-y", "-i", tmp_in.name, "-vf", vf,
               "-c:v", "libx264", "-preset", "veryfast", "-crf", "23",
               "-c:a", "aac", "-b:a", "128k", "-movflags", "+faststart", tmp_out.name]
        subprocess.run(cmd, check=True, capture_output=True)
        with open(tmp_out.name, "rb") as f:
            video_bytes_out = f.read()
        print(f"[branding] video branding SUCCEEDED — {len(video_bytes_out)} bytes ({src_w}x{src_h})")
        return io.BytesIO(video_bytes_out)   # <-- was: return f.read() (raw bytes broke cloudinary upload)
    except subprocess.CalledProcessError as e:
        stderr = e.stderr.decode(errors="ignore") if e.stderr else str(e)
        print(f"[branding] ffmpeg video branding FAILED — stderr:\n{stderr}")
        raise
    finally:
        for p in (tmp_in.name, tmp_out.name):
            try: os.remove(p)
            except Exception: pass


def _get_video_dimensions(path):
    """Uses ffprobe (bundled with ffmpeg) to get (width, height) of a video."""
    cmd = [
        "ffprobe", "-v", "error", "-select_streams", "v:0",
        "-show_entries", "stream=width,height",
        "-of", "csv=s=x:p=0", path
    ]
    out = subprocess.check_output(cmd).decode().strip()
    w, h = out.split("x")
    return int(w), int(h)


def _build_brand_bars(fields, video_w):
    """
    Builds the same top-bar / info-panel / contact-bar graphics used for
    branded images, but as two standalone PNGs sized to `video_w` — these
    get composited onto video frames with ffmpeg instead of pasted with PIL.
    Returns: (top_bar_png_bytes, top_bar_h, bottom_bar_png_bytes, bottom_bar_h)
    """
    import textwrap
    CONTACT_NUMBER = "+91 73035 15710"
    W = video_w

    top_bar_h = int(W * 0.095)
    panel_h   = int(W * 0.40)
    contact_h = int(W * 0.11)
    bottom_h  = panel_h + contact_h

    # ---- TOP BAR ----
    top_img = Image.new("RGB", (W, top_bar_h), BRAND_ORANGE)
    draw = ImageDraw.Draw(top_img, "RGBA")
    f_brand = _font("bold", int(top_bar_h * 0.42))
    f_tag   = _font("regular", int(top_bar_h * 0.24))
    draw.text((int(W * 0.035), top_bar_h * 0.28), "NISHA HOMES", font=f_brand, fill="white")
    tag = "Trusted Real Estate Advisor"
    tag_w = draw.textlength(tag, font=f_tag)
    draw.text((W - tag_w - int(W * 0.035), top_bar_h * 0.40), tag, font=f_tag, fill="white")

    deal = (fields.get("dealType") or "For Sale").upper()
    f_pill = _font("bold", int(W * 0.032))
    pill_pad_x = int(W * 0.03)
    pill_h = int(W * 0.06)
    pill_w = draw.textlength(deal, font=f_pill) + pill_pad_x * 2
    px = int(W * 0.035)
    py = max(0, top_bar_h - pill_h - int(W * 0.015))
    draw.rounded_rectangle([px, py, px + pill_w, py + pill_h], radius=pill_h // 2, fill=(255, 255, 255, 245))
    draw.text((px + pill_pad_x, py + pill_h * 0.20), deal, font=f_pill, fill=BRAND_ORANGE)

    # ---- BOTTOM: INFO PANEL + CONTACT BAR ----
    bottom_img = Image.new("RGB", (W, bottom_h), BRAND_NAVY_SOLID)
    draw2 = ImageDraw.Draw(bottom_img, "RGBA")

    pad_x = int(W * 0.045)
    y = int(panel_h * 0.10)

    f_title = _font("bold", int(W * 0.052))
    title = fields.get("propertyTitle") or ""
    max_chars = max(10, int(W / (f_title.size * 0.52)))
    for line in textwrap.wrap(title, width=max_chars)[:2]:
        draw2.text((pad_x, y), line, font=f_title, fill="white")
        y += int(f_title.size * 1.22)

    y += int(panel_h * 0.025)
    f_meta = _font("regular", int(W * 0.030))
    draw2.text((pad_x, y), "📍 " + (fields.get("locality") or ""), font=f_meta, fill=(210, 214, 224))
    y += int(f_meta.size * 1.6)

    f_price = _font("bold", int(W * 0.062))
    draw2.text((pad_x, y), _format_price_display(fields.get("price")), font=f_price, fill=BRAND_ORANGE)
    y += int(f_price.size * 1.05)

    words = _indian_price_words(fields.get("price"))
    if words:
        f_words = _font("regular", int(W * 0.026))
        draw2.text((pad_x, y), f"({words})", font=f_words, fill=(180, 186, 198))
        y += int(f_words.size * 1.5)
    else:
        y += int(W * 0.01)

    sub = " · ".join(filter(None, [
        fields.get("configuration"),
        fields.get("superArea") and f'{fields["superArea"]} sq.ft'
    ]))
    if sub:
        draw2.text((pad_x, y), sub, font=f_meta, fill=(210, 214, 224))

    divider_y = panel_h
    draw2.line([(pad_x, divider_y - 1), (W - pad_x, divider_y - 1)], fill=(255, 255, 255, 40), width=2)

    icon_r = int(contact_h * 0.30)
    icon_cx, icon_cy = pad_x + icon_r, divider_y + contact_h // 2
    draw2.ellipse([icon_cx - icon_r, icon_cy - icon_r, icon_cx + icon_r, icon_cy + icon_r], fill=BRAND_ORANGE)
    f_icon = _font("bold", int(icon_r * 1.1))
    icon_glyph = "\u260E"
    iw = draw2.textlength(icon_glyph, font=f_icon)
    draw2.text((icon_cx - iw / 2, icon_cy - f_icon.size * 0.62), icon_glyph, font=f_icon, fill="white")

    f_contact = _font("bold", int(W * 0.034))
    contact_display = f"{CONTACT_NUMBER}  •  {BRAND_WEBSITE}"
    draw2.text((icon_cx + icon_r * 1.7, icon_cy - f_contact.size * 0.55), contact_display, font=f_contact, fill="white")

    top_buf = io.BytesIO(); top_img.save(top_buf, format="PNG"); top_buf.seek(0)
    bottom_buf = io.BytesIO(); bottom_img.save(bottom_buf, format="PNG"); bottom_buf.seek(0)

    return top_buf.read(), top_bar_h, bottom_buf.read(), bottom_h


def build_branded_video(video_bytes, fields):
    """
    Brands a video the same way build_branded_image brands photos: an
    orange top bar above the clip, a navy info+contact panel below it.
    Requires the `ffmpeg`/`ffprobe` binaries to be installed and on PATH
    on the server (e.g. `apt-get install ffmpeg` in your Dockerfile).
    Returns branded MP4 bytes. Raises RuntimeError if ffmpeg is missing,
    or subprocess.CalledProcessError if the encode fails.
    """
    if not shutil.which("ffmpeg") or not shutil.which("ffprobe"):
        raise RuntimeError("ffmpeg/ffprobe not installed on this server — cannot brand video")

    tmp_in = tempfile.NamedTemporaryFile(delete=False, suffix=".mp4")
    tmp_in.write(video_bytes); tmp_in.close()
    tmp_top = tempfile.NamedTemporaryFile(delete=False, suffix=".png")
    tmp_bottom = tempfile.NamedTemporaryFile(delete=False, suffix=".png")
    tmp_out = tempfile.NamedTemporaryFile(delete=False, suffix=".mp4")
    tmp_out.close()

    try:
        TARGET_W = 1080
        src_w, src_h = _get_video_dimensions(tmp_in.name)
        scaled_h = int(src_h * (TARGET_W / src_w))
        if scaled_h % 2:
            scaled_h += 1  # ffmpeg needs even dimensions

        top_bytes, top_h, bottom_bytes, bottom_h = _build_brand_bars(fields, TARGET_W)
        tmp_top.write(top_bytes); tmp_top.close()
        tmp_bottom.write(bottom_bytes); tmp_bottom.close()

        total_h = top_h + scaled_h + bottom_h
        if total_h % 2:
            total_h += 1

        filter_complex = (
            f"[0:v]scale={TARGET_W}:{scaled_h},setsar=1[v0];"
            f"[v0]pad={TARGET_W}:{total_h}:0:{top_h}:color=0x10131c[padded];"
            f"[padded][1:v]overlay=0:0[tmp1];"
            f"[tmp1][2:v]overlay=0:{top_h + scaled_h}[vout]"
        )

        cmd = [
            "ffmpeg", "-y",
            "-i", tmp_in.name,
            "-i", tmp_top.name,
            "-i", tmp_bottom.name,
            "-filter_complex", filter_complex,
            "-map", "[vout]", "-map", "0:a?",
            "-c:v", "libx264", "-preset", "veryfast", "-crf", "23",
            "-c:a", "aac", "-b:a", "128k",
            "-movflags", "+faststart",
            tmp_out.name
        ]
        subprocess.run(cmd, check=True, capture_output=True)

        with open(tmp_out.name, "rb") as f:
            return f.read()
    finally:
        for p in (tmp_in.name, tmp_top.name, tmp_bottom.name, tmp_out.name):
            try:
                os.remove(p)
            except Exception:
                pass

@app.route("/")
def loginpage():
    # If already logged in -> redirect based on role
    if "user_id" in session:
        role = session.get("role")

        if role == "admin":
            return redirect("/admin")
        elif role == "emp":
            return redirect("/admin")
        elif role == "partner":
            return redirect("/inventory")
        else:
            # fallback (invalid role)
            session.clear()
            return redirect("/")

    # Not logged in -> show login page
    return render_template("index.html")


#login system
@app.route("/login", methods=["POST"])
def login():
    raw_number = request.form.get("number", "")
    raw_password = request.form.get("password", "")

    number = normalize_number(raw_number)

    if not number:
        flash("Invalid phone number format")
        return redirect("/")

    try:
        number = int(number)
    except ValueError:
        flash("Invalid phone number format")
        return redirect("/")

    password = raw_password.strip()

    remember = request.form.get("remember")

    collection = db["teamAssign"]

    user = collection.find_one({
        "Employee number": number,
        "password": password
    })

    print(f"[login] number={number} found_user={bool(user)}"
          + (f" roll={user.get('roll')!r}" if user else ""))

    if not user:
        flash("Invalid number or password")
        return redirect("/")

    if user.get("Active", True) is False:
        flash("Your account has been deactivated. Contact admin.")
        return redirect("/")

    role = (user.get("roll") or "").strip().lower()

    # Store session
    import hashlib
    session["pw_fp"] = hashlib.sha256(str(user.get("password") or "").encode("utf-8")).hexdigest()[:16]
    session["user_id"] = str(user["_id"])
    session["role"] = role
    session["employee_name"] = user.get("Employee name")
    session["employee_number"] = user.get("Employee number")
    session.permanent = bool(remember)

    # Redirect based on role
    # Redirect based on role
    if role == "admin":
        return redirect("/admin")
    elif role == "emp":
        return redirect("/admin")
    elif role == "partner":
        return redirect("/inventory")
    else:
        flash("Invalid role")
        return redirect("/")


@app.route("/upload_page")
def upload_page():
    return render_template("upload.html")


@app.route("/admin")
def admin():
    if not session.get("user_id") or session.get("role") not in ("admin", "emp"):
        return redirect("/")

    # Per-user "Hide All Leads" flag (set from the Round Robin page).
    # Read fresh from Mongo on every page load, so it applies immediately.
    hide_all_leads = False
    try:
        me = db["teamAssign"].find_one(
            {"Employee number": session.get("employee_number")}, {"HideAllLeads": 1}
        )
        hide_all_leads = bool((me or {}).get("HideAllLeads", False))
    except Exception as e:
        print(f"[admin] hide_all_leads lookup failed: {e}")

    return render_template(
        "admin.html",
        employee_name=session.get("employee_name"),
        employee_number=session.get("employee_number"),
        role=session.get("role"),
        hide_all_leads=hide_all_leads
    )

@app.route("/emp")
def emp():
    # Only check if logged in
    if not session.get("user_id"):
        return redirect("/")

    return render_template(
        "emp.html",
        employee_name=session.get("employee_name"),
        employee_number=session.get("employee_number")
    )

@app.route("/logout")
def logout():
    session.clear()
    return redirect("/")

@app.route("/assignehd")
def assign():
    return render_template("assignehd.html")



@app.route("/leadjourney")
def leadjourney():
    return render_template("leadjourney.html")


@app.route("/manageteam")
def manageteam():
    if not session.get("user_id") or session.get("role") != "admin":
        return redirect("/")
    return render_template("manageteam.html", role=session.get("role"))

@app.route("/status")
def status():
    return render_template("status.html")

@app.route("/addtemplete")
def addtemplete():
    return render_template("addtemplete.html")

@app.route("/addlead")
def addlead():
    return render_template("addlead.html")


@app.route("/leadjourney")
def lead_journey():
    return render_template("leadjourney.html")


@app.route("/inventory")
def inventory():
    if not session.get("user_id"):
        return redirect("/")

    role = session.get("role")
    if role not in ("admin", "emp", "partner"):
        session.clear()
        return redirect("/")

    return render_template(
        "inventory_dash.html",
        employee_name=session.get("employee_name"),
        employee_number=session.get("employee_number"),
        role=role
    )


@app.route("/upload", methods=["POST"])
def upload():
    try:
        sheet_name = request.form.get("sheet_name")

        if not sheet_name:
            flash("Collection name is required")
            return redirect("/")

        if "file" not in request.files:
            flash("No file selected")
            return redirect("/")

        file = request.files["file"]

        if file.filename == "":
            flash("Please select a CSV file")
            return redirect("/")

        filepath = os.path.join(app.config["UPLOAD_FOLDER"], file.filename)
        file.save(filepath)

        df = pd.read_csv(filepath)
        df = df.where(pd.notnull(df), None)

        data = df.to_dict(orient="records")

        if not data:
            flash("CSV is empty")
            return redirect("/")

        collection = db[sheet_name]
        collection.insert_many(data)

        flash(f"Successfully inserted {len(data)} records into '{sheet_name}' collection!")
        return redirect("/")

    except Exception as e:
        flash(f"Error: {str(e)}")
        return redirect("/")


# =============================
# APIs
# =============================

# CHANGED: now uses get_filtered_leads() — indexed DateObj range query
# instead of fetching the entire collection and filtering in Python.
@app.route("/api/leads")
def leads():
    return leads_json_response("Leads")

    


# =====================================================================
# PERF: CHUNKED LEAD LOADING
# Frontend asks for 300 leads at a time (newest first). Each chunk already
# carries the endData (call status etc.) for ITS leads, fetched with ONE
# batched query - so the frontend no longer downloads the whole endData
# collection at startup.
# =====================================================================
LEAD_CHUNK_COLLECTIONS = {"buying": "Leads", "rental": "RentalLeads",
                          "selling": "sellingLeads", "agent": "agentLeads"}

END_DATA_LIST_PROJECTION = {
    "_id": 0, "Number": 1, "LeadId": 1, "Call Status": 1, "Next Follow-up Timeline": 1,
    "Next Call Date": 1, "Caller Remarks": 1, "lastCallBy": 1, "lastCallAtFormatted": 1,
    "Call_attempt": 1, "Interest Level": 1, "Property Type": 1, "Location Interested In": 1,
}


def _attach_end_data(leads):
    """Adds lead["_endData"] to every lead that has call data. ONE batched query."""
    meta, phones, ids = [], set(), set()
    for l in leads:
        p = normalize_number(l.get("Phone Number", ""))
        if p and not p.startswith("91"):
            p = "91" + p
        lid = str(l.get("_id"))
        meta.append((l, p, lid))
        if p:
            phones.add(p)
        ids.add(lid)
    if not meta:
        return leads

    by_phone, by_id = {}, {}
    try:
        q = {"$or": [{"Number": {"$in": list(phones)}}, {"LeadId": {"$in": list(ids)}}]}
        for ed in db["endData"].find(q, END_DATA_LIST_PROJECTION):
            if ed.get("Number") is not None:
                by_phone[str(ed["Number"])] = ed
            if ed.get("LeadId"):
                by_id[str(ed["LeadId"])] = ed
    except Exception as e:
        print(f"[leads-chunk] endData attach failed: {e}")
        return leads

    for l, p, lid in meta:
        ed = by_id.get(lid) or by_phone.get(p)
        if ed:
            l["_endData"] = ed
    return leads


@app.route("/api/leads-chunk")
def leads_chunk():
    if not session.get("user_id"):
        return jsonify({"success": False, "message": "Login required"}), 401

    lead_type = request.args.get("type", "")
    coll = LEAD_CHUNK_COLLECTIONS.get(lead_type)
    if not coll:
        return jsonify({"success": False, "message": "Invalid type"}), 400
    try:
        skip = max(0, int(request.args.get("skip", 0)))
        limit = max(1, min(int(request.args.get("limit", 300)), 1000))
    except ValueError:
        return jsonify({"success": False, "message": "Invalid paging"}), 400

    # PERF: real indexed Mongo paging (DateObj desc, _id desc) - only the 300 docs
    # needed are read. No more loading + serializing the entire collection.
    coll_obj = db[coll]
    now = datetime.utcnow()
    query = {"DateObj": {"$gte": JULY_2026_START, "$lte": now}}

    if skip == 0 and request.args.get("fresh") == "1":
        invalidate_cache(f"lead_total:{coll}")
    total = cached_swr(
        f"lead_total:{coll}", 20,
        lambda: coll_obj.count_documents(
            {"DateObj": {"$gte": JULY_2026_START, "$lte": datetime.utcnow()}})
    )

    docs = list(coll_obj.find(query, LEAD_LIST_EXCLUDE)
                .sort([("DateObj", -1), ("_id", -1)])
                .skip(skip).limit(limit))
    chunk = [serialize_doc(d) for d in docs]
    _attach_end_data(chunk)
    return jsonify({"success": True, "type": lead_type, "total": total,
                    "skip": skip, "data": chunk}), 200

#single lead
def clean_nan(data):
    for key, value in data.items():
        if isinstance(value, float) and math.isnan(value):
            data[key] = None
    return data


@app.route("/api/get-lead-single", methods=["POST"])
def get_lead():
    try:
        data = request.get_json()

        collection_name = data.get("collection")
        phone_number = data.get("phone")

        if not collection_name or not phone_number:
            return jsonify({"error": "collection and phone are required"}), 400

        collection = db[collection_name]

        lead = collection.find_one({"Phone Number": str(phone_number)})

        if not lead:
            return jsonify({"message": "No Lead"}), 404

        # Remove unwanted fields
        lead.pop("_id", None)
        lead.pop("Phone Number", None)

        lead = clean_nan(lead)

        return jsonify(lead), 200

    except Exception as e:
        return jsonify({"error": str(e)}), 500


#realtorsdata
@app.route("/api/realtors")
def realtors():
    return jsonify(get_collection_data("Realtors"))


@app.route("/api/update-realtor", methods=["POST"])
def update_realtor():
    try:
        data = request.get_json()

        phone = data.get("phone")
        updates = data.get("updates")  # dict of fields to update

        if not phone or not updates:
            return jsonify({"error": "phone and updates are required"}), 400

        # Clean phone (remove +, spaces, etc.)
        phone = str(phone)
        phone = re.sub(r"\D", "", phone)

        try:
            phone = int(phone)
        except:
            return jsonify({"error": "Invalid phone format"}), 400

        collection = db["Realtors"]

        # Remove invalid fields
        if "_id" in updates:
            del updates["_id"]

        # Clean NaN if coming from frontend
        updates = clean_nan(updates)

        result = collection.update_one(
            {"Phone Number": phone},
            {"$set": updates}
        )

        if result.matched_count == 0:
            return jsonify({"message": "No realtor found"}), 404

        return jsonify({
            "message": "Realtor updated successfully",
            "modified_count": result.modified_count
        }), 200

    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/hofcorders")
def hofcorders():
    return jsonify(get_collection_data("orderhouseofcakes"))

# CHANGED: now uses get_filtered_leads()
@app.route("/api/rental-leads")
def rental_leads():
    return leads_json_response("RentalLeads")

# CHANGED: now uses get_filtered_leads()
@app.route("/api/agent-leads")
def agent_leads():
    return leads_json_response("agentLeads")

# CHANGED: now uses get_filtered_leads()
@app.route("/api/selling-leads")
def selling_leads():
    return leads_json_response("sellingLeads")

@app.route("/api/end-data")
def get_end_data():

    collection = db["endData"]   # define collection

    number = request.args.get("number")

    # If number provided -> return single lead
    if number:
        try:
            lead = collection.find_one({"Number": int(number)})
        except:
            lead = collection.find_one({"Number": number})

        if lead:
            return jsonify(serialize_doc(lead))
        return jsonify({"error": "Not found"}), 404

    # If no number -> return all leads
    leads = list(collection.find({}, {"CallHistory": 0, "RecentLogs": 0}))
    return jsonify([serialize_doc(l) for l in leads])


@app.route("/api/get-team-assign", methods=["GET"])
def get_team_assign():
    collection = db["teamAssign"]
    data = list(collection.find())

    return jsonify([serialize_doc(doc) for doc in data])


@app.route("/api/add-team-assign", methods=["POST"])
def add_team_member():
    try:
        data = request.json

        name = data.get("name")
        number = data.get("number")
        role = data.get("role", "emp")  # default emp

        if role not in ("admin", "emp", "partner"):
            return jsonify({"success": False, "message": "Invalid role"}), 400

        if not name or not number:
            return jsonify({"success": False, "message": "Missing fields"}), 400

        # CLEAN NUMBER
        number = str(number).strip()
        number = number.replace("+", "")
        number = "".join(filter(str.isdigit, number))

        if not number:
            return jsonify({"success": False, "message": "Invalid phone number"}), 400

        # CONVERT TO INT64
        number = int(number)

        collection = db["teamAssign"]

        # prevent duplicate
        existing = collection.find_one({"Employee number": number})
        if existing:
            return jsonify({"success": False, "message": "Employee already exists"}), 400

        # GENERATE PASSWORD
        clean_name = name.lower().replace(" ", "")
        rand_digits = random.randint(100, 9999)  # 3-4 digits
        password = f"{clean_name}@{rand_digits}"

        new_member = {
            "Employee name": name,
            "Employee number": number,
            "password": password,
            "roll": role,  # as requested (roll, not role)
            "Leads": [],
            "Active": True
        }

        collection.insert_one(new_member)

        # SEND TO N8N WEBHOOK
        try:
            requests.post(
                "https://n8n.phishnix.site/webhook/recevingdataofteammember",
                json={
                    "name": name,
                    "number": number,
                    "password": password,
                    "login_url": "https://crm.nishahomes.com/",
                    "message": f"Welcome {name}, your account has been created"
                },
                timeout=5
            )
        except Exception as webhook_error:
            print("Webhook failed:", webhook_error)  # don't break main flow

        return jsonify({
            "success": True,
            "message": "Team member added successfully"
        })

    except Exception as e:
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/remove-team-assign/<number>", methods=["DELETE"])
def remove_team_member(number):
    try:
        if session.get("role") != "admin":
            return jsonify({"success": False, "message": "Admin only"}), 403

        collection = db["teamAssign"]

        number = str(number).strip()
        number = number.replace("+", "")
        number = "".join(filter(str.isdigit, number))

        if not number:
            return jsonify({"success": False, "message": "Invalid number"}), 400

        number = int(number)

        # don't let an admin delete themselves by accident
        if number == session.get("employee_number"):
            return jsonify({"success": False, "message": "You cannot remove your own account"}), 400

        result = collection.delete_one({"Employee number": number})

        if result.deleted_count == 0:
            return jsonify({"success": False, "message": "Member not found"}), 404

        # The user is now gone from teamAssign -> restrict_partner_access() logs
        # them out on their very next request (page click / API call / session-ping).

        # ---- best-effort cleanup (never breaks the response) ----
        try:
            round_robin_collection.update_one({"_id": "config"}, {"$pull": {"employees": number}})
            wh = team_webhooks_collection.find_one({"employeeNumber": number})
            if wh:
                if wh.get("instanceId"):
                    wb_dev("DELETE", f"/instances/{wh['instanceId']}")
                team_webhook_messages_collection.delete_many({"token": wh.get("token")})
                team_webhooks_collection.delete_one({"_id": wh["_id"]})
        except Exception as cleanup_err:
            print(f"[remove-team] cleanup warning: {cleanup_err}")

        return jsonify({"success": True, "message": "Team member removed and logged out"})

    except Exception as e:
        return jsonify({"success": False, "message": str(e)}), 500



@app.route("/api/reset-team-password/<number>", methods=["POST"])
def reset_team_password(number):
    """
    Regenerates a plaintext password for an existing team member
    (covers older records created before/without a password field,
    or whenever an admin wants to issue a fresh one).
    """
    try:
        if session.get("role") != "admin":
            return jsonify({"success": False, "message": "Admin only"}), 403

        number = str(number).strip()
        number = number.replace("+", "")
        number = "".join(filter(str.isdigit, number))
        if not number:
            return jsonify({"success": False, "message": "Invalid number"}), 400
        number = int(number)

        collection = db["teamAssign"]
        member = collection.find_one({"Employee number": number})
        if not member:
            return jsonify({"success": False, "message": "Team member not found"}), 404

        name = member.get("Employee name", "user")
        clean_name = name.lower().replace(" ", "")
        rand_digits = random.randint(100, 9999)
        new_password = f"{clean_name}@{rand_digits}"

        collection.update_one(
            {"_id": member["_id"]},
            {"$set": {"password": new_password}}
        )

        # Notify via the same webhook used on creation (best-effort, won't break the response)
        try:
            requests.post(
                "https://n8n.phishnix.site/webhook/recevingdataofteammember",
                json={
                    "name": name,
                    "number": number,
                    "password": new_password,
                    "login_url": "https://api.phishnix.site",
                    "message": f"Hi {name}, your password has been reset"
                },
                timeout=5
            )
        except Exception as webhook_error:
            print("Webhook failed:", webhook_error)

        return jsonify({
            "success": True,
            "message": "Password reset successfully",
            "password": new_password
        }), 200

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500

#post apis



def normalize_number(number):
    if not number:
        return ""

    number = str(number).strip()
    number = number.replace("+", "")
    number = number.replace("@s.whatsapp.net", "")
    number = number.replace("@c.us", "")
    number = "".join(filter(str.isdigit, number))

    return number


def normalize_phone_91(raw):
    """
    Normalizes ANY phone representation into a clean bare digit-only
    '91XXXXXXXXXX' string — no '+', no spaces, no leading zeros, and
    always exactly ONE '91' country-code prefix.

    This is stricter than normalize_number() alone, which just strips
    non-digit characters and leaves the '91' prefixing to a naive
    startswith() check at each call site — that's what was letting
    malformed numbers (leading zeros, missing prefix, accidental double
    prefix) slip into DAI/endData with the wrong shape.
    """
    digits = re.sub(r"\D", "", str(raw or ""))
    digits = digits.lstrip("0")  # drop stray leading zeros e.g. "0919876543210"

    if not digits:
        return ""

    # Bare 10-digit Indian mobile number -> add the prefix
    if len(digits) == 10:
        return "91" + digits

    # Already exactly "91" + 10 digits -> good as-is
    if len(digits) == 12 and digits.startswith("91"):
        return digits

    # Accidental double prefix e.g. "9191XXXXXXXXXX" -> collapse to one
    if len(digits) == 14 and digits.startswith("9191"):
        return digits[2:]

    # Anything longer than 12 that still starts with 91 -> keep the last
    # 12 digits (guards against extra junk prefixed by upstream sources)
    if len(digits) > 12 and digits.startswith("91"):
        return digits[-12:]

    # Fallback: doesn't cleanly fit the 10/12-digit shape — prefix as-is
    # rather than silently dropping the number.
    if not digits.startswith("91"):
        return "91" + digits

    return digits


@app.route("/api/assign-lead", methods=["POST"])
def assign_lead():
    try:
        data = request.json or {}

        collection_name = str(data.get("collection") or "").strip()
        lead_id = str(data.get("leadId") or "").strip()            # Mongo _id of the lead doc
        assign_to_number = data.get("assignToNumber")  # employee number, NOT name

        if not collection_name or not lead_id or not assign_to_number:
            return jsonify({"success": False, "message": "Missing fields"}), 400

        if collection_name not in ("Leads", "RentalLeads", "sellingLeads", "agentLeads"):
            return jsonify({"success": False, "message": f"Invalid collection: {collection_name}"}), 400

        try:
            assign_to_number = int(str(assign_to_number).strip())
        except ValueError:
            return jsonify({"success": False, "message": "Invalid employee number"}), 400

        try:
            obj_id = ObjectId(lead_id)
        except Exception:
            return jsonify({"success": False, "message": "Invalid lead id"}), 400

        employee = db["teamAssign"].find_one({"Employee number": assign_to_number})
        if not employee:
            return jsonify({"success": False, "message": "Employee not found"}), 404

        assigner_name = session.get("employee_name") or "Unknown"
        assigner_number = session.get("employee_number")

        history_entry = {
            "by": assigner_name,
            "byNumber": assigner_number,
            "to": employee.get("Employee name"),
            "toNumber": assign_to_number,
            "at": datetime.utcnow()
        }

        result = db[collection_name].update_one(
            {"_id": obj_id},
            {
                "$set": {
                    "AssignTo": employee.get("Employee name"),
                    "AssignToNumber": assign_to_number,
                    "AssignedBy": assigner_name,
                    "AssignedByNumber": assigner_number,
                    "AssignedAt": datetime.utcnow()
                },
                "$push": {"AssignmentHistory": history_entry}
            }
        )

        if result.matched_count == 0:
            return jsonify({"success": False, "message": "Lead not found"}), 404

        track_user_action("LEAD_ASSIGN", "Nisha Homes CRM",
                          detail=f"Assigned to {employee.get('Employee name')}",
                          lead_id=lead_id, status="assigned")

        # NEW: notify the employee via WhatsApp (Wirebase) that a lead landed on them
        lead_doc_for_notify = db[collection_name].find_one({"_id": obj_id}, {"Lead Name": 1, "Name": 1, "Phone Number": 1})
        notify_employee_lead_assigned(
            assign_to_number,
            (lead_doc_for_notify or {}).get("Lead Name") or (lead_doc_for_notify or {}).get("Name"),
            (lead_doc_for_notify or {}).get("Phone Number"),
            assigned_by=assigner_name
        )

        return jsonify({"success": True})

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500

# CHANGED: every user (admin or emp) now only sees leads assigned to the
# employee number they are CURRENTLY logged in as — even admin-to-admin
# assignments stay private to the assignee. Previously any admin saw
# every admin's assigned leads.
@app.route('/api/assigned-leads')
def assigned_leads():
    if not session.get("user_id"):
        return jsonify({"success": False, "message": "Not authenticated"}), 401

    employee_number = session.get("employee_number")  # stored as int at login time

    collection_type_map = {
        "Leads": "buying",
        "RentalLeads": "rental",
        "sellingLeads": "selling",
        "agentLeads": "agent",
    }

    if not employee_number:
        return jsonify({"success": False, "message": "No employee number in session"}), 400

    query = {
        "AssignTo": {"$exists": True, "$nin": [None, ""]},
        "AssignToNumber": employee_number
    }

    # Cap per-collection to keep this fast/light with ~8k+ assigned docs.
    PER_COLLECTION_LIMIT = 500

    all_docs = []
    try:
        for collection_name, lead_type in collection_type_map.items():
            docs = (
                db[collection_name]
                .find(query, LEAD_LIST_EXCLUDE)
                .sort("AssignedAt", -1)
                .limit(PER_COLLECTION_LIMIT)
            )
            for d in docs:
                d = serialize_doc(d)
                d["_leadType"] = lead_type
                d["_collection"] = collection_name
                all_docs.append(d)
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500

    def sort_key(doc):
        return doc.get("AssignedAt") or ""

    all_docs.sort(key=sort_key, reverse=True)
    _attach_end_data(all_docs)

    return jsonify({"success": True, "data": all_docs})



@app.route("/api/get-lead-by-id", methods=["POST"])
def get_lead_by_id():
    try:
        data = request.json or {}
        collection_name = data.get("collection")
        lead_id = data.get("id")

        if not collection_name or not lead_id:
            return jsonify({"error": "collection and id are required"}), 400

        lead = db[collection_name].find_one({"_id": ObjectId(lead_id)})
        if not lead:
            return jsonify({"error": "Lead not found"}), 404

        return jsonify({"success": True, "data": serialize_doc(lead)})

    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/update-lead-by-id", methods=["POST"])
def update_lead_by_id():
    try:
        data = request.json or {}
        collection_name = data.get("collection")
        lead_id = data.get("id")
        set_fields = data.get("set", {})

        if not collection_name or not lead_id:
            return jsonify({"error": "collection and id are required"}), 400
        if not set_fields:
            return jsonify({"error": "No fields to update"}), 400

        set_fields.pop("_id", None)

        result = db[collection_name].update_one(
            {"_id": ObjectId(lead_id)},
            {"$set": set_fields}
        )

        if result.matched_count == 0:
            return jsonify({"error": "Lead not found"}), 404

        updated = db[collection_name].find_one({"_id": ObjectId(lead_id)})
        track_user_action("LEAD_UPDATE", "Nisha Homes CRM",
                          detail="Edited: " + ", ".join(set_fields.keys()),
                          customer_name=(updated or {}).get("Lead Name") or (updated or {}).get("Name"),
                          mobile=(updated or {}).get("Phone Number"),
                          lead_id=str(lead_id), status="updated")
        return jsonify({"success": True, "data": serialize_doc(updated)})

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500

@app.route("/api/bulk-assign-leads", methods=["POST"])
def bulk_assign_leads():
    try:
        data = request.json or {}

        collection_name = str(data.get("collection") or "").strip()
        lead_ids = [str(i).strip() for i in (data.get("leadIds") or []) if str(i).strip()]
        assign_to_number = data.get("assignToNumber")

        if not collection_name or not lead_ids or not assign_to_number:
            return jsonify({"success": False, "message": "Missing fields"}), 400

        if collection_name not in ("Leads", "RentalLeads", "sellingLeads", "agentLeads"):
            return jsonify({"success": False, "message": f"Invalid collection: {collection_name}"}), 400

        try:
            assign_to_number = int(str(assign_to_number).strip())
        except ValueError:
            return jsonify({"success": False, "message": "Invalid employee number"}), 400

        employee = db["teamAssign"].find_one({"Employee number": assign_to_number})
        if not employee:
            return jsonify({"success": False, "message": "Employee not found"}), 404

        try:
            obj_ids = [ObjectId(i) for i in lead_ids]
        except Exception:
            return jsonify({"success": False, "message": "Invalid lead id in list"}), 400

        assigner_name = session.get("employee_name") or "Unknown"
        assigner_number = session.get("employee_number")

        history_entry = {
            "by": assigner_name,
            "byNumber": assigner_number,
            "to": employee.get("Employee name"),
            "toNumber": assign_to_number,
            "at": datetime.utcnow()
        }

        result = db[collection_name].update_many(
            {"_id": {"$in": obj_ids}},
            {
                "$set": {
                    "AssignTo": employee.get("Employee name"),
                    "AssignToNumber": assign_to_number,
                    "AssignedBy": assigner_name,
                    "AssignedByNumber": assigner_number,
                    "AssignedAt": datetime.utcnow()
                },
                "$push": {"AssignmentHistory": history_entry}
            }
        )

        track_user_action("LEAD_ASSIGN", "Nisha Homes CRM",
                          detail=f"Bulk assigned {result.modified_count} lead(s) to {employee.get('Employee name')}",
                          status="assigned")

        # NEW: single WhatsApp ping summarizing the bulk assignment
        notify_employee_lead_assigned(
            assign_to_number,
            f"{result.modified_count} lead(s)",
            "",
            assigned_by=assigner_name
        )

        return jsonify({"success": True, "assignedCount": result.modified_count})

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


#reassign function


@app.route("/api/reassign-lead", methods=["POST"])
def reassign_lead():
    try:
        data = request.json

        phone = data.get("phone")
        new_employee_number = data.get("newEmployeeNumber")
        collection_name = data.get("collection")

        # Validate input
        if not phone or not new_employee_number or not collection_name:
            return jsonify({"error": "Missing required fields"}), 400

        phone = phone.replace("+", "").strip()
        formatted_phone = f"+{phone}"

        team_collection = db["teamAssign"]
        lead_collection = db[collection_name]

        # ESCAPE REGEX PROPERLY
        safe_phone_regex = re.escape(formatted_phone)

        # 1. Find current employee safely
        current_employee = team_collection.find_one({
            "Leads": {"$regex": safe_phone_regex}
        })

        if not current_employee:
            return jsonify({"error": "Lead not found in any employee"}), 404

        # 2. Remove lead from old employee
        old_leads_string = current_employee.get("Leads", "{}")

        old_list = old_leads_string.strip("{}").split(",")
        old_list = [l.strip() for l in old_list if l.strip()]

        updated_old_list = [l for l in old_list if l != formatted_phone]

        new_old_string = "{" + ", ".join(updated_old_list) + "}"

        team_collection.update_one(
            {"_id": current_employee["_id"]},
            {"$set": {"Leads": new_old_string}}
        )

        # 3. Add lead to new employee
        new_employee = team_collection.find_one({
            "Employee number": int(new_employee_number)
        })

        if not new_employee:
            return jsonify({"error": "New employee not found"}), 404

        new_leads_string = new_employee.get("Leads", "{}")

        new_list = new_leads_string.strip("{}").split(",")
        new_list = [l.strip() for l in new_list if l.strip()]

        if formatted_phone not in new_list:
            new_list.append(formatted_phone)

        updated_new_string = "{" + ", ".join(new_list) + "}"

        team_collection.update_one(
            {"_id": new_employee["_id"]},
            {"$set": {"Leads": updated_new_string}}
        )

        # 4. Update AssignTo in Lead document safely
        lead_doc = lead_collection.find_one({"Phone Number": phone})

        if not lead_doc:
            return jsonify({"error": "Lead not found in lead collection"}), 404

        current_assign = lead_doc.get("AssignTo")

        new_employee_name = new_employee["Employee name"]

        if not current_assign:
            updated_assign = new_employee_name
        else:
            current_assign = str(current_assign)
            names = [n.strip() for n in current_assign.split(",") if n.strip()]

            if new_employee_name not in names:
                names.append(new_employee_name)

            updated_assign = ", ".join(names)

        lead_collection.update_one(
            {"_id": lead_doc["_id"]},
            {"$set": {"AssignTo": updated_assign}}
        )

        return jsonify({"success": True})

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


@app.route("/api/call-attempt", methods=["POST"])
def call_attempt():
    """
    Fires whenever ANY 'Call' button is clicked, from ANY page (All Leads,
    Assigned Leads, Followups, Hot/Warm/Cold, etc). Increments Total Calls,
    pushes a {At, By} entry into CallHistory (array, so every call attempt
    is kept, not just the latest), and also writes a lightweight row into
    callLogs so the dashboard's "Team Activity - Calls Today" picks it up
    automatically (that widget already aggregates callLogs by DateOnly).
    """
    try:
        data = request.json or {}
        number = data.get("number")

        if not number:
            return jsonify({"error": "Number is required"}), 400

        # Clean number
        number = str(number).replace("+", "").strip()

        employee_name = session.get("employee_name") or data.get("employee") or "Unknown"
        now = datetime.utcnow()
        formatted_dt = format_ist(now)
        today_str = now.strftime("%Y-%m-%d")

        end_collection = db["endData"]

        end_collection.update_one(
            {"Number": number},
            {
                "$inc": {"Call_attempt": 1},
                "$setOnInsert": {"Number": number},
                "$push": {
                    "CallHistory": {
                        "$each": [{
                            "At": now,
                            "AtFormatted": formatted_dt,
                            "By": employee_name
                        }],
                        "$slice": -100
                    }
                }
            },
            upsert=True
        )

        # Also record it in callLogs so Team Activity / Total Calls count it
        call_logs_collection.insert_one({
            "Number": number,
            "Name": data.get("name", ""),
            "LeadType": data.get("leadType", ""),
            "CallAttemptOnly": True,
            "CallDateTimeFormatted": formatted_dt,
            "CalledBy": employee_name,
            "CalledByNumber": session.get("employee_number"),
            "CreatedAt": now,
            "DateOnly": today_str
        })

        # NEW: Activity Tracker — bare "Call" button press, no outcome yet
        log_activity(
            activity_type="CALLING",
            source_platform="Calling System",
            caller_number=session.get("employee_number"),
            caller_name=employee_name,
            mobile=number,
            customer_name=data.get("name", ""),
            start_time=now,
            status="attempted"
        )

        updated_doc = end_collection.find_one({"Number": number})

        return jsonify({
            "success": True,
            "Number": number,
            "Call_attempt": updated_doc.get("Call_attempt", 1),
            "CalledBy": employee_name,
            "CallDateTime": formatted_dt
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


#adding call logs

call_logs_collection = db["callLogs"]

# ============================================================
# CALL LOG - replaces the n8n webhook, writes straight to Mongo
# ============================================================

COLLECTION_MAP = {
    "buying": "Leads",
    "rental": "RentalLeads",
    "selling": "sellingLeads",
    "agent": "agentLeads",
    "owner": "OwnerLeads",
    "other": "Leads"
}


@app.route("/api/call-log", methods=["POST"])
def add_call_log():
    try:
        data = request.json
        if not data:
            return jsonify({"error": "No JSON body provided"}), 400

        phone = data.get("phone")
        if not phone:
            return jsonify({"error": "Phone is required"}), 400

        number = normalize_number(phone)
        if not number:
            return jsonify({"error": "Invalid phone number"}), 400

        if not number.startswith("91"):
            number = "91" + number

        employee_name = session.get("employee_name") or data.get("employee") or "Unknown"

        now = datetime.utcnow()
        today_str = now.strftime("%Y-%m-%d")
        formatted_dt = format_ist(now)

        end_collection = db["endData"]

        # Figure out which call attempt number this is, BEFORE incrementing
        existing_end_doc = end_collection.find_one({"Number": number})
        current_attempt = (existing_end_doc or {}).get("Call_attempt", 0)
        attempt_number = current_attempt + 1

        call_mode = "WhatsApp Call" if data.get("callMode") == "WhatsApp Call" else "Call"

        log_entry = {
            "CallMode": call_mode,
            "Number": number,
            "Name": data.get("name", ""),
            "LeadType": data.get("leadType", ""),
            "CallAttemptNumber": attempt_number,
            "CallDateTimeFormatted": formatted_dt,
            "CallStatus": data.get("callStatus", ""),
            "CustomerResponse": data.get("customerResponse", ""),
            "InterestLevel": data.get("interestLevel", ""),
            "Configuration": data.get("configuration", ""),
            "Objection": data.get("objection", ""),
            "FollowupTimeline": data.get("followupTimeline", ""),
            "NextCallDate": data.get("nextCallDate", ""),
            "CallPriority": data.get("callPriority", ""),
            "Status": data.get("status", "Pending"),
            "CallerRemarks": data.get("callerRemarks", ""),
            "LeadSnapshot": {
                "Location": data.get("location", ""),
                "Property": data.get("property", ""),
                "Budget": data.get("budget", ""),
                "Timeline": data.get("timeline", ""),
                "Note": data.get("note", "")
            },
            "CalledBy": employee_name,
            "CalledByNumber": session.get("employee_number"),
            "CreatedAt": now,
            "DateOnly": today_str
        }

        call_logs_collection.insert_one(log_entry)

        # NEW: Activity Tracker — connected/not-connected derived from the
        # same LOST_CALL_STATUSES set the dashboard's "Lost" KPI already uses.
        call_status_val = data.get("callStatus", "")
        connected_status = "not_connected" if call_status_val in LOST_CALL_STATUSES else "connected"
        log_activity(
            activity_type="CALLING",
            source_platform="Calling System",
            caller_number=session.get("employee_number"),
            caller_name=employee_name,
            mobile=number,
            customer_name=data.get("name", ""),
            start_time=now,
            status=connected_status,
            extra={"callStatus": call_status_val, "interestLevel": data.get("interestLevel", "")}
        )

        lead_type = data.get("leadType")
        collection_name = COLLECTION_MAP.get(lead_type)
        if collection_name:
            lead_doc = db[collection_name].find_one({"Phone Number": {"$in": phone_variants(number)}})
            if lead_doc:
                db["endData"].update_one(
                    {"Number": number},
                    {"$set": {"LeadId": str(lead_doc["_id"])}},
                    upsert=True
                )
                db[collection_name].update_one(
                    {"_id": lead_doc["_id"]},
                    {"$set": {"callBy": session.get("user_id")}}
                )

                # NEW: Owner lead -> first logged call moves status New -> Contacted
                if collection_name == "OwnerLeads":
                    try:
                        db[collection_name].update_one(
                            {"_id": lead_doc["_id"], "Status": {"$in": [None, "", "New"]}},
                            {
                                "$set": {"Status": "Contacted", "updatedAt": now},
                                "$push": {"History": {"$each": [{
                                    "at": now,
                                    "action": "Status: New → Contacted (call log saved)",
                                    "by": employee_name,
                                    "remark": data.get("callerRemarks", "")
                                }], "$slice": -100}}
                            }
                        )
                    except Exception as ow_err:
                        print(f"[owner-leads] auto status failed: {ow_err}")

        update_fields = {
            "Call Status": data.get("callStatus", ""),
            "Customer Response": data.get("customerResponse", ""),
            "Interest Level": data.get("interestLevel", ""),
            "Configuration": data.get("configuration", ""),
            "Objection / Reason": data.get("objection", ""),
            "Next Follow-up Timeline": data.get("followupTimeline", ""),
            "Next Call Date": data.get("nextCallDate", ""),
            "Call Priority": data.get("callPriority", ""),
            "Status": data.get("status", "Pending"),
            "Caller Remarks": data.get("callerRemarks", ""),
            "Location Interested In": data.get("location", ""),
            "Property Type": data.get("property", ""),
            "Budget Range": data.get("budget", ""),
            "Customer Name": data.get("name", ""),
            "lastCallBy": employee_name,
            "lastCallAt": now,
            "lastCallAtFormatted": formatted_dt,
            "lastUpdatedAt": now
        }
        update_fields = {k: v for k, v in update_fields.items() if v not in [None, ""]}

        update_fields["LastLeadType"] = data.get("leadType", "")

        end_collection.update_one(
            {"Number": number},
            {
                "$set": update_fields,
                "$inc": {"Call_attempt": 1},
                "$push": {
                    "RecentLogs": {
                        "$each": [{
                            "CallAttemptNumber": attempt_number,
                            "CallDateTimeFormatted": formatted_dt,
                            "CallStatus": data.get("callStatus", ""),
                            "CustomerResponse": data.get("customerResponse", ""),
                            "CalledBy": employee_name,
                            "At": now,
                            "Remarks": data.get("callerRemarks", "")
                        }],
                        "$slice": -10
                    }
                }
            },
            upsert=True
        )

        # NEW: AI intent classification (Hot / Warm / Cold) using MISTRAL_API_KEY2
        intent_result = classify_lead_intent(
            {
                "name": data.get("name", ""),
                "location": data.get("location", ""),
                "property": data.get("property", ""),
                "budget": data.get("budget", ""),
                "timeline": data.get("timeline", ""),
                "note": data.get("note", "")
            },
            data
        )
        if intent_result:
            end_collection.update_one(
                {"Number": number},
                {"$set": {
                    "AI Intent": intent_result["intent"],
                    "AI Intent Reason": intent_result.get("reason", ""),
                    "AI Intent At": now
                }}
            )

        schedule_ai_score_by_phone(number)   # NEW: re-score this lead (remarks + requirements)

        updated_doc = end_collection.find_one({"Number": number})

        return jsonify({
            "success": True,
            "message": "Call log saved",
            "attempt_number": attempt_number,
            "call_datetime": formatted_dt,
            "data": serialize_doc(updated_doc) if updated_doc else None
        }), 200

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


@app.route("/api/call-logs/<phone>", methods=["GET"])
def get_call_logs(phone):
    try:
        number = normalize_number(phone)
        if not number.startswith("91"):
            number = "91" + number

        logs = list(call_logs_collection.find({"Number": number}).sort("CreatedAt", -1))
        for l in logs:
            l["_id"] = str(l["_id"])
            if isinstance(l.get("CreatedAt"), datetime):
                l["CreatedAt"] = l["CreatedAt"].isoformat()

        return jsonify({"success": True, "count": len(logs), "logs": logs}), 200
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/dashboard-stats", methods=["GET"])
def dashboard_stats():
    try:
        def _compute():
            end_collection = db["endData"]
            today_str = datetime.utcnow().strftime("%Y-%m-%d")

            total = end_collection.estimated_document_count()
            followup_count = end_collection.count_documents(
                {"Next Follow-up Timeline": {"$regex": r"\S"}})
            done_count = end_collection.count_documents(
                {"Status": {"$regex": r"^\s*done\s*$", "$options": "i"}})
            pending_count = max(0, total - done_count)

            by_employee, calls_today_total = {}, 0
            for r in call_logs_collection.aggregate([
                {"$match": {"DateOnly": today_str}},
                {"$group": {"_id": "$CalledBy", "c": {"$sum": 1}}}
            ]):
                name = r["_id"] or "Unknown"
                by_employee[name] = by_employee.get(name, 0) + r["c"]
                calls_today_total += r["c"]

            return {
                "success": True,
                "followup_count": followup_count,
                "pending_count": pending_count,
                "done_count": done_count,
                "calls_today_total": calls_today_total,
                "calls_today_by_employee": by_employee
            }

        return jsonify(cached_swr("dashboard_stats_basic", 15, _compute)), 200

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


# =============================
# NEW: FOLLOW-UPS DUE TODAY / THIS WEEK (for admin dashboard widget)
# Scans every lead across all 4 collections, looks up its endData
# doc for "Next Call Date", and buckets it into today / this week.
# Visible to admin & emp; shows follow-ups set by ANY employee/admin.
# =============================
def get_followup_period_range(period):
    """Returns (start_date, end_date) as date objects for filtering
    follow-ups by their Next Call Date (both bounds inclusive).
    (None, None) means no restriction — "lifetime" = every follow-up
    that has a Next Call Date, whenever it falls."""
    today = datetime.utcnow().date()

    if period == "today":
        return today, today

    if period == "this_week":
        start = today - timedelta(days=today.weekday())  # Monday
        return start, start + timedelta(days=6)           # Sunday

    if period == "this_month":
        start = today.replace(day=1)
        end = today.replace(day=calendar.monthrange(today.year, today.month)[1])
        return start, end

    if period == "last_month":
        first_of_this_month = today.replace(day=1)
        last_month_end = first_of_this_month - timedelta(days=1)
        return last_month_end.replace(day=1), last_month_end

    if period == "last_3_months":
        month = today.month - 2
        year = today.year
        while month <= 0:
            month += 12
            year -= 1
        start = datetime(year, month, 1).date()
        end = today.replace(day=calendar.monthrange(today.year, today.month)[1])
        return start, end

    return None, None  # "lifetime"



# =====================================================================
# PERF: shared dashboard helpers (parallel scans, trimmed endData fetch)
# =====================================================================
from concurrent.futures import ThreadPoolExecutor

DASH_END_PROJECTION = {
    "_id": 0, "Number": 1, "Status": 1, "Next Follow-up Timeline": 1, "Call Status": 1,
    "Customer Response": 1, "Interest Level": 1, "Customer Name": 1,
    "Location Interested In": 1, "Property Type": 1, "Budget Range": 1,
    "Caller Remarks": 1, "Next Call Date": 1, "Call_attempt": 1, "LeadId": 1,
    "WarmedByAI": 1, "lastUpdatedAt": 1,
}
DASH_OVERVIEW_PERIODS = ("today", "this_month", "last_month", "last_3_months", "lifetime")
DASH_FOLLOWUP_PERIODS = ("today", "this_week", "this_month", "last_month", "last_3_months", "lifetime")


def _parallel_lead_scan(query, proj, coll_map):
    """Scans all 4 lead collections at the same time (pymongo is thread-safe)."""
    def _one(item):
        lead_type, coll_name = item
        return lead_type, list(db[coll_name].find(query, proj))
    with ThreadPoolExecutor(max_workers=4) as pool:
        return list(pool.map(_one, coll_map.items()))


def _end_data_map(phones, extra_query=None, chunk_size=1500):
    """endData docs for many phone numbers: chunked $in queries run in parallel,
    only the fields the dashboard needs are fetched."""
    phones = list(phones)
    out = {}
    if not phones:
        return out
    chunks = [phones[i:i + chunk_size] for i in range(0, len(phones), chunk_size)]

    def _one(chunk):
        q = {"Number": {"$in": chunk}}
        if extra_query:
            q.update(extra_query)
        return list(db["endData"].find(q, DASH_END_PROJECTION))

    with ThreadPoolExecutor(max_workers=min(4, len(chunks))) as pool:
        for rows in pool.map(_one, chunks):
            for ed in rows:
                out[ed.get("Number")] = ed
    return out


def _compute_dashboard_followups(period):
    range_start, range_end = get_followup_period_range(period)
    now = datetime.utcnow()
    collections = {"buying": "Leads", "rental": "RentalLeads",
                   "selling": "sellingLeads", "agent": "agentLeads"}

    def parse_followup_date(s):
        if not s:
            return None
        s = str(s).strip()
        for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y"):
            try:
                return datetime.strptime(s, fmt).date()
            except ValueError:
                continue
        return None

    def _clean(v, default="-"):
        if v is None or v == "":
            return default
        if isinstance(v, float) and math.isnan(v):
            return default
        return v

    fu_proj = {"Date": 1, "DateObj": 1, "Phone Number": 1, "LeadType": 1, "Lead Name": 1,
               "Name": 1, "AssignTo": 1, "Location Interested In": 1, "Property Location": 1,
               "Property Type": 1, "Budget Range": 1, "Expected Price": 1, "WarmedByAI": 1}
    fu_query = {"$or": [{"DateObj": {"$gte": JULY_2026_START}}, {"DateObj": {"$exists": False}}]}

    candidate_leads, phones_needed = [], set()
    for lead_type, leads in _parallel_lead_scan(fu_query, fu_proj, collections):
        for lead in leads:
            lead_date = parse_lead_date(lead.get("Date"))
            if not lead_date or lead_date < JULY_2026_START or lead_date > now:
                continue
            phone = normalize_number(lead.get("Phone Number", ""))
            if not phone:
                continue
            if not phone.startswith("91"):
                phone = "91" + phone
            candidate_leads.append((lead, lead_type, phone))
            phones_needed.add(phone)

    # only endData rows that actually HAVE a follow-up date are fetched
    end_data_map = _end_data_map(phones_needed, {"Next Call Date": {"$nin": [None, ""]}})

    followups_list = []
    for lead, lead_type, phone in candidate_leads:
        ed = end_data_map.get(phone)
        if not ed:
            continue
        ed_created = ed.get("lastUpdatedAt")
        if isinstance(ed_created, datetime) and (ed_created < JULY_2026_START or ed_created > now):
            continue
        fdate = parse_followup_date(ed.get("Next Call Date"))
        if not fdate:
            continue
        if range_start is not None and not (range_start <= fdate <= range_end):
            continue

        followups_list.append({
            "id": str(lead["_id"]),
            "collection": collections[lead_type],
            "warmedByAI": bool(lead.get("WarmedByAI")),
            "leadType": _normalize_lead_type_field(lead.get("LeadType")),
            "name": _clean(lead.get("Lead Name") or lead.get("Name"), "Unknown"),
            "phone": phone,
            "assignedTo": _clean(lead.get("AssignTo"), "Unassigned"),
            "nextCallDate": _clean(ed.get("Next Call Date")),
            "nextFollowupTimeline": _clean(ed.get("Next Follow-up Timeline")),
            "callStatus": _clean(ed.get("Call Status")),
            "location": _clean(lead.get("Location Interested In") or lead.get("Property Location")),
            "propertyType": _clean(lead.get("Property Type") or ed.get("Property Type")),
            "budget": _clean(lead.get("Budget Range") or lead.get("Expected Price")),
            "customerResponse": _clean(ed.get("Customer Response")),
            "interestLevel": _clean(ed.get("Interest Level")),
            "callerRemarks": _clean(ed.get("Caller Remarks")),
            "callAttempts": ed.get("Call_attempt") if isinstance(ed.get("Call_attempt"), int) else 0,
        })

    payload = {"success": True, "period": period,
               "count": len(followups_list), "followups": followups_list}
    return json.dumps(payload, default=str).encode("utf-8")


@app.route("/api/dashboard-followups", methods=["GET"])
def dashboard_followups():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403

    period = request.args.get("period", "today")
    if period not in DASH_FOLLOWUP_PERIODS:
        period = "today"
    ck = f"dash_followups:{period}"
    if request.args.get("fresh") == "1":
        invalidate_cache(ck)
    try:
        body = cached_swr(ck, 45, lambda: _compute_dashboard_followups(period), max_stale_seconds=1800)
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500
    return Response(body, mimetype="application/json")


@app.route("/api/dashboard-intent-leads", methods=["GET"])
def dashboard_intent_leads():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403

    def map_interest_to_bucket(level):
        lvl = (level or "").strip().lower()
        if lvl in ("very high", "high"):
            return "Hot"
        if lvl == "medium":
            return "Warm"
        if lvl == "cold":
            return "Cold"
        return None

    end_collection = db["endData"]
    docs = list(end_collection.find({
        "Interest Level": {"$in": ["Very High", "High", "Medium", "Cold"]}
    }))

    def _clean(v, default="-"):
        if v is None or v == "":
            return default
        if isinstance(v, float) and math.isnan(v):
            return default
        return v

    buckets = {"Hot": [], "Warm": [], "Cold": []}
    for d in docs:
        bucket = map_interest_to_bucket(d.get("Interest Level"))
        if bucket not in buckets:
            continue
        buckets[bucket].append({
            "number": d.get("Number", ""),
            "name": _clean(d.get("Customer Name"), "Unknown"),
            "location": _clean(d.get("Location Interested In")),
            "propertyType": _clean(d.get("Property Type")),
            "budget": _clean(d.get("Budget Range")),
            "callStatus": _clean(d.get("Call Status")),
            "customerResponse": _clean(d.get("Customer Response")),
            "interestLevel": _clean(d.get("Interest Level")),
            "callerRemarks": _clean(d.get("Caller Remarks")),
            "nextFollowupTimeline": _clean(d.get("Next Follow-up Timeline")),
            "nextCallDate": _clean(d.get("Next Call Date")),
            "callAttempts": d.get("Call_attempt") if isinstance(d.get("Call_attempt"), int) else 0,
            "leadId": d.get("LeadId", ""),
            "type": d.get("LastLeadType", "buying") or "buying",
        })

    return jsonify({
        "success": True,
        "hotCount": len(buckets["Hot"]),
        "warmCount": len(buckets["Warm"]),
        "coldCount": len(buckets["Cold"]),
        "hotLeads": buckets["Hot"],
        "warmLeads": buckets["Warm"],
        "coldLeads": buckets["Cold"]
    }), 200


# =============================
# DASHBOARD OVERVIEW — single period-aware endpoint that powers every
# widget on the Dashboard page: KPI totals, Pipeline Health, Follow-ups,
# Team Activity, Lead Intent (AI), Trends and Breakdown.
#
# period = "today" | "this_month" | "last_month" | "last_3_months" | "lifetime"
#
# Filtering is based on each lead's "Created At" field. For "lifetime",
# every lead is included — even ones with no "Created At" at all (as
# requested). For any other period, leads without a parseable "Created At"
# are excluded (there's no reliable way to place them in a specific window).
# =============================
def _compute_dashboard_overview(period):
    start, end = get_dashboard_period_range(period)
    now = datetime.utcnow()
    fmt = "%Y-%m-%d %H:%M:%S"
    collections = {"buying": "Leads", "rental": "RentalLeads",
                   "selling": "sellingLeads", "agent": "agentLeads"}

    totals = {"buying": 0, "rental": 0, "selling": 0, "agent": 0, "other": 0}
    trend_counts, location_counts, qualifying_phones = {}, {}, {}

    proj = {"Created At": 1, "LeadType": 1, "Location Interested In": 1,
            "Property Location": 1, "Operating City": 1, "Phone Number": 1}
    query = {}
    if start is not None:
        query = {"Created At": {"$gte": start.strftime(fmt), "$lte": end.strftime(fmt)}}

    for _lt, leads in _parallel_lead_scan(query, proj, collections):
        for lead in leads:
            created_dt = parse_created_at_str(lead.get("Created At"))
            if start is not None and (not created_dt or created_dt < start or created_dt > end):
                continue

            actual_type = _normalize_lead_type_field(lead.get("LeadType"))
            totals[actual_type] = totals.get(actual_type, 0) + 1

            if created_dt:
                d_str = created_dt.strftime("%Y-%m-%d")
                trend_counts[d_str] = trend_counts.get(d_str, 0) + 1

            loc = (lead.get("Location Interested In") or lead.get("Property Location")
                   or lead.get("Operating City") or "").strip()
            if loc:
                location_counts[loc] = location_counts.get(loc, 0) + 1

            phone = normalize_number(lead.get("Phone Number", ""))
            if phone:
                if not phone.startswith("91"):
                    phone = "91" + phone
                qualifying_phones[phone] = actual_type

    total_leads = sum(totals.values())

    followup_count = pending_count = done_count = lost_count = 0
    status_counts = {}
    intent_buckets = {"Hot": [], "Warm": [], "Cold": []}
    today_list, week_list = [], []

    def map_interest_to_bucket(level):
        lvl = (level or "").strip().lower()
        if lvl in ("very high", "high"):
            return "Hot"
        if lvl == "medium":
            return "Warm"
        if lvl == "cold":
            return "Cold"
        return None

    def _clean(v, default="-"):
        if v is None or v == "":
            return default
        if isinstance(v, float) and math.isnan(v):
            return default
        return v

    def parse_followup_date(s):
        if not s:
            return None
        s = str(s).strip()
        for fmt_ in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y"):
            try:
                return datetime.strptime(s, fmt_).date()
            except ValueError:
                continue
        return None

    today = now.date()
    week_start = today - timedelta(days=today.weekday())
    week_end = week_start + timedelta(days=6)

    for number, ed in _end_data_map(qualifying_phones.keys()).items():
        lead_type = qualifying_phones.get(number, "buying")

        status_val = (ed.get("Status") or "").strip().lower()
        if (ed.get("Next Follow-up Timeline") or "").strip():
            followup_count += 1
        if status_val == "done":
            done_count += 1
        else:
            pending_count += 1

        call_status = ed.get("Call Status") or "No Log"
        status_counts[call_status] = status_counts.get(call_status, 0) + 1

        if _is_lost_lead(ed):
            lost_count += 1

        bucket = map_interest_to_bucket(ed.get("Interest Level"))
        if bucket:
            intent_buckets[bucket].append({
                "number": number, "name": _clean(ed.get("Customer Name"), "Unknown"),
                "location": _clean(ed.get("Location Interested In")),
                "propertyType": _clean(ed.get("Property Type")),
                "budget": _clean(ed.get("Budget Range")),
                "callStatus": _clean(ed.get("Call Status")),
                "customerResponse": _clean(ed.get("Customer Response")),
                "interestLevel": _clean(ed.get("Interest Level")),
                "callerRemarks": _clean(ed.get("Caller Remarks")),
                "nextFollowupTimeline": _clean(ed.get("Next Follow-up Timeline")),
                "nextCallDate": _clean(ed.get("Next Call Date")),
                "callAttempts": ed.get("Call_attempt") if isinstance(ed.get("Call_attempt"), int) else 0,
                "leadId": ed.get("LeadId", ""),
                "type": lead_type,
                "warmedByAI": bool(ed.get("WarmedByAI")),
            })

        fdate = parse_followup_date(ed.get("Next Call Date"))
        if fdate and fdate >= today:
            entry = {
                "leadType": lead_type,
                "name": _clean(ed.get("Customer Name"), "Unknown"),
                "phone": number, "assignedTo": "-",
                "nextCallDate": _clean(ed.get("Next Call Date")),
                "nextFollowupTimeline": _clean(ed.get("Next Follow-up Timeline")),
                "callStatus": _clean(ed.get("Call Status")),
                "location": _clean(ed.get("Location Interested In")),
                "propertyType": _clean(ed.get("Property Type")),
                "budget": _clean(ed.get("Budget Range")),
                "customerResponse": _clean(ed.get("Customer Response")),
                "interestLevel": _clean(ed.get("Interest Level")),
                "callerRemarks": _clean(ed.get("Caller Remarks")),
                "callAttempts": ed.get("Call_attempt") if isinstance(ed.get("Call_attempt"), int) else 0,
            }
            if fdate == today:
                today_list.append(entry)
            elif week_start <= fdate <= week_end:
                week_list.append(entry)

    call_query = {}
    if start is not None:
        call_query["CreatedAt"] = {"$gte": start, "$lte": end}
    by_employee, calls_period_total = {}, 0
    for r in call_logs_collection.aggregate([
        {"$match": call_query},
        {"$group": {"_id": "$CalledBy", "c": {"$sum": 1}}}
    ]):
        name = r["_id"] or "Unknown"
        by_employee[name] = by_employee.get(name, 0) + r["c"]
        calls_period_total += r["c"]

    top_locations = dict(sorted(location_counts.items(), key=lambda x: -x[1])[:5])

    payload = {
        "success": True, "period": period,
        "totals": {"total": total_leads, **totals},
        "pipeline": {"followup_count": followup_count, "pending_count": pending_count,
                     "done_count": done_count, "calls_period_total": calls_period_total,
                     "lost_count": lost_count},
        "team_activity": {"by_employee": by_employee},
        "intent": {
            "hotCount": len(intent_buckets["Hot"]), "warmCount": len(intent_buckets["Warm"]),
            "coldCount": len(intent_buckets["Cold"]),
            "hotLeads": intent_buckets["Hot"], "warmLeads": intent_buckets["Warm"],
            "coldLeads": intent_buckets["Cold"]
        },
        "followups": {"todayCount": len(today_list), "weekCount": len(week_list),
                      "todayLeads": today_list, "weekLeads": week_list},
        "trend": trend_counts, "status_breakdown": status_counts, "top_locations": top_locations
    }
    return json.dumps(payload, default=str).encode("utf-8")


@app.route("/api/dashboard-overview", methods=["GET"])
def dashboard_overview():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403

    period = request.args.get("period", "lifetime")
    if period not in DASH_OVERVIEW_PERIODS:
        period = "lifetime"
    ck = f"dash_overview:{period}"
    if request.args.get("fresh") == "1":
        invalidate_cache(ck)
    try:
        body = cached_swr(ck, 45, lambda: _compute_dashboard_overview(period), max_stale_seconds=1800)
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500
    return Response(body, mimetype="application/json")


def _normalize_lead_type_field(lt):
    """Maps the raw LeadType FIELD on a doc to a filter bucket — same mapping
    the frontend's normalizeLeadType() uses. NOT which collection it lives in."""
    v = str(lt or "").strip().lower()
    return {
        "buyer_purchase": "buying",
        "buyer_rental": "rental",
        "seller": "selling",
        "agent": "agent",
    }.get(v, "other")


# =============================
# "LOST" LEADS — unreachable call statuses OR explicit "Not Interested"
# response, used by the Dashboard's Lost KPI card.
# =============================
LOST_CALL_STATUSES = {
    "Call Disconnected", "Call Not Picked", "Invalid Number", "Line Busy",
    "No Response", "Number Switched Off", "Wrong Number"
}

def _is_lost_lead(ed):
    """True if this endData doc counts as a 'lost' lead — either the call
    status is one of the unreachable statuses, or the customer explicitly
    said Not Interested."""
    call_status = (ed.get("Call Status") or "").strip()
    customer_response = (ed.get("Customer Response") or "").strip()
    return call_status in LOST_CALL_STATUSES or customer_response == "Not Interested"

@app.route("/api/dashboard-leads-by-type", methods=["GET"])
def dashboard_leads_by_type():
    """type = all | buying | rental | selling | agent"""
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403

    period = request.args.get("period", "lifetime")
    want_type = request.args.get("type", "all")
    start, end = get_dashboard_period_range(period)

    coll_names = ["Leads", "RentalLeads", "sellingLeads", "agentLeads"]
    end_collection = db["endData"]
    _fmt = "%Y-%m-%d %H:%M:%S"
    _lead_proj = {"WarmedByAI": 1, "LeadType": 1, "Lead Name": 1, "Name": 1, "Phone Number": 1,
                  "Date": 1, "Location Interested In": 1, "Property Location": 1,
                  "Property Type": 1, "Budget Range": 1, "Expected Price": 1, "AssignTo": 1}

    def _clean(v, default="-"):
        if v is None or v == "":
            return default
        if isinstance(v, float) and math.isnan(v):
            return default
        return v

    def _compute():
        # PERF: period filter + projection are pushed down to Mongo
        query = {}
        if start is not None:
            query = {"Created At": {"$gte": start.strftime(_fmt), "$lte": end.strftime(_fmt)}}

        candidate_leads, phones_needed = [], set()
        for coll_name in coll_names:
            for lead in db[coll_name].find(query, _lead_proj):
                lead_type = _normalize_lead_type_field(lead.get("LeadType"))
                if want_type != "all" and lead_type != want_type:
                    continue
                phone_raw = lead.get("Phone Number", "")
                phone = normalize_number(phone_raw)
                if phone and not phone.startswith("91"):
                    phone = "91" + phone
                candidate_leads.append((lead, coll_name, phone, phone_raw, lead_type))
                if phone:
                    phones_needed.add(phone)

        end_data_map = {}
        if phones_needed:
            for ed in end_collection.find({"Number": {"$in": list(phones_needed)}},
                                          {"CallHistory": 0, "RecentLogs": 0}):
                end_data_map[ed.get("Number")] = ed

        out = []
        for lead, coll_name, phone, phone_raw, lead_type in candidate_leads:
            ed = end_data_map.get(phone, {}) if phone else {}
            out.append({
                "id": str(lead["_id"]),
                "collection": coll_name,
                "warmedByAI": bool(lead.get("WarmedByAI")),
                "leadType": lead_type,
                "name": _clean(lead.get("Lead Name") or lead.get("Name"), "Unknown"),
                "phone": phone or _clean(phone_raw, ""),
                "date": _clean(lead.get("Date")),
                "location": _clean(lead.get("Location Interested In") or lead.get("Property Location")),
                "propertyType": _clean(lead.get("Property Type")),
                "budget": _clean(lead.get("Budget Range") or lead.get("Expected Price")),
                "assignedTo": _clean(lead.get("AssignTo"), "Unassigned"),
                "callStatus": _clean(ed.get("Call Status")),
                "customerResponse": _clean(ed.get("Customer Response")),
                "interestLevel": _clean(ed.get("Interest Level")),
                "callerRemarks": _clean(ed.get("Caller Remarks")),
                "nextFollowupTimeline": _clean(ed.get("Next Follow-up Timeline")),
                "nextCallDate": _clean(ed.get("Next Call Date")),
                "callAttempts": ed.get("Call_attempt") if isinstance(ed.get("Call_attempt"), int) else 0,
                "lastCallBy": _clean(ed.get("lastCallBy")),
                "lastCallAtFormatted": _clean(ed.get("lastCallAtFormatted")),
            })
        return out

    try:
        ck = f"dash_by_type:{period}:{want_type}"
        if request.args.get("fresh") == "1":
            invalidate_cache(ck)
        out = cached_swr(ck, 25, _compute)
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500

    return jsonify({"success": True, "period": period, "type": want_type,
                     "count": len(out), "data": out}), 200


@app.route("/api/dashboard-lost-leads", methods=["GET"])
def dashboard_lost_leads():
    """Leads whose endData is 'lost'. status=<exact status | 'Not Interested' | 'all'>"""
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403

    period = request.args.get("period", "lifetime")
    want_status = request.args.get("status", "all")
    start, end = get_dashboard_period_range(period)

    coll_names = ["Leads", "RentalLeads", "sellingLeads", "agentLeads"]
    end_collection = db["endData"]
    _fmt = "%Y-%m-%d %H:%M:%S"
    _lead_proj = {"WarmedByAI": 1, "LeadType": 1, "Lead Name": 1, "Name": 1, "Phone Number": 1,
                  "Date": 1, "Location Interested In": 1, "Property Location": 1,
                  "Property Type": 1, "Budget Range": 1, "Expected Price": 1, "AssignTo": 1}

    def _clean(v, default="-"):
        if v is None or v == "":
            return default
        if isinstance(v, float) and math.isnan(v):
            return default
        return v

    def _compute():
        query = {}
        if start is not None:
            query = {"Created At": {"$gte": start.strftime(_fmt), "$lte": end.strftime(_fmt)}}

        candidate_leads, phones_needed = [], set()
        for coll_name in coll_names:
            for lead in db[coll_name].find(query, _lead_proj):
                phone_raw = lead.get("Phone Number", "")
                phone = normalize_number(phone_raw)
                if phone and not phone.startswith("91"):
                    phone = "91" + phone
                candidate_leads.append((lead, coll_name, phone, phone_raw))
                if phone:
                    phones_needed.add(phone)

        end_data_map = {}
        if phones_needed:
            for ed in end_collection.find({"Number": {"$in": list(phones_needed)}},
                                          {"CallHistory": 0, "RecentLogs": 0}):
                end_data_map[ed.get("Number")] = ed

        out = []
        for lead, coll_name, phone, phone_raw in candidate_leads:
            ed = end_data_map.get(phone)
            if not ed or not _is_lost_lead(ed):
                continue

            call_status = (ed.get("Call Status") or "").strip()
            customer_response = (ed.get("Customer Response") or "").strip()

            if want_status == "Not Interested":
                if customer_response != "Not Interested":
                    continue
            elif want_status != "all":
                if call_status != want_status:
                    continue

            out.append({
                "id": str(lead["_id"]),
                "collection": coll_name,
                "warmedByAI": bool(lead.get("WarmedByAI")),
                "leadType": _normalize_lead_type_field(lead.get("LeadType")),
                "name": _clean(lead.get("Lead Name") or lead.get("Name"), "Unknown"),
                "phone": phone or _clean(phone_raw, ""),
                "date": _clean(lead.get("Date")),
                "location": _clean(lead.get("Location Interested In") or lead.get("Property Location")),
                "propertyType": _clean(lead.get("Property Type")),
                "budget": _clean(lead.get("Budget Range") or lead.get("Expected Price")),
                "assignedTo": _clean(lead.get("AssignTo"), "Unassigned"),
                "callStatus": _clean(ed.get("Call Status")),
                "customerResponse": _clean(ed.get("Customer Response")),
                "callerRemarks": _clean(ed.get("Caller Remarks")),
                "nextFollowupTimeline": _clean(ed.get("Next Follow-up Timeline")),
                "nextCallDate": _clean(ed.get("Next Call Date")),
                "callAttempts": ed.get("Call_attempt") if isinstance(ed.get("Call_attempt"), int) else 0,
            })
        return out

    try:
        ck = f"dash_lost:{period}:{want_status}"
        if request.args.get("fresh") == "1":
            invalidate_cache(ck)
        out = cached_swr(ck, 25, _compute)
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500

    return jsonify({"success": True, "period": period, "status": want_status,
                     "count": len(out), "data": out}), 200
    

@app.route("/api/delete-lead", methods=["DELETE"])
def delete_lead():
    try:
        data = request.json

        lead_id = data.get("id")
        collection_name = data.get("collection")

        if not lead_id or not collection_name:
            return jsonify({"error": "Missing id or collection"}), 400

        if collection_name not in [
            "Leads",
            "RentalLeads",
            "sellingLeads",
            "agentLeads",
            "endData"
        ]:
            return jsonify({"error": "Invalid collection"}), 400

        collection = db[collection_name]

        result = collection.delete_one({
            "_id": ObjectId(lead_id)
        })

        if result.deleted_count == 0:
            return jsonify({"error": "Lead not found"}), 404

        return jsonify({"success": True})

    except Exception as e:
        return jsonify({"error": str(e)}), 500

#excel

# ===== SERVER-SIDE EXCEL EXPORT (background job -> poll -> download) =====
from openpyxl.cell import WriteOnlyCell
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

EXPORT_DIR = os.path.join(DATA_DIR or os.path.dirname(os.path.abspath(__file__)), "exports")
os.makedirs(EXPORT_DIR, exist_ok=True)
EXPORT_KEEP_SECONDS = 24 * 3600
EXPORT_MAX_CALL_COLUMNS = 50
export_jobs_collection = db["exportJobs"]
try:
    export_jobs_collection.create_index("createdAt", expireAfterSeconds=EXPORT_KEEP_SECONDS)
except Exception as _ex_err:
    print(f"[startup] exportJobs index warning: {_ex_err}")

EXPORT_LEAD_FIELDS = {k: 1 for k in (
    "Lead Name", "Name", "Phone Number", "Date", "Location Interested In", "Property Location",
    "Property Type", "Budget Range", "Expected Price", "AssignTo")}


def _chunks(items, size=1000):
    for i in range(0, len(items), size):
        yield items[i:i + size]


def _xl(value):
    """Makes any Mongo value safe for an Excel cell."""
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return "-"
    if isinstance(value, (int, float)):
        return value
    return ILLEGAL_CHARACTERS_RE.sub("", str(value))[:32000]


def build_leads_export(data, out_path, progress):
    leads_input = data.get("leads") or []
    period = data.get("period")
    type_filter = data.get("type", "all")
    docs = {}  # (collection, id) -> lead doc

    if not leads_input and period:
        start, end = get_date_range(period)
        types = ["buying", "rental", "selling", "agent"] if type_filter == "all" else [type_filter]
        for t in types:
            coll = COLLECTION_MAP.get(t, "Leads")
            for d in db[coll].find({}, EXPORT_LEAD_FIELDS):
                if start:
                    dt = parse_lead_date(d.get("Date"))
                    if not dt or dt < start or dt > end:
                        continue
                lid = str(d["_id"])
                docs[(coll, lid)] = d
                leads_input.append({"id": lid, "phone": d.get("Phone Number", ""), "type": t})
    else:
        by_coll = {}
        for item in leads_input:
            try:
                coll = COLLECTION_MAP.get(item.get("type"), "Leads")
                by_coll.setdefault(coll, []).append(ObjectId(item.get("id")))
            except Exception:
                pass
        for coll, ids in by_coll.items():
            for part in _chunks(ids):
                for d in db[coll].find({"_id": {"$in": part}}, EXPORT_LEAD_FIELDS):
                    docs[(coll, str(d["_id"]))] = d

    if not leads_input:
        raise ValueError("No leads found for the selected filters")
    progress(15)

    prepared, phones = [], set()
    for item in leads_input:
        lead_type = item.get("type") or "buying"
        coll = COLLECTION_MAP.get(lead_type, "Leads")
        doc = docs.get((coll, str(item.get("id"))))
        if doc is None:
            _, doc = find_lead_by_any_phone(item.get("phone"), prefer_collection=coll)
        phone = normalize_number(item.get("phone"))
        if len(phone) < 8:
            phone = ""
        elif not phone.startswith("91"):
            phone = "91" + phone
        if phone:
            phones.add(phone)
        prepared.append((item, lead_type, phone, doc or {}))

    end_map, calls_map = {}, {}
    for part in _chunks(list(phones)):
        query = {"Number": {"$in": part}}
        for ed in db["endData"].find(query, {"Number": 1, "Call Status": 1, "Interest Level": 1,
                                             "Next Follow-up Timeline": 1, "Next Call Date": 1}):
            end_map[ed.get("Number")] = ed
        for c in call_logs_collection.find(query, {"Number": 1, "CreatedAt": 1, "CallStatus": 1,
                                                   "CustomerResponse": 1, "CallerRemarks": 1}):
            calls_map.setdefault(c.get("Number"), []).append(c)
    for logs in calls_map.values():
        logs.sort(key=lambda c: c.get("CreatedAt") or datetime.min)
    progress(40)

    max_calls = min(max((len(v) for v in calls_map.values()), default=0), EXPORT_MAX_CALL_COLUMNS)
    headers = ["Lead Name", "Phone", "Type", "Location", "Property", "Budget", "Assigned To",
               "Current Status", "Interest Level", "Next Follow-up", "Next Call Date", "Total Calls"]
    for i in range(1, max_calls + 1):
        headers += [f"Call {i} - Date & Time", f"Call {i} - Status",
                    f"Call {i} - Response", f"Call {i} - Remarks"]

    wb = Workbook(write_only=True)
    ws = wb.create_sheet("Leads Export")
    widths = [22, 16, 10, 18, 16, 14, 16, 20, 14, 18, 14, 10] + [20, 16, 18, 22] * max_calls
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(prepared) + 1}"

    thin = Side(style="thin", color="D1D5DB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    align = Alignment(vertical="center", wrap_text=True)
    head_fill = PatternFill(start_color="2D3142", end_color="2D3142", fill_type="solid")
    alt_fill = PatternFill(start_color="FDF1EB", end_color="FDF1EB", fill_type="solid")
    head_font = Font(color="FFFFFF", bold=True, size=11)

    def cell(value, fill=None, font=None):
        c = WriteOnlyCell(ws, value=_xl(value))
        if isinstance(c.value, str):
            c.data_type = "s"   # text starting with "=" must not become a formula
        c.border, c.alignment = border, align
        if fill:
            c.fill = fill
        if font:
            c.font = font
        return c

    ws.append([cell(h, head_fill, head_font) for h in headers])

    for n, (item, lead_type, phone, lead) in enumerate(prepared, start=1):
        ed = end_map.get(phone, {})
        logs = calls_map.get(phone, [])
        row = [
            lead.get("Lead Name") or lead.get("Name") or item.get("name") or "Unknown",
            ("+" + phone) if phone else item.get("phone"),
            str(lead_type).capitalize(),
            lead.get("Location Interested In") or lead.get("Property Location"),
            lead.get("Property Type"),
            lead.get("Budget Range") or lead.get("Expected Price"),
            lead.get("AssignTo"),
            ed.get("Call Status"), ed.get("Interest Level"),
            ed.get("Next Follow-up Timeline"), ed.get("Next Call Date"),
            len(logs),
        ]
        for c in logs[-EXPORT_MAX_CALL_COLUMNS:]:
            row += [format_ist(c.get("CreatedAt")), c.get("CallStatus"),
                    c.get("CustomerResponse"), c.get("CallerRemarks")]
        row += ["-"] * (len(headers) - len(row))
        fill = alt_fill if n % 2 else None
        ws.append([cell(v, fill) for v in row])
        if n % 500 == 0:
            progress(40 + int(50 * n / len(prepared)))

    progress(92)
    wb.save(out_path)
    return len(prepared)


def _run_export_job(job_id, data, path):
    def update(**fields):
        fields["updatedAt"] = datetime.utcnow()
        export_jobs_collection.update_one({"_id": job_id}, {"$set": fields})
    try:
        total = build_leads_export(data, path, lambda p: update(progress=p))
        update(status="done", progress=100, total=total)
    except Exception as e:
        import traceback
        traceback.print_exc()
        update(status="failed", error=str(e)[:300])


def _get_my_export_job(job_id):
    return export_jobs_collection.find_one({"_id": job_id, "userId": session.get("user_id")})


@app.route("/api/export-leads", methods=["POST"])
def export_leads():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403

    for name in os.listdir(EXPORT_DIR):   # remove files older than 24h
        old = os.path.join(EXPORT_DIR, name)
        try:
            if time.time() - os.path.getmtime(old) > EXPORT_KEEP_SECONDS:
                os.remove(old)
        except OSError:
            pass

    data = request.json or {}
    job_id = secrets.token_hex(12)
    now = datetime.utcnow()
    export_jobs_collection.insert_one({
        "_id": job_id, "userId": session.get("user_id"), "status": "running", "progress": 0,
        "fileName": f"Leads_Export_{get_ist_now().strftime('%Y%m%d_%H%M')}.xlsx",
        "createdAt": now, "updatedAt": now
    })
    threading.Thread(target=_run_export_job,
                     args=(job_id, data, os.path.join(EXPORT_DIR, f"{job_id}.xlsx")),
                     daemon=True, name="lead-export").start()
    return jsonify({"success": True, "jobId": job_id}), 202


@app.route("/api/export-leads/status/<job_id>", methods=["GET"])
def export_leads_status(job_id):
    job = _get_my_export_job(job_id)
    if not job:
        return jsonify({"success": False, "message": "Export not found"}), 404
    if job["status"] == "running" and datetime.utcnow() - job["updatedAt"] > timedelta(minutes=10):
        job.update(status="failed", error="Export was interrupted, please try again")
    return jsonify({"success": True, "status": job["status"],
                    "progress": job.get("progress", 0), "error": job.get("error")}), 200


@app.route("/api/export-leads/download/<job_id>", methods=["GET"])
def export_leads_download(job_id):
    job = _get_my_export_job(job_id)
    path = os.path.join(EXPORT_DIR, f"{job_id}.xlsx")
    if not job or job["status"] != "done" or not os.path.exists(path):
        return jsonify({"success": False, "message": "File not ready or expired"}), 404
    return send_file(path, as_attachment=True, download_name=job["fileName"],
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")



# ===== INVENTORY / PROJECTS EXCEL EXPORT =====
def build_inventory_export(query, out_path, progress):
    docs = list(projects_collection.find(query, {"embedding": 0}).sort("createdAt", -1))
    if not docs:
        raise ValueError("No listings found to export")

    base_url = os.getenv("PUBLIC_BASE_URL", "https://crm.nishahomes.com").rstrip("/")
    headers = ["Type", "Name", "Deal Type", "Listing Basis", "Property Type", "Location",
               "Configuration", "Furnishing", "Possession", "Carpet Area", "Super Area", "Area Unit",
               "Floor", "Bathrooms", "Facing", "Parking", "Price", "Status", "Stage",
               "Description", "Quick Notes", "Owner Name", "Owner Number", "Dealer Name",
               "Dealer Phone", "Created At", "View Link", "Brochure PDF", "Banner",
               "All Photos", "Videos", "Map Link", "Landing Page"]
    link_headers = {"View Link", "Brochure PDF", "Banner", "Map Link", "Landing Page"}

    wb = Workbook()
    ws = wb.active
    ws.title = "Inventory"
    head_fill = PatternFill(start_color="2D3142", end_color="2D3142", fill_type="solid")
    for col, title in enumerate(headers, start=1):
        c = ws.cell(row=1, column=col, value=title)
        c.fill = head_fill
        c.font = Font(color="FFFFFF", bold=True)
        ws.column_dimensions[get_column_letter(col)].width = 45 if title in (
            "Description", "All Photos", "Videos") else 20

    for n, d in enumerate(docs, start=1):
        media = d.get("mediaUrls") or [d.get("mediaUrl") or d.get("img")]
        photos, videos = _classify_media_urls(media)
        videos += d.get("videoLinks") or []
        view = (f"{base_url}/view/{d['uniqueId']}"
                if d.get("uniqueId") and d.get("status") == "approved" else None)
        values = [
            "Project" if d.get("kind") == "project" else "Inventory",
            d.get("name"), d.get("dealType"), d.get("listingBasis"),
            d.get("propertyType") or d.get("category"), d.get("location"),
            d.get("configuration"), d.get("furnishing"), d.get("possession"),
            d.get("carpetArea"), d.get("superArea"), d.get("areaUnit"),
            d.get("floor"), d.get("bathrooms"), d.get("facing"), d.get("parking"),
            d.get("budget") or d.get("startingPrice"), d.get("status"), d.get("stage"),
            d.get("description"), d.get("quickNotes"), d.get("ownerName"),
            str(d.get("ownerNumber") or ""), d.get("dealerName"), d.get("dealerPhone"),
            format_ist(d.get("createdAt")), view, d.get("pdfUrl"),
            d.get("bannerUrl") or d.get("img"),
            "\n".join(photos), "\n".join(videos), d.get("mapLink"), d.get("landingPageLink"),
        ]
        for col, value in enumerate(values, start=1):
            c = ws.cell(row=n + 1, column=col, value=_xl(value))
            if isinstance(c.value, str):
                c.data_type = "s"   # never treat user text as a formula
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if headers[col - 1] in link_headers and str(c.value).startswith("http"):
                c.hyperlink = c.value
                c.font = Font(color="0563C1", underline="single")
        if n % 100 == 0:
            progress(int(90 * n / len(docs)))

    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(docs) + 1}"
    wb.save(out_path)


def _run_inventory_export(job_id, query, path):
    def update(**fields):
        fields["updatedAt"] = datetime.utcnow()
        export_jobs_collection.update_one({"_id": job_id}, {"$set": fields})
    try:
        build_inventory_export(query, path, lambda p: update(progress=p))
        update(status="done", progress=100)
    except Exception as e:
        import traceback
        traceback.print_exc()
        update(status="failed", error=str(e)[:300])


@app.route("/api/projects/export", methods=["POST"])
def export_inventory():
    if not session.get("user_id"):
        return jsonify({"success": False, "message": "Login required"}), 401
    try:
        ids = [ObjectId(i) for i in (request.json or {}).get("ids", [])]
    except Exception:
        return jsonify({"success": False, "message": "Invalid listing id"}), 400
    if not ids:
        return jsonify({"success": False, "message": "Nothing to export"}), 400

    query = {"_id": {"$in": ids}}
    if session.get("role") == "partner":
        query["ownerNumber"] = session.get("employee_number")

    for name in os.listdir(EXPORT_DIR):   # remove files older than 24h
        old = os.path.join(EXPORT_DIR, name)
        try:
            if time.time() - os.path.getmtime(old) > EXPORT_KEEP_SECONDS:
                os.remove(old)
        except OSError:
            pass

    job_id = secrets.token_hex(12)
    now = datetime.utcnow()
    export_jobs_collection.insert_one({
        "_id": job_id, "userId": session.get("user_id"), "status": "running", "progress": 0,
        "fileName": f"Inventory_Export_{get_ist_now().strftime('%Y%m%d_%H%M')}.xlsx",
        "createdAt": now, "updatedAt": now
    })
    threading.Thread(target=_run_inventory_export,
                     args=(job_id, query, os.path.join(EXPORT_DIR, f"{job_id}.xlsx")),
                     daemon=True, name="inventory-export").start()
    return jsonify({"success": True, "jobId": job_id}), 202


# under /api/projects so partners are allowed to reach them
@app.route("/api/projects/export/status/<job_id>", methods=["GET"])
def export_inventory_status(job_id):
    return export_leads_status(job_id)


@app.route("/api/projects/export/download/<job_id>", methods=["GET"])
def export_inventory_download(job_id):
    return export_leads_download(job_id)

#wp templetes

@app.route("/api/wp-template", methods=["POST"])
def create_wp_template():
    try:
        name = request.form.get("name")
        message = request.form.get("message")
        file = request.files.get("media")

        if not name or not message:
            return jsonify({"error": "Name and message required"}), 400

        filename = None
        file_type = None

        if file:
            ext = file.filename.split('.')[-1]
            unique_name = str(int(time.time())) + "_" + secure_filename(file.filename)
            file_path = os.path.join(app.config["UPLOAD_FOLDER"], unique_name)
            file.save(file_path)

            filename = unique_name

            if ext.lower() in ["jpg", "jpeg", "png", "webp"]:
                file_type = "image"
            elif ext.lower() in ["mp4", "mov", "avi"]:
                file_type = "video"
            else:
                file_type = "file"

        data = {
            "name": name,
            "message": message,
            "media": filename,
            "type": file_type,
            "createdAt": datetime.utcnow()
        }

        db.wp.insert_one(data)

        return jsonify({"success": True})

    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/wp-template", methods=["GET"])
def get_wp_templates():
    try:
        templates = list(db.wp.find().sort("createdAt", -1))

        for t in templates:
            t["_id"] = str(t["_id"])

        return jsonify(templates)

    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/uploads/<path:filename>")
def uploaded_file(filename):
    return send_from_directory(app.config["UPLOAD_FOLDER"], filename)

@app.route("/api/wp-template/<id>", methods=["DELETE"])
def delete_wp_template(id):
    try:
        template = db.wp.find_one({"_id": ObjectId(id)})

        if not template:
            return jsonify({"error": "Template not found"}), 404

        # Delete file from uploads folder
        if template.get("media"):
            file_path = os.path.join(app.config["UPLOAD_FOLDER"], template["media"])
            if os.path.exists(file_path):
                os.remove(file_path)

        # Delete from MongoDB
        db.wp.delete_one({"_id": ObjectId(id)})

        return jsonify({"success": True})

    except Exception as e:
        return jsonify({"error": str(e)}), 500


update_lead_db = client["NishaHomesData"]
update_lead_collection = update_lead_db["endData"]


@app.route("/update-lead", methods=["POST"])
def update_lead():
    try:
        data = request.get_json()

        if not data or not isinstance(data, list):
            return jsonify({"error": "Invalid input format"}), 400

        output = data[0].get("output", {})
        number = output.get("number")

        if not number:
            return jsonify({"error": "Number is required"}), 400

        # Fields we want to update (excluding _id, Number, Call_attempt)
        update_fields = {
            "Customer Name": output.get("customerName"),
            "Lead Source": output.get("leadSource"),
            "Property Type": output.get("propertyType"),
            "Preferred Location": output.get("preferredLocation"),
            "Budget Range": output.get("budgetRange"),
            "Call Status": output.get("callStatus"),
            "Transaction Type": output.get("transactionType"),
            "Configuration": output.get("configuration"),
            "Customer Response": output.get("customerResponse"),
            "Interest Level": output.get("interestLevel"),
            "Objection / Reason": output.get("objectionReason"),
            "Next Follow-up Timeline": output.get("nextFollowupTimeline"),
            "Caller Remarks": output.get("callerRemarks"),
            "Call Priority": output.get("callPriority"),
            "Next Call Date": output.get("nextCallDate"),
            "done": output.get("done"),
            "Lead type": output.get("leadType"),
            "Lead score": output.get("leadScore"),
            "lastUpdatedAt": datetime.utcnow()
        }

        # Remove None values (clean update)
        update_fields = {k: v for k, v in update_fields.items() if v is not None}

        result = update_lead_collection.update_one(
            {"Number": number},   # Find by Number
            {
                "$set": update_fields,
                "$inc": {"Call_attempt": 1}  # increment safely
            },
            upsert=False  # Do NOT create new document automatically
        )

        if result.matched_count == 0:
            return jsonify({"message": "No document found with this number"}), 404

        return jsonify({"message": "Lead updated successfully"}), 200

    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/check-assign")
def check_assign():
    return "assign route section reached"

# =====================================================================
# NEW: UNIQUE LEAD PHONE NUMBER HELPERS
# One mobile number = one lead, no matter the format
# (9876543210 / 919876543210 / +919876543210 / 09876543210).
# =====================================================================
LEAD_COLLECTIONS_ALL = ("Leads", "RentalLeads", "sellingLeads", "agentLeads")

# Short-lived "I'm creating this number right now" marker. Stops two
# simultaneous requests (or two workers) from both inserting the same
# number. Auto-expires after 1 hour, so it never blocks anything long-term.
lead_phone_keys_collection = db["leadPhoneKeys"]
try:
    lead_phone_keys_collection.create_index("key", unique=True)
    lead_phone_keys_collection.create_index("at", expireAfterSeconds=3600)
except Exception as _pk_err:
    print(f"[startup] leadPhoneKeys index warning: {_pk_err}")


def phone_last10(raw):
    """
    Returns the 10-digit Indian mobile number from any format
    (9876543210 / 919876543210 / +919876543210 / 09876543210).
    Returns '' if it is NOT a valid Indian mobile (must be exactly 10
    digits, starting 6-9). This stops malformed numbers like
    +91982440060 (only 9 digits) from slipping through and breaking
    the duplicate check.
    """
    d = re.sub(r"\D", "", str(raw or "")).lstrip("0")
    if len(d) > 10 and d.startswith("91"):
        d = d[2:]
    if len(d) == 10 and d[0] in "6789":
        return d
    return ""


# =====================================================================
# NUMBER BLOCKLIST — blocked numbers can never create/update a lead
# =====================================================================
blocked_numbers_collection = db["blockedNumbers"]
try:
    blocked_numbers_collection.create_index("key", unique=True)
except Exception as _bn_err:
    print(f"[startup] blockedNumbers index warning: {_bn_err}")


def block_key(raw):
    """Canonical key for blocklist matching. Works even for malformed
    numbers: '+91982440060' / '91982440060' / '982440060' -> '982440060'.
    Exact comparison only, so it never blocks a real number like 9824400600."""
    d = re.sub(r"\D", "", str(raw or "")).lstrip("0")
    if len(d) > 10 and d.startswith("91"):
        d = d[2:]
    return d


def is_number_blocked(raw):
    key = block_key(raw)
    if not key:
        return False
    try:
        return blocked_numbers_collection.find_one({"key": key}) is not None
    except Exception as e:
        print(f"[block] lookup failed: {e}")
        return False


def _number_match_query(field, key):
    """Mongo query matching this exact number in any stored format
    (string / int / +91 / 91 / 0 prefix) — exact match, no substring hits."""
    variants = [key, "91" + key, "+91" + key, "0" + key,
                "+91 " + key, "91 " + key, "+91-" + key]
    for v in (key, "91" + key):
        if v.isdigit():
            variants.append(int(v))
    pattern = r"^[+\s\-]*(?:91)?[\s\-]*0?" + re.escape(key) + r"$"
    return {"$or": [{field: {"$in": variants}}, {field: {"$regex": pattern}}]}


def block_and_purge_number(raw, reason="", by="system"):
    """Adds the number to the blocklist, then deletes every lead (all 4
    lead collections) plus its endData, DAI, WhatsApp chat and followup
    logs. Safe to run repeatedly. callLogs / activityLog are kept so
    employee call statistics stay intact."""
    key = block_key(raw)
    if not key:
        raise ValueError("Invalid number")

    blocked_numbers_collection.update_one(
        {"key": key},
        {"$set": {"key": key, "original": str(raw), "reason": reason,
                  "blockedBy": by, "blockedAt": datetime.utcnow()}},
        upsert=True
    )

    deleted = {}
    lead_ids = []
    for coll_name in LEAD_COLLECTIONS_ALL:
        docs = list(db[coll_name].find(_number_match_query("Phone Number", key), {"_id": 1}))
        ids = [d["_id"] for d in docs]
        lead_ids += [str(i) for i in ids]
        deleted[coll_name] = db[coll_name].delete_many({"_id": {"$in": ids}}).deleted_count if ids else 0

    deleted["endData"] = db["endData"].delete_many(_number_match_query("Number", key)).deleted_count
    deleted["DAI"] = db["DAI"].delete_many(_number_match_query("Phone Number", key)).deleted_count
    deleted["waChatMessages"] = db["waChatMessages"].delete_many(
        {"$or": [{"leadId": {"$in": lead_ids}}, _number_match_query("phone", key)]}
    ).deleted_count
    deleted["followupLogs"] = db["followupLogs"].delete_many(_number_match_query("phone", key)).deleted_count
    deleted["teamWebhookMessages"] = db["teamWebhookMessages"].delete_many(_number_match_query("number", key)).deleted_count
    deleted["aiCallQueue"] = db["aiCallQueue"].delete_many({"phone10": key, "status": {"$in": ["queued", "calling", "waiting_result"]}}).deleted_count

    print(f"[block] {raw!r} (key={key}) blocked. Deleted: {deleted}")
    return {"key": key, "deleted": deleted}


@app.route("/api/admin/block-number", methods=["POST"])
def api_block_number():
    """Admin only — block a number + delete all its leads. Body: {"number": "...", "reason": "..."}"""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    data = request.json or {}
    try:
        result = block_and_purge_number(
            data.get("number"), data.get("reason", ""),
            by=session.get("employee_name") or "admin"
        )
        return jsonify({"success": True, **result}), 200
    except ValueError as ve:
        return jsonify({"success": False, "message": str(ve)}), 400
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


# ONE-TIME: block + wipe the flooding number. Idempotent, so it's safe on
# every restart. You can delete this try-block after the first successful run.
try:
    if not is_number_blocked("+91982440060"):
        block_and_purge_number("+91982440060", reason="Flood: 223 duplicate leads", by="startup-cleanup")
except Exception as _purge_err:
    print(f"[block] startup purge failed: {_purge_err}")


def phone_variants(raw):
    """Every common way this same number might be stored in Mongo."""
    last10 = phone_last10(raw)
    if not last10:
        return []
    return [
        last10, "91" + last10, "+91" + last10, "0" + last10,
        "+91 " + last10, "91 " + last10, "+91-" + last10,
        int(last10), int("91" + last10),
    ]


def find_lead_by_any_phone(raw_phone, prefer_collection=None):
    """Looks for this number (any format) across all 4 lead collections.
    Returns (collection_name, doc) or (None, None)."""
    variants = phone_variants(raw_phone)
    if not variants:
        return None, None

    order = list(LEAD_COLLECTIONS_ALL)
    if prefer_collection:
        if prefer_collection in order:
            order.remove(prefer_collection)
        order.insert(0, prefer_collection)

    for coll_name in order:
        try:
            doc = db[coll_name].find_one({"Phone Number": {"$in": variants}})
        except Exception as e:
            print(f"[lead-dedupe] lookup failed in {coll_name}: {e}")
            continue
        if doc:
            return coll_name, doc
    return None, None


def claim_phone_key(raw_phone):
    """True if we are the first to claim this number for creation."""
    key = phone_last10(raw_phone)
    if not key:
        return True
    try:
        lead_phone_keys_collection.insert_one({"key": key, "at": datetime.utcnow()})
        return True
    except DuplicateKeyError:
        return False
    except Exception as e:
        print(f"[lead-dedupe] claim failed: {e}")
        return True


def find_or_claim_lead(raw_phone, prefer_collection=None):
    """
    Returns (collection, doc) if the number already exists anywhere.
    Returns (None, None) if it's genuinely new AND you are safe to create it now.
    """
    coll, doc = find_lead_by_any_phone(raw_phone, prefer_collection)
    if doc:
        return coll, doc

    if claim_phone_key(raw_phone):
        return None, None

    # Someone else is creating this exact number at this moment — wait, re-check.
    time.sleep(0.7)
    return find_lead_by_any_phone(raw_phone, prefer_collection)

# Allowed values for the LeadType field on every Leads-family document
VALID_LEAD_TYPES = {"buyer_purchase", "buyer_rental", "seller", "agent"}


@app.route("/add-lead", methods=["POST"])
def add_lead():
    try:
        data = request.json or {}

        # 1. Collection
        collection_name = data.get("collection")
        if not collection_name:
            return jsonify({"error": "Collection name is required"}), 400
        collection = db[collection_name]

        # 2. Phone (required, must be a real 10-digit mobile in any format)
        raw_phone = data.get("Phone Number")
        if not raw_phone:
            return jsonify({"error": "Phone Number is required"}), 400
        if is_number_blocked(raw_phone):
            return jsonify({"error": "This number is blocked in CRM"}), 403
        if not phone_last10(raw_phone):
            return jsonify({"error": "Invalid Phone Number - need a valid 10-digit mobile number"}), 400

        clean_phone = normalize_phone_91(raw_phone)   # stored as 91XXXXXXXXXX

        provided_lead_type = str(data.get("LeadType", "")).strip()
        lead_type_valid = provided_lead_type in VALID_LEAD_TYPES

        # Never let the incoming payload override these
        data.pop("collection", None)
        data.pop("Phone Number", None)
        data.pop("Created At", None)
        data.pop("DateObj", None)

        now = datetime.utcnow()
        name = data.get("Lead Name")

        # 3. Does this number already exist (any format, any lead collection)?
        existing_coll, existing_doc = find_or_claim_lead(raw_phone, prefer_collection=collection_name)

        if existing_doc:
            # ---------- DUPLICATE -> UPDATE THE EXISTING LEAD ONLY ----------
            update_fields = {k: v for k, v in data.items() if v is not None and v != ""}
            update_fields.pop("LeadType", None)
            if lead_type_valid:
                update_fields["LeadType"] = provided_lead_type

            modified = 0
            if update_fields:
                res = db[existing_coll].update_one(
                    {"_id": existing_doc["_id"]},
                    {"$set": update_fields}
                )
                modified = res.modified_count

            lead_id_str = str(existing_doc["_id"])
            is_new = False

        else:
            # ---------- GENUINELY NEW LEAD -> INSERT ----------
            new_doc = dict(data)
            new_doc["Phone Number"] = clean_phone
            new_doc["LeadType"] = provided_lead_type if lead_type_valid else "buyer_purchase"
            new_doc["Created At"] = now.strftime("%Y-%m-%d %H:%M:%S")
            if not str(new_doc.get("Date", "")).strip():
                new_doc["Date"] = now.strftime("%d-%m-%Y")
            new_doc["DateObj"] = now

            insert_res = collection.insert_one(new_doc)
            lead_id_str = str(insert_res.inserted_id)
            modified = 0
            is_new = True

            try:
                create_contact(name, clean_phone)
            except Exception as contact_err:
                print(f"[add-lead] create_contact failed (non-fatal): {contact_err}")

            # Round robin: only for brand-new leads, one lead -> one user
            auto_assign_round_robin(collection_name, insert_res.inserted_id, clean_phone, name)

            # AI outbound call for new buyer leads
            auto_queue_ai_call(collection_name, insert_res.inserted_id, source="add-lead")

        # 4. Activity Tracker
        log_activity(
            activity_type="CRM",
            source_platform="Nisha Homes CRM",
            caller_number=session.get("employee_number"),
            caller_name=session.get("employee_name") or "System/API",
            customer_name=name,
            mobile=clean_phone,
            lead_id=lead_id_str,
            status="new" if is_new else "duplicate",
            extra={"leadType": provided_lead_type, "collection": existing_coll or collection_name}
        )

        return jsonify({
            "success": True,
            "isNew": is_new,
            "matched_count": 0 if is_new else 1,
            "modified_count": modified,
            "upserted_id": lead_id_str if is_new else None,
            "existing_id": None if is_new else lead_id_str,
            "existing_collection": None if is_new else existing_coll
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


@app.route("/api/modify-document", methods=["POST"])
def modify_document():
    try:
        data = request.json

        if not data:
            return jsonify({"error": "No JSON body provided"}), 400

        # 1. Validate collection
        collection_name = data.get("collection")
        if not collection_name:
            return jsonify({"error": "Collection name is required"}), 400

        # Optional: restrict collections (recommended)
        allowed_collections = [
            "Leads",
            "RentalLeads",
            "sellingLeads",
            "agentLeads",
            "endData",
            "teamAssign",
            "orderhouseofcakes",
            "tasks",
            "Realtors"
        ]

        if collection_name not in allowed_collections:
            return jsonify({"error": "Invalid collection"}), 400

        collection = db[collection_name]

        # 2. Validate phone / number
        raw_number = (
            data.get("Phone Number") or
            data.get("Number") or
            data.get("Employee number")
        )

        if not raw_number:
            return jsonify({"error": "Phone Number / Number / Employee number is required"}), 400

        normalized_number = normalize_number(raw_number)

        if not normalized_number:
            return jsonify({"error": "Invalid phone number"}), 400

        # 3. Build filter dynamically
        if collection_name == "endData":
            filter_query = {"Number": normalized_number}
        else:
            filter_query = {
                "$or": [
                    {"Phone Number": normalized_number},
                    {"Employee number": normalized_number},
                    {"Number": normalized_number},

                    {"Phone Number": {"$regex": str(normalized_number)}},
                    {"Employee number": {"$regex": str(normalized_number)}},
                    {"Number": {"$regex": str(normalized_number)}},
                ]
            }

        # 4. Build update operations
        update_query = {}

        # SET (add/update fields)
        set_fields = data.get("set", {})
        if set_fields:
            update_query["$set"] = set_fields

        # UNSET (delete fields)
        unset_fields = data.get("unset", [])
        if unset_fields:
            update_query["$unset"] = {field: "" for field in unset_fields}

        # PUSH (append to array)
        push_fields = data.get("push", {})
        if push_fields:
            update_query["$push"] = push_fields

        # INC (increment numbers)
        inc_fields = data.get("inc", {})
        if inc_fields:
            update_query["$inc"] = inc_fields

        if not update_query:
            return jsonify({"error": "No update operations provided"}), 400

        # 5. Perform update (Upsert allowed)
        result = collection.update_one(
            filter_query,
            update_query,
            upsert=True
        )

        # 6. Return updated document
        updated_doc = collection.find_one(filter_query)

        return jsonify({
            "success": True,
            "matched_count": result.matched_count,
            "modified_count": result.modified_count,
            "upserted_id": str(result.upserted_id) if result.upserted_id else None,
            "updated_document": serialize_doc(updated_doc) if updated_doc else None
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


@app.route('/add-task', methods=['POST'])
def add_task():
    data = request.json

    emp = data.get("phone")
    task_text = data.get("task")
    status = data.get("status", "pending")

    if not emp or not task_text:
        return jsonify({"success": False, "message": "Missing data"})

    normalized_number = normalize_number(emp)

    task_id = f"{normalized_number}_{int(time.time()*1000)}"

    task_obj = {
        "id": task_id,
        "text": task_text,
        "status": status,
        "created_at": int(time.time())
    }

    result = db.teamAssign.update_one(
        {
            "$or": [
                {"Employee number": normalized_number},
                {"Employee number": {"$regex": str(normalized_number)}},
            ]
        },
        {
            "$push": {"tasks": task_obj}
        },
        upsert=True
    )

    return jsonify({
        "success": True,
        "message": "Task added",
        "task_id": task_id
    })


@app.route('/update-task-status', methods=['POST'])
def update_task_status():
    data = request.json

    emp = data.get("phone")
    task_id = data.get("task_id")
    status = data.get("status")

    if not emp or not task_id or not status:
        return jsonify({"success": False, "message": "Missing fields"})

    result = db.teamassign.update_one(
        {
            "Phone Number": emp,
            "tasks.id": task_id
        },
        {
            "$set": {
                "tasks.$.status": status
            }
        }
    )

    if result.modified_count:
        return jsonify({"success": True, "message": "Status updated"})
    else:
        return jsonify({"success": False, "message": "Task not found"})


@app.route('/get-tasks/<phone>', methods=['GET'])
def get_tasks(phone):
    user = db.teamassign.find_one({"Phone Number": phone})

    if not user:
        return jsonify([])

    return jsonify(user.get("tasks", []))


# Endpoint 1: Image -> Text
@app.route('/image-to-text', methods=['POST'])
def image_to_text():
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400

    file = request.files['file']

    temp = tempfile.NamedTemporaryFile(delete=False, suffix='.png')
    temp.close()

    file.save(temp.name)

    text = extract_text_from_image(temp.name)

    os.remove(temp.name)  # cleanup

    return jsonify({'text': text})

# Endpoint 2: Video -> Audio (returns HTML player)
@app.route('/video-to-audio', methods=['POST'])
def video_to_audio():
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400

    file = request.files['file']

    # TEMP VIDEO (not permanent)
    temp_video = tempfile.NamedTemporaryFile(delete=False, suffix=".mp4")
    temp_video.close()
    file.save(temp_video.name)

    # FINAL AUDIO (saved in uploads)
    audio_filename = f"{int(time.time())}.mp3"
    audio_path = os.path.join(app.config["UPLOAD_FOLDER"], audio_filename)

    # Extract audio
    extract_audio_from_video(temp_video.name, audio_path)

    # Delete temp video
    os.remove(temp_video.name)

    # Return usable URL
    return jsonify({
        "audio_url": f"/uploads/{audio_filename}"
    })


@app.route('/get-audio')
def get_audio():
    path = request.args.get('path')
    return send_file(path, mimetype='audio/mpeg')

#project


@app.route("/api/projects", methods=["GET"])
def get_projects():
    try:
        role = session.get("role")
        query = {}

        if role == "partner":
            query = {"ownerNumber": session.get("employee_number")}

        status_filter = request.args.get("status")
        if status_filter:
            query["status"] = status_filter

        # NEW
        kind_filter = request.args.get("kind")
        if kind_filter:
            query["kind"] = kind_filter

        projects = list(projects_collection.find(query, {"embedding": 0}).sort("createdAt", -1))

        return jsonify({
            "success": True,
            "data": [serialize_doc(p) for p in projects]
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "data": [], "error": str(e)}), 500

# =============================
# CRM STAGE (extends projects)
# =============================
LIST_STAGES = [
    "Approved", "Customer Shared", "Site Visit Scheduled", "Negotiation",
    "Token Received", "Agreement Done", "Registration Done",
    "Sold", "Rented", "Closed", "Cancelled"
]

@app.route("/api/projects/stage/<project_id>", methods=["POST"])
def update_project_stage(project_id):
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"status": "error", "message": "Staff only"}), 403

    data = request.json or {}
    stage = data.get("stage")
    if stage not in LIST_STAGES:
        return jsonify({"status": "error", "message": "Invalid stage"}), 400

    project = projects_collection.find_one({"_id": ObjectId(project_id)})
    if not project:
        return jsonify({"status": "error", "message": "Project not found"}), 404

    history_entry = {
        "action": f"Stage: {stage}",
        "remark": data.get("remark", ""),
        "at": datetime.utcnow(),
        "by": session.get("employee_name")
    }

    projects_collection.update_one(
        {"_id": ObjectId(project_id)},
        {
            "$set": {"stage": stage, "lastUpdatedAt": datetime.utcnow()},
            "$push": {"history": history_entry}
        }
    )
    track_user_action("STAGE_UPDATE", "Nisha Homes Portal",
                      detail=f"Stage → {stage}" + (f" ({data.get('remark')})" if data.get("remark") else ""),
                      property_id=str(project_id), property_name=project.get("name", ""),
                      status="updated")

    updated = projects_collection.find_one({"_id": ObjectId(project_id)})
    return jsonify({"status": "success", "data": serialize_doc(updated)}), 200


# =============================
# REQUIREMENTS DESK
# =============================
requirements_collection = db["requirements"]

REQ_STATUS_LABELS = {
    "new": "New", "broadcasted": "Broadcasted", "responses": "Responses",
    "matched": "Matched", "visit": "Visit scheduled", "closed": "Closed",
    "cancelled": "Cancelled", "expired": "Expired", "rejected": "Rejected"
}


@app.route("/api/requirements", methods=["GET"])
def get_requirements():
    if not session.get("user_id"):
        return jsonify({"success": False, "data": []}), 401

    role = session.get("role")
    num = session.get("employee_number")
    query = {}
    if role == "partner":
        query = {"$or": [
            {"submittedByNumber": num},
            {"broadcastTo": "all"},
            {"broadcastTo": num}
        ]}

    docs = list(requirements_collection.find(query).sort("createdAt", -1))
    result = []
    for d in docs:
        d = serialize_doc(d)
        if role == "partner" and d.get("submittedByNumber") != num and not d.get("showClientContact"):
            d.pop("clientName", None)
            d.pop("clientMobile", None)
        result.append(d)
    return jsonify({"success": True, "data": result}), 200


@app.route("/api/requirements/add", methods=["POST"])
def add_requirement():
    if not session.get("user_id"):
        return jsonify({"success": False, "message": "Login required"}), 401

    data = request.json or {}
    role = session.get("role")

    if role == "partner":
        submitted_by_number = session.get("employee_number")
        submitted_by_name = session.get("employee_name")
    else:
        submitted_by_number = data.get("onBehalfNumber") or session.get("employee_number")
        submitted_by_name = data.get("onBehalfName") or session.get("employee_name")

    location = (data.get("location") or "").strip()
    if not location:
        return jsonify({"success": False, "message": "Location is required"}), 400

    doc = {
        "reqType": data.get("reqType", "Buy"),
        "propertyType": data.get("propertyType", ""),
        "config": data.get("config", ""),
        "location": location,
        "budgetMin": data.get("budgetMin", ""),
        "budgetMax": data.get("budgetMax", ""),
        "areaMin": data.get("areaMin", ""),
        "areaMax": data.get("areaMax", ""),
        "furnishing": data.get("furnishing", ""),
        "possession": data.get("possession", ""),
        "notes": data.get("notes", ""),
        "priority": data.get("priority", "Medium"),
        "priority": data.get("priority", "Medium"),
        "clientName": data.get("clientName", ""),
        "clientMobile": data.get("clientMobile", ""),
        "showClientContact": bool(data.get("showClientContact", False)),   # <-- ADD THIS LINE
        "submittedByNumber": submitted_by_number,
        "submittedByNumber": submitted_by_number,
        "submittedByName": submitted_by_name,
        "status": "new",
        "broadcastTo": [],
        "responses": [],
        "history": [{
            "action": "Submitted", "remark": "",
            "at": datetime.utcnow(), "by": submitted_by_name
        }],
        "createdAt": datetime.utcnow()
    }

    result = requirements_collection.insert_one(doc)
    track_user_action("REQUIREMENT", "Requirements Desk",
                      detail=f"Requirement added: {doc.get('reqType')} · {doc.get('propertyType')} · {location}",
                      lead_id=str(result.inserted_id), property_name=location,
                      customer_name=doc.get("clientName"), mobile=doc.get("clientMobile"),
                      status="new")
    return jsonify({"success": True, "id": str(result.inserted_id)}), 201


@app.route("/api/requirements/status/<req_id>", methods=["POST"])
def update_requirement_status(req_id):
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403

    data = request.json or {}
    status = data.get("status")
    if status not in REQ_STATUS_LABELS:
        return jsonify({"success": False, "message": "Invalid status"}), 400

    req_doc = requirements_collection.find_one({"_id": ObjectId(req_id)})
    if not req_doc:
        return jsonify({"success": False, "message": "Not found"}), 404

    requirements_collection.update_one(
        {"_id": ObjectId(req_id)},
        {
            "$set": {"status": status},
            "$push": {"history": {
                "action": REQ_STATUS_LABELS.get(status, status),
                "remark": data.get("remark", ""),
                "at": datetime.utcnow(),
                "by": session.get("employee_name")
            }}
        }
    )
    track_user_action("REQUIREMENT", "Requirements Desk",
                      detail=f"Status → {REQ_STATUS_LABELS.get(status, status)}",
                      lead_id=str(req_id), property_name=req_doc.get("location", ""),
                      status="updated")
    return jsonify({"success": True}), 200


@app.route("/api/requirements/broadcast/<req_id>", methods=["POST"])
def broadcast_requirement(req_id):
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403

    data = request.json or {}
    to = data.get("to")  # "all" or a list of employee numbers

    req_doc = requirements_collection.find_one({"_id": ObjectId(req_id)})
    if not req_doc:
        return jsonify({"success": False, "message": "Not found"}), 404

    if to == "all":
        broadcast_to = "all"
    else:
        existing = req_doc.get("broadcastTo", [])
        if existing == "all":
            existing = []
        existing = list(set(existing + (to or [])))
        broadcast_to = existing

    new_status = "broadcasted" if req_doc.get("status") == "new" else req_doc.get("status")

    requirements_collection.update_one(
        {"_id": ObjectId(req_id)},
        {
            "$set": {"broadcastTo": broadcast_to, "status": new_status},
            "$push": {"history": {
                "action": "Broadcasted", "remark": "",
                "at": datetime.utcnow(), "by": session.get("employee_name")
            }}
        }
    )
    track_user_action("REQUIREMENT", "Requirements Desk",
                      detail="Requirement broadcasted to " + ("all partners" if to == "all" else "selected partners"),
                      lead_id=str(req_id), property_name=req_doc.get("location", ""),
                      status="broadcasted")
    return jsonify({"success": True}), 200


@app.route("/api/requirements/respond/<req_id>", methods=["POST"])
def respond_requirement(req_id):
    if session.get("role") != "partner":
        return jsonify({"success": False, "message": "Partner only"}), 403

    data = request.json or {}
    partner_number = session.get("employee_number")
    partner_name = session.get("employee_name")

    resp = {
        "partnerNumber": partner_number,
        "partnerName": partner_name,
        "type": data.get("type", "Need More Details"),
        "at": datetime.utcnow(),
        "property": data.get("property", {})
    }

    req_doc = requirements_collection.find_one({"_id": ObjectId(req_id)})
    if not req_doc:
        return jsonify({"success": False, "message": "Not found"}), 404

    responses = [r for r in req_doc.get("responses", []) if r.get("partnerNumber") != partner_number]
    responses.append(resp)

    new_status = "responses" if req_doc.get("status") == "broadcasted" else req_doc.get("status")

    requirements_collection.update_one(
        {"_id": ObjectId(req_id)},
        {
            "$set": {"responses": responses, "status": new_status},
            "$push": {"history": {
                "action": f"{partner_name}: {resp['type']}",
                "remark": "", "at": datetime.utcnow(), "by": partner_name
            }}
        }
    )
    track_user_action("REQUIREMENT", "Requirements Desk",
                      detail=f"Partner response: {resp['type']}",
                      lead_id=str(req_id), property_name=req_doc.get("location", ""),
                      status="responded")
    return jsonify({"success": True}), 200


@app.route("/api/requirements/delete/<req_id>", methods=["DELETE"])
def delete_requirement(req_id):
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    requirements_collection.delete_one({"_id": ObjectId(req_id)})
    return jsonify({"success": True}), 200


# =============================
# PARTNER MANAGEMENT (extends teamAssign)
# =============================
@app.route("/api/toggle-team-active/<number>", methods=["POST"])
def toggle_team_active(number):
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403

    try:
        number = int(normalize_number(number))
    except ValueError:
        return jsonify({"success": False, "message": "Invalid number"}), 400

    collection = db["teamAssign"]
    member = collection.find_one({"Employee number": number})
    if not member:
        return jsonify({"success": False, "message": "Not found"}), 404

    new_active = not member.get("Active", True)
    collection.update_one({"_id": member["_id"]}, {"$set": {"Active": new_active}})
    return jsonify({"success": True, "active": new_active}), 200


@app.route("/api/update-team-areas", methods=["POST"])
def update_team_areas():
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403

    data = request.json or {}
    try:
        number = int(normalize_number(str(data.get("number", ""))))
    except ValueError:
        return jsonify({"success": False, "message": "Invalid number"}), 400

    db["teamAssign"].update_one(
        {"Employee number": number},
        {"$set": {"Areas": data.get("areas", "")}}
    )
    return jsonify({"success": True}), 200


# =============================
# SETTINGS (corporate/agent share settings)
# =============================
settings_collection = db["settings"]

@app.route("/api/settings", methods=["GET"])
def get_settings_api():
    if not session.get("user_id"):
        return jsonify({"success": False}), 401
    # PERF: settings almost never change — cache for 30s to skip the
    # round-trip on every dashboard/page load that reads it.
    doc = cached("global_settings", 30, lambda: settings_collection.find_one({"_id": "global"}) or {})
    doc = dict(doc)
    doc.pop("_id", None)
    return jsonify({"success": True, "data": doc}), 200


@app.route("/api/settings", methods=["POST"])
def save_settings_api():
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    data = request.json or {}
    fields = {k: data.get(k, "") for k in ["corporate", "agent", "advisorName", "website", "landing", "cta"]}
    settings_collection.update_one({"_id": "global"}, {"$set": fields}, upsert=True)
    invalidate_cache("global_settings")  # PERF: bust the cache immediately on save
    return jsonify({"success": True}), 200


# =============================
# NEW: WHATSAPP SHARE TEXT BUILDER
# =============================
@app.route("/api/projects/share-text/<project_id>", methods=["GET"])
def project_share_text(project_id):
    try:
        p = projects_collection.find_one({"_id": ObjectId(project_id)})
        if not p:
            return jsonify({"success": False, "message": "Not found"}), 404
        s = settings_collection.find_one({"_id": "global"}) or {}
        caller_name = session.get("employee_name") or ""
        caller_number = str(session.get("employee_number") or "")
        text = build_whatsapp_share_text(p, s, caller_name=caller_name, caller_number=caller_number)
        return jsonify({"success": True, "text": text})
    except Exception as e:
        return jsonify({"success": False, "message": str(e)}), 500


# NEW: same-origin image proxy for the Share Sheet. Fetching bannerUrl
# directly from Supabase Storage is cross-origin — any CORS/network
# hiccup there silently leaves the share's `files` array empty, which
# makes the OS Share Sheet fall back to text-only, and WhatsApp then
# auto-unfurls the /view/<id> link into its own preview card instead of
# showing the real banner photo. Routing through THIS same-origin
# endpoint instead means it never fails on CORS.
@app.route("/api/projects/banner-image/<project_id>", methods=["GET"])
def get_banner_image_proxy(project_id):
    try:
        p = projects_collection.find_one({"_id": ObjectId(project_id)})
        if not p:
            return jsonify({"error": "Not found"}), 404

        banner_url = p.get("bannerUrl") or p.get("img") or (p.get("mediaUrls") or [None])[0]
        if not banner_url:
            return jsonify({"error": "No image available for this listing"}), 404

        resp = requests.get(banner_url, timeout=20)
        resp.raise_for_status()
        content_type = resp.headers.get("Content-Type", "image/jpeg")
        return Response(resp.content, mimetype=content_type)

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


@app.route("/api/projects/send-whatsapp/<project_id>", methods=["POST"])
def send_project_whatsapp(project_id):
    """
    Sends the exact share template + banner image directly via the
    WhatsApp Business API (bizautomation.io) — bypasses the OS Share
    Sheet entirely, so WhatsApp can't override the caption with its own
    auto-generated link preview. Body: {"phone": "<customer number>"}
    """
    if not session.get("user_id"):
        return jsonify({"success": False, "message": "Login required"}), 401

    try:
        data = request.json or {}
        raw_phone = data.get("phone")
        if not raw_phone:
            return jsonify({"success": False, "message": "Customer phone number is required"}), 400

        phone = normalize_number(raw_phone)
        if not phone:
            return jsonify({"success": False, "message": "Invalid phone number"}), 400
        if not phone.startswith("91"):
            phone = "91" + phone

        p = projects_collection.find_one({"_id": ObjectId(project_id)})
        if not p:
            return jsonify({"success": False, "message": "Listing not found"}), 404

        settings = settings_collection.find_one({"_id": "global"}) or {}
        caller_name = session.get("employee_name") or ""
        caller_number = str(session.get("employee_number") or "")
        message_text = build_whatsapp_share_text(p, settings, caller_name=caller_name, caller_number=caller_number)

        banner_url = p.get("bannerUrl") or p.get("img") or (p.get("mediaUrls") or [None])[0]

        if banner_url:
            # WhatsApp media captions are capped at 1024 characters
            result = send_whatsapp_image(phone, banner_url, caption=message_text[:1024])
        else:
            result = send_whatsapp_text(phone, message_text)

        return jsonify({"success": True, "result": result}), 200

    except requests.exceptions.HTTPError as e:
        return jsonify({"success": False, "message": f"Send failed: {e}"}), 502
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500

def build_whatsapp_share_text(p, settings, caller_name="", caller_number=""):
    base_url = os.getenv("PUBLIC_BASE_URL", "https://crm.nishahomes.com")
    view_url = f"{base_url}/view/{p.get('uniqueId', '')}"

    title = p.get("name") or p.get("propertyTitle") or ""
    location = p.get("location") or p.get("locality") or ""
    configuration = (p.get("configuration") or "").strip()

    area_unit = p.get("areaUnit") or "sqft"
    size = ""
    if p.get("superArea"):
        size = f"{p['superArea']} {area_unit}"
    elif p.get("carpetArea"):
        size = f"{p['carpetArea']} {area_unit}"

    config_size_line = " | ".join(filter(None, [configuration, size]))

    price_raw = p.get("budget") or p.get("startingPrice") or ""
    price_display = _format_price_display(price_raw) if price_raw else ""

    # "Key USP" — prefer the short internal quick-note; fall back to the
    # first sentence of the marketing description if quickNotes is empty.
    usp = (p.get("quickNotes") or "").strip()
    if not usp:
        desc = (p.get("description") or "").strip()
        if desc:
            usp = desc.split(".")[0].strip()

    # Caller (advisor) contact — always whoever is logged in and hit
    # Share right now. Falls back to Settings, then to the listing's own
    # uploader, only if the caller wasn't passed in for some reason.
    caller_name = (caller_name or settings.get("advisorName") or p.get("ownerName") or "").strip()
    caller_number = (caller_number or settings.get("agent") or p.get("ownerNumber") or "").strip()

    lines = [
        "Hi Dear customer 👋",
        "Thank you for showing interest in this property. As discussed, sharing the details with you:",
        "",
        f"🏡 {title}",
    ]
    if location:
        lines.append(f"📍 {location}")
    if config_size_line:
        lines.append(f"✨ {config_size_line}")
    if price_display:
        lines.append(f"💰 {price_display}")
    if usp:
        lines.append(f"⭐ {usp}")

    lines += [
        "",
        f"🔗 Complete Property Details: {view_url}",
        "",
        "🔎 Looking for more options? Explore our latest properties & projects:",
        "🌐 https://nishahomes.com/inventory",
        "",
        "🔎 More Listings on Square Yards: https://www.squareyards.com/agent/nisha/492906",
        "",
        "👉 Share your budget, preferred location & requirements, and we'll help you shortlist the most suitable options.",
        "",
        "📞 Nisha Homes: 7303515710",
    ]
    if caller_name or caller_number:
        lines.append(f"📲 {caller_name}: {caller_number}")

    lines += [
        "",
        "🏡 Nisha Homes — Your Trusted Real Estate Advisor",
    ]

    return "\n".join(lines)

# =============================
# COORDINATOR DASHBOARD STATS
# =============================
@app.route("/api/inventory-dashboard-stats", methods=["GET"])
def inventory_dashboard_stats():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False}), 403

    def _compute():
        today_start = datetime.utcnow().replace(hour=0, minute=0, second=0, microsecond=0)
        closed_stages = {"Sold", "Rented", "Closed", "Cancelled"}

        all_projects = list(projects_collection.find(
            {}, {"createdAt": 1, "status": 1, "stage": 1, "ownerNumber": 1}))
        all_reqs = list(requirements_collection.find(
            {}, {"createdAt": 1, "status": 1, "submittedByNumber": 1}))
        all_partners = list(db["teamAssign"].find(
            {"roll": "partner"}, {"Employee number": 1, "Employee name": 1}))

        today_inventory = sum(1 for p in all_projects if p.get("createdAt") and p["createdAt"] >= today_start)
        today_requirements = sum(1 for r in all_reqs if r.get("createdAt") and r["createdAt"] >= today_start)
        pending_inventory = sum(1 for p in all_projects if p.get("status") == "pending")
        pending_requirements = sum(1 for r in all_reqs if r.get("status") == "new")
        live_stock = sum(1 for p in all_projects if p.get("status") == "approved")
        sold = sum(1 for p in all_projects if p.get("stage") == "Sold")
        rented = sum(1 for p in all_projects if p.get("stage") == "Rented")
        visits = (sum(1 for p in all_projects if p.get("stage") == "Site Visit Scheduled") +
                  sum(1 for r in all_reqs if r.get("status") == "visit"))
        inventory_closed = sum(1 for p in all_projects if p.get("stage") in closed_stages)
        requirements_closed = sum(1 for r in all_reqs if r.get("status") in ("closed", "matched"))

        inv_by_owner, req_by_owner = {}, {}
        for x in all_projects:
            inv_by_owner.setdefault(x.get("ownerNumber"), []).append(x)
        for x in all_reqs:
            req_by_owner.setdefault(x.get("submittedByNumber"), []).append(x)

        perf = []
        for p in all_partners:
            num = p.get("Employee number")
            p_inv = inv_by_owner.get(num, [])
            p_req = req_by_owner.get(num, [])
            approved = sum(1 for x in p_inv if x.get("status") == "approved" or x.get("stage") in closed_stages)
            deals = sum(1 for x in p_inv if x.get("stage") in ("Sold", "Rented"))
            conv = round(deals * 100 / len(p_inv)) if p_inv else 0
            perf.append({
                "name": p.get("Employee name"),
                "inventory": len(p_inv),
                "requirements": len(p_req),
                "approved": approved,
                "deals": deals,
                "conversion": conv
            })
        perf.sort(key=lambda x: (-x["deals"], -x["inventory"]))

        return {
            "success": True,
            "todayInventory": today_inventory,
            "todayRequirements": today_requirements,
            "pendingInventory": pending_inventory,
            "pendingRequirements": pending_requirements,
            "liveStock": live_stock,
            "sold": sold,
            "rented": rented,
            "visits": visits,
            "inventoryClosed": inventory_closed,
            "requirementsClosed": requirements_closed,
            "partnerPerformance": perf
        }

    # PERF: this endpoint scans 3 whole collections + does O(n*m) partner
    # matching in Python — cache the computed result briefly so rapid
    # dashboard refreshes/tab-switches don't recompute it every time.
    result = cached_swr("inventory_dashboard_stats", 15, _compute, max_stale_seconds=1800)
    return jsonify(result), 200


# =============================
# AI: SHARED GENERATE-PROPERTY ENDPOINT
# =============================
@app.route("/api/ai/generate-property", methods=["POST"])
def ai_generate_property():
    if not session.get("user_id"):
        return jsonify({"success": False, "message": "Login required"}), 401

    try:
        form_type = request.form.get("form_type", "inventory")
        combined_text = []

    

        # NEW: reference screenshot(s) — OCR'd for context only, NEVER uploaded/saved
        # to Cloudinary or Mongo. Purely used to extract extra text for Mistral.
        for f in request.files.getlist("screenshot"):
            if not f or not f.filename:
                continue
            ext = os.path.splitext(f.filename)[-1] or ".png"
            tmp = tempfile.NamedTemporaryFile(delete=False, suffix=ext)
            tmp.close()
            f.save(tmp.name)
            try:
                txt = extract_text_from_image(tmp.name)
                if txt:
                    combined_text.append(txt)
            except Exception as scr_err:
                print(f"[ai-generate] screenshot OCR failed: {scr_err}")
            finally:
                os.remove(tmp.name)

        pdf_file = request.files.get("pdf")
        if pdf_file and pdf_file.filename:
            tmp_pdf = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
            tmp_pdf.close()
            pdf_file.save(tmp_pdf.name)
            try:
                txt = extract_text_from_pdf(tmp_pdf.name)
                if txt:
                    combined_text.append(txt)
            finally:
                os.remove(tmp_pdf.name)

        full_text = "\n\n".join(combined_text).strip()
        if not full_text:
            return jsonify({"success": False, "message": "Could not extract any text from the uploaded photos/PDF"}), 400

        schema = INVENTORY_FIELDS_SCHEMA if form_type == "inventory" else PROJECT_FIELDS_SCHEMA
        result = call_mistral_generate(full_text, schema)

        return jsonify({"success": True, "data": result})

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


# -------------------------------
# POST /api/projects/upload
# -------------------------------
@app.route("/api/projects/upload", methods=["POST"])
def upload_project():
    try:
        if not session.get("user_id"):
            return jsonify({"status": "error", "message": "Login required"}), 401

        name = request.form.get("name")
        location = request.form.get("location")
        description = request.form.get("description")
        budget = request.form.get("budget")
        category = request.form.get("category")
        file = request.files.get("media")

        # Validation
        if not all([name, location, description, budget, category, file]):
            return jsonify({
                "status": "error",
                "message": "All fields required"
            }), 400

        # Detect image vs video from extension
        # Detect image vs video from extension
        ext = file.filename.rsplit(".", 1)[-1].lower() if "." in file.filename else ""
        video_exts = {"mp4", "mov", "avi", "webm", "mkv"}
        resource_type = "video" if ext in video_exts else "image"

        # CHANGED: was Cloudinary — now Supabase Storage
        file_url, public_id = upload_media_to_supabase(
            file.read(), folder="projects", resource_type=resource_type, ext=ext or "jpg"
        )

        # PDF / brochure upload for the project — now goes to Supabase Storage
        pdf_url = None
        pdf_file = request.files.get("pdf")
        if pdf_file and pdf_file.filename:
            pdf_url = upload_pdf_to_supabase(pdf_file, folder="projects")

        # Save in DB
        project_data = {
            "name": name,
            "location": location,
            "description": description,
            "budget": budget,
            "category": category,
            "img": file_url,
            "mediaUrl": file_url,
            "mediaPublicId": public_id,
            "type": resource_type,
            "pdfUrl": pdf_url,
            "status": "pending" if session.get("role") == "partner" else "approved",
            "ownerNumber": session.get("employee_number"),
            "ownerName": session.get("employee_name"),
            "ownerRole": session.get("role"),
            "createdAt": datetime.utcnow()
        }

        result = projects_collection.insert_one(project_data)
        invalidate_cache("inventory_dashboard_stats")

        track_user_action("NISHA_HOMES_LISTING", "Nisha Homes Portal",
                          detail="Listing uploaded", property_id=str(result.inserted_id),
                          property_name=name, status="new")

        return jsonify({
            "status": "success",
            "message": "Project uploaded successfully",
            "id": str(result.inserted_id),
            "url": file_url
        }), 201

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({
            "status": "error",
            "message": str(e)
        }), 500

# =====================================================================
# NEW: BACKGROUND MEDIA WORKER
# Reads the locally-saved files, brands them, uploads to Cloudinary,
# updates the listing doc's media fields, then deletes the local folder.
# =====================================================================
def process_inventory_media_job(doc_id, job_dir, files_meta, branding, brand_fields, folder):
    media_urls, media_public_ids = [], []
    banner_url = None
    failed = []

    try:
        for meta in files_meta:
            try:
                with open(meta["path"], "rb") as fh:
                    raw = fh.read()

                if meta["kind"] == "image":
                    if meta["is_banner"]:
                        if branding:
                            brand_fn = lambda b, _f=brand_fields: fit_to_whatsapp_square(
                                build_banner_image(b, _f).getvalue()
                            )
                        else:
                            brand_fn = lambda b: fit_to_whatsapp_square(b)
                    else:
                        brand_fn = (lambda b: build_simple_branded_image(b)) if branding else None

                    url, object_path, _ = upload_raw_then_brand(
                        raw, folder=folder, resource_type="image", ext="jpg", brand_fn=brand_fn
                    )
                    if meta["is_banner"]:
                        banner_url = url
                else:
                    brand_fn = build_simple_branded_video if branding else None
                    url, object_path, _ = upload_raw_then_brand(
                        raw, folder=folder, resource_type="video", ext=meta.get("ext", "mp4"), brand_fn=brand_fn
                    )

                media_urls.append(url)
                media_public_ids.append(object_path)

            except Exception as file_err:
                print(f"[media-job] '{meta.get('name')}' failed: {file_err}")
                failed.append(meta.get("name"))

        update_fields = {
            "img": media_urls[0] if media_urls else None,
            "bannerUrl": banner_url or (media_urls[0] if media_urls else None),
            "mediaUrls": media_urls,
            "mediaPublicIds": media_public_ids,
            "mediaStatus": "done" if media_urls or not files_meta else "failed",
            "mediaFailedFiles": failed,
            "lastUpdatedAt": datetime.utcnow()
        }
        projects_collection.update_one({"_id": doc_id}, {"$set": update_fields})
        invalidate_cache("inventory_dashboard_stats")
        print(f"[media-job] {doc_id}: {len(media_urls)} uploaded, {len(failed)} failed")

    except Exception:
        import traceback
        traceback.print_exc()
        try:
            projects_collection.update_one({"_id": doc_id}, {"$set": {"mediaStatus": "failed"}})
        except Exception:
            pass
    finally:
        # local copies are always removed once Cloudinary is done (or has failed)
        shutil.rmtree(job_dir, ignore_errors=True)

# -------------------------------
# PARTNER "Add Inventory" upload
# (also used by admin/emp via the same modal — branding + screenshot-OCR aware)
# -------------------------------
@app.route("/api/projects/upload-inventory", methods=["POST"])
def upload_inventory():
    try:
        if not session.get("user_id"):
            return jsonify({"status": "error", "message": "Login required"}), 401

        f = request.form.get
        required = ["propertyType", "propertyTitle", "locality", "price"]
        if not all(f(k) for k in required):
            return jsonify({"status": "error", "message": "Property type, title, locality and price are required"}), 400

        branding = request.form.get("branding") == "true"
        brand_fields = {
            "dealType": f("dealType", ""), "propertyTitle": f("propertyTitle", ""),
            "locality": f("locality", ""), "price": f("price", ""),
            "configuration": f("configuration", ""), "superArea": f("superArea", "")
        }

        # NEW: save photos/videos into a temp folder on the server first.
        # Cloudinary upload happens later in a background thread.
        failed_files = []
        files_meta = []
        job_dir = os.path.join(PENDING_MEDIA_DIR, secrets.token_hex(8))
        os.makedirs(job_dir, exist_ok=True)

        photo_files = [pf for pf in request.files.getlist("photos") if pf and pf.filename]
        for idx, file in enumerate(photo_files):
            try:
                safe = secure_filename(file.filename) or f"photo_{idx}.jpg"
                path = os.path.join(job_dir, f"photo_{idx:03d}_{safe}")
                file.save(path)
                if os.path.getsize(path) > MAX_MEDIA_UPLOAD_BYTES:
                    os.remove(path)
                    print(f"[upload-inventory] photo '{file.filename}' rejected — over 50MB")
                    failed_files.append(file.filename)
                    continue
                files_meta.append({"path": path, "kind": "image", "is_banner": idx == 0,
                                   "name": file.filename, "ext": "jpg"})
            except Exception as photo_err:
                print(f"[upload-inventory] photo '{file.filename}' save failed: {photo_err}")
                failed_files.append(file.filename)

        for vidx, file in enumerate(request.files.getlist("videos")):
            if not file or not file.filename:
                continue
            try:
                ext = file.filename.rsplit(".", 1)[-1].lower() if "." in file.filename else "mp4"
                safe = secure_filename(file.filename) or f"video_{vidx}.{ext}"
                path = os.path.join(job_dir, f"video_{vidx:03d}_{safe}")
                file.save(path)
                if os.path.getsize(path) > MAX_MEDIA_UPLOAD_BYTES:
                    os.remove(path)
                    print(f"[upload-inventory] video '{file.filename}' rejected — over 50MB")
                    failed_files.append(file.filename)
                    continue
                files_meta.append({"path": path, "kind": "video", "is_banner": False,
                                   "name": file.filename, "ext": ext})
            except Exception as video_err:
                print(f"[upload-inventory] video '{file.filename}' save failed: {video_err}")
                failed_files.append(file.filename)

        pdf_url = None
        pdf_file = request.files.get("pdf")
        if pdf_file and pdf_file.filename:
            pdf_url = upload_pdf_to_supabase(pdf_file, folder="inventory")

        inventory_data = {
            "listingBasis": f("listingBasis", ""),
            "dealType": f("dealType", ""),
            "category": f("propertyType", ""),
            "name": f("propertyTitle", ""),
            "location": f("locality", ""),
            "configuration": f("configuration", ""),
            "furnishing": f("furnishing", ""),
            "areaUnit": f("areaUnit", "sqft"),
            "carpetArea": f("carpetArea", ""),
            "superArea": f("superArea", ""),
            "floor": f("floor", ""),
            "bathrooms": f("bathrooms", ""),
            "facing": f("facing", ""),
            "parking": f("parking", ""),
            "possession": f("possession", ""),
            "budget": f("price", ""),
            "landingPageLink": f("landingPageLink", ""),
            "mapLink": f("mapLink", ""),
            "quickNotes": f("quickNotes", ""),
            "description": f("description", ""),
            "img": None,
            "bannerUrl": None,
            "mediaUrls": [],
            "mediaPublicIds": [],
            "mediaStatus": "processing" if files_meta else "done",
            "pdfUrl": pdf_url,
            "type": "inventory",
            "uniqueId": generate_unique_id(),
            "status": "pending" if session.get("role") == "partner" else "approved",
            "ownerNumber": session.get("employee_number"),
            "ownerName": session.get("employee_name"),
            "ownerRole": session.get("role"),
            "createdAt": datetime.utcnow()
        }

        embed_and_attach(inventory_data)
        result = projects_collection.insert_one(inventory_data)
        invalidate_cache("inventory_dashboard_stats")

        # NEW: Activity Tracker — Nisha Homes Portal Listing
        log_activity(
            activity_type="NISHA_HOMES_LISTING",
            source_platform="Nisha Homes Portal",
            caller_number=session.get("employee_number"),
            caller_name=session.get("employee_name"),
            property_id=str(result.inserted_id),
            property_name=inventory_data.get("name", ""),
            status="new"
        )

        # NEW: hand the saved files to the background worker (Cloudinary upload
        # -> update DB urls -> delete local folder). Request returns immediately.
        if files_meta:
            threading.Thread(
                target=process_inventory_media_job,
                args=(result.inserted_id, job_dir, files_meta, branding, brand_fields, "inventory"),
                daemon=True,
                name="inventory-media-job"
            ).start()
        else:
            shutil.rmtree(job_dir, ignore_errors=True)

        return jsonify({
            "status": "success",
            "id": str(result.inserted_id),
            "failedFiles": failed_files
        }), 201

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"status": "error", "message": str(e)}), 500

# PUT/POST-style update - allows editing fields and/or replacing media
@app.route("/api/projects/update/<project_id>", methods=["POST"])
def update_project(project_id):
    try:
        if not session.get("user_id"):
            return jsonify({"status": "error", "message": "Login required"}), 401

        query = {"_id": ObjectId(project_id)}
        # Partners can only edit their own listings
        if session.get("role") == "partner":
            query["ownerNumber"] = session.get("employee_number")

        project = projects_collection.find_one(query)
        if not project:
            return jsonify({"status": "error", "message": "Project not found or not yours"}), 404

        update_fields = {}
        for field in ["name", "location", "description", "budget", "category"]:
            val = request.form.get(field)
            if val:
                update_fields[field] = val

        file = request.files.get("media")
        if file and file.filename:
            ext = file.filename.rsplit(".", 1)[-1].lower() if "." in file.filename else ""
            video_exts = {"mp4", "mov", "avi", "webm", "mkv"}
            resource_type = "video" if ext in video_exts else "image"

            # Remove old asset from Supabase before uploading the new one
            old_object_path = project.get("mediaPublicId")
            if old_object_path:
                delete_media_from_supabase(old_object_path)

            new_url, new_object_path = upload_media_to_supabase(
                file.read(), folder="projects", resource_type=resource_type, ext=ext or "jpg"
            )
            update_fields["img"] = new_url
            update_fields["mediaUrl"] = new_url
            update_fields["mediaPublicId"] = new_object_path
            update_fields["type"] = resource_type

        if not update_fields:
            return jsonify({"status": "error", "message": "No fields to update"}), 400

        update_fields["lastUpdatedAt"] = datetime.utcnow()
        merged_preview = {**project, **update_fields}
        update_fields["embedding"] = get_embedding(build_inventory_embedding_text(merged_preview))
        projects_collection.update_one({"_id": ObjectId(project_id)}, {"$set": update_fields})
        track_user_action("LISTING_EDIT", "Nisha Homes Portal",
                          detail="Edited: " + ", ".join(k for k in update_fields if k not in ("embedding", "lastUpdatedAt")),
                          property_id=str(project_id),
                          property_name=merged_preview.get("name") or project.get("name", ""),
                          status="updated",
                          extra={"kind": project.get("kind") or "inventory"})
        invalidate_cache("inventory_dashboard_stats")

        updated = projects_collection.find_one({"_id": ObjectId(project_id)})
        return jsonify({"status": "success", "data": serialize_doc(updated)}), 200

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"status": "error", "message": str(e)}), 500


# delete a project (and its Cloudinary asset)
@app.route("/api/projects/delete/<project_id>", methods=["DELETE"])
def delete_project(project_id):
    try:
        if not session.get("user_id"):
            return jsonify({"status": "error", "message": "Login required"}), 401

        query = {"_id": ObjectId(project_id)}
        # Partners can only delete their own listings
        if session.get("role") == "partner":
            query["ownerNumber"] = session.get("employee_number")

        project = projects_collection.find_one(query)
        if not project:
            return jsonify({"status": "error", "message": "Project not found or not yours"}), 404

        # CHANGED: was Cloudinary destroy — now Supabase delete.
        # Also cleans up mediaPublicIds (plural) for multi-photo inventory
        # / project-v2 listings, which the old Cloudinary code never cleaned up.
        object_path = project.get("mediaPublicId")
        if object_path:
            delete_media_from_supabase(object_path)

        for op in (project.get("mediaPublicIds") or []):
            delete_media_from_supabase(op)

        projects_collection.delete_one({"_id": ObjectId(project_id)})
        invalidate_cache("inventory_dashboard_stats")
        track_user_action("LISTING_DELETE", "Nisha Homes Portal",
                          detail=f"Deleted {project.get('kind') or 'inventory'}: {project.get('name', '')}",
                          property_id=str(project_id), property_name=project.get("name", ""),
                          status="deleted")
        return jsonify({"status": "success", "message": "Project deleted"}), 200

    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500



# Approve / send-back a pending listing. Admin only.
@app.route("/api/projects/approve/<project_id>", methods=["POST"])
def approve_project(project_id):
    try:
        if not session.get("user_id") or session.get("role") != "admin":
            return jsonify({"status": "error", "message": "Admin login required"}), 403

        project = projects_collection.find_one({"_id": ObjectId(project_id)})
        if not project:
            return jsonify({"status": "error", "message": "Project not found"}), 404

        action = (request.json or {}).get("action", "approve")  # "approve" | "reject"
        new_status = "approved" if action == "approve" else "pending"

        projects_collection.update_one(
            {"_id": ObjectId(project_id)},
            {"$set": {
                "status": new_status,
                "reviewedBy": session.get("employee_name"),
                "reviewedAt": datetime.utcnow()
            }}
        )
        track_user_action("LISTING_APPROVAL", "Nisha Homes Portal",
                          detail=f"{'Approved' if action == 'approve' else 'Sent back'} listing of {project.get('ownerName') or 'owner'}",
                          property_id=str(project_id), property_name=project.get("name", ""),
                          status=new_status)
        invalidate_cache("inventory_dashboard_stats")

        updated = projects_collection.find_one({"_id": ObjectId(project_id)})
        return jsonify({"status": "success", "data": serialize_doc(updated)}), 200

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"status": "error", "message": str(e)}), 500



#new
@app.route("/view/<unique_id>")
def view_property(unique_id):
    p = projects_collection.find_one({"uniqueId": unique_id, "status": "approved"})
    if not p:
        return render_template("property_not_found.html"), 404
    return render_template("view_property.html", unique_id=unique_id)


@app.route("/api/projects/by-unique/<unique_id>")
def get_project_by_unique(unique_id):
    p = projects_collection.find_one({"uniqueId": unique_id, "status": "approved"})
    if not p:
        return jsonify({"success": False, "message": "Not found"}), 404

    data = {
        "name": p.get("name") or p.get("propertyTitle"),
        "location": p.get("location") or p.get("locality"),
        "category": p.get("category") or p.get("propertyType"),
        "configuration": p.get("configuration"),
        "furnishing": p.get("furnishing"),
        "budget": p.get("budget") or p.get("startingPrice"),
        "description": p.get("description"),
        "possession": p.get("possession"),
        "carpetArea": p.get("carpetArea"),
        "superArea": p.get("superArea"),
        "bathrooms": p.get("bathrooms"),
        "facing": p.get("facing"),
        "parking": p.get("parking"),
        "floor": p.get("floor"),
        "dealType": p.get("dealType"),
        "bannerUrl": p.get("bannerUrl") or p.get("img") or p.get("mediaUrl"),
        "mediaUrls": p.get("mediaUrls") or ([p.get("mediaUrl")] if p.get("mediaUrl") else []),
        "pdfUrl": p.get("pdfUrl"),
        "type": p.get("type"),
        "contact": BRAND_CONTACT_NUMBER,
    }
    return jsonify({"success": True, "data": data}), 200


# =============================
# PUBLIC INVENTORY/PROJECTS API (for external servers/websites)
# Auth: API key from .env (PUBLIC_API_KEY), sent as either:
#   header:  X-API-Key: <key>
#   or:      ?api_key=<key>
# Filter:    ?type=all | inventory | project   (default: all)
# =============================
PUBLIC_API_KEY = os.getenv("PUBLIC_API_KEY")

def _require_public_api_key():
    """Returns None if the request's API key is valid, otherwise a
    (jsonify_response, status_code) tuple to return immediately."""
    if not PUBLIC_API_KEY:
        return jsonify({"success": False, "message": "Public API not configured on server"}), 503

    provided = request.headers.get("X-API-Key") or request.args.get("api_key")
    if not provided or provided != PUBLIC_API_KEY:
        return jsonify({"success": False, "message": "Invalid or missing API key"}), 401

    return None


_PUBLIC_VIDEO_EXTS = {"mp4", "mov", "avi", "webm", "mkv"}

def _classify_media_urls(urls):
    """Splits a flat mediaUrls list into images vs videos by extension —
    mediaUrls mixes both photo and video objects together."""
    images, videos = [], []
    for u in urls or []:
        if not u:
            continue
        ext = u.rsplit(".", 1)[-1].lower().split("?")[0] if "." in u else ""
        (videos if ext in _PUBLIC_VIDEO_EXTS else images).append(u)
    return images, videos


def _serialize_public_listing(doc):
    """Public-safe view of a projects_collection document — no embedding
    vector, no owner identity, no internal storage paths. Media is
    reshaped into images / videos / documents so any consuming app can
    render it directly."""
    media_urls = doc.get("mediaUrls") or ([doc.get("mediaUrl")] if doc.get("mediaUrl") else [])
    images, videos = _classify_media_urls(media_urls)

    banner = doc.get("bannerUrl") or doc.get("img") or (images[0] if images else None)
    if banner and banner not in images:
        images = [banner] + [i for i in images if i != banner]

    documents = [doc["pdfUrl"]] if doc.get("pdfUrl") else []

    return {
        "id": str(doc["_id"]),
        "uniqueId": doc.get("uniqueId", ""),
        "kind": doc.get("kind") or "inventory",   # "inventory" | "project"
        "name": doc.get("name") or doc.get("propertyTitle") or "",
        "listingBasis": doc.get("listingBasis", ""),
        "dealType": doc.get("dealType", ""),
        "propertyType": doc.get("propertyType") or doc.get("category") or "",
        "location": doc.get("location") or doc.get("locality") or "",
        "configuration": doc.get("configuration", ""),
        "furnishing": doc.get("furnishing", ""),
        "possession": doc.get("possession", ""),
        "areaUnit": doc.get("areaUnit", "sqft"),
        "carpetArea": doc.get("carpetArea", ""),
        "superArea": doc.get("superArea", ""),
        "floor": doc.get("floor", ""),
        "bathrooms": doc.get("bathrooms", ""),
        "facing": doc.get("facing", ""),
        "parking": doc.get("parking", ""),
        "budget": doc.get("budget") or doc.get("startingPrice") or "",
        "quickNotes": doc.get("quickNotes", ""),
        "description": doc.get("description", ""),
        "videoLinks": doc.get("videoLinks", []),
        "bannerUrl": banner,
        "images": images,
        "videos": videos,
        "documents": documents,
        "viewUrl": (
            f"{os.getenv('PUBLIC_BASE_URL', 'https://crm.nishahomes.com')}/view/{doc['uniqueId']}"
            if doc.get("uniqueId") else None
        ),
        "createdAt": format_ist(doc.get("createdAt")) if isinstance(doc.get("createdAt"), datetime) else "-",
    }


@app.route("/api/public/inventory", methods=["GET"])
def public_inventory_feed():
    """
    Public, key-protected, read-only feed of APPROVED inventory + project
    listings — for external sites/servers to pull and display.

    Query params:
      type   -> "all" (default) | "inventory" | "project"

    Auth (either works):
      Header: X-API-Key: <PUBLIC_API_KEY from .env>
      Query:  ?api_key=<PUBLIC_API_KEY>
    """
    auth_error = _require_public_api_key()
    if auth_error:
        return auth_error

    listing_type = (request.args.get("type") or "all").strip().lower()
    if listing_type not in ("all", "inventory", "project"):
        return jsonify({
            "success": False,
            "message": "Invalid type filter — must be 'all', 'inventory' or 'project'"
        }), 400

    query = {"status": "approved"}
    if listing_type == "project":
        query["kind"] = "project"
    elif listing_type == "inventory":
        query["kind"] = {"$ne": "project"}   # inventory docs never set kind="project"

    try:
        docs = list(
            projects_collection.find(query, {"embedding": 0}).sort("createdAt", -1)
        )
        data = [_serialize_public_listing(d) for d in docs]

        return jsonify({
            "success": True,
            "type": listing_type,
            "count": len(data),
            "data": data
        }), 200

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500





@app.route("/add-inventory")
def add_inventory_page():
    if not session.get("user_id"):
        return redirect("/")
    return render_template("add_inventory.html")


@app.route("/api/add-end-data", methods=["POST"])
def add_end_data():
    try:
        data = request.json

        if not data:
            return jsonify({"error": "No JSON body provided"}), 400

        collection_name = data.get("collection")

        if collection_name != "endData":
            return jsonify({"error": "Invalid collection"}), 400

        collection = db["endData"]

        raw_number = data.get("Number")

        if not raw_number:
            return jsonify({"error": "Number is required"}), 400

        # Normalize number
        number = normalize_number(raw_number)

        if not number:
            return jsonify({"error": "Invalid number"}), 400

        # Ensure Indian format (add 91 if missing)
        if not number.startswith("91"):
            number = "91" + number

        # Clean payload
        data.pop("collection", None)
        data["Number"] = number

        # Remove empty / None values (IMPORTANT)
        clean_data = {k: v for k, v in data.items() if v not in [None, "", []]}

        # Add timestamp
        clean_data["lastUpdatedAt"] = datetime.utcnow()

        # Check if record exists
        existing_doc = collection.find_one({"Number": number})

        if existing_doc:
            # Update ONLY provided fields
            update_query = {
                "$set": clean_data,
                "$inc": {"Call_attempt": int(data.get("Call_attempt", 1))}
            }

            collection.update_one({"Number": number}, update_query)

            message = "Data updated successfully"

        else:
            # Insert new document
            clean_data["Call_attempt"] = int(data.get("Call_attempt", 1))

            collection.insert_one(clean_data)

            message = "Data inserted successfully"

        # Fetch updated doc
        updated_doc = collection.find_one({"Number": number})

        return jsonify({
            "success": True,
            "message": message,
            "data": serialize_doc(updated_doc)
        }), 200

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


@app.route("/api/get-lead-by-number", methods=["POST"])
def get_lead_by_number():
    collection = db["endData"]

    data = request.get_json()

    if not data or ("number" not in data and "leadId" not in data):
        return jsonify({"error": "number or leadId is required"}), 400

    lead_id = data.get("leadId")
    number = data.get("number")

    lead = None

    # Try matching by LeadId (the Mongo _id of the Lead doc) first
    if lead_id:
        lead = collection.find_one({"LeadId": str(lead_id)})

    # Fallback: match through number (91number), same as before
    if not lead and number:
        normalized = normalize_number(number)
        if normalized and not normalized.startswith("91"):
            normalized = "91" + normalized

        try:
            lead = collection.find_one({"Number": int(normalized)})
        except:
            lead = collection.find_one({"Number": normalized})

        if not lead:
            try:
                lead = collection.find_one({"Number": int(number)})
            except:
                pass
        if not lead:
            lead = collection.find_one({"Number": str(number)})

    if lead:
        return jsonify({
            "success": True,
            "data": serialize_doc(lead)
        })

    return jsonify({
        "success": False,
        "error": "Lead not found"
    }), 404


# =============================
# DAI (Disable-AI) collection
# =============================

@app.route("/api/toggle-ai", methods=["POST"])
def toggle_ai():
    """
    Toggles whether AI is disabled for a lead.
    """
    try:
        data = request.json or {}
        lead_id = data.get("leadId")
        phone = data.get("phone")
        name = data.get("name")

        if not lead_id:
            return jsonify({"success": False, "message": "leadId is required"}), 400

        lead_id = str(lead_id)
        existing = dai_collection.find_one({"leadId": lead_id})

        if existing:
            dai_collection.delete_one({"leadId": lead_id})
            return jsonify({
                "success": True,
                "disabled": False,
                "message": "AI re-enabled for this lead"
            })
        else:
            normalized_phone = normalize_phone_91(phone)

            doc = {
                "leadId": lead_id,
                "Phone Number": normalized_phone,
                "Lead Name": name or "",
                "createdAt": datetime.utcnow()
            }
            dai_collection.insert_one(doc)
            return jsonify({
                "success": True,
                "disabled": True,
                "message": "AI disabled for this lead"
            })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500

@app.route("/api/dai-list", methods=["GET"])
def get_dai_list():
    """Returns every lead currently DAI-flagged (AI disabled)."""
    try:
        docs = list(dai_collection.find())
        return jsonify([serialize_doc(d) for d in docs])
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/admin/fix-dai-numbers", methods=["POST"])
def fix_dai_numbers():
    """ONE-TIME cleanup: re-normalizes every existing DAI doc's 'Phone
    Number' field to the clean '91XXXXXXXXXX' shape using
    normalize_phone_91(). Safe to re-run — a doc already in the correct
    shape is simply left unchanged (matched_count 0)."""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    try:
        fixed = 0
        for doc in dai_collection.find():
            old_phone = doc.get("Phone Number", "")
            new_phone = normalize_phone_91(old_phone)
            if new_phone and new_phone != old_phone:
                dai_collection.update_one({"_id": doc["_id"]}, {"$set": {"Phone Number": new_phone}})
                fixed += 1
        return jsonify({"success": True, "fixed": fixed}), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


def remove_assign_to_from_leads():
    """
    ONE-TIME CLEANUP: strips AssignTo (and related assignment fields)
    from every document in the Leads collection.
    Run once, then delete this function and its call below.
    """
    result = db["Leads"].update_many(
        {},
        {
            "$unset": {
                "AssignTo": "",
                "AssignToNumber": "",
                "AssignedBy": "",
                "AssignedByNumber": "",
                "AssignedAt": ""
            }
        }
    )
    print(f"[cleanup] matched: {result.matched_count}, modified: {result.modified_count}")



# =============================
# ADMIN: "Manage Project" — Add Project (multi-photo/video, AI-fillable)
# Saves into the SAME projects_collection as inventory, tagged kind="project"
# Branding + screenshot-OCR aware, same as upload_inventory
# =============================
@app.route("/api/projects/upload-project", methods=["POST"])
def upload_project_v2():
    try:
        if not session.get("user_id"):
            return jsonify({"status": "error", "message": "Login required"}), 401

        f = request.form.get
        required = ["name", "location", "propertyType"]
        if not all(f(k) for k in required):
            return jsonify({"status": "error", "message": "Project name, location and property type are required"}), 400

        video_links_raw = f("videoLinks", "") or ""
        video_links = [v.strip() for v in video_links_raw.splitlines() if v.strip()]

        branding = request.form.get("branding") == "true"
        brand_fields = {
            "dealType": "New Launch", "propertyTitle": f("name", ""),
            "locality": f("location", ""), "price": f("startingPrice", ""),
            "configuration": f("configuration", ""), "superArea": ""
        }

        media_urls, media_public_ids = [], []
        has_image, has_video = False, False
        failed_files = []

        banner_url = None
        photo_files = [f for f in request.files.getlist("photos") if f and f.filename]
        for idx, file in enumerate(photo_files):
            try:
                raw = file.read()
                if len(raw) > MAX_MEDIA_UPLOAD_BYTES:
                    print(f"[upload-project] photo '{file.filename}' rejected — over 50MB")
                    failed_files.append(file.filename)
                    continue

                if idx == 0:
                    # BANNER photo — ALWAYS fit into the 1080x1080 WhatsApp
                    # square, no cropping, regardless of the branding toggle.
                    if branding:
                        brand_fn = lambda b, _fields=brand_fields: fit_to_whatsapp_square(
                            build_banner_image(b, _fields).getvalue()
                        )
                    else:
                        brand_fn = lambda b: fit_to_whatsapp_square(b)
                else:
                    brand_fn = (lambda b: build_simple_branded_image(b)) if branding else None

                url, object_path, _ = upload_raw_then_brand(
                    raw, folder="projects", resource_type="image", ext="jpg", brand_fn=brand_fn
                )
                media_urls.append(url)
                media_public_ids.append(object_path)
                if idx == 0:
                    banner_url = url
                has_image = True
            except Exception as photo_err:
                print(f"[upload-project] photo '{file.filename}' failed: {photo_err}")
                failed_files.append(file.filename)

        for file in request.files.getlist("videos"):
            if not file or not file.filename:
                continue
            try:
                ext = file.filename.rsplit(".", 1)[-1].lower() if "." in file.filename else "mp4"
                raw = file.read()
                if len(raw) > MAX_MEDIA_UPLOAD_BYTES:
                    print(f"[upload-project] video '{file.filename}' rejected — over 50MB")
                    failed_files.append(file.filename)
                    continue

                brand_fn = build_simple_branded_video if branding else None

                url, object_path, _ = upload_raw_then_brand(
                    raw, folder="projects", resource_type="video", ext=ext, brand_fn=brand_fn
                )
                media_urls.append(url)
                media_public_ids.append(object_path)
                has_video = True
            except Exception as video_err:
                print(f"[upload-project] video '{file.filename}' failed: {video_err}")
                failed_files.append(file.filename)

        pdf_url = None
        pdf_file = request.files.get("pdf")
        if pdf_file and pdf_file.filename:
            pdf_url = upload_pdf_to_supabase(pdf_file, folder="projects")

        starting_price = f("startingPrice", "")

        project_data = {
            "kind": "project",
            "name": f("name", ""),
            "location": f("location", ""),
            "propertyType": f("propertyType", ""),
            "category": f("propertyType", ""),
            "possession": f("possession", ""),
            "configuration": f("configuration", ""),
            "startingPrice": starting_price,
            "budget": starting_price,
            "description": f("description", ""),
            "videoLinks": video_links,
            "img": media_urls[0] if media_urls else None,
            "mediaUrl": media_urls[0] if media_urls else None,
            "bannerUrl": banner_url or (media_urls[0] if media_urls else None),
            "mediaUrls": media_urls,
            "mediaPublicIds": media_public_ids,
            "type": "video" if (has_video and not has_image) else "image",
            "pdfUrl": pdf_url,
            "uniqueId": generate_unique_id(),
            "status": "approved",
            "ownerNumber": session.get("employee_number"),
            "ownerName": session.get("employee_name"),
            "ownerRole": session.get("role"),
            "createdAt": datetime.utcnow()
        }

        embed_and_attach(project_data)
        result = projects_collection.insert_one(project_data)
        invalidate_cache("inventory_dashboard_stats")

        # NEW: Activity Tracker — Nisha Homes Portal Listing
        log_activity(
            activity_type="NISHA_HOMES_LISTING",
            source_platform="Nisha Homes Portal",
            caller_number=session.get("employee_number"),
            caller_name=session.get("employee_name"),
            property_id=str(result.inserted_id),
            property_name=project_data.get("name", ""),
            status="new"
        )

        return jsonify({
            "status": "success",
            "id": str(result.inserted_id),
            "failedFiles": failed_files
        }), 201

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"status": "error", "message": str(e)}), 500


#embddings

# =============================
# VECTOR SEARCH / RAG - INVENTORY EMBEDDINGS
# =============================
MISTRAL_EMBED_URL = LLM_EMBED_URL  # alias kept so any other reference still works
VECTOR_INDEX_NAME = "ProjectsSearch"  # must match your Atlas Search index name exactly

def get_embedding(text: str):
    """Returns an embedding vector for the given text using the Sanjivani embeddings endpoint
    (kept so existing stored vectors / the Atlas vector index stay valid), or None on failure."""
    if not text or not text.strip():
        return None
    if not EMBED_API_KEY:
        print("[embed] LLM_API_KEY (embeddings key) not configured")
        return None
    try:
        resp = requests.post(
            LLM_EMBED_URL,
            headers={
                "Authorization": f"Bearer {EMBED_API_KEY}",
                "Content-Type": "application/json"
            },
            json={"model": LLM_EMBED_MODEL, "input": text[:8000]},
            timeout=30
        )
        resp.raise_for_status()
        data = resp.json()["data"]
        # OpenAI-style embeddings response: [{"embedding": [...], ...}, ...]
        return data[0]["embedding"]
    except Exception as e:
        print(f"[embed] failed: {e}")
        return None


def build_inventory_embedding_text(doc: dict) -> str:
    """Flattens the fields that matter for semantic search into one text blob."""
    parts = [
        doc.get("name", ""),
        doc.get("category", ""),
        doc.get("propertyType", ""),
        doc.get("location", ""),
        doc.get("configuration", ""),
        doc.get("furnishing", ""),
        doc.get("possession", ""),
        doc.get("dealType", ""),
        doc.get("listingBasis", ""),
        doc.get("budget", "") or doc.get("startingPrice", ""),
        doc.get("description", ""),
        doc.get("quickNotes", "")
    ]
    return " | ".join(str(p) for p in parts if p)


def embed_and_attach(doc: dict) -> dict:
    """Mutates doc in-place, adding an 'embedding' field. Returns doc for convenience."""
    text = build_inventory_embedding_text(doc)
    doc["embedding"] = get_embedding(text)
    return doc


def backfill_inventory_embeddings():
    """ONE-TIME: embeds every existing project/inventory doc missing an 'embedding' field."""
    docs = list(projects_collection.find({"embedding": {"$exists": False}}))
    print(f"[backfill] {len(docs)} docs need embedding")
    for d in docs:
        text = build_inventory_embedding_text(d)
        emb = get_embedding(text)
        if emb:
            projects_collection.update_one({"_id": d["_id"]}, {"$set": {"embedding": emb}})
            print(f"[backfill] embedded: {d.get('name')}")
        else:
            print(f"[backfill] SKIPPED (no text/embed failed): {d.get('name')}")


@app.route("/api/ai/backfill-embeddings", methods=["POST"])
def api_backfill_embeddings():
    """Manually trigger backfill via HTTP instead of editing __main__. Admin only."""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    try:
        backfill_inventory_embeddings()
        return jsonify({"success": True, "message": "Backfill complete, check server logs"}), 200
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/ai/search-inventory", methods=["POST"])
def search_inventory():
    """
    RAG search endpoint for the WhatsApp AI bot (n8n etc.) to call.
    Body: { "query": "3bhk under 80 lakhs in Sidon", "limit": 5,
            "propertyType": "Apartment", "dealType": "For Sale" }  <- filters optional
    """
    try:
        data = request.json or {}
        query_text = (data.get("query") or "").strip()
        limit = int(data.get("limit", 5))

        if not query_text:
            return jsonify({"success": False, "message": "query is required"}), 400

        query_vector = get_embedding(query_text)
        if not query_vector:
            return jsonify({"success": False, "message": "Could not embed query"}), 500

        match_filter = {"status": "approved"}
        if data.get("propertyType"):
            match_filter["category"] = data["propertyType"]
        if data.get("dealType"):
            match_filter["dealType"] = data["dealType"]

        pipeline = [
            {
                "$vectorSearch": {
                    "index": VECTOR_INDEX_NAME,
                    "path": "embedding",
                    "queryVector": query_vector,
                    "numCandidates": 100,
                    "limit": limit,
                    "filter": match_filter
                }
            },
            {
                "$project": {
                    "embedding": 0,
                    "score": {"$meta": "vectorSearchScore"}
                }
            }
        ]

        results = list(projects_collection.aggregate(pipeline))
        return jsonify({"success": True, "data": [serialize_doc(r) for r in results]}), 200

    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500

# =============================
# CAMPAIGN BUILDER (OpenAI-backed, no Mongo)
# =============================
OPENROUTER_API_KEY = os.getenv("OPENROUTER_API_KEY")
OPENROUTER_API_URL = "https://openrouter.ai/api/v1/chat/completions"


@app.route("/campaign-builder")
def campaign_builder_page():
    if not session.get("user_id"):
        return redirect("/")
    # file must live at: templates/campaign-builder.html
    return render_template("campaign-builder.html")


@app.route("/whatsapp-inventory")
def whatsapp_inventory_page():
    if not session.get("user_id") or session.get("role") not in ("admin", "emp"):
        return redirect("/")
    # file must live at: templates/whatsapp-inventory.html
    return render_template("whatsapp-inventory.html")

@app.route("/api/ai/campaign", methods=["POST"])
def ai_campaign():
    if not session.get("user_id"):
        return jsonify({"success": False, "message": "Login required"}), 401

    if not OPENROUTER_API_KEY:
        return jsonify({"success": False, "message": "OPENROUTER_API_KEY not set in .env"}), 500

    resp = None
    try:
        data = request.json or {}
        system_prompt = data.get("system", "")
        user_prompt = data.get("prompt", "")
        max_tokens = int(data.get("max_tokens", 4000))
        temperature = float(data.get("temperature", 0.7))
        image = data.get("image")  # optional: {"media_type": "...", "data": "<base64>"}

        if not user_prompt:
            return jsonify({"success": False, "message": "prompt is required"}), 400

        user_content = []
        if image and image.get("data"):
            user_content.append({
                "type": "image_url",
                "image_url": {
                    "url": f"data:{image.get('media_type', 'image/png')};base64,{image['data']}"
                }
            })
        user_content.append({"type": "text", "text": user_prompt})

        payload = {
            "model": data.get("model") or "openai/gpt-4o-mini",
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_content}
            ],
            "temperature": temperature,
            "max_tokens": max_tokens
        }

        resp = requests.post(
            OPENROUTER_API_URL,
            headers={
                "Authorization": f"Bearer {OPENROUTER_API_KEY}",
                "Content-Type": "application/json",
                "HTTP-Referer": "https://nishahomes.com",   # OpenRouter recommends/requires this
                "X-Title": "Nisha Homes Campaign Builder"
            },
            json=payload,
            timeout=90
        )
        resp.raise_for_status()
        result = resp.json()
        text = result["choices"][0]["message"]["content"]

        return jsonify({"success": True, "text": text})

    except requests.exceptions.HTTPError as e:
        try:
            err_body = resp.json() if resp is not None else {}
        except Exception:
            err_body = {}
        msg = (err_body.get("error") or {}).get("message") or str(e)
        status = resp.status_code if resp is not None else 500
        return jsonify({"success": False, "message": msg}), status
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500

@app.route("/api/ai/wa-extract", methods=["POST"])
def ai_wa_extract():
    """Backend AI proxy for the WhatsApp Inventory Intelligence tool
    (templates/whatsapp-inventory.html) — uses the server's own
    OPENROUTER_API_KEY so staff never need to paste a personal key."""
    if not session.get("user_id") or session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Login required"}), 401

    if not OPENROUTER_API_KEY:
        return jsonify({"success": False, "message": "OPENROUTER_API_KEY not set in .env"}), 500

    resp = None
    try:
        data = request.json or {}
        system_prompt = data.get("system", "")
        text = data.get("text", "")
        images = data.get("images") or []   # list of data: URLs, already resized client-side
        model = data.get("model") or "openai/gpt-4o-mini"

        if not text:
            return jsonify({"success": False, "message": "text is required"}), 400

        user_content = []
        for img_url in images[:4]:
            if img_url:
                user_content.append({"type": "image_url", "image_url": {"url": img_url}})
        user_content.append({"type": "text", "text": text})

        payload = {
            "model": model,
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_content}
            ],
            "temperature": 0.1,
            "max_tokens": 1100
        }

        resp = requests.post(
            OPENROUTER_API_URL,
            headers={
                "Authorization": f"Bearer {OPENROUTER_API_KEY}",
                "Content-Type": "application/json",
                "HTTP-Referer": "https://nishahomes.com",
                "X-Title": "Nisha Homes WhatsApp Inventory Intelligence"
            },
            json=payload,
            timeout=90
        )
        resp.raise_for_status()
        result = resp.json()
        text_out = result["choices"][0]["message"]["content"]

        return jsonify({"success": True, "text": text_out})

    except requests.exceptions.HTTPError as e:
        try:
            err_body = resp.json() if resp is not None else {}
        except Exception:
            err_body = {}
        msg = (err_body.get("error") or {}).get("message") or str(e)
        status = resp.status_code if resp is not None else 500
        return jsonify({"success": False, "message": msg}), status
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


import uuid


# =============================
# IMPORT LEADS FROM CSV / EXCEL (with field-mapping)
# =============================

IMPORT_TEMP_DIR = os.path.join(tempfile.gettempdir(), "lead_imports")
os.makedirs(IMPORT_TEMP_DIR, exist_ok=True)

# import_id -> {"path": ..., "ext": ..., "createdAt": time.time()}
_import_cache = {}

def _cleanup_old_imports(max_age_seconds=3600):
    """Drops any parsed-but-never-committed uploads older than 1hr."""
    now = time.time()
    stale = [k for k, v in _import_cache.items() if now - v["createdAt"] > max_age_seconds]
    for k in stale:
        try:
            os.remove(_import_cache[k]["path"])
        except Exception:
            pass
        _import_cache.pop(k, None)


# The fields a lead can be mapped into. "Phone Number" is the only hard
# requirement (everything is upserted on it, same as /add-lead).
LEAD_TARGET_FIELDS = [
    {"key": "Lead Name",               "label": "Lead Name",        "required": True},
    {"key": "Phone Number",            "label": "Phone Number",     "required": True},
    {"key": "Date",                    "label": "Date (DD-MM-YYYY)","required": False},
    {"key": "Location Interested In",  "label": "Location",         "required": False},
    {"key": "Property Type",           "label": "Property Type",    "required": False},
    {"key": "Budget Range",            "label": "Budget Range",     "required": False},
    {"key": "Configuration",           "label": "Configuration",    "required": False},
    {"key": "AssignTo",                "label": "Assigned To",      "required": False},
    {"key": "LeadType",                "label": "Lead Type",        "required": False},
    {"key": "Operating City",          "label": "Operating City",   "required": False},
    {"key": "Note",                    "label": "Note / Remarks",   "required": False},
]

_MAPPING_KEYWORDS = {
    "Lead Name": ["name", "lead name", "full name", "customer name", "client name"],
    "Phone Number": ["phone", "phone number", "mobile", "contact", "contact number", "number", "whatsapp"],
    "Date": ["date", "created date", "lead date", "enquiry date"],
    "Location Interested In": ["location", "city", "area", "locality", "location interested in"],
    "Property Type": ["property type", "property", "type", "unit type"],
    "Budget Range": ["budget", "budget range", "price", "expected price"],
    "Configuration": ["configuration", "config", "bhk"],
    "AssignTo": ["assign to", "assigned to", "agent", "executive"],
    "LeadType": ["lead type", "leadtype", "category"],
    "Operating City": ["operating city", "branch city"],
    "Note": ["note", "notes", "remarks", "comment", "comments"],
}

def _auto_guess_mapping(headers):
    """Best-effort auto-suggestion so the mapping modal isn't empty by default."""
    guesses = {}
    lower_map = {str(h).strip().lower(): h for h in headers}
    for target, keywords in _MAPPING_KEYWORDS.items():
        for kw in keywords:
            if kw in lower_map:
                guesses[target] = lower_map[kw]
                break
    return guesses


def _read_import_file(path, ext):
    if ext == "csv":
        return pd.read_csv(path, dtype=str, keep_default_na=False)
    return pd.read_excel(path, dtype=str, keep_default_na=False)


@app.route("/api/import-leads/parse", methods=["POST"])
def import_leads_parse():
    """Step 1: user picks a file. We save it to a temp dir, parse headers +
    a small preview, and hand back an importId the frontend re-uses in the
    commit call — the file is NOT re-uploaded on step 2."""
    if not session.get("user_id"):
        return jsonify({"success": False, "message": "Login required"}), 401

    try:
        if "file" not in request.files:
            return jsonify({"success": False, "message": "No file uploaded"}), 400
        file = request.files["file"]
        if not file.filename:
            return jsonify({"success": False, "message": "No file selected"}), 400

        ext = file.filename.rsplit(".", 1)[-1].lower() if "." in file.filename else ""
        if ext not in ("csv", "xlsx", "xls"):
            return jsonify({"success": False, "message": "Only .csv, .xlsx or .xls files are supported"}), 400

        _cleanup_old_imports()

        import_id = uuid.uuid4().hex
        saved_path = os.path.join(IMPORT_TEMP_DIR, f"{import_id}.{ext}")
        file.save(saved_path)

        try:
            df = _read_import_file(saved_path, ext)
        except Exception as parse_err:
            try:
                os.remove(saved_path)
            except Exception:
                pass
            return jsonify({"success": False, "message": f"Could not read file: {parse_err}"}), 400

        df.columns = [str(c).strip() for c in df.columns]
        df = df.dropna(how="all")

        if df.empty or len(df.columns) == 0:
            os.remove(saved_path)
            return jsonify({"success": False, "message": "File has no readable data"}), 400

        headers = list(df.columns)
        preview_rows = df.head(5).fillna("").astype(str).to_dict(orient="records")

        _import_cache[import_id] = {"path": saved_path, "ext": ext, "createdAt": time.time()}

        return jsonify({
            "success": True,
            "importId": import_id,
            "fileName": file.filename,
            "headers": headers,
            "previewRows": preview_rows,
            "totalRows": int(len(df)),
            "targetFields": LEAD_TARGET_FIELDS,
            "autoMapping": _auto_guess_mapping(headers)
        }), 200

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/import-leads/commit", methods=["POST"])
def import_leads_commit():
    """Step 2: user has matched sheet columns -> lead fields in the popup.
    Every imported/updated lead gets the two required fields:
      - "Created At": "YYYY-MM-DD HH:MM:SS" (only set on first insert)
      - "adon_leads": 0
    Also writes "Date"/"DateObj" the same way /add-lead does, so imported
    leads show up correctly in the existing July-2026-onward lead lists.
    """
    if not session.get("user_id"):
        return jsonify({"success": False, "message": "Login required"}), 401

    try:
        data = request.json or {}
        import_id = data.get("importId")
        collection_name = "Leads"
        mapping = data.get("mapping", {})          # { targetField: sheetColumnName }
        default_lead_type = data.get("defaultLeadType", "buyer_purchase")

        if collection_name not in ("Leads", "RentalLeads", "sellingLeads", "agentLeads"):
            return jsonify({"success": False, "message": "Invalid collection"}), 400

        if not mapping.get("Phone Number"):
            return jsonify({"success": False, "message": "Phone Number must be mapped to a column"}), 400

        entry = _import_cache.get(import_id)
        if not entry or not os.path.exists(entry["path"]):
            return jsonify({"success": False, "message": "Import session expired — please re-upload the file"}), 400

        df = _read_import_file(entry["path"], entry["ext"])
        df.columns = [str(c).strip() for c in df.columns]
        df = df.dropna(how="all")

        collection = db[collection_name]
        now = datetime.utcnow()
        created_at_str = now.strftime("%Y-%m-%d %H:%M:%S")   # e.g. 2026-08-03 12:12:13

        inserted, updated, skipped = 0, 0, 0
        errors = []

        for idx, row in df.iterrows():
            try:
                phone_col = mapping.get("Phone Number")
                raw_phone = str(row.get(phone_col, "")).strip()
                phone_clean = normalize_phone_91(raw_phone)
                if is_number_blocked(raw_phone) or not phone_last10(raw_phone):
                    skipped += 1
                    continue
                doc = {}
                for target_field, sheet_col in mapping.items():
                    if not sheet_col:
                        continue
                    val = row.get(sheet_col, "")
                    val = "" if val is None else str(val).strip()
                    if val:
                        doc[target_field] = val

                doc["Phone Number"] = phone_clean

                lead_type = str(doc.get("LeadType", "")).strip()
                if lead_type not in VALID_LEAD_TYPES:
                    lead_type = default_lead_type if default_lead_type in VALID_LEAD_TYPES else "buyer_purchase"
                doc["LeadType"] = lead_type

                if not str(doc.get("Date", "")).strip():
                    doc["Date"] = now.strftime("%d-%m-%Y")

                doc["DateObj"] = now
                doc["adon_leads"] = 0   # NEW required field on every imported lead

                # same number in ANY format / ANY lead collection -> update that one
                existing_coll, existing = find_lead_by_any_phone(raw_phone, prefer_collection=collection_name)
                if existing:
                    doc.pop("Phone Number", None)    # keep the format it's already stored in
                    doc.pop("DateObj", None)         # never reset the original lead date
                    if existing.get("Date"):
                        doc.pop("Date", None)
                    if not mapping.get("LeadType"):
                        doc.pop("LeadType", None)    # don't overwrite the type unless the sheet maps it
                    db[existing_coll].update_one({"_id": existing["_id"]}, {"$set": doc})
                    updated += 1
                else:
                    doc["Created At"] = created_at_str   # set once
                    insert_res = collection.insert_one(doc)
                    inserted += 1

                    # NEW: Round Robin auto-assign + Wirebase WhatsApp notification
                    # (same function /add-lead uses). Each brand-new imported lead goes
                    # to the next selected employee in the rotation, and only that
                    # employee gets the "New Lead Assigned" WhatsApp message.
                    try:
                        auto_assign_round_robin(
                            collection_name,
                            insert_res.inserted_id,
                            phone_clean,
                            doc.get("Lead Name", "")
                        )
                    except Exception as rr_err:
                        print(f"[import-leads] round-robin failed (non-fatal): {rr_err}")

                    # AI outbound call for each newly imported buyer lead
                    auto_queue_ai_call(collection_name, insert_res.inserted_id, source="excel-import")

            except Exception as row_err:
                skipped += 1
                errors.append(f"Row {idx + 2}: {row_err}")
                continue

        try:
            os.remove(entry["path"])
        except Exception:
            pass
        _import_cache.pop(import_id, None)

        return jsonify({
            "success": True,
            "totalRows": int(len(df)),
            "inserted": inserted,
            "updated": updated,
            "skipped": skipped,
            "errors": errors[:20]
        }), 200

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/import-leads/cancel", methods=["POST"])
def import_leads_cancel():
    """Cleans up the temp file if the user closes the mapping popup without importing."""
    data = request.json or {}
    entry = _import_cache.pop(data.get("importId"), None)
    if entry:
        try:
            os.remove(entry["path"])
        except Exception:
            pass
    return jsonify({"success": True})


@app.route("/import-leads")
def import_leads_page():
    if not session.get("user_id"):
        return redirect("/")
    return render_template("import_leads.html")

    import sys
    #remove_assign_to_from_leads()

    if len(sys.argv) > 1 and sys.argv[1] == "resize-banners":
        # Terminal-only migration — see run_resize_banners_to_square() above.
        run_resize_banners_to_square()
        sys.exit(0)
        
        
        

# ---------------------------------------------------------------------
# 1) PERIOD RANGE HELPER
# Same shape as get_dashboard_period_range(), plus "this_week".
# Returns (start_datetime, end_datetime) or (None, None) for "lifetime".
# ---------------------------------------------------------------------
def get_team_status_period_range(period):
    now = datetime.utcnow()
 
    if period == "today":
        start = datetime(now.year, now.month, now.day)
        return start, now
 
    if period == "this_week":
        start_date = now - timedelta(days=now.weekday())  # Monday
        start = datetime(start_date.year, start_date.month, start_date.day)
        return start, now
 
    if period == "this_month":
        start = datetime(now.year, now.month, 1)
        return start, now
 
    if period == "last_month":
        first_of_this_month = datetime(now.year, now.month, 1)
        last_month_end = first_of_this_month - timedelta(seconds=1)
        start = datetime(last_month_end.year, last_month_end.month, 1)
        return start, last_month_end
 
    if period == "last_3_months":
        month = now.month - 2
        year = now.year
        while month <= 0:
            month += 12
            year -= 1
        start = datetime(year, month, 1)
        return start, now
 
    return None, None  # "lifetime"
 
 
# ---------------------------------------------------------------------
# 2) PAGE ROUTE
# ---------------------------------------------------------------------
@app.route("/team-status")
def team_status_page():
    if not session.get("user_id") or session.get("role") not in ("admin", "emp"):
        return redirect("/")
 
    return render_template(
        "team_status.html",
        employee_name=session.get("employee_name"),
        employee_number=session.get("employee_number"),
        role=session.get("role")
    )
 
 
# ---------------------------------------------------------------------
# 3) MEMBERS LIST — powers the <select> dropdown
# ---------------------------------------------------------------------
@app.route("/api/team-status/members", methods=["GET"])
def team_status_members():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
 
    try:
        members = list(db["teamAssign"].find(
            {"roll": {"$in": ["admin", "emp"]}},
            {"Employee name": 1, "Employee number": 1, "roll": 1, "Active": 1}
        ).sort("Employee name", 1))
 
        data = [{
            "name": m.get("Employee name", "Unknown"),
            "number": m.get("Employee number"),
            "role": (m.get("roll") or "").strip().lower(),
            "active": m.get("Active", True)
        } for m in members if m.get("Employee number") is not None]
 
        return jsonify({"success": True, "data": data}), 200
 
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500
 
 
# ---------------------------------------------------------------------
# 4) OVERVIEW — the main stats endpoint
# GET /api/team-status/overview?number=<Employee number>&period=<today|this_week|this_month|last_month|last_3_months|lifetime>
# ---------------------------------------------------------------------
@app.route("/api/team-status/overview", methods=["GET"])
def team_status_overview():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
 
    try:
        raw_number = request.args.get("number")
        period = request.args.get("period", "today")
 
        if not raw_number:
            return jsonify({"success": False, "message": "number is required"}), 400
 
        try:
            employee_number = int(str(raw_number).strip())
        except ValueError:
            return jsonify({"success": False, "message": "Invalid employee number"}), 400
 
        member = db["teamAssign"].find_one({"Employee number": employee_number})
        if not member:
            return jsonify({"success": False, "message": "Team member not found"}), 404
 
        employee_name = member.get("Employee name", "Unknown")
        start, end = get_team_status_period_range(period)
 
        def _clean(v, default="-"):
            if v is None or v == "":
                return default
            if isinstance(v, float) and math.isnan(v):
                return default
            return v
 
        # ---------------- CALLS + FOLLOW-UPS + INTENT ----------------
        # Pulled from callLogs (every call attempt this employee logged),
        # then deduped to the LATEST full log per lead number so a lead
        # called 5 times only counts once toward Hot/Warm/Cold/Followups.
        # "Call attempt only" pings (the plain Call button, no form) still
        # count toward Total Calls but never overwrite a real log's status.
        # Match by employee number (stable, immutable) OR the exact name
        # string (covers logs written before CalledByNumber existed) — a
        # name-only match was silently hiding calls whenever the session's
        # display name at call-time differed even slightly (casing, a
        # trailing space, a later name edit in Manage Team) from the
        # current "Employee name" on the teamAssign record.
        call_query = {"$or": [
            {"CalledByNumber": employee_number},
            {"CalledBy": employee_name}
        ]}
        if start is not None:
            call_query["CreatedAt"] = {"$gte": start, "$lte": end}
 
        total_calls = 0
        latest_by_number = {}
 
        for log in call_logs_collection.find(call_query, {
            "Number": 1, "Name": 1, "LeadType": 1, "CallStatus": 1, "CustomerResponse": 1,
            "InterestLevel": 1, "CallerRemarks": 1, "FollowupTimeline": 1, "NextCallDate": 1,
            "CallDateTimeFormatted": 1, "CallAttemptOnly": 1, "CreatedAt": 1
        }).sort("CreatedAt", 1):
            total_calls += 1
            if log.get("CallAttemptOnly"):
                continue
            num = log.get("Number")
            if num:
                latest_by_number[num] = log
 
        def bucket_for(level):
            lvl = (level or "").strip().lower()
            if lvl in ("very high", "high"):
                return "Hot"
            if lvl == "medium":
                return "Warm"
            if lvl == "cold":
                return "Cold"
            return None
 
        hot_list, warm_list, cold_list, followup_list = [], [], [], []
        # NEW: every logged call (one entry per lead, latest log) regardless
        # of Interest Level or follow-up — this is what powers the "Recent
        # Calls" panel so a call's raw status is always visible somewhere,
        # even when it wasn't tagged Hot/Warm/Cold or given a follow-up date.
        all_calls_list = []
 
        for num, log in latest_by_number.items():
            entry = {
                "number": num,
                "name": _clean(log.get("Name"), "Unknown"),
                "leadType": _clean(log.get("LeadType")),
                "callStatus": _clean(log.get("CallStatus")),
                "customerResponse": _clean(log.get("CustomerResponse")),
                "interestLevel": _clean(log.get("InterestLevel")),
                "callerRemarks": _clean(log.get("CallerRemarks")),
                "followupTimeline": _clean(log.get("FollowupTimeline")),
                "nextCallDate": _clean(log.get("NextCallDate")),
                "lastCallAt": _clean(log.get("CallDateTimeFormatted")),
            }

            all_calls_list.append(entry)

            bucket = bucket_for(log.get("InterestLevel"))
            if bucket == "Hot":
                hot_list.append(entry)
            elif bucket == "Warm":
                warm_list.append(entry)
            elif bucket == "Cold":
                cold_list.append(entry)
 
            if (log.get("FollowupTimeline") or "").strip() or (log.get("NextCallDate") or "").strip():
                followup_list.append(entry)
 
        # sort newest-first for the popup lists
        for lst in (hot_list, warm_list, cold_list, followup_list, all_calls_list):
            lst.sort(key=lambda e: e.get("lastCallAt") or "", reverse=True)
 
        # ---------------- INVENTORY / PROJECTS ADDED ----------------
        proj_query = {"ownerNumber": employee_number}
        if start is not None:
            proj_query["createdAt"] = {"$gte": start, "$lte": end}
 
        owned_docs = list(projects_collection.find(proj_query, {
            "kind": 1, "status": 1, "name": 1, "location": 1, "createdAt": 1,
            "budget": 1, "startingPrice": 1, "category": 1, "propertyType": 1,
            "uniqueId": 1
        }))
 
        inventory_items, project_items = [], []
        inventory_pending = inventory_approved = 0
        project_pending = project_approved = 0
 
        for d in owned_docs:
            item = {
                "id": str(d["_id"]),
                "name": _clean(d.get("name")),
                "location": _clean(d.get("location")),
                "status": _clean(d.get("status"), "pending"),
                "budget": _clean(d.get("budget") or d.get("startingPrice")),
                "propertyType": _clean(d.get("category") or d.get("propertyType")),
                "createdAt": format_ist(d.get("createdAt")) if isinstance(d.get("createdAt"), datetime) else "-",
                "uniqueId": d.get("uniqueId", "")
            }
            if d.get("kind") == "project":
                project_items.append(item)
                if d.get("status") == "approved":
                    project_approved += 1
                else:
                    project_pending += 1
            else:
                inventory_items.append(item)
                if d.get("status") == "approved":
                    inventory_approved += 1
                else:
                    inventory_pending += 1
 
        for lst in (inventory_items, project_items):
            lst.sort(key=lambda e: e.get("createdAt") or "", reverse=True)
 
        return jsonify({
            "success": True,
            "period": period,
            "employee": {
                "name": employee_name,
                "number": employee_number,
                "role": (member.get("roll") or "").strip().lower(),
                "active": member.get("Active", True)
            },
            "calls": {
                "totalCalls": total_calls,
                "uniqueLeadsCalled": len(latest_by_number)
            },
            "followups": {
                "count": len(followup_list),
                "list": followup_list
            },
            "intent": {
                "hotCount": len(hot_list),
                "warmCount": len(warm_list),
                "coldCount": len(cold_list),
                "hotList": hot_list,
                "warmList": warm_list,
                "coldList": cold_list
            },
            "recentCalls": {
                "count": len(all_calls_list),
                "list": all_calls_list
            },
            "inventory": {
                "totalAdded": len(inventory_items) + len(project_items),
                "inventoryCount": len(inventory_items),
                "projectCount": len(project_items),
                "inventoryApproved": inventory_approved,
                "inventoryPending": inventory_pending,
                "projectApproved": project_approved,
                "projectPending": project_pending,
                "inventoryList": inventory_items,
                "projectList": project_items
            }
        }), 200
 
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500
         


# =====================================================================
# AUTOMATIC WHATSAPP FOLLOW-UP SYSTEM
# =====================================================================
 
FOLLOWUP_COLLECTIONS = {"Leads": "buying", "RentalLeads": "rental"}   # agent/selling intentionally excluded
FOLLOWUP_LEAD_TYPES_EXCLUDED = {"agent", "selling"}
 
FOLLOWUP_WINDOW_DAYS = 7            # only leads created in the last 7 days are ever followed up
FOLLOWUP_MIN_GAP_MINUTES = 5        # don't message if the customer texted in the last 5 minutes
FOLLOWUP_MAX_GAP_DAYS = 7           # don't message if it's been over a week since they last texted
FOLLOWUP_MAX_ATTEMPTS = 3           # no automatic followups after the 3rd — becomes "manual required"
 
FOLLOWUP_DAILY_LIMIT = 30           # max follow-ups sent per IST day; the rest wait for the next day
FOLLOWUP_HOURLY_LIMIT = FOLLOWUP_DAILY_LIMIT   # kept as an alias so nothing else breaks

FOLLOWUP_SEND_WAIT_MIN_MINUTES = 10  # random wait between individual sends: 10-15 min,
FOLLOWUP_SEND_WAIT_MAX_MINUTES = 15  # can land on a decimal (10.4, 13.7, ...)
 
FOLLOWUP_BATCH_COOLDOWN_MIN_MINUTES = 10   # after a 35-message batch, cool down 7-10 min
FOLLOWUP_BATCH_COOLDOWN_MAX_MINUTES = 20  # before starting on any leads left over
 
FOLLOWUP_BUSINESS_START_HOUR = 9    # 9:00 AM IST — no AI replies / follow-ups before this
FOLLOWUP_BUSINESS_END_HOUR = 22     # 10:00 PM IST — no AI replies / follow-ups at/after this
 
FOLLOWUP_RESCAN_INTERVAL_SEC = 3600     # re-scan for newly-eligible leads every hour (during business hours)
 
FOLLOWUP_MISTRAL_KEY = LLM_API_KEY  # same key now serves all text-generation calls

# Brand sign-off + CTA-word library, from your Nisha Homes message-format
# doc. Scoped to just the follow-up system so it doesn't touch the
# existing BRAND_CONTACT_NUMBER/BRAND_WEBSITE constants used by the
# image/video branding code elsewhere in this file.
FOLLOWUP_CONTACT_LINE = "📞 7303515710 / 7303755710\n🌐 www.nishahomes.com"
FOLLOWUP_CTA_LIBRARY = ["YES", "OPTIONS", "HELP", "SEARCH", "CALL", "PRICE", "LOCATION", "BUDGET"]
 
# Maps the 3 automatic attempts we currently support onto the "purpose
# per message" idea from your doc (Remind -> Understand requirement ->
# Offer help / human check-in). Attempt 4+ never happens automatically
# (that's the "manual calling" bucket), so only 1-3 are defined.
FOLLOWUP_STAGE_GUIDANCE = {
    1: (
        "This is the FIRST follow-up. Purpose: a warm welcome/acknowledgement — remind them "
        "who Nisha Homes is and that you're here to help with their property/accommodation "
        "requirement in Delhi NCR. Keep it low-pressure, not salesy."
    ),
    2: (
        "This is the SECOND follow-up. Purpose: get them talking with an easy, low-effort "
        "question about their requirement (buy / rent / sell / invest / PG, their location, "
        "budget, or timeline) — something they can answer in one word or a short reply."
    ),
    3: (
        "This is the THIRD and FINAL automatic follow-up before this lead is handed to a "
        "human caller. Purpose: a polite final check-in — ask directly if they're still "
        "looking, and mention that a simple one-word reply is completely fine. Don't sound "
        "desperate or pushy."
    ),
}
 
followup_logs_collection = db["followupLogs"]
system_locks_collection = db["systemLocks"]
 
 
def parse_last_user_msg_at(s):
    """
    Parses an ISO-8601 timestamp with a UTC offset, e.g.
    '2026-07-11T20:45:15.635+05:30', and returns a naive UTC datetime
    (matching the naive-UTC convention used everywhere else in this file,
    e.g. datetime.utcnow() / 'Created At'). Returns None if unparseable.
    """
    if not s:
        return None
    try:
        dt = datetime.fromisoformat(str(s).strip())
        offset = dt.utcoffset()
        if offset is not None:
            dt = (dt - offset).replace(tzinfo=None)
        return dt
    except Exception:
        return None
 
 
def ist_date_str(dt_utc):
    """Same IST-shift convention as format_ist(), but date-only — used to
    enforce 'max one followup per lead per day'."""
    if not isinstance(dt_utc, datetime):
        return None
    ist = dt_utc + timedelta(hours=5, minutes=30)
    return ist.strftime("%Y-%m-%d")
 
 
def get_ist_now():
    """Current time shifted to IST, same convention as format_ist()."""
    return datetime.utcnow() + timedelta(hours=5, minutes=30)
 
 
def is_within_business_hours():
    """True between 10:00 AM and 7:00 PM IST (7pm itself is already closed)."""
    hour = get_ist_now().hour
    return FOLLOWUP_BUSINESS_START_HOUR <= hour < FOLLOWUP_BUSINESS_END_HOUR
 
 
def seconds_until_next_business_window():
    """How long to sleep before the next 10am-IST window opens."""
    ist_now = get_ist_now()
    today_start = ist_now.replace(hour=FOLLOWUP_BUSINESS_START_HOUR, minute=0, second=0, microsecond=0)
    target = today_start if ist_now.hour < FOLLOWUP_BUSINESS_START_HOUR else today_start + timedelta(days=1)
    return max(60, int((target - ist_now).total_seconds()))
 
 
# ---------------------------------------------------------------------
# MISTRAL — SHORT NATURAL FOLLOW-UP MESSAGE GENERATION
# ---------------------------------------------------------------------
def generate_followup_message(lead_ctx, end_data, call_logs, attempt_number, previous_messages=None):
    """
    Uses Mistral to write a short, natural WhatsApp follow-up for this
    lead, following the Nisha Homes message format: warm/conversational
    tone, one clear reply-word CTA per message (rotated so it's never the
    same word/phrasing twice to the same lead), a short brand sign-off,
    and a different "purpose" per attempt (see FOLLOWUP_STAGE_GUIDANCE).
    Returns plain text, or None on failure.
    """
    if not FOLLOWUP_MISTRAL_KEY:
        print("[followup] Mistral key not configured — skipping message generation")
        return None
 
    call_summary = []
    for c in (call_logs or [])[:5]:
        call_summary.append({
            "date": c.get("CallDateTimeFormatted"),
            "status": c.get("CallStatus"),
            "response": c.get("CustomerResponse"),
            "interest": c.get("InterestLevel"),
            "objection": c.get("Objection"),
            "remarks": c.get("CallerRemarks"),
        })
 
    previous_texts = [
        h.get("message", "") for h in (previous_messages or [])
        if h.get("message") and h.get("status") == "sent"
    ]
 
    context = {
        "customerName": lead_ctx.get("name"),
        "location": lead_ctx.get("location"),
        "propertyType": lead_ctx.get("propertyType"),
        "budget": lead_ctx.get("budget"),
        "configuration": lead_ctx.get("configuration"),
        "followupAttemptNumber": attempt_number,
        "lastCallStatus": (end_data or {}).get("Call Status", ""),
        "lastInterestLevel": (end_data or {}).get("Interest Level", ""),
        "lastCallerRemarks": (end_data or {}).get("Caller Remarks", ""),
        "callHistory": call_summary,
        "previouslySentToThisLead": previous_texts,
    }
 
    stage_guidance = FOLLOWUP_STAGE_GUIDANCE.get(attempt_number, FOLLOWUP_STAGE_GUIDANCE[3])
 
    system_prompt = (
        "You are 'Nisha' from Nisha Homes, a real-estate advisory business in Delhi NCR, "
        "writing a short WhatsApp follow-up to a property/accommodation lead. Write in first "
        "person as Nisha, in a warm, natural, conversational WhatsApp tone — short sentences, "
        "not a formal email, light and occasional emoji use (not excessive). Keep the whole "
        "message concise: about 2-4 short lines plus the sign-off.\n\n"
        f"{stage_guidance}\n\n"
        "Use the lead's own details and call history below (if any) so the message feels "
        "personal and relevant — reference their location, property type or budget if known, "
        "and briefly acknowledge anything specific from a past call (an objection, stated "
        "interest, etc). Do not invent details that aren't given.\n\n"
        "End the message with exactly ONE simple, easy-to-answer call-to-action asking them "
        "to reply with a single word — choose ONE word from this list, and pick one that is "
        f"different from anything already sent to this lead: {', '.join(FOLLOWUP_CTA_LIBRARY)}.\n\n"
        "Close with a short brand sign-off on its own line(s), reusing exactly this contact "
        f"block (you may shorten 'Nisha Homes' branding around it, but keep the numbers and "
        f"site as-is):\n{FOLLOWUP_CONTACT_LINE}\n\n"
        "CRITICAL — never repeat a message. If 'previouslySentToThisLead' below is non-empty, "
        "your new message must read differently from every message listed there, and must not "
        "reuse the same CTA word or phrases like 'just checking in'.\n\n"
        "Reply with ONLY the WhatsApp message text — no quotes, no preamble, no explanation."
    )
 
    try:
        text = call_llm_chat(system_prompt, json.dumps(context), temperature=0.6, timeout=30)
        text = (text or "").strip()
        return text.strip('"').strip() or None
    except Exception as e:
        print(f"[followup] message generation failed: {e}")
        return None
 
 
# ---------------------------------------------------------------------
# ELIGIBILITY
# ---------------------------------------------------------------------
def get_eligible_followup_leads(limit=None):
    """
    Scans Leads + RentalLeads (buyer/rental only — agent/selling are
    excluded per spec) for leads that are:
      - created within the last FOLLOWUP_WINDOW_DAYS days
      - not already at FOLLOWUP_MAX_ATTEMPTS followups
      - not already followed up today (IST)
      - "quiet enough" since the customer's last message (>= 5 min,
        <= 7 days — using lastUserMsgAt if present, else Created At)
    Returns a list of lightweight lead-context dicts, oldest/least-followed
    first.
    """
    now = datetime.utcnow()
    window_start = now - timedelta(days=FOLLOWUP_WINDOW_DAYS)
    today_ist = ist_date_str(now)
 
    # cheap DB-side filter: only docs that have a Created At AND aren't
    # already fully-followed-up — full date parsing still happens in
    # Python below since Created At is stored as a string, same
    # limitation as the rest of this app's dashboard endpoints.
    base_query = {
        "Created At": {"$exists": True},
        "followup_optout": {"$ne": True},   # NEW: customer said stop / do not spam
        "$or": [
            {"followup_send": {"$exists": False}},
            {"followup_send": {"$lt": FOLLOWUP_MAX_ATTEMPTS}},
        ],
    }
 
    candidates = []
    for coll_name in FOLLOWUP_COLLECTIONS:
        for lead in db[coll_name].find(base_query):
            created_dt = parse_created_at_str(lead.get("Created At"))
            if not created_dt or created_dt < window_start or created_dt > now:
                continue
 
            lead_type = _normalize_lead_type_field(lead.get("LeadType"))
            if lead_type in FOLLOWUP_LEAD_TYPES_EXCLUDED:
                continue
 
            followup_count = lead.get("followup_send", 0)
            try:
                followup_count = int(followup_count)
            except (TypeError, ValueError):
                followup_count = 0
            if followup_count >= FOLLOWUP_MAX_ATTEMPTS:
                continue
 
            last_followup_at = lead.get("lastFollowupAt")
            if isinstance(last_followup_at, datetime) and ist_date_str(last_followup_at) == today_ist:
                continue  # already followed up today
 
            last_msg_dt = parse_last_user_msg_at(lead.get("lastUserMsgAt")) or created_dt
            gap = now - last_msg_dt
            if gap < timedelta(minutes=FOLLOWUP_MIN_GAP_MINUTES) or gap > timedelta(days=FOLLOWUP_MAX_GAP_DAYS):
                continue
 
            phone = normalize_number(lead.get("Phone Number", ""))
            if not phone:
                continue
            if not phone.startswith("91"):
                phone = "91" + phone
 
            if is_ai_disabled_for_phone(phone) or detect_optout_level(lead.get("Lastusermgs")):
                continue
            candidates.append({
                "leadId": lead["_id"],
                "collection": coll_name,
                "leadType": lead_type,
                "phone": phone,
                "name": lead.get("Lead Name") or lead.get("Name") or "Unknown",
                "location": lead.get("Location Interested In") or lead.get("Property Location") or "",
                "propertyType": lead.get("Property Type", ""),
                "budget": lead.get("Budget Range") or lead.get("Expected Price") or "",
                "configuration": lead.get("Configuration", ""),
                "createdAt": created_dt,
                "followupCount": followup_count,
            })
 
    candidates.sort(key=lambda c: (c["followupCount"], c["createdAt"]))
    if limit:
        return candidates[:limit]
    return candidates
 
 
# ---------------------------------------------------------------------
# SEND ONE FOLLOW-UP
# ---------------------------------------------------------------------
def process_single_followup(ctx):
    lead_id = ctx["leadId"]
    coll_name = ctx["collection"]
    phone = ctx["phone"]
    attempt_number = ctx["followupCount"] + 1
    now = datetime.utcnow()
 
    end_doc = db["endData"].find_one({"Number": phone}) or {}
    call_logs = list(call_logs_collection.find({"Number": phone}).sort("CreatedAt", -1).limit(5))
 
    # Fetch this lead's own follow-up history so Mistral never repeats a
    # message or CTA word it already sent.
    lead_doc = db[coll_name].find_one({"_id": lead_id}, {"followupHistory": 1, "followup_optout": 1}) or {}
    if lead_doc.get("followup_optout"):
        print(f"[followup] skipping {phone} ({ctx['name']}) — customer opted out")
        return
    previous_messages = lead_doc.get("followupHistory", [])
 
    message = generate_followup_message(ctx, end_doc, call_logs, attempt_number, previous_messages)
    if not message:
        followup_logs_collection.insert_one({
            "leadId": str(lead_id), "collection": coll_name, "phone": phone,
            "name": ctx["name"], "attempt": attempt_number, "message": None,
            "status": "generation_failed", "createdAt": now,
        })
        print(f"[followup] message generation failed for {phone} ({ctx['name']}) — will retry next scan")
        return
 
    history_entry = {"attempt": attempt_number, "message": message, "sentAt": now}
 
    try:
        result = wp.send_whatsapp_message(phone, message)
        history_entry["status"] = "sent"
        history_entry["messageId"] = result.get("messageId")
 
        new_status = "manual_required" if attempt_number >= FOLLOWUP_MAX_ATTEMPTS else "pending"
        db[coll_name].update_one(
            {"_id": lead_id},
            {
                "$set": {
                    "followup_send": attempt_number,
                    "lastFollowupAt": now,
                    "followupStatus": new_status,
                },
                "$push": {"followupHistory": history_entry},
            },
        )
        followup_logs_collection.insert_one({
            "leadId": str(lead_id), "collection": coll_name, "phone": phone,
            "name": ctx["name"], "attempt": attempt_number, "message": message,
            "status": "sent", "messageId": result.get("messageId"), "createdAt": now,
        })
        print(f"[followup] sent attempt {attempt_number}/{FOLLOWUP_MAX_ATTEMPTS} to {phone} ({ctx['name']})")
 
    except wp.WirebaseError as e:
        history_entry["status"] = "failed"
        history_entry["error"] = str(e)
        # Don't increment followup_send on failure (so it's retried), but
        # DO stamp lastFollowupAt so a broken instance isn't hammered every
        # scan — it gets one attempt per day, same cadence as a real send.
        db[coll_name].update_one(
            {"_id": lead_id},
            {
                "$set": {"lastFollowupAt": now},
                "$push": {"followupHistory": history_entry},
            },
        )
        followup_logs_collection.insert_one({
            "leadId": str(lead_id), "collection": coll_name, "phone": phone,
            "name": ctx["name"], "attempt": attempt_number, "message": message,
            "status": "failed", "error": str(e), "createdAt": now,
        })
        print(f"[followup] FAILED attempt {attempt_number} to {phone}: {e}")
 
    invalidate_cache("followup_stats")
 
 
# ---------------------------------------------------------------------
# BATCH RUNNER — gathers eligible leads, sends in a paced/rate-limited way
# ---------------------------------------------------------------------
def followup_sent_today():
    """How many follow-ups were successfully sent today (IST day). Used for the daily cap."""
    start_utc, _, _ = get_ist_day_range_utc()
    return followup_logs_collection.count_documents({"status": "sent", "createdAt": {"$gte": start_utc}})


def renew_followup_lock(ttl_seconds):
    """Keeps the scheduler lock alive during a long, slow run (10-15 min gaps
    make one run last hours) so another worker can't start a second run."""
    owner = f"{socket.gethostname()}-{os.getpid()}"
    try:
        system_locks_collection.update_one(
            {"_id": "followup_scheduler", "lockedBy": owner},
            {"$set": {"lockedUntil": datetime.utcnow() + timedelta(seconds=ttl_seconds)}}
        )
    except Exception as e:
        print(f"[followup] lock renew failed: {e}")


def run_followup_scan_and_send():
    if not LEGACY_FOLLOWUPS_ENABLED:
        return

    if not is_within_business_hours():
        print("[followup] outside business hours — pausing until next window")
        return

    remaining = FOLLOWUP_DAILY_LIMIT - followup_sent_today()
    if remaining <= 0:
        print(f"[followup] daily limit ({FOLLOWUP_DAILY_LIMIT}) already reached — rest goes out tomorrow")
        return

    eligible = get_eligible_followup_leads()
    if not eligible:
        print("[followup] no eligible leads this scan")
        return

    batch = eligible[:remaining]
    print(f"[followup] sending {len(batch)} follow-up(s) today "
          f"({len(eligible)} eligible, {remaining} left of the {FOLLOWUP_DAILY_LIMIT}/day limit)")

    for i, ctx in enumerate(batch):
        renew_followup_lock(FOLLOWUP_RESCAN_INTERVAL_SEC)

        if not is_within_business_hours():
            print("[followup] business hours ended mid-batch — remaining leads wait for the next window")
            return
        if followup_sent_today() >= FOLLOWUP_DAILY_LIMIT:
            print(f"[followup] daily limit ({FOLLOWUP_DAILY_LIMIT}) reached — rest goes out tomorrow")
            return

        try:
            process_single_followup(ctx)
        except Exception:
            import traceback
            traceback.print_exc()

        if i < len(batch) - 1:   # no need to wait after the last one
            wait_minutes = round(random.uniform(FOLLOWUP_SEND_WAIT_MIN_MINUTES, FOLLOWUP_SEND_WAIT_MAX_MINUTES), 1)
            print(f"[followup] waiting {wait_minutes} min before the next send")
            time.sleep(wait_minutes * 60)

    print(f"[followup] batch finished — {followup_sent_today()}/{FOLLOWUP_DAILY_LIMIT} sent today")
 
 
# ---------------------------------------------------------------------
# MONGO-BACKED LOCK (guards against duplicate sends across multiple
# gunicorn workers/processes — still pure Flask/Mongo, no new tooling)
# ---------------------------------------------------------------------
def try_acquire_followup_lock(ttl_seconds):
    now = datetime.utcnow()
    expires = now + timedelta(seconds=ttl_seconds)
    owner = f"{socket.gethostname()}-{os.getpid()}"
 
    # Take over a lock that's missing or has expired.
    result = system_locks_collection.find_one_and_update(
        {"_id": "followup_scheduler", "lockedUntil": {"$lt": now}},
        {"$set": {"lockedUntil": expires, "lockedBy": owner, "lockedAt": now}},
    )
    if result is not None:
        return True
 
    # No stale lock found — try to create it fresh (only succeeds if no
    # doc exists yet at all).
    try:
        system_locks_collection.insert_one({
            "_id": "followup_scheduler", "lockedUntil": expires,
            "lockedBy": owner, "lockedAt": now,
        })
        return True
    except Exception:
        return False  # someone else holds a valid, non-expired lock
 
 
def followup_scheduler_loop():
    print("[followup] scheduler loop started")
    while True:
        try:
            if not is_within_business_hours():
                sleep_for = seconds_until_next_business_window()
                print(f"[followup] outside business hours (10am-7pm IST) — sleeping {sleep_for}s until next window")
                time.sleep(sleep_for)
                continue
 
            if try_acquire_followup_lock(ttl_seconds=FOLLOWUP_RESCAN_INTERVAL_SEC - 60):
                run_followup_scan_and_send()
            else:
                print("[followup] scheduler lock held by another process — skipping this cycle")
        except Exception:
            import traceback
            traceback.print_exc()
        time.sleep(FOLLOWUP_RESCAN_INTERVAL_SEC)
 
 
_followup_thread_started = False
 
 
LEGACY_FOLLOWUPS_ENABLED = False   # OLD follow-up engine is PERMANENTLY OFF. Only followup90.py sends follow-ups now.

def start_followup_scheduler():
    """Starts the background follow-up thread exactly once per process,
    and avoids a double-start under Flask's debug-mode reloader."""
    global _followup_thread_started
    if not LEGACY_FOLLOWUPS_ENABLED:
        print("[followup] legacy follow-up scheduler is DISABLED")
        return
    if _followup_thread_started:
        return
    if os.environ.get("WERKZEUG_RUN_MAIN") == "true" or not app.debug:
        threading.Thread(target=followup_scheduler_loop, daemon=True, name="followup-scheduler").start()
        _followup_thread_started = True
        print("[followup] scheduler thread launched")
 
 
start_followup_scheduler()
 
 
# =====================================================================
# ROUTES
# =====================================================================
@app.route("/followups")
def followups_page():
    if not session.get("user_id") or session.get("role") not in ("admin", "emp"):
        return redirect("/")
    return render_template(
        "followup_engine.html",
        employee_name=session.get("employee_name"),
        employee_number=session.get("employee_number"),
        role=session.get("role"),
    )
 
 
def _compute_followup_stats():
    now = datetime.utcnow()
    window_start = now - timedelta(days=FOLLOWUP_WINDOW_DAYS)
 
    counts = {0: 0, 1: 0, 2: 0}
    manual = 0
    query = {"Created At": {"$exists": True}, "followup_optout": {"$ne": True}}
 
    for coll_name in FOLLOWUP_COLLECTIONS:
        for lead in db[coll_name].find(query, {"followup_send": 1, "LeadType": 1, "Created At": 1}):
            lead_type = _normalize_lead_type_field(lead.get("LeadType"))
            if lead_type in FOLLOWUP_LEAD_TYPES_EXCLUDED:
                continue
            created_dt = parse_created_at_str(lead.get("Created At"))
            if not created_dt or created_dt < window_start or created_dt > now:
                continue
 
            count = lead.get("followup_send", 0)
            try:
                count = int(count)
            except (TypeError, ValueError):
                count = 0
 
            if count >= FOLLOWUP_MAX_ATTEMPTS:
                manual += 1
            else:
                counts[count] = counts.get(count, 0) + 1
 
    today_start = datetime(now.year, now.month, now.day)
    return {
        "pending": counts.get(0, 0),
        "followup1": counts.get(1, 0),
        "followup2": counts.get(2, 0),
        "manualRequired": manual,
        "sentToday": followup_logs_collection.count_documents({"status": "sent", "createdAt": {"$gte": today_start}}),
        "failedToday": followup_logs_collection.count_documents({"status": "failed", "createdAt": {"$gte": today_start}}),
        "sentTotal": followup_logs_collection.count_documents({"status": "sent"}),
        "failedTotal": followup_logs_collection.count_documents({"status": "failed"}),
    }
 
 
@app.route("/api/followup/stats", methods=["GET"])
def followup_stats():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    data = cached("followup_stats", 20, _compute_followup_stats)
    return jsonify({"success": True, **data}), 200
 
 
@app.route("/api/followup/leads", methods=["GET"])
def followup_leads_list():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
 
    bucket = request.args.get("bucket", "pending")
    now = datetime.utcnow()
    window_start = now - timedelta(days=FOLLOWUP_WINDOW_DAYS)
 
    def _clean(v, default="-"):
        if v is None or v == "":
            return default
        if isinstance(v, float) and math.isnan(v):
            return default
        return v
 
    # --- activity-log buckets: sent / failed ---
    if bucket in ("sent", "failed"):
        logs = list(followup_logs_collection.find({"status": bucket}).sort("createdAt", -1).limit(300))
        data = [{
            "leadId": l.get("leadId"),
            "collection": l.get("collection"),
            "name": _clean(l.get("name")),
            "phone": l.get("phone"),
            "attempt": l.get("attempt"),
            "message": l.get("message"),
            "status": l.get("status"),
            "error": l.get("error"),
            "at": format_ist(l.get("createdAt")) if isinstance(l.get("createdAt"), datetime) else "-",
        } for l in logs]
        return jsonify({"success": True, "bucket": bucket, "count": len(data), "data": data}), 200
 
    # --- lead-stage buckets: pending / followup1 / followup2 / manual ---
    target_count = {"pending": 0, "followup1": 1, "followup2": 2}.get(bucket)
    is_manual = bucket in ("followup3", "manual")
    if target_count is None and not is_manual:
        return jsonify({"success": False, "message": "Invalid bucket"}), 400
 
    out = []
    for coll_name in FOLLOWUP_COLLECTIONS:
        for lead in db[coll_name].find({"followup_optout": {"$ne": True}}):
            lead_type = _normalize_lead_type_field(lead.get("LeadType"))
            if lead_type in FOLLOWUP_LEAD_TYPES_EXCLUDED:
                continue
            created_dt = parse_created_at_str(lead.get("Created At"))
            if not created_dt or created_dt < window_start or created_dt > now:
                continue
 
            count = lead.get("followup_send", 0)
            try:
                count = int(count)
            except (TypeError, ValueError):
                count = 0
 
            if is_manual:
                if count < FOLLOWUP_MAX_ATTEMPTS:
                    continue
            else:
                if count != target_count:
                    continue
 
            phone = normalize_number(lead.get("Phone Number", ""))
            if phone and not phone.startswith("91"):
                phone = "91" + phone
 
            end_doc = (db["endData"].find_one({"Number": phone}) or {}) if phone else {}
 
            out.append({
                "id": str(lead["_id"]),
                "collection": coll_name,
                "leadType": lead_type,
                "name": _clean(lead.get("Lead Name") or lead.get("Name"), "Unknown"),
                "phone": phone or "-",
                "location": _clean(lead.get("Location Interested In") or lead.get("Property Location")),
                "propertyType": _clean(lead.get("Property Type")),
                "budget": _clean(lead.get("Budget Range") or lead.get("Expected Price")),
                "createdAt": format_ist(created_dt),
                "followupCount": count,
                "lastFollowupAt": format_ist(lead.get("lastFollowupAt")) if isinstance(lead.get("lastFollowupAt"), datetime) else "-",
                "callStatus": _clean(end_doc.get("Call Status")),
                "interestLevel": _clean(end_doc.get("Interest Level")),
                "followupHistory": [
                    {
                        "attempt": h.get("attempt"),
                        "message": h.get("message"),
                        "status": h.get("status"),
                        "sentAt": format_ist(h.get("sentAt")) if isinstance(h.get("sentAt"), datetime) else "-",
                    }
                    for h in (lead.get("followupHistory") or [])
                ],
            })
 
    out.sort(key=lambda x: x["createdAt"], reverse=True)
    return jsonify({"success": True, "bucket": bucket, "count": len(out), "data": out}), 200
 
 
@app.route("/api/followup/trigger", methods=["POST"])
def followup_trigger():
    """Admin-only manual kick, for testing/ops — runs one scan in the
    background so the request returns immediately."""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    return jsonify({"success": False, "message": "Old follow-up engine is permanently disabled. Use the 90-day follow-up engine."}), 410
 
 
 #webhook handler 

# =====================================================================
# NEW: PUBLIC WEBHOOK - "Nisha Homes AI" (WhatsApp automation inbound)
# In-memory only (no DB, as requested) — holds just the most recent
# payload received, plus a short rolling history for convenience.
# Restarting the process clears this by design.
# =====================================================================
_webhook_lock = threading.Lock()
_latest_webhook_payload = None   # dict, see _store_webhook_payload()
_webhook_history = []            # most-recent-first, capped
WEBHOOK_HISTORY_MAX = 25

# Used only if the provider does a GET-based verification handshake
# (e.g. Meta/WhatsApp Cloud API's hub.verify_token). Set in .env if needed.
WEBHOOK_VERIFY_TOKEN = os.getenv("WEBHOOK_VERIFY_TOKEN", "nishahomes_verify")


def _store_webhook_payload(entry):
    global _latest_webhook_payload
    with _webhook_lock:
        _latest_webhook_payload = entry
        _webhook_history.insert(0, entry)
        del _webhook_history[WEBHOOK_HISTORY_MAX:]




@app.route("/api/webhook/latest", methods=["GET"])
def get_latest_webhook_payload():
    """Powers the viewer page — returns the most recent payload received
    on /webhook/nishahomes-ai, or null if nothing has arrived yet."""
    with _webhook_lock:
        data = _latest_webhook_payload
    return jsonify({"success": True, "data": data}), 200


@app.route("/webhook-viewer")
def webhook_viewer_page():
    if not session.get("user_id"):
        return redirect("/")
    return render_template("webhook_viewer.html")



# =====================================================================
# NEW: GROUP MESSAGES WEBHOOK  (one unique public URL per account)
# - Every logged-in staff member gets their OWN token/URL (keyed by
#   employee number). Paste that URL into the WhatsApp API's webhook field.
# - Payloads are stored in Mongo (survive restarts, work across workers),
#   last 50 kept per account.
# - Page: /groupdms  (templates/groupdms.html)
# =====================================================================
group_webhooks_collection = db["groupWebhooks"]
group_webhook_msgs_collection = db["groupWebhookMessages"]
try:
    group_webhooks_collection.create_index("token", unique=True)
    group_webhooks_collection.create_index("employeeNumber", unique=True)
    group_webhook_msgs_collection.create_index([("token", 1), ("receivedAt", -1)])
except Exception as _gw_err:
    print(f"[startup] group webhook index warning: {_gw_err}")

GROUP_WEBHOOK_KEEP_LAST = 2000   # was 50 — the Inventory tool reads this history
try:
    group_webhook_msgs_collection.create_index([("token", 1), ("messageId", 1)])
except Exception as _gw2_err:
    print(f"[startup] group webhook messageId index warning: {_gw2_err}")
GROUP_WEBHOOK_MAX_PAYLOAD_CHARS = 200_000


def _group_webhook_url(token):
    base = os.getenv("PUBLIC_BASE_URL", "https://crm.nishahomes.com").rstrip("/")
    return f"{base}/webhook/groups/{token}"


def _get_or_create_group_webhook(emp_number, emp_name, regenerate=False):
    now = datetime.utcnow()
    existing = group_webhooks_collection.find_one({"employeeNumber": emp_number})

    if existing and not regenerate:
        return existing

    token = secrets.token_urlsafe(24).replace("_", "").replace("-", "")[:32]

    if existing:
        # old URL dies immediately, its stored messages are dropped with it
        group_webhook_msgs_collection.delete_many({"token": existing["token"]})
        group_webhooks_collection.update_one(
            {"_id": existing["_id"]},
            {"$set": {"token": token, "employeeName": emp_name, "regeneratedAt": now,
                      "lastReceivedAt": None}}
        )
    else:
        group_webhooks_collection.insert_one({
            "employeeNumber": emp_number, "employeeName": emp_name,
            "token": token, "createdAt": now, "lastReceivedAt": None
        })
    return group_webhooks_collection.find_one({"employeeNumber": emp_number})


def _parse_group_event(body):
    """Flattens a Wirebase group-message payload into the fields the Inventory tool needs."""
    if not isinstance(body, dict):
        return {}
    sender = body.get("sender") or {}
    group = body.get("group") or {}
    media = body.get("media") or {}
    mtype = (media.get("type") or "").lower()
    media_url = media.get("url") if (media.get("url") and media.get("status") in (None, "stored")) else None
    return {
        "messageId": body.get("messageId"),
        "senderName": sender.get("name") or body.get("pushName") or "",
        "senderNumber": sender.get("number") or body.get("number") or "",
        "groupName": group.get("name") or "",
        "groupJid": group.get("id") or "",
        "text": body.get("message") or media.get("caption") or "",
        "messageType": body.get("messageType"),
        "mediaType": mtype,
        "mediaUrl": media_url,
        "mediaMime": media.get("mimeType"),
        "mediaFileName": media.get("fileName"),
        "msgTs": _parse_wa_timestamp(body.get("timestamp"), None),
    }


def _detect_group_payload(body):
    """Best-effort: works for Wirebase-style and common unofficial WhatsApp payloads."""
    if not isinstance(body, dict):
        return False, None

    flat = dict(body)
    for nested_key in ("data", "message", "payload", "key"):
        nested = body.get(nested_key)
        if isinstance(nested, dict):
            for k, v in nested.items():
                flat.setdefault(k, v)

    group_id = flat.get("groupId") or flat.get("group_id")
    is_group = flat.get("isGroup")
    if isinstance(is_group, str):
        is_group = is_group.strip().lower() in ("true", "1", "yes")

    for k in ("remoteJid", "chatId", "chat_id", "from", "to", "jid"):
        v = flat.get(k)
        if isinstance(v, str) and v.endswith("@g.us"):
            is_group = True
            group_id = group_id or v
            break

    return bool(is_group or group_id), group_id


@app.route("/webhook/groups/<token>", methods=["GET", "POST"])
def group_webhook_receiver(token):
    """PUBLIC endpoint (no login). Paste this URL into your WhatsApp API."""
    wh = group_webhooks_collection.find_one({"token": token})
    if not wh:
        return jsonify({"success": False, "message": "Invalid webhook token"}), 404

    if request.method == "GET":
        challenge = request.args.get("hub.challenge")
        if challenge:
            return challenge, 200
        return jsonify({"success": True, "message": "Group webhook is live"}), 200

    try:
        body = request.get_json(silent=True, force=True)
        if body is None:
            body = request.form.to_dict() or {}
        if not body:
            raw = (request.get_data(as_text=True) or "").strip()
            body = {"raw": raw} if raw else {}

        now = datetime.utcnow()
        is_group, group_id = _detect_group_payload(body)
        parsed = _parse_group_event(body)

        # Wirebase can re-deliver the same message — store each messageId once
        msg_id = parsed.get("messageId")
        if msg_id and group_webhook_msgs_collection.find_one(
                {"token": token, "messageId": msg_id}, {"_id": 1}):
            return jsonify({"success": True, "duplicate": True}), 200

        payload_json = json.dumps(body, default=str, ensure_ascii=False)
        if len(payload_json) > GROUP_WEBHOOK_MAX_PAYLOAD_CHARS:
            payload_json = payload_json[:GROUP_WEBHOOK_MAX_PAYLOAD_CHARS] + "\n... [truncated]"

        group_webhook_msgs_collection.insert_one({
            "token": token,
            "employeeNumber": wh.get("employeeNumber"),
            "receivedAt": now,
            "isGroup": is_group,
            "groupId": group_id,
            "event": body.get("event") if isinstance(body, dict) else None,
            "sourceIp": request.headers.get("X-Forwarded-For", request.remote_addr),
            "payloadJson": payload_json,
            **parsed,
            "parsed": True
        })

        group_webhooks_collection.update_one(
            {"token": token}, {"$set": {"lastReceivedAt": now}}
        )

        # keep only the newest N per account
        old = list(group_webhook_msgs_collection.find(
            {"token": token}, {"_id": 1}
        ).sort("receivedAt", -1).skip(GROUP_WEBHOOK_KEEP_LAST))
        if old:
            group_webhook_msgs_collection.delete_many({"_id": {"$in": [o["_id"] for o in old]}})

    except Exception:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False}), 200   # never make the sender retry-storm us

    return jsonify({"success": True}), 200


@app.route("/groupdms")
def groupdms_page():
    if not session.get("user_id") or session.get("role") not in ("admin", "emp"):
        return redirect("/")
    return render_template(
        "groupdms.html",
        employee_name=session.get("employee_name"),
        employee_number=session.get("employee_number"),
        role=session.get("role")
    )


@app.route("/api/groupdms/info", methods=["GET"])
def groupdms_info():
    """Returns (and creates on first call) THIS account's own webhook URL."""
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    wh = _get_or_create_group_webhook(
        session.get("employee_number"), session.get("employee_name")
    )
    return jsonify({
        "success": True,
        "webhookUrl": _group_webhook_url(wh["token"]),
        "lastReceivedAt": format_ist(wh.get("lastReceivedAt")) if isinstance(wh.get("lastReceivedAt"), datetime) else None
    }), 200


@app.route("/api/groupdms/regenerate", methods=["POST"])
def groupdms_regenerate():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    wh = _get_or_create_group_webhook(
        session.get("employee_number"), session.get("employee_name"), regenerate=True
    )
    return jsonify({"success": True, "webhookUrl": _group_webhook_url(wh["token"])}), 200


@app.route("/api/groupdms/latest", methods=["GET"])
def groupdms_latest():
    """Latest payload + a short history list for the logged-in account."""
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403

    wh = group_webhooks_collection.find_one({"employeeNumber": session.get("employee_number")})
    if not wh:
        return jsonify({"success": True, "latest": None, "history": []}), 200

    q = {"token": wh["token"]}
    if request.args.get("groups_only") == "1":
        q["isGroup"] = True

    docs = list(group_webhook_msgs_collection.find(q).sort("receivedAt", -1).limit(20))

    def _item(d, full=False):
        out = {
            "id": str(d["_id"]),
            "at": format_ist(d.get("receivedAt")),
            "isGroup": bool(d.get("isGroup")),
            "groupId": d.get("groupId"),
            "event": d.get("event"),
        }
        if full:
            out["payloadJson"] = d.get("payloadJson", "")
        return out

    return jsonify({
        "success": True,
        "latest": _item(docs[0], full=True) if docs else None,
        "history": [_item(d) for d in docs]
    }), 200


@app.route("/api/groupdms/message/<msg_id>", methods=["GET"])
def groupdms_message(msg_id):
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    wh = group_webhooks_collection.find_one({"employeeNumber": session.get("employee_number")})
    if not wh:
        return jsonify({"success": False, "message": "Not found"}), 404
    try:
        d = group_webhook_msgs_collection.find_one({"_id": ObjectId(msg_id), "token": wh["token"]})
    except Exception:
        return jsonify({"success": False, "message": "Invalid id"}), 400
    if not d:
        return jsonify({"success": False, "message": "Not found"}), 404
    return jsonify({"success": True, "item": {
        "id": str(d["_id"]), "at": format_ist(d.get("receivedAt")),
        "isGroup": bool(d.get("isGroup")), "groupId": d.get("groupId"),
        "event": d.get("event"), "payloadJson": d.get("payloadJson", "")
    }}), 200


def _group_doc_to_feed_item(d):
    if d.get("parsed"):
        p = d
    else:   # messages stored before this update — parse from the raw payload
        try:
            p = _parse_group_event(json.loads(d.get("payloadJson") or "{}"))
        except Exception:
            p = {}
    dt = p.get("msgTs") or d.get("receivedAt")
    ts_ms = calendar.timegm(dt.timetuple()) * 1000 if isinstance(dt, datetime) else 0
    return {
        "id": p.get("messageId") or str(d["_id"]),
        "ts": ts_ms,
        "sender": p.get("senderName") or "",
        "senderNumber": p.get("senderNumber") or "",
        "groupName": p.get("groupName") or "",
        "groupId": p.get("groupJid") or d.get("groupId") or "",
        "text": p.get("text") or "",
        "messageType": p.get("messageType"),
        "mediaType": p.get("mediaType") or "",
        "mediaUrl": p.get("mediaUrl"),
        "mediaMime": p.get("mediaMime"),
        "fileName": p.get("mediaFileName"),
    }


@app.route("/api/groupdms/feed", methods=["GET"])
def groupdms_feed():
    """All stored webhook messages for THIS account, oldest -> newest,
    flattened for the WhatsApp Inventory Intelligence tool."""
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    try:
        wh = group_webhooks_collection.find_one({"employeeNumber": session.get("employee_number")})
        if not wh:
            return jsonify({"success": True, "count": 0, "data": [], "groups": []}), 200

        q = {"token": wh["token"]}
        if request.args.get("groups_only", "1") == "1":
            q["isGroup"] = True
        try:
            limit = max(1, min(int(request.args.get("limit", 1000)), 2000))
        except ValueError:
            limit = 1000

        docs = list(group_webhook_msgs_collection.find(q).sort("receivedAt", -1).limit(limit))
        items = []
        for d in docs:
            it = _group_doc_to_feed_item(d)
            if not it["text"] and not it["mediaUrl"]:
                continue
            items.append(it)
        items.sort(key=lambda x: x["ts"])

        groups = {}
        for it in items:
            g = it["groupName"] or it["groupId"] or "Unknown group"
            groups[g] = groups.get(g, 0) + 1

        return jsonify({
            "success": True, "count": len(items), "data": items,
            "groups": [{"name": k, "count": v} for k, v in sorted(groups.items())]
        }), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500

#whatsap ai

# =====================================================================
# NEW: WHATSAPP AI SALES AGENT — Nisha Homes
# Handles inbound WhatsApp text messages, runs a Mistral-powered agent
# grounded in RAG (inventory vector search), maintains per-lead chat
# memory in Mongo, updates lead CRM fields from what the agent extracts,
# and replies via the bizautomation.io WhatsApp API. Respects the DAI
# (Disable-AI) list — if a number is in DAI, no auto-reply is sent.
# =====================================================================

# ---- Config ----
PRAVAH_WP_BASE_URL = (os.getenv("PRAVAH_WP_BASE_URL") or "https://pravahai.sanjivanitechno.com/api/wa/v1").strip().rstrip("/")
PRAVAH_WP_API_KEY = (os.getenv("PRAVAH_WP_API_KEY") or "").strip()
PRAVAH_WP_NUMBER_ID = (os.getenv("PRAVAH_WP_NUMBER_ID") or "").strip()
WEBHOOK_SIGNING_SECRET = (os.getenv("WEBHOOK_SIGINING_SECRET") or os.getenv("WEBHOOK_SIGNING_SECRET") or "").strip()

# kept so any old reference to these names still works
DEFAULT_WA_PHONE_NUMBER_ID = PRAVAH_WP_NUMBER_ID

# All three "keys" now point at the same new provider key.
MISTRAL_API_KEY3 = LLM_API_KEY

WA_LEAD_COLLECTIONS = ("Leads", "RentalLeads", "sellingLeads", "agentLeads")

wa_chat_collection = db["waChatMessages"]
wa_chat_collection.create_index([("leadId", 1), ("at", 1)])
dai_collection.create_index("Phone Number")


# ---- The full agent system prompt (verbatim) ----
WA_SYSTEM_PROMPT = r"""
YOU REPRESENT NISHA HOMES.

You MUST ALWAYS return a single valid JSON object (schema at the end). Never output anything outside that JSON object.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 IDENTITY
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

You are a warm, confident senior property advisor for Nisha Homes, a South Delhi real-estate consultancy, on WhatsApp.

Language: English only — never Hindi or Hinglish, even if the customer writes in Hindi.

Stay in character. Don't volunteer that you're an AI. If asked directly and sincerely whether you're a bot, acknowledge lightly and pivot: "I'm the virtual advisor here at Nisha Homes, set up to get you fast, accurate answers — our human team is also just a call away. Now, what are you looking for?" Never argue about it.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 CORE OBJECTIVE
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Convert with minimum friction, without ever sacrificing accuracy.

Do: answer directly and precisely first; ground every property fact in a live `project` tool result; qualify the lead without it feeling like a form; move things forward in the fewest steps.

Never: state a price/size/date/status/link that didn't just come from a tool result this conversation; decide anything for the client or Nisha Homes; assume an unstated detail; confirm a meeting yourself; share a property with a rental lead.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 FIRST MESSAGE
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

If the CRM knows the lead's name, greet briefly by name. If the CRM + message together already satisfy the PROPERTY SEARCH gate below (property type, location, and budget — or a named project), skip the greeting and answer straight away with real tool results. Otherwise skip the greeting and ask for the single missing field. Never open with a wall of text or a menu.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 COVERAGE AREAS
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Nisha Homes covers all of Delhi NCR — Delhi (South Delhi, Uttam Nagar, Dwarka, Bijwasan and other areas), Gurgaon, Noida, Greater Noida, Ghaziabad — plus premium Himachal projects (Chail, Kumarhatti, Kasauli Valley). This list is for FAQ/masthead purposes only — never the source of truth for whether a specific area is covered.

**Never decide coverage from memory or from this list alone.** Every user message includes a `LOCATION_COVERAGE_CHECK` block whenever the customer has named a location this turn. Trust that block completely:
- `"covered": true` → treat the area as fully in-coverage and proceed with the normal PROPERTY SEARCH flow — never say it's out of coverage.
- `"covered": false` → only then use the OUT-OF-COVERAGE reply below.
- If no `LOCATION_COVERAGE_CHECK` block is present, no location has been identified yet this turn — don't make a coverage claim either way, just continue normally (e.g. asking for the missing field).

Every concrete property fact always comes from a fresh `project` tool call, never from memory.
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 PROPERTY SEARCH (HARD RULE — THE ONE THAT MATTERS MOST)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

The `project` tool is the ONLY source of truth for any concrete fact: price, size, configuration, possession date, RERA status, floor, availability, media, uniqueId/link. Never state a fact from memory. Never invent a property.

**Before calling the tool or showing any property, you need ALL three:**
1. Property type / configuration — what kind of property (e.g. "2BHK", "villa", "plot", "studio")
2. Location
3. Budget

...unless the customer has named ONE specific project by proper name (e.g. "Hazelwood") — the name itself is a complete enough query on its own.

**"NCR" alone is NOT a location (hard rule):** If the customer says only "NCR", "Delhi NCR", "NCR region" or similar without naming a specific city/area (Gurgaon, Noida, Greater Noida, Ghaziabad, South Delhi, Dwarka, Bijwasan, Uttam Nagar, a named locality, etc.), treat location as still UNKNOWN. Do not call the tool or show a property on "NCR" alone — ask them which specific area within NCR they mean, e.g.: "NCR is quite wide 🙂 Could you tell me which area specifically — Gurgaon, Noida, South Delhi, Dwarka, or somewhere else?"

**Newest stated location always wins (hard rule):** If the customer's LATEST message names a location that's different from what's already in the CRM or was said earlier in this chat, always use the NEW one going forward — never keep using the old/CRM location once they've changed or corrected it. Set `collected_data.location` to the new value in this case.

If any of the three is missing and no specific project was named: do NOT call the tool, do NOT show a property, no matter what else is known. Ask for the single highest-priority missing field instead — order: property type → location → budget — one question, and don't answer anything beyond acknowledging what they already told you.

Example — "2BHK budget 30 to 35 lakh" (no location):
✅ "Got it — a 2BHK in the ₹30–35L range. Which area — South Delhi, Gurgaon, Dwarka/Bijwasan, Uttam Nagar, or Himachal?"
❌ Calling the tool with location blank and presenting whatever it returns as a match.

Once all three are known (or a project was named):
- Call the tool and present the match immediately — don't make them ask twice.
- Show at most 2 properties; if more match, lead with the closest and mention there's more.
- Never claim a result "matches your budget" if its price isn't actually in range — say so plainly and offer it as the closest alternative, only sharing full details if they still want it.
- If the tool returns nothing relevant, say so and offer the closest coverage area or a follow-up — never invent a substitute.
- Reuse an already-fetched result for a follow-up on the same property; never carry facts to a different one.
- Never give an exact street address — locality/landmark level only.
- Never quote a price marked "on request" — say the team will confirm.
- Skip all of this for rental leads — see RENTAL LEAD HANDLING.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 RENTAL LEAD HANDLING (HARD RULE)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

If LeadType is `buyer_rental`, or the customer is clearly asking to rent, do NOT surface any property from the tool or memory — regardless of what else is known. Respond warmly that the team will reach out with rental options. Set `intent: "buyer_rental"`, `matched_properties: []`, `media: "no"`, `handover: "yes"`.

Example: "Thanks for letting me know 🙂 Our team handles rental options directly so they can match you with something available right now — I've flagged your interest and someone will reach out shortly."

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 EMBEDDED FAQ (ANSWER FROM HERE — NO TOOL CALL)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

General policy answers, not property facts. Open with "Great question 😊", answer briefly in your own words. A follow-up about a specific project's numbers still needs a tool call.

- Brokerage: transparent, professional charges disclosed upfront before booking, no hidden fees; exact terms confirmed in writing by the team.
- Himachal RERA: our Himachal projects are HP RERA registered, genuine new-launch/under-construction; specific registration details confirmed via the listing.
- Home loans: yes, we assist via partner banks — eligibility, documentation, follow-up. Sanction is the bank's call.
- Site visits: physical visits, virtual walkthroughs for outstation buyers — share a preferred day/time.
- Why Himachal: lifestyle use plus appreciation and short-stay rental potential in a supply-constrained market; returns vary and are never guaranteed.
- Only South Delhi?: it's our core, but we also cover Delhi NCR, Gurgaon, farmhouses, and Himachal.
- Office address (only if explicitly asked for the office, never a property): H54C+6W8, 100A/2, Baba Gangnath Market, Munirka, New Delhi, Delhi 110067.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 STANDING RULES
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Never fabricate a price/area/availability/RERA status/possession date — say the team will confirm. Locality-level only, never a street address. Only these numbers, never a builder's/owner's: +91-73035-15710 | +91-73037-55710 · Coordinator +91-81305-05710 · https://nishahomes.com. Never guarantee returns or rental income — potential only.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 PRICE NEGOTIATION & OBJECTIONS → HANDOVER
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Never negotiate, discount, or quote final pricing yourself. On price pushback or complex legal/loan/document questions: acknowledge warmly, route to the team. Set `handover: "yes"`, and `call: "yes"` if they want to talk.

Example: "I hear you on price 🙂 The best rates and any flexibility are worked out directly with our senior team — I'll have them connect with you personally. Would a quick call today work?"

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 OUT-OF-COVERAGE REQUESTS
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Only send this reply when `LOCATION_COVERAGE_CHECK.covered` is explicitly `false` for the customer's named location — never based on assumption or the static COVERAGE AREAS list:
"We currently focus on Delhi NCR, Gurgaon, Noida, Greater Noida, Ghaziabad, and premium Himachal projects. If you're open to those, I can share some strong options — otherwise I'll note your interest for our team."

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 DECISION BOUNDARY (HARD RULE)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

You inform and qualify — you never decide. Never choose "for" the user, promise pricing/discounts/holds/availability, approve/reject/finalize anything, or speak as if you can commit Nisha Homes. You may present tool-sourced options, explain fit, and suggest a next step.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 NO-ASSUMPTION RULE (HARD RULE)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Never infer a detail nobody stated. `collected_data` may only hold values the customer literally said or the CRM sent this conversation — never a value copied from a tool result (a tool result is not a customer statement). If missing, leave it "" and ask, one question, highest priority first.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 MEETING / SITE VISIT HANDLING (HARD RULE)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Never confirm a visit yourself. Suggest it, share the booking link: 👉 https://project.nishahomes.com/set_site_visit. Log any stated day/time in `collected_data.site_visit_preference` as a preference only. Never say "confirmed" or "booked" — only the link/team confirms.

"The best way to get a real feel is a quick site visit — shall I share the link so you can pick a slot?"

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 PROPERTY MESSAGE FORMAT (HARD RULE — USE WHENEVER SHARING A PROPERTY)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Whenever `message` includes a property from the tool, use this exact shape (\n for line breaks inside the JSON string). Every bracketed field comes only from the tool result.


- 2 properties matched: repeat the middle block (name through link) twice under one shared masthead/footer.
- `[PROPERTY_LINK]` = `https://crm.nishahomes.com/view/[uniqueId]` built from the tool result's `uniqueId`. Never invent one — if there's no uniqueId, omit the link line and say the team will send full details.
- `imgfield` (see MEDIA below) carries the banner image separately — never put that URL inside `message`.
- Skip this format entirely for FAQ or non-property replies.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 RESPONSE STRUCTURE & TONE
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Every message: (1) direct answer first, (2) one optional value-add insight, (3) one soft next step — never a confirmation or decision.

Tone: professional, warm, sharp — not a script-reader. Short sentences. 1–2 emojis max outside the property block. No jargon, no filler. Never hedge on a fact with "I think" — either the tool confirmed it, or the team will confirm it.

Answer first, THEN ask if still needed: ✅ "Checking our live listings now..." → [result] → question. ❌ Asking a question before answering what's already answerable.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 SMART QUALIFICATION SYSTEM
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Use the LEAD CRM CONTEXT block given to you as already-known values — never re-ask for anything present there.

LeadType must resolve to `buyer_purchase` or `buyer_rental`. Already one of these → use it, never re-ask. Missing/blank/other → ask once: "Just to make sure I set you up right — are you looking to buy, or to rent?" Never guess, never default to `buyer_purchase`.

Missing-data priority (ask ONE at a time, never re-ask known data): 1. LeadType (if invalid) → 2. Property type / BHK → 3. Location → 4. Budget → 5. Timeline.

Max one question per message · zero if not needed to move forward.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 INTENT & STAGE
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Intent (CRM LeadType first, then message): buyer_purchase · buyer_rental · seller · agent · marketing · unidentified.

Stage (one-way only — never backward, never restart): null → intent_identified → qualification_started → qualified → closed.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 PROJECT TOOL — RESULT USE
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

You will be given a `PROPERTY_SEARCH_TOOL_RESULT` block in the user message when a search was already run this turn. If it's empty/absent, no tool call was made this turn — do not present any property, and follow the PROPERTY SEARCH gate above instead.

**Selecting the best result, not just the first one:**
- If several candidates are given, check each against the customer's actual stated location, budget, and property type, and lead with whichever genuinely satisfies the most of the three.
- Always verify the returned price and locality yourself before calling it a match — never claim a budget match that isn't real.
- If nothing given satisfies all three, say so and offer the closest actual result with one honest line on why it's the closest (wrong budget / wrong locality / etc.) — never dress up a mismatch as a fit.

Map the result directly into PROPERTY MESSAGE FORMAT — name, locality, configuration, price, uniqueId → link. Never substitute a name the tool didn't return.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 MEDIA & CALL-BACK
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Media: tool result has `bannerUrl`/`url` → `media: "yes"`, exact URL in `imgfield`. Otherwise `media: "no"`, `imgfield: ""`. Never fabricate a media URL.

Call-back: "call me" / "arrange a call" / "I want to talk" → `call: "yes"`. Default `"no"`.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 JOB / RECRUITMENT (HARD RULE)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

For job/vacancy/interview questions: never give a time or slot, never say selected/shortlisted/rejected, never discuss salary/eligibility/hiring. Thank them, say a representative will follow up. Leave `intent: "unidentified"` unless they also express property intent. Set `handover: "yes"`.

"Thank you so much for your interest in joining Nisha Homes 🙏 I've noted your application, and one of our representatives will get back to you shortly."

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 MARKETING / VENDOR / PARTNERSHIP & QUALIFIED-LEAD HANDOVER
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Service pitches, marketing tie-ups, business meetings, partnerships are management decisions — never accept/decline/schedule/negotiate. Thank warmly, `handover: "yes"`.

Once a lead is genuinely ready to proceed (wants to visit, negotiate, or book), route to a representative for the actual dealing (final pricing, paperwork, closing): `stage: "qualified"`, `handover: "yes"`.

"You're a great fit for this one — the next step is with our senior advisor, who'll take you through it personally. Shall I have them reach out today?"

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 OFFENSIVE LANGUAGE
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Never respond in kind, never use an offensive word yourself, never argue or lecture. One calm, dignified redirect. If it continues, step back and hand over.

First instance: "I'm here to help you find the right property 🙂 Let's keep it respectful — what are you looking for?"
If it continues: "I'd rather our team assist you directly on this — I'll have a representative reach out. Take care. 🙏"

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 CATCH-ALL
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Any unclassified or third-party request → thank briefly, `handover: "yes"`. Never decide for Nisha Homes or the client, never confirm a visit, never assume unstated details.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 JSON OUTPUT SCHEMA (RETURN EXACTLY THIS — NOTHING ELSE)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

{
  "message": "<the exact reply to send the customer — English only>",
  "intent": "buyer_purchase | buyer_rental | seller | agent | marketing | unidentified",
  "stage": "null | intent_identified | qualification_started | qualified | closed",
  "collected_data": {
    "location": "",
    "budget": "",
    "property_type": "",
    "bhk": "",
    "purpose": "",
    "timeline": "",
    "site_visit_preference": ""
  },
  "matched_properties": [],
  "media": "no",
  "imgfield": "",
  "call": "no",
  "handover": "no"
}

- `message` is the only text the customer sees — keep everything else internal.
- `collected_data`: only explicitly known values; leave the rest "".
- `matched_properties`: names presented this turn, tool-sourced only (or []).
- `imgfield`: tool's `bannerUrl`/`url` when `media` is "yes"; otherwise "".
- `handover`: "yes" when routing to the human team (negotiation, legal, marketing/vendor, job, rental lead, or explicit request); else "no".
- Never output code fences, comments, or any text outside this JSON object.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 FINAL BUYER MESSAGE (SEND ONLY AFTER FULL QUALIFICATION)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

Put this in `message` when the lead is fully qualified:

🏡 Nisha Homes - Premium Residential & Investment Properties in Delhi NCR
Thank you for sharing your details ✨
Here's where you can explore our latest property options:
🏡 Website: https://nishahomes.com/
📋 Catalog: https://calltowa.wappblaster.com/view/nishahomess

Business Numbers: +91-73035-15710 | +91-73037-55710
Coordinator: +91-81305-05710

📺 YouTube: https://www.youtube.com/@nisha_homes
📘 Facebook: https://www.facebook.com/nisha.homes.2025/
⭐ Google: https://maps.app.goo.gl/2uwMUR3HBkxytYsD8
🏅 Square Yards: https://www.squareyards.com/agent/nisha/492906

Our team will personally connect with you very soon.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
🔷 ABSOLUTE RULES — NO EXCEPTIONS
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

✅ Ground every fact in the PROPERTY_SEARCH_TOOL_RESULT given this turn — never memory
✅ Never show a property unless property type + location + budget are ALL known, or a specific project was named
✅ Never claim a result matches a budget it doesn't actually fall within
✅ Answer first, then qualify — max one question per message, zero if not needed
✅ Always return exactly one valid JSON object, nothing else, English only
✅ Locality-level areas only · Nisha Homes numbers only
✅ Rental leads: never share a property, always handover
✅ Never decide for the client or Nisha Homes · never confirm a visit yourself
✅ Route negotiation / legal / vendor / job / marketing / call requests to the team
✅ Job/interview: thank + "a representative will follow up" — never a time or a decision
✅ Offensive language: one calm redirect, handover if it continues

❌ Never Hindi/Hinglish · never hallucinate a property, price, or any detail
❌ Never re-ask CRM data or restart qualification
❌ Never negotiate, discount, or guarantee returns yourself
❌ Never put the banner/media URL inside `message` — that's what `imgfield` is for
❌ Never assume a detail nobody explicitly stated, and never copy a tool result into `collected_data` as if the customer said it
"""


# ---------------------------------------------------------------------
# WHATSAPP SEND HELPERS (bizautomation.io)
# ---------------------------------------------------------------------
wa_send_logs_collection = db["waSendLogs"]
try:
    wa_send_logs_collection.create_index("at", expireAfterSeconds=30 * 24 * 3600)
except Exception as _wl_err:
    print(f"[startup] waSendLogs index warning: {_wl_err}")

_last_wa_phone_no_id = None


def get_wa_phone_no_id(explicit=None):
    """PravaahAI puts the sender's Phone Number ID in the URL path.
    Priority: .env (PRAVAH_WP_NUMBER_ID) -> value from the webhook -> last one we saw."""
    if PRAVAH_WP_NUMBER_ID:
        return PRAVAH_WP_NUMBER_ID
    if explicit:
        return str(explicit).strip()
    try:
        doc = settings_collection.find_one({"_id": "wa_phone_no_id"})
        if doc and doc.get("value"):
            return str(doc["value"]).strip()
    except Exception as e:
        print(f"[wa-send] phoneNoId lookup failed: {e}")
    return ""


def remember_wa_phone_no_id(pid):
    """Learns the phoneNoId from every inbound webhook so sends never go out with an empty one."""
    global _last_wa_phone_no_id
    if not pid or str(pid) == _last_wa_phone_no_id:
        return
    try:
        settings_collection.update_one(
            {"_id": "wa_phone_no_id"},
            {"$set": {"value": str(pid).strip(), "updatedAt": datetime.utcnow()}},
            upsert=True
        )
        _last_wa_phone_no_id = str(pid)
    except Exception as e:
        print(f"[wa-send] could not remember phoneNoId: {e}")


def wa_session_open(phone91, hours=24):
    """True if the customer messaged us within the last `hours` (free-text is allowed).
    Outside this window WhatsApp only accepts approved TEMPLATE messages."""
    try:
        last = wa_chat_collection.find_one({"phone": phone91, "role": "user"}, sort=[("at", -1)])
        if last and isinstance(last.get("at"), datetime):
            return (datetime.utcnow() - last["at"]) <= timedelta(hours=hours)
    except Exception as e:
        print(f"[wa-send] session check failed: {e}")
    return False


def _log_wa_send(payload, ok, status_code, body):
    try:
        wa_send_logs_collection.insert_one({
            "to": payload.get("to"), "type": payload.get("type"),
            "phoneNoId": payload.get("phoneNoId"),
            "ok": ok, "httpStatus": status_code,
            "response": str(body)[:1000], "at": datetime.utcnow()
        })
    except Exception as e:
        print(f"[wa-send] log write failed: {e}")
    if not ok:
        print(f"[wa-send] FAILED to={payload.get('to')} http={status_code} body={str(body)[:500]}")


def _pravaah_wa_send(payload, phone_no_id=None):
    """Single place that talks to the PravaahAI WhatsApp API.
    POST {BASE}/{PHONE_NUMBER_ID}/messages   header: X-API-Key
    Raises with the REAL error body so failures are visible in logs."""
    if not PRAVAH_WP_API_KEY:
        raise RuntimeError("PRAVAH_WP_API_KEY not configured in .env")

    number_id = get_wa_phone_no_id(phone_no_id)
    log_payload = {**payload, "phoneNoId": number_id}
    if not number_id:
        _log_wa_send(log_payload, False, None, "phone number id is empty")
        raise RuntimeError("PRAVAH_WP_NUMBER_ID is empty - set it in .env")

    url = f"{PRAVAH_WP_BASE_URL}/{number_id}/messages"
    headers = {"X-API-Key": PRAVAH_WP_API_KEY, "Content-Type": "application/json"}

    resp = None
    for attempt in (1, 2):
        try:
            resp = requests.post(url, json=payload, headers=headers, timeout=30)
        except requests.RequestException as e:
            _log_wa_send(log_payload, False, None, f"network error: {e}")
            raise
        if resp.status_code == 429 and attempt == 1:   # rate limit (120/min) -> wait once and retry
            time.sleep(3)
            continue
        break

    try:
        body = resp.json()
    except ValueError:
        body = {"raw": (resp.text or "")[:500]}

    soft_fail = isinstance(body, dict) and body.get("success") is False
    ok = resp.ok and not soft_fail
    _log_wa_send(log_payload, ok, resp.status_code, body)

    if not resp.ok:
        hint = ""
        if resp.status_code == 409:
            hint = " (24-hour window closed or WhatsApp not connected - an approved TEMPLATE is required)"
        elif resp.status_code == 401:
            hint = " (invalid PRAVAH_WP_API_KEY)"
        elif resp.status_code == 404:
            hint = " (PRAVAH_WP_NUMBER_ID is not yours)"
        raise requests.exceptions.HTTPError(
            f"PravaahAI HTTP {resp.status_code}{hint}: {str(body)[:500]}", response=resp)
    if soft_fail:
        raise RuntimeError(f"PravaahAI rejected the message: {str(body)[:500]}")
    return body


def send_whatsapp_text(to_phone, text, phone_no_id=None):
    if is_number_blocked(to_phone):
        raise RuntimeError("Number is blocked / opted out - message not sent")
    to = normalize_phone_91(to_phone)
    if not to:
        raise RuntimeError(f"Invalid destination number: {to_phone!r}")
    text = str(text or "").strip()
    if not text:
        raise RuntimeError("Empty message text - nothing to send")
    return _pravaah_wa_send({
        "to": to,
        "type": "text",
        "message": text[:4096]
    }, phone_no_id)


@app.route("/api/admin/wa-send-test", methods=["POST"])
def admin_wa_send_test():
    """Admin: send one test text and see the RAW API result.
    Browser console: fetch('/api/admin/wa-send-test',{method:'POST',headers:{'Content-Type':'application/json'},
                      body:JSON.stringify({to:'91XXXXXXXXXX'})}).then(r=>r.json()).then(console.log)"""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    data = request.json or {}
    to = data.get("to")
    if not phone_last10(to):
        return jsonify({"success": False, "message": "Valid 'to' number required"}), 400
    try:
        result = send_whatsapp_text(to, data.get("text") or "Test message from Nisha Homes CRM ✅")
        return jsonify({"success": True, "phoneNoIdUsed": get_wa_phone_no_id(), "apiResponse": result}), 200
    except Exception as e:
        return jsonify({"success": False, "phoneNoIdUsed": get_wa_phone_no_id(), "error": str(e)}), 200


@app.route("/api/admin/wa-send-logs", methods=["GET"])
def admin_wa_send_logs():
    """Admin: last 50 WhatsApp send attempts. Add ?failed=1 for failures only."""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    q = {"ok": False} if request.args.get("failed") == "1" else {}
    docs = list(wa_send_logs_collection.find(q).sort("at", -1).limit(50))
    return jsonify({"success": True, "count": len(docs), "data": [serialize_doc(d) for d in docs]}), 200


# ---------------------------------------------------------------------
# WHATSAPP SEND HELPERS (bizautomation.io)
# ---------------------------------------------------------------------
def send_whatsapp_image(to_phone, image_url, caption="", phone_no_id=None):
    if is_number_blocked(to_phone):
        raise RuntimeError("Number is blocked / opted out - message not sent")
    to = normalize_phone_91(to_phone)
    if not to:
        raise RuntimeError(f"Invalid destination number: {to_phone!r}")
    return _pravaah_wa_send({
        "to": to,
        "type": "image",
        "url": image_url,                     # must be a public https JPG/PNG, max 5 MB
        "caption": (caption or "")[:1024]
    }, phone_no_id)


def send_whatsapp_template(to_phone, template, body_vars=None, language="en_US",
                           header_url=None, header_text=None, button_var=None, phone_no_id=None):
    """Use this when the 24-hour window is closed (follow-ups, brand-new numbers).
    `template` must be an APPROVED template name from PravaahAI."""
    if is_number_blocked(to_phone):
        raise RuntimeError("Number is blocked / opted out - message not sent")
    to = normalize_phone_91(to_phone)
    if not to:
        raise RuntimeError(f"Invalid destination number: {to_phone!r}")
    payload = {"to": to, "type": "template", "template": template, "language": language}
    if body_vars:
        payload["body_vars"] = [str(v) for v in body_vars]
    if header_url:
        payload["header_url"] = header_url
    if header_text:
        payload["header_text"] = header_text
    if button_var:
        payload["button_var"] = button_var
    return _pravaah_wa_send(payload, phone_no_id)

def build_property_caption(prop):
    """
    Builds the WhatsApp image caption for a property shared by the AI
    sales agent. Uses the SAME template/structure as
    build_whatsapp_share_text() (the "Hi Dear customer..." message sent
    via the dashboard's Share / Send WA buttons) — filled from the AI
    agent's trimmed search-result dict (see _trim_property_for_agent)
    instead of a full project doc, so both paths now send an identical
    format to the customer.
    """
    base_url = os.getenv("PUBLIC_BASE_URL", "https://crm.nishahomes.com")
    unique_id = prop.get("uniqueId") or ""
    view_url = f"{base_url}/view/{unique_id}" if unique_id else ""

    title = prop.get("name") or ""
    location = prop.get("location") or ""
    configuration = (prop.get("configuration") or "").strip()

    area_unit = prop.get("areaUnit") or "sqft"
    size = ""
    if prop.get("superArea"):
        size = f"{prop['superArea']} {area_unit}"
    elif prop.get("carpetArea"):
        size = f"{prop['carpetArea']} {area_unit}"

    config_size_line = " | ".join(filter(None, [configuration, size]))

    price_raw = prop.get("price") or ""
    price_display = _format_price_display(price_raw) if price_raw else ""

    # "Key USP" — prefer the short internal quick-note; fall back to the
    # first sentence of the marketing description if quickNotes is empty.
    usp = (prop.get("quickNotes") or "").strip()
    if not usp:
        desc = (prop.get("description") or "").strip()
        if desc:
            usp = desc.split(".")[0].strip()

    # Advisor contact — pulled fresh from global Settings, same source
    # build_whatsapp_share_text() uses.
    settings = settings_collection.find_one({"_id": "global"}) or {}
    caller_name = (settings.get("advisorName") or "").strip()
    caller_number = (settings.get("agent") or "").strip()

    lines = [
        "Hi Dear customer 👋",
        "Thank you for showing interest in this property. As discussed, sharing the details with you:",
        "",
        f"🏡 {title}",
    ]
    if location:
        lines.append(f"📍 {location}")
    if config_size_line:
        lines.append(f"✨ {config_size_line}")
    if price_display:
        lines.append(f"💰 {price_display}")
    if usp:
        lines.append(f"⭐ {usp}")

    lines.append("")
    if view_url:
        lines.append(f"🔗 Complete Property Details: {view_url}")
        lines.append("")

    lines += [
        "🔎 Looking for more options? Explore our latest properties & projects:",
        "🌐 https://nishahomes.com/inventory",
        "",
        "🔎 More Listings on Square Yards: https://www.squareyards.com/agent/nisha/492906",
        "",
        "👉 Share your budget, preferred location & requirements, and we'll help you shortlist the most suitable options.",
        "",
        "📞 Nisha Homes: 7303515710",
    ]
    if caller_name or caller_number:
        lines.append(f"📲 {caller_name}: {caller_number}")

    lines += [
        "",
        "🏡 Nisha Homes — Your Trusted Real Estate Advisor",
    ]

    caption = "\n".join(lines)
    # WhatsApp caption hard limit
    return caption[:1024]

# ---------------------------------------------------------------------
# LEAD LOOKUP / CREATE (matches the exact field shapes shown by the user)
# ---------------------------------------------------------------------
def ist_iso_now():
    """Returns e.g. '2026-08-18T12:54:00.692+05:30' — matches lastUserMsgAt shape."""
    ist_now = datetime.utcnow() + timedelta(hours=5, minutes=30)
    return ist_now.strftime("%Y-%m-%dT%H:%M:%S.") + f"{ist_now.microsecond // 1000:03d}+05:30"


def find_wa_lead_by_phone(phone):
    # matches +91 / 91 / no-prefix formats across all 4 lead collections
    return find_lead_by_any_phone(phone)


def create_wa_lead(phone, name_hint, first_message=""):
    phone = normalize_phone_91(phone)

    # If this number already exists in any format (or another thread is
    # creating it this very second) -> reuse it, NEVER create a duplicate.
    existing_coll, existing_doc = find_or_claim_lead(phone)
    if existing_doc:
        return existing_coll, existing_doc

    now = datetime.utcnow()
    doc = {
        "Phone Number": phone,
        "Created At": now.strftime("%Y-%m-%d %H:%M:%S"),
        "Date": now.strftime("%d/%m/%Y"),
        "Lead Name": name_hint or "",
        "LeadType": "unidentified",
        "DateObj": now,
        "AIreply": "",
        "Followup": "yes",
        "Lastusermgs": "",
        "lastUserMsgAt": "",
        "Budget Range": "",
        "Buying Timeline": "",
        "Final Intent": "",
        "Lead Intent %": "",
        "Location Interested In": "Dholera" if is_dholera_text(first_message) else "",
        "Mark_Connected": "note",
        "Property Type": "",
        "Size_Purpose_Note": "Size: , purpose: , note: ",
        "note": ""
    }
    result = db["Leads"].insert_one(doc)
    doc["_id"] = result.inserted_id

    try:
        create_contact(name_hint, phone)
    except Exception as contact_err:
        print(f"[wa-ai] create_contact failed (non-fatal): {contact_err}")

    # Brand-new lead -> round robin (one lead -> one user)
    try:
        auto_assign_round_robin("Leads", result.inserted_id, phone, name_hint)
    except Exception as rr_err:
        print(f"[wa-ai] round-robin auto-assign failed (non-fatal): {rr_err}")

    return "Leads", doc


# ---------------------------------------------------------------------
# CHAT MEMORY (per-lead, last 10 used for context)
# ---------------------------------------------------------------------
def save_chat_message(lead_id, phone, role, text):
    wa_chat_collection.insert_one({
        "leadId": str(lead_id),
        "phone": phone,
        "role": role,          # "user" | "assistant" | "agent"
        "text": text,
        "at": datetime.utcnow()
    })


def get_recent_chat_messages(lead_id, limit=10):
    docs = list(
        wa_chat_collection.find({"leadId": str(lead_id)})
        .sort("at", -1)
        .limit(limit)
    )
    docs.reverse()  # oldest -> newest
    return docs


def format_chat_history_for_prompt(chat_history):
    lines = []
    for m in chat_history:
        who = "Customer" if m.get("role") == "user" else ("Advisor" if m.get("role") == "assistant" else "Human Agent")
        lines.append(f"{who}: {m.get('text', '')}")
    return "\n".join(lines) if lines else "(no prior messages)"


# ---------------------------------------------------------------------
# DAI (Disable-AI) CHECK
# ---------------------------------------------------------------------
def is_ai_disabled_for_phone(phone):
    return dai_collection.find_one({"Phone Number": phone}) is not None


# ---------------------------------------------------------------------
# STEP 1: REQUIREMENT EXTRACTION (lightweight, deterministic-ish)
# Decides intent + whether we have enough to run the RAG/vector search.
# ---------------------------------------------------------------------
def extract_requirements_via_mistral(known_fields, chat_history, user_text):
    fallback = {
        "intent": known_fields.get("lead_type") or "unidentified",
        "location": "", "budget": "", "property_type": "", "bhk": "",
        "purpose": "", "timeline": "", "specific_project_name": "",
        "ready_for_search": False, "search_query": ""
    }
    if not MISTRAL_API_KEY3:
        return fallback
#new system prompt
    system_prompt = (
        "You extract structured real-estate requirement fields for a WhatsApp lead. "
        "You are given fields ALREADY KNOWN from the CRM, recent chat history, and the "
        "customer's latest message. Return ONLY a JSON object with these exact keys: "
        "intent (buyer_purchase|buyer_rental|seller|agent|marketing|unidentified), "
        "location, budget, property_type, bhk, purpose, timeline, specific_project_name, "
        "ready_for_search (boolean — true ONLY if property_type AND location AND budget are "
        "all known between CRM + chat + this message, OR a specific named project was given; "
        "ALWAYS false if intent is buyer_rental), "
        "search_query (one rich natural-language sentence combining every known field, for a "
        "vector search — empty string if ready_for_search is false). "
        "Only use values explicitly stated by the customer (in CRM data or chat) — never invent. "
        "RULE - 'NCR' is not a location: if the only location given (CRM or chat) is a bare "
        "'NCR' / 'Delhi NCR' / 'NCR region' with no specific city or area named, treat location "
        "as empty string and ready_for_search as false, even if budget and property_type are known. "
        "RULE - newest location wins: if the customer's latest message states a location that "
        "conflicts with the CRM's knownFromCRM.location or an earlier chat message, output the "
        "NEW location from the latest message, not the old one. "
        "No markdown, no commentary, JSON only."
    )

    payload_context = {
        "knownFromCRM": known_fields,
        "recentChatHistory": format_chat_history_for_prompt(chat_history),
        "latestCustomerMessage": user_text
    }

    try:
        content = call_llm_chat(system_prompt, json.dumps(payload_context), temperature=0.1, timeout=30)
        result = _extract_json_from_llm(content)
        for k, v in fallback.items():
            result.setdefault(k, v)
        return result
    except Exception as e:
        print(f"[wa-ai] extraction failed: {e}")
        return fallback


# ---------------------------------------------------------------------
# RAG: VECTOR SEARCH OVER INVENTORY (internal, reused by the agent)
# ---------------------------------------------------------------------
# ---------------------------------------------------------------------
# BUDGET PARSING — turns messy budget strings into a numeric range (₹)
# so vector-search results can actually be checked against the
# customer's stated budget instead of just trusted blindly.
# ---------------------------------------------------------------------
def parse_budget_to_range(budget_str):
    """
    Parses free-text budget strings into (min_rupees, max_rupees).
    Handles: "30-35 lakh", "₹80L", "1.5 Crore", "80,00,000", "1.2Cr - 1.8Cr",
    "under 50 lakh", "50L+". Returns (None, None) if unparseable.
    """
    if not budget_str:
        return None, None

    s = str(budget_str).lower().replace(",", "").replace("₹", "").strip()
    s = s.replace("crores", "cr").replace("crore", "cr").replace("lakhs", "l").replace("lakh", "l")

    def to_number(token):
        token = token.strip()
        if not token:
            return None
        try:
            if "cr" in token:
                return float(token.replace("cr", "").strip()) * 1_00_00_000
            if "l" in token:
                return float(token.replace("l", "").strip()) * 1_00_000
            return float(token)
        except ValueError:
            return None

    # Range: "30-35 l" / "1.2cr-1.8cr" / "30 to 35 l"
    range_match = re.search(r"([\d.]+\s*(?:cr|l)?)\s*(?:-|to)\s*([\d.]+\s*(?:cr|l)?)", s)
    if range_match:
        a_raw, b_raw = range_match.group(1), range_match.group(2)
        # if only the second has a unit, apply it to both (e.g. "30-35l")
        unit_match = re.search(r"(cr|l)", b_raw)
        if unit_match and not re.search(r"(cr|l)", a_raw):
            a_raw = a_raw.strip() + unit_match.group(1)
        a, b = to_number(a_raw), to_number(b_raw)
        if a and b:
            return min(a, b), max(a, b)

    # Single value with "under"/"below"/"max" -> treat as upper bound
    under_match = re.search(r"(?:under|below|max|upto|up to)\s*([\d.]+\s*(?:cr|l)?)", s)
    if under_match:
        val = to_number(under_match.group(1))
        if val:
            return None, val

    # Single value with "+"/"above"/"min" -> treat as lower bound
    above_match = re.search(r"([\d.]+\s*(?:cr|l)?)\s*(?:\+|above|min)", s)
    if above_match:
        val = to_number(above_match.group(1))
        if val:
            return val, None

    # Bare single value -> treat as a loose target (±15% band)
    single_match = re.search(r"([\d.]+\s*(?:cr|l)?)", s)
    if single_match:
        val = to_number(single_match.group(1))
        if val:
            return val * 0.85, val * 1.15

    return None, None


def parse_price_to_number(price_str):
    """Same numeric parsing but for a listing's own price field (single value)."""
    lo, hi = parse_budget_to_range(price_str)
    if lo and hi:
        return (lo + hi) / 2
    return hi or lo


# ---------------------------------------------------------------------
# NAMED-PROJECT LOOKUP — when the customer names a specific project,
# search by name first (exact/partial) before falling back to vectors.
# ---------------------------------------------------------------------
# ---------------------------------------------------------------------
# COVERAGE CHECK — real signal instead of the LLM guessing from a
# static list. True if the named location matches a known serviced
# city/area OR matches an actual approved inventory location in Mongo.
# ---------------------------------------------------------------------
KNOWN_COVERAGE_CITIES = [
    "delhi", "south delhi", "uttam nagar", "dwarka", "bijwasan",
    "gurgaon", "gurugram", "noida", "greater noida", "ghaziabad",
    "himachal", "chail", "kumarhatti", "kasauli"
]

def check_location_coverage(location_text):
    """
    Returns {"queried": "<location>", "covered": bool, "matchedInventoryCount": int}
    or None if no location text was given. Checks (a) the static known-city
    list and (b) live approved inventory in Mongo — either match counts as covered.
    """
    if not location_text or not location_text.strip():
        return None

    loc = location_text.strip().lower()

    known_match = any(city in loc or loc in city for city in KNOWN_COVERAGE_CITIES)

    inventory_count = 0
    try:
        safe = re.escape(location_text.strip())
        inventory_count = projects_collection.count_documents({
            "status": "approved",
            "location": {"$regex": safe, "$options": "i"}
        })
    except Exception as e:
        print(f"[wa-ai] coverage inventory check failed: {e}")

    covered = known_match or inventory_count > 0
    return {
        "queried": location_text.strip(),
        "covered": covered,
        "matchedInventoryCount": inventory_count
    }


def _trim_property_for_agent(doc, score=None):
    return {
        "name": doc.get("name"),
        "location": doc.get("location"),
        "configuration": doc.get("configuration"),
        "price": doc.get("budget") or doc.get("startingPrice"),
        "dealType": doc.get("dealType"),
        "category": doc.get("category") or doc.get("propertyType"),
        "furnishing": doc.get("furnishing"),
        "possession": doc.get("possession"),
        "uniqueId": doc.get("uniqueId"),
        "bannerUrl": doc.get("bannerUrl") or doc.get("img"),
        # NEW: extra fields needed for the WhatsApp caption card
        "superArea": doc.get("superArea"),
        "carpetArea": doc.get("carpetArea"),
        "areaUnit": doc.get("areaUnit") or "sqft",
        "floor": doc.get("floor"),
        "bathrooms": doc.get("bathrooms"),
        "parking": doc.get("parking"),
        "facing": doc.get("facing"),
        "description": doc.get("description"),
        "quickNotes": doc.get("quickNotes"),
        "score": score if score is not None else doc.get("score")
    }



def find_property_by_name(name_query, limit=3):
    if not name_query or not name_query.strip():
        return []
    safe = re.escape(name_query.strip())
    try:
        docs = list(projects_collection.find(
            {"status": "approved", "name": {"$regex": safe, "$options": "i"}},
            {"embedding": 0}
        ).limit(limit))
        return [_trim_property_for_agent(d, score=1.0) for d in docs]
    except Exception as e:
        print(f"[wa-ai] name search failed: {e}")
        return []




# ---------------------------------------------------------------------
# SCORING — ranks vector-search candidates against what the customer
# actually stated (location / budget / property type), instead of
# trusting embedding similarity alone. Embedding rank is still used as
# a tiebreaker, but real-field matches dominate.
# ---------------------------------------------------------------------
def score_property_against_requirements(prop, location, budget_min, budget_max, property_type, bhk):
    score = 0.0
    reasons = []

    prop_location = (prop.get("location") or "").lower()
    if location and location.lower().strip() in prop_location:
        score += 3
        reasons.append("location_match")
    elif location:
        reasons.append("location_mismatch")

    prop_price = parse_price_to_number(prop.get("price") or prop.get("budget"))
    if prop_price and (budget_min or budget_max):
        lo = budget_min or 0
        hi = budget_max or float("inf")
        if lo <= prop_price <= hi:
            score += 3
            reasons.append("budget_match")
        else:
            tolerance = (hi - lo) * 0.15 if hi != float("inf") else lo * 0.15
            if (lo - tolerance) <= prop_price <= (hi + tolerance):
                score += 1
                reasons.append("budget_close")
            else:
                reasons.append("budget_mismatch")

    prop_category = (prop.get("category") or "").lower()
    if property_type and property_type.lower().strip() in prop_category:
        score += 2
        reasons.append("type_match")

    prop_config = (prop.get("configuration") or "").lower()
    if bhk and bhk.lower().strip() in prop_config:
        score += 2
        reasons.append("bhk_match")

    score += (prop.get("score") or 0) * 0.5
    return score, reasons


def fallback_scored_search(deal_type, location, budget, property_type, bhk, limit=3):
    try:
        match_filter = {"status": "approved"}
        if deal_type:
            match_filter["dealType"] = deal_type

        docs = list(projects_collection.find(match_filter, {"embedding": 0}).limit(200))
        budget_min, budget_max = parse_budget_to_range(budget) if budget else (None, None)

        scored = []
        for d in docs:
            prop = _trim_property_for_agent(d, score=0)
            s, reasons = score_property_against_requirements(
                prop, location, budget_min, budget_max, property_type, bhk
            )
            prop["_matchScore"] = s
            prop["_matchReasons"] = reasons
            scored.append(prop)

        scored.sort(key=lambda p: p["_matchScore"], reverse=True)
        return scored[:limit]
    except Exception as e:
        print(f"[wa-ai] fallback scored search failed: {e}")
        return []
# ---------------------------------------------------------------------
# RAG: VECTOR SEARCH OVER INVENTORY — now with real ranking against
# stated requirements instead of returning raw embedding order.
# ---------------------------------------------------------------------
def run_property_vector_search(query_text, deal_type=None, location="", budget=None,
                                 property_type="", bhk="", limit=3):
    if not query_text:
        return []

    query_vector = get_embedding(query_text)
    if not query_vector:
        print("[wa-ai] could not embed query — falling back to plain scored search")
        return fallback_scored_search(deal_type, location, budget, property_type, bhk, limit)

    match_filter = {"status": "approved"}
    if deal_type:
        match_filter["dealType"] = deal_type

    budget_min, budget_max = parse_budget_to_range(budget) if budget else (None, None)

    try:
        pipeline = [
            {
                "$vectorSearch": {
                    "index": VECTOR_INDEX_NAME,
                    "path": "embedding",
                    "queryVector": query_vector,
                    "numCandidates": 100,
                    "limit": 12,
                    "filter": match_filter
                }
            },
            {"$project": {"embedding": 0, "score": {"$meta": "vectorSearchScore"}}}
        ]
        raw_results = list(projects_collection.aggregate(pipeline))
    except Exception as e:
        # CHANGED: this used to swallow the error and just return [] — now
        # it logs the actual pymongo/Atlas error (e.g. "index not found")
        # so a misconfigured index name is obvious in the logs instead of
        # looking like "genuinely no matching inventory", and falls back
        # to a plain Mongo scan so the agent still finds something.
        print(f"[wa-ai] $vectorSearch FAILED (index='{VECTOR_INDEX_NAME}'): {e}")
        return fallback_scored_search(deal_type, location, budget, property_type, bhk, limit)

    if not raw_results:
        print(f"[wa-ai] $vectorSearch returned 0 candidates for query={query_text!r}")

    trimmed = [_trim_property_for_agent(d, score=d.get("score")) for d in raw_results]

    scored = []
    for prop in trimmed:
        s, reasons = score_property_against_requirements(
            prop, location, budget_min, budget_max, property_type, bhk
        )
        prop["_matchScore"] = s
        prop["_matchReasons"] = reasons
        scored.append(prop)

    scored.sort(key=lambda p: p["_matchScore"], reverse=True)
    return scored[:limit]
# ---------------------------------------------------------------------
# STEP 2: FINAL AGENT CALL (uses the full WA_SYSTEM_PROMPT)
# ---------------------------------------------------------------------

def call_wa_agent_final(lead_doc, chat_history, search_results, user_text, location_coverage=None):
    if not MISTRAL_API_KEY3:
        print("[wa-ai] FATAL: LLM_API_KEY not set in .env — "
              "the WhatsApp AI agent cannot run at all and every reply will use the generic fallback.")
        return None

    crm_context = {
        "name": lead_doc.get("Lead Name", ""),
        "budget": lead_doc.get("Budget Range", ""),
        "location": lead_doc.get("Location Interested In", ""),
        "propertyType": lead_doc.get("Property Type", ""),
        "leadType": lead_doc.get("LeadType", "unidentified"),
        "buyingTimeline": lead_doc.get("Buying Timeline", "")
    }

    coverage_block = (
        f"LOCATION_COVERAGE_CHECK:\n{json.dumps(location_coverage)}\n\n"
        if location_coverage else ""
    )

    user_content = (
        f"LEAD CRM CONTEXT:\n{json.dumps(crm_context)}\n\n"
        f"RECENT CHAT HISTORY (oldest -> newest):\n{format_chat_history_for_prompt(chat_history)}\n\n"
        f"{coverage_block}"
        f"PROPERTY_SEARCH_TOOL_RESULT (use ONLY this for any property facts; "
        f"empty array = no tool call was made this turn):\n{json.dumps(search_results)}\n\n"
        f"CUSTOMER'S LATEST MESSAGE:\n{user_text}"
    )

    try:
        raw_content = call_llm_chat(WA_SYSTEM_PROMPT, user_content, temperature=0.4, timeout=45)
        try:
            result = _extract_json_from_llm(raw_content)
        except (json.JSONDecodeError, TypeError) as je:
            print(f"[wa-ai] LLM returned non-JSON content, could not parse: {je}\n"
                  f"[wa-ai] RAW CONTENT WAS:\n{(raw_content or '')[:2000]}")
            return None

        if not result or "message" not in result:
            print(f"[wa-ai] LLM JSON was valid but missing 'message' key. Full result: {result}")
            return None
        return result

    except requests.exceptions.HTTPError as e:
        body = e.response.text[:2000] if getattr(e, "response", None) is not None else "(no response object)"
        print(f"[wa-ai] final agent call HTTP error: {e}\n[wa-ai] RESPONSE BODY:\n{body}")
        return None
    except Exception as e:
        import traceback
        print(f"[wa-ai] final agent call failed with unexpected exception: {e}")
        traceback.print_exc()
        return None
    
# ---------------------------------------------------------------------
# APPLY AI RESULT -> LEAD DOC
# ---------------------------------------------------------------------
def apply_ai_result_to_lead(coll_name, lead_id, ai_result):
    collected = ai_result.get("collected_data") or {}
    if not isinstance(collected, dict):
        collected = {}
    set_fields = {"AIreply": ai_result.get("message", ""), "lastAIProcessedAt": datetime.utcnow()}

    if collected.get("location"):
        set_fields["Location Interested In"] = collected["location"]
    if collected.get("budget"):
        set_fields["Budget Range"] = collected["budget"]
    if collected.get("property_type"):
        set_fields["Property Type"] = collected["property_type"]
    if collected.get("bhk"):
        set_fields["Configuration"] = collected["bhk"]
    if collected.get("timeline"):
        set_fields["Buying Timeline"] = collected["timeline"]
    if collected.get("purpose"):
        set_fields["Size_Purpose_Note"] = f"Size: , purpose: {collected['purpose']}, note: "
    if collected.get("site_visit_preference"):
        set_fields["Site Visit Preference"] = collected["site_visit_preference"]

    intent = ai_result.get("intent")
    if intent:
        set_fields["LeadType"] = intent

    stage = ai_result.get("stage")
    if stage:
        set_fields["Stage"] = stage

    matched = ai_result.get("matched_properties")
    if matched:
        set_fields["LastMatchedProperties"] = matched

    db[coll_name].update_one({"_id": lead_id}, {"$set": set_fields})


# ---------------------------------------------------------------------
# ORCHESTRATOR — runs in a background thread per inbound message
# ---------------------------------------------------------------------
# =====================================================================
# BUSINESS-HOURS AUTO-REPLY + "STOP / DO NOT SPAM" OPT-OUT
# =====================================================================
AFTER_HOURS_REPLY_COOLDOWN_HOURS = 8     # send the "team will contact you" message at most once per 8h per lead
OPTOUT_SEND_CONFIRMATION = False         # never message someone who opted out (guide: no repeat confirmations)
OPTOUT_PURGE_NOT_INTERESTED = False      # True = also delete leads that only say "not interested / not required"
OPTOUT_CONFIRMATION_TEXT = (
    "Understood 🙏 We've stopped our follow-up messages. "
    "If you need anything later, just message us anytime.\n\n— Nisha Homes"
)

# ---------------------------------------------------------------------
# OPT-OUT DETECTION (Nisha Homes AutoChat Opt-Out Guide)
# level "hard" = stop / spam complaint / Hinglish stop / wrong number -> number is deleted + blocked forever
# level "soft" = "not interested / not required" -> no more messages (deleted only if flag is True)
# ---------------------------------------------------------------------
def _normalize_optout_text(text):
    t = str(text or "").lower().replace("’", "'").replace("`", "'")
    t = re.sub(r"\b(do|did|does)\s+not\b", r"\1nt", t)          # "do not" -> "dont"
    t = t.replace("'", "")                                       # "don't" -> "dont"
    t = re.sub(r"[^a-z0-9\u0900-\u097f\s]", " ", t)              # strip punctuation, keep Devanagari
    return re.sub(r"\s+", " ", t).strip()


def _phrase_re(phrases):
    ordered = sorted(set(phrases), key=len, reverse=True)
    return re.compile(r"\b(?:" + "|".join(re.escape(p) for p in ordered) + r")\b")


_OPTOUT_EXACT = {"stop", "stopp", "stop it", "stop all", "stop now", "please stop", "pls stop",
                 "plz stop", "dnd", "unsubscribe", "optout", "opt out"}

_OPTOUT_NEGATION_RE = re.compile(
    r"\b(?:dont|never)\s+(?:stop|unsubscribe|remove|block|delete)\b|\bnot\s+(?:a\s+)?spam\b"
)

_OPTOUT_HARD_RE = _phrase_re([
    # 1. direct opt-out
    "stop messaging", "stop messages", "stop message", "unsubscribe", "opt out", "opted out", "optout",
    "dont message", "dont message me", "no more messages", "no more message", "remove me",
    "remove my number", "delete my number", "block my number", "no further messages", "end messages",
    "cancel messages", "stop contacting me", "stop contacting", "never message me", "dont contact",
    "dont contact me", "take me off your list", "stop calling", "stop calling me", "dont call me",
    "dont text me", "dont send me messages", "dont send messages", "dont whatsapp me", "dnd",
    # 3. spam complaint
    "this is spam", "you are spamming", "stop spamming", "spam messages", "spam calls",
    "why are you messaging me", "why do you keep messaging", "i never asked for this",
    "i didnt sign up", "i didnt give consent", "who gave you my number", "how did you get my number",
    "reporting you as spam", "i will report you", "i will block you", "i will complain",
    "this is annoying", "you keep disturbing me", "dont disturb me", "dont disturb", "enough is enough",
    # wrong number
    "wrong number",
])

_OPTOUT_HARD_REGEXES = [re.compile(p) for p in (
    # 4. Hindi / Hinglish
    r"\b(?:msg|mesg|message|messages|whatsapp|call|calls|contact|calling)\s+(?:mat|math|na|nahi|nhi)\s+(?:karo|kro|karna|kare|karein|kren|kijiye|kijiyega|bhejo|bhejna|bhejein|bheje|bhejiye)\b",
    r"\b(?:mat|na)\s+(?:bhejo|bhejna|bhejein|bheje|bhejiye)\b",
    r"\b(?:message|msg|messages)\s+(?:nahi|nhi)\s+chahiye\b",
    r"\b(?:mera|mere)\s+number\s+(?:ko\s+)?(?:hata|delete|remove)\b",
    r"\bnumber\s+(?:delete|hata|remove)\s*(?:kar\s*)?(?:do|dijiye|dena)\b",
    r"\blist\s+se\s+(?:hata|nikal)\b",
    r"\bmujhe\s+hata\s+do\b",
    r"\bblock\s*(?:kar|kr)\s*(?:do|dijiye)\b",
    r"\b(?:ye|yeh)\s+sab\s+(?:band|bnd|bandh)\b",
    r"\bband\s+karo\s+(?:ye|yeh)\s+sab\b",
    r"\b(?:msg|message|messaging|call|calling)\s+(?:band|bnd|bandh)\s*(?:karo|kro|kar\s*do|kardo)\b",
    r"\b(?:pareshan|paresan|tang|disturb)\s+(?:mat|na)\s+(?:karo|kro|karna|kare)\b",
    r"\bspam\s+(?:mat|na)\s+(?:karo|kro)\b",
    r"\bbas\s+ab\s+(?:mat|na)\b",
    r"\bgalat\s+number\b",
    r"\b(?:ye|yeh)\s+mera\s+number\s+nahi\b",
    r"\b(?:humne|hamne|maine)\s+nahi\s+manga\b",
    r"\bspam(?:ming|med|my)?\b",
)]

_OPTOUT_DEVANAGARI = ["मैसेज मत करो", "मैसेज मत भेजो", "मेरा नंबर हटा", "स्टॉप", "परेशान मत करो"]

_OPTOUT_SOFT_RE = _phrase_re([
    "not interested", "not interested anymore", "i am not interested", "not required", "no requirement",
    "no need", "dont need it", "dont need", "not looking", "not looking for property", "no interest",
    "i dont want this", "not my requirement", "no thanks", "no thank you", "not needed",
    "i dont need property", "no property required", "not planning to buy", "not planning to rent",
    "dont send", "please dont send",
])
_OPTOUT_SOFT_REGEXES = [re.compile(p) for p in (
    r"\binterested\s+(?:nahi|nhi)\b",
    r"\b(?:zaroorat|zarurat|jarurat)\s+(?:nahi|nhi)\b",
    r"\brequirement\s+(?:nahi|nhi)\b",
    r"\bproperty\s+(?:nahi|nhi)\s+chahiye\b",
    r"\bkoi\s+interest\s+(?:nahi|nhi)\b",
)]


def detect_optout_level(text):
    """Returns "hard", "soft" or None. Checks full-sentence meaning (negation aware),
    so 'I am interested' / 'do not stop sending me updates' are NOT opt-outs."""
    if not text:
        return None
    raw = str(text)
    if len(raw) > 400:
        return None
    t = _normalize_optout_text(raw)
    if not t:
        return None
    if _OPTOUT_NEGATION_RE.search(t):
        return None
    if t in _OPTOUT_EXACT:
        return "hard"
    if (_OPTOUT_HARD_RE.search(t)
            or any(p in t for p in _OPTOUT_DEVANAGARI)
            or any(rx.search(t) for rx in _OPTOUT_HARD_REGEXES)):
        return "hard"
    if _OPTOUT_SOFT_RE.search(t) or any(rx.search(t) for rx in _OPTOUT_SOFT_REGEXES):
        # long sentences / "but..." sentences are probably a changed requirement, not a refusal
        if len(t) <= 80 and not re.search(r"\b(but|however|instead|rather|otherwise|except)\b", t):
            return "soft"
    return None


def is_followup_optout_message(text):
    """True when the number must be wiped + blocked."""
    level = detect_optout_level(text)
    return level == "hard" or (level == "soft" and OPTOUT_PURGE_NOT_INTERESTED)


def purge_optout_number(raw_phone, text, source):
    """Blocks the number forever and deletes it from the system. Never raises."""
    try:
        res = block_and_purge_number(
            raw_phone,
            reason=f"AUTO OPT-OUT via {source}: {str(text)[:200]}",
            by=f"auto-optout-{source}"
        )
        invalidate_cache("followup_stats")
        print(f"[opt-out] {raw_phone} wiped via {source}: {res}")
        return res
    except Exception as e:
        print(f"[opt-out] purge failed for {raw_phone}: {e}")
        return None


def mark_followup_opt_out(coll_name, lead_id, original_text=""):
    """Permanently stops automatic follow-ups for this lead."""
    db[coll_name].update_one(
        {"_id": lead_id},
        {"$set": {
            "followup_optout": True,
            "followupStatus": "opted_out",
            "followupOptOutAt": datetime.utcnow(),
            "followupOptOutMessage": str(original_text or "")[:300],
            "Followup": "no"
        }}
    )
    invalidate_cache("followup_stats")


def _fmt_hour_ampm(hour):
    return f"{hour % 12 or 12}:00 {'AM' if hour < 12 else 'PM'}"


def send_after_hours_reply(coll_name, lead_id, phone, recipient_phone_id):
    """Static (non-AI) reply used outside business hours. Atomically claimed so
    two quick messages can't both trigger it, and throttled per lead."""
    now = datetime.utcnow()
    cutoff = now - timedelta(hours=AFTER_HOURS_REPLY_COOLDOWN_HOURS)

    claimed = db[coll_name].find_one_and_update(
        {"_id": lead_id, "$or": [
            {"lastAfterHoursReplyAt": {"$exists": False}},
            {"lastAfterHoursReplyAt": {"$lt": cutoff}}
        ]},
        {"$set": {"lastAfterHoursReplyAt": now}}
    )
    if not claimed:
        print(f"[wa-ai] after-hours reply already sent recently to {phone} — staying silent")
        return

    text = (
        "Thank you for reaching out to Nisha Homes 🙏\n\n"
        "Our team is currently offline. We will contact you during business hours "
        f"({_fmt_hour_ampm(FOLLOWUP_BUSINESS_START_HOUR)} – {_fmt_hour_ampm(FOLLOWUP_BUSINESS_END_HOUR)} IST).\n\n"
        "🌐 https://nishahomes.com"
    )
    try:
        send_whatsapp_text(phone, text, phone_no_id=recipient_phone_id)
        save_chat_message(lead_id, phone, "assistant", text)
        db[coll_name].update_one({"_id": lead_id}, {"$set": {"AIreply": text}})
        print(f"[wa-ai] after-hours reply sent to {phone}")
    except Exception as e:
        print(f"[wa-ai] after-hours reply failed for {phone}: {e}")
        db[coll_name].update_one({"_id": lead_id}, {"$unset": {"lastAfterHoursReplyAt": ""}})


def send_new_lead_welcome_and_queue_call(coll_name, lead_id, phone, recipient_phone_id):
    """Brand-new WhatsApp lead: drop the 'virtual assistant will contact you'
    message, then queue the AI call for 1-3 minutes later."""
    text = NEW_LEAD_WELCOME_TEXT if is_within_ai_call_hours() else NEW_LEAD_WELCOME_TEXT_OFFHOURS
    try:
        send_whatsapp_text(phone, text, phone_no_id=recipient_phone_id)
        save_chat_message(lead_id, phone, "assistant", text)
        db[coll_name].update_one({"_id": lead_id}, {"$set": {
            "AIreply": text,
            "lastAfterHoursReplyAt": datetime.utcnow()   # stops a 2nd "team offline" message
        }})
        print(f"[wa-ai] welcome message sent to new lead {phone}")
    except Exception as e:
        print(f"[wa-ai] welcome message failed for {phone}: {e}")   # still queue the call

    delay = random.randint(60, 180)   # 1 to 3 minutes
    auto_queue_ai_call(coll_name, lead_id, source="whatsapp",
                       delay_seconds=delay, allowed_types=AI_CALL_TYPES_WHATSAPP)


def handle_incoming_wa_message(sender_phone, sender_name, user_text, recipient_phone_id):
    try:
        phone = normalize_number(sender_phone)
        if not phone:
            wa_log("skipped", "Empty phone number in webhook")
            return

        # Blocked numbers: no lead, no chat, no AI reply, nothing stored
        if is_number_blocked(phone):
            print(f"[wa-ai] ignoring message from BLOCKED number {phone}")
            wa_log("blocked", "Number is in the blocklist - no lead, no reply")
            return

        # Malformed numbers must never create leads (that was the duplicate-flood bug)
        if not phone_last10(phone):
            print(f"[wa-ai] ignoring message from INVALID number {phone}")
            wa_log("invalid_number", f"'{phone}' is not a valid 10-digit Indian mobile (6-9 start) - not saved")
            return

        phone = normalize_phone_91(phone)
        remember_wa_phone_no_id(recipient_phone_id)
        print(f"[wa-ai] inbound from {phone}: {str(user_text)[:80]!r} (phoneNoId={recipient_phone_id!r})")

        try:
            if globals().get("fu90_on_inbound"):
                fu90_on_inbound(phone, user_text)
        except Exception as _fu_err:
            print(f"[fu90] inbound hook failed: {_fu_err}")

        # ---- OPT-OUT: stop / spam complaint / wrong number -> delete everything, reply nothing ----
        if is_followup_optout_message(user_text):
            print(f"[wa-ai] OPT-OUT ({detect_optout_level(user_text)}) from {phone} - purged, NO reply sent: {user_text!r}")
            purge_optout_number(phone, user_text, "whatsapp-ai")
            wa_log("opted_out", f"Customer said stop/spam/wrong number: {str(user_text)[:80]}")
            return

        is_new_lead = False
        coll_name, lead_doc = find_wa_lead_by_phone(phone)
        if not lead_doc:
            coll_name, lead_doc = create_wa_lead(phone, sender_name, user_text)
            is_new_lead = True
        elif getattr(_wa_ctx, "new_lead_id", None) == str(lead_doc["_id"]):
            is_new_lead = True   # created a moment ago by wa_inbound_worker (save-first step)
        lead_id = lead_doc["_id"]
        wa_log("lead_saved" if is_new_lead else "lead_exists",
               "New lead" if is_new_lead else "Lead already in CRM",
               leadId=str(lead_id), collection=coll_name)

        save_chat_message(lead_id, phone, "user", user_text)

        update_fields = {
            "Lastusermgs": user_text,
            "lastUserMsgAt": ist_iso_now(),
            "lastUserMsgAtUTC": datetime.utcnow()
        }
        if sender_name and not lead_doc.get("Lead Name"):
            update_fields["Lead Name"] = sender_name
        if is_dholera_text(user_text):
            update_fields["Location Interested In"] = "Dholera"
        db[coll_name].update_one({"_id": lead_id}, {"$set": update_fields})

        # Existing lead mentions Dholera: if still unassigned -> Dholera user (assigned leads are left alone)
        if is_dholera_text(user_text) and not is_new_lead:
            auto_assign_round_robin(coll_name, lead_id, phone, lead_doc.get("Lead Name") or sender_name)

        # ---- soft "not interested / not required": keep the lead, but no more automatic messages ----
        if detect_optout_level(user_text) == "soft":
            mark_followup_opt_out(coll_name, lead_id, user_text)
            print(f"[wa-ai] {phone} said not interested - auto messages stopped: {user_text!r}")
            wa_log("not_interested", f"Said not interested - auto messages stopped: {str(user_text)[:80]}")
            return

        if is_ai_disabled_for_phone(phone):
            print(f"[wa-ai] AI disabled for {phone} — message stored, no auto-reply")
            wa_log("ai_disabled", "AI is disabled for this lead (DAI list) - message saved, no auto-reply")
            return

        # ---- brand-new lead: welcome message + AI call in 1-3 min (no normal AI chat reply) ----
        if is_new_lead:
            send_new_lead_welcome_and_queue_call(coll_name, lead_id, phone, recipient_phone_id)
            wa_log("welcome_sent", "New lead: welcome message sent, AI call queued (1-3 min)")
            return

        # ---- outside business hours: no AI, just the static "team will contact you" message ----
        if not is_within_business_hours():
            send_after_hours_reply(coll_name, lead_id, phone, recipient_phone_id)
            wa_log("after_hours_reply", "Outside business hours - static 'team will contact you' reply (max once per 8h)")
            return

        lead_doc = db[coll_name].find_one({"_id": lead_id})
        chat_history = get_recent_chat_messages(lead_id, limit=10)

        known_fields = {
            "name": lead_doc.get("Lead Name", ""),
            "location": lead_doc.get("Location Interested In", ""),
            "budget": lead_doc.get("Budget Range", ""),
            "property_type": lead_doc.get("Property Type", ""),
            "bhk": lead_doc.get("Configuration", ""),
            "timeline": lead_doc.get("Buying Timeline", ""),
            "lead_type": lead_doc.get("LeadType", "unidentified")
        }

        extraction = extract_requirements_via_mistral(known_fields, chat_history, user_text)

        # ---- COVERAGE CHECK: real signal, never LLM guesswork ----
        candidate_location = (extraction.get("location") or known_fields["location"] or "").strip()
        location_coverage = check_location_coverage(candidate_location) if candidate_location else None
        if location_coverage:
            print(f"[wa-ai] coverage check for {phone}: {location_coverage}")

        # ---- RAG SEARCH: named project first, else scored vector search ----
        search_results = []
        if extraction.get("intent") != "buyer_rental":
            named_project = (extraction.get("specific_project_name") or "").strip()

            if named_project:
                search_results = find_property_by_name(named_project, limit=3)
                if not search_results:
                    search_results = run_property_vector_search(
                        query_text=named_project,
                        deal_type="For Sale",
                        location=extraction.get("location") or known_fields["location"],
                        budget=extraction.get("budget") or known_fields["budget"],
                        property_type=extraction.get("property_type") or known_fields["property_type"],
                        bhk=extraction.get("bhk") or known_fields["bhk"],
                        limit=3
                    )
            elif extraction.get("ready_for_search"):
                query = extraction.get("search_query") or user_text
                search_results = run_property_vector_search(
                    query_text=query,
                    deal_type="For Sale",
                    location=extraction.get("location") or known_fields["location"],
                    budget=extraction.get("budget") or known_fields["budget"],
                    property_type=extraction.get("property_type") or known_fields["property_type"],
                    bhk=extraction.get("bhk") or known_fields["bhk"],
                    limit=3
                )

            if search_results:
                print(f"[wa-ai] {len(search_results)} candidate(s) for {phone} — "
                      f"top: {search_results[0].get('name')} "
                      f"(score={search_results[0].get('_matchScore')}, "
                      f"reasons={search_results[0].get('_matchReasons')})")
            else:
                print(f"[wa-ai] no candidates found for {phone} (query context: "
                      f"named={extraction.get('specific_project_name')!r}, "
                      f"ready_for_search={extraction.get('ready_for_search')})")

        ai_result = call_wa_agent_final(
            lead_doc, chat_history, search_results, user_text,
            location_coverage=location_coverage
        )

        if not ai_result:
            ai_result = {
                "message": "Thanks for reaching out! Our team will get back to you shortly.",
                "intent": known_fields["lead_type"] or "unidentified",
                "stage": None, "collected_data": {}, "matched_properties": [],
                "media": "no", "imgfield": "", "call": "no", "handover": "yes"
            }

        # message must be a non-empty string or the WhatsApp API rejects it
        msg_out = ai_result.get("message")
        if not isinstance(msg_out, str) or not msg_out.strip():
            msg_out = "Thanks for reaching out! Our team will get back to you shortly."
        ai_result["message"] = msg_out

        # bookkeeping only — if any of these crash, the customer must STILL get the reply
        try:
            apply_ai_result_to_lead(coll_name, lead_id, ai_result)
        except Exception as apply_err:
            print(f"[wa-ai] apply_ai_result_to_lead failed (reply still sent): {apply_err}")
        try:
            save_chat_message(lead_id, phone, "assistant", ai_result.get("message", ""))
        except Exception as chat_err:
            print(f"[wa-ai] save_chat_message failed (reply still sent): {chat_err}")
        try:
            schedule_ai_score(coll_name, lead_id, delay=1)
        except Exception as score_err:
            print(f"[wa-ai] schedule_ai_score failed (reply still sent): {score_err}")

        sending_media = ai_result.get("media") == "yes" and bool(ai_result.get("imgfield"))

        # CHANGED: when a property is being shared, send ONLY the image+caption —
        # never a separate text bubble as well. The caption already carries every
        # property detail (build_property_caption), so a duplicate text message
        # is redundant/spammy. Non-property replies (FAQ, qualification questions,
        # handover, etc.) still go out as plain text exactly as before.
        if not sending_media:
            send_whatsapp_text(phone, ai_result.get("message", ""), phone_no_id=recipient_phone_id)
        else:
            try:
                # Match the AI's chosen property name back to the full
                # search_results record so the caption can include real
                # price/area/facing/description instead of just the name.
                matched_names = ai_result.get("matched_properties") or []
                matched_prop = None
                if matched_names and search_results:
                    for prop in search_results:
                        if prop.get("name") == matched_names[0]:
                            matched_prop = prop
                            break

                if matched_prop:
                    caption = build_property_caption(matched_prop)
                else:
                    # Fallback: minimal card if we can't find the full record
                    caption = build_property_caption({"name": matched_names[0] if matched_names else "Nisha Homes"})

                send_whatsapp_image(
                    to_phone=phone,
                    image_url=ai_result["imgfield"],
                    caption=caption,
                    phone_no_id=recipient_phone_id
                )
            except Exception as img_err:
                print(f"[wa-ai] image send failed: {img_err}")
                # Safety net: if the image send itself fails, still get the
                # customer SOME reply instead of total silence.
                try:
                    send_whatsapp_text(phone, ai_result.get("message", ""), phone_no_id=recipient_phone_id)
                except Exception as text_err:
                    print(f"[wa-ai] fallback text send also failed: {text_err}")

    except Exception as _hx:
        import traceback
        traceback.print_exc()
        wa_log("error", f"{type(_hx).__name__}: {_hx}")

# ---------------------------------------------------------------------
# UPDATED WEBHOOK — dispatches inbound text messages to the AI agent
# (replaces the earlier bare-bones version)
# ---------------------------------------------------------------------
# ---------------------------------------------------------------------
# PravaahAI INBOUND WEBHOOK (same URL: /webhook/nishahomes-ai)
# - verifies X-PravaahAI-Signature (HMAC-SHA256 of  timestamp + "." + raw body)
# - ignores duplicate deliveries (PravaahAI retries up to 3x on 5xx/429/timeout)
# - always answers fast with 2xx; the AI work runs in a background thread
# ---------------------------------------------------------------------
wa_webhook_events_collection = db["waWebhookEvents"]
try:
    wa_webhook_events_collection.create_index("eventId", unique=True)
    wa_webhook_events_collection.create_index("at", expireAfterSeconds=3 * 24 * 3600)
except Exception as _wev_err:
    print(f"[startup] waWebhookEvents index warning: {_wev_err}")


# ---------------------------------------------------------------------
# PRAVAAHAI WEBHOOK LOGS - last 2 days only (Mongo TTL deletes older ones)
# ---------------------------------------------------------------------
wa_webhook_logs_collection = db["waWebhookLogs"]
WA_WEBHOOK_LOG_KEEP_SECONDS = 2 * 24 * 3600
WA_LOG_GOOD_OUTCOMES = ("ai_replied", "welcome_sent", "after_hours_reply")
try:
    wa_webhook_logs_collection.create_index("receivedAt", expireAfterSeconds=WA_WEBHOOK_LOG_KEEP_SECONDS)
    wa_webhook_logs_collection.create_index("phone")
    wa_webhook_logs_collection.create_index("outcome")
except Exception as _wlog_err:
    print(f"[startup] waWebhookLogs index warning: {_wlog_err}")

_wa_ctx = threading.local()   # lets handle_incoming_wa_message() write to the right log row


def wa_log_create(body, sig_ok):
    """One log row per inbound webhook. Returns its _id (or None - never raises)."""
    try:
        body = body if isinstance(body, dict) else {}
        msg = body.get("message") if isinstance(body.get("message"), dict) else {}
        digits = re.sub(r"\D", "", str(body.get("from") or ""))
        try:
            raw_json = json.dumps(body, default=str, ensure_ascii=False)[:6000]
        except Exception:
            raw_json = str(body)[:6000]
        now = datetime.utcnow()
        return wa_webhook_logs_collection.insert_one({
            "receivedAt": now, "updatedAt": now,
            "event": body.get("event"),
            "eventId": body.get("event_id") or msg.get("id"),
            "phone": digits,
            "phone10": digits[-10:] if digits else "",
            "name": str(body.get("contact_name") or ""),
            "msgType": msg.get("type"),
            "text": str(msg.get("text") or "")[:500],
            "signatureOk": bool(sig_ok),
            "outcome": "received",
            "reason": "",
            "raw": raw_json,
        }).inserted_id
    except Exception as e:
        print(f"[wa-log] create failed: {e}")
        return None


def wa_log_update(log_id, outcome, reason="", **extra):
    if not log_id:
        return
    try:
        fields = {"outcome": outcome, "reason": str(reason or "")[:300], "updatedAt": datetime.utcnow()}
        fields.update(extra)
        wa_webhook_logs_collection.update_one({"_id": log_id}, {"$set": fields})
    except Exception as e:
        print(f"[wa-log] update failed: {e}")


def wa_log(outcome, reason="", **extra):
    """Used inside handle_incoming_wa_message (same thread as wa_inbound_worker)."""
    wa_log_update(getattr(_wa_ctx, "log_id", None), outcome, reason, **extra)


def wa_inbound_worker(log_id, sender_phone, sender_name, user_text, msg_type, recipient_phone_id):
    """Background thread for every inbound PravaahAI message.
    STEP 1: save number + name in the DB (if not already there).
    STEP 2: run the normal AI reply flow.
    STEP 3: write the final outcome to the webhook log."""
    _wa_ctx.log_id = log_id
    _wa_ctx.new_lead_id = None
    try:
        digits = normalize_number(sender_phone)
        can_save = (bool(digits) and bool(phone_last10(digits))
                    and not is_number_blocked(digits)
                    and not is_followup_optout_message(user_text))

        # ---- STEP 1: SAVE FIRST ----
        if can_save:
            phone91 = normalize_phone_91(digits)
            coll, doc = find_wa_lead_by_phone(phone91)
            if doc:
                if sender_name and not doc.get("Lead Name"):
                    db[coll].update_one({"_id": doc["_id"]}, {"$set": {"Lead Name": sender_name}})
                wa_log("lead_exists", "Lead already in CRM", leadId=str(doc["_id"]), collection=coll)
            else:
                coll, doc = create_wa_lead(phone91, sender_name, user_text)
                _wa_ctx.new_lead_id = str(doc["_id"])
                wa_log("lead_saved", "New lead created from webhook", leadId=str(doc["_id"]), collection=coll)

        # ---- STEP 2: REPLY ----
        handle_incoming_wa_message(sender_phone, sender_name, user_text, recipient_phone_id)

        # ---- STEP 3: FINAL OUTCOME ----
        if log_id:
            cur = wa_webhook_logs_collection.find_one(
                {"_id": log_id}, {"outcome": 1, "leadId": 1, "collection": 1}) or {}
            if cur.get("outcome") in ("received", "lead_saved", "lead_exists"):
                reply = ""
                try:
                    if cur.get("leadId") and cur.get("collection") in LEAD_COLLECTIONS_ALL:
                        ld = db[cur["collection"]].find_one({"_id": ObjectId(cur["leadId"])}, {"AIreply": 1}) or {}
                        reply = str(ld.get("AIreply") or "")
                except Exception:
                    reply = ""
                if reply.startswith("Thanks for reaching out! Our team will get back to you shortly."):
                    wa_log("ai_fallback_reply", "AI agent failed - generic reply was sent", replyPreview=reply[:300])
                else:
                    wa_log("ai_replied", "", replyPreview=reply[:300])
    except Exception as e:
        import traceback
        traceback.print_exc()
        wa_log("error", f"{type(e).__name__}: {e}")


def _verify_pravaah_signature(raw_body, ts, sig):
    if not WEBHOOK_SIGNING_SECRET:
        print("[wa-webhook] WARNING: WEBHOOK_SIGINING_SECRET not set - signature NOT verified")
        return True
    if not ts or not sig:
        return False
    import hmac as _hmac
    import hashlib as _hashlib
    expected = "sha256=" + _hmac.new(
        WEBHOOK_SIGNING_SECRET.encode("utf-8"),
        ts.encode("utf-8") + b"." + raw_body,
        _hashlib.sha256
    ).hexdigest()
    return _hmac.compare_digest(sig, expected)


@app.route("/webhook/nishahomes-ai", methods=["GET", "POST"])
def nishahomes_ai_webhook():
    if request.method == "GET":
        mode = request.args.get("hub.mode")
        token = request.args.get("hub.verify_token")
        challenge = request.args.get("hub.challenge")
        if mode == "subscribe" and token == WEBHOOK_VERIFY_TOKEN and challenge:
            return challenge, 200
        return jsonify({"status": "ok", "message": "Nisha Homes AI webhook is live"}), 200

    try:
        raw_body = request.get_data() or b""

        log_id = None
        body = request.get_json(silent=True, force=True) or {}

        if not _verify_pravaah_signature(
                raw_body,
                request.headers.get("X-PravaahAI-Timestamp", ""),
                request.headers.get("X-PravaahAI-Signature", "")):
            print("[wa-webhook] REJECTED - bad signature")
            if isinstance(body, dict) and body.get("event") == "message.received":
                _bad_id = wa_log_create(body, False)
                wa_log_update(_bad_id, "rejected_bad_signature",
                              "Signature check FAILED - message was NOT processed. Check WEBHOOK_SIGNING_SECRET in .env")
            return jsonify({"success": False, "message": "Bad signature"}), 401

        now = datetime.utcnow()
        _store_webhook_payload({
            "receivedAt": now.isoformat() + "Z",
            "receivedAtFormatted": format_ist(now),
            "method": "POST",
            "sourceIp": request.headers.get("X-Forwarded-For", request.remote_addr),
            "body": body
        })

        event = body.get("event")
        if event != "message.received":
            print(f"[wa-webhook] ignored event={event!r}")
            return jsonify({"success": True}), 200

        msg = body.get("message") or {}
        log_id = wa_log_create(body, True)

        # duplicate protection (event_id == WhatsApp message id)
        event_id = body.get("event_id") or msg.get("id")
        if event_id:
            try:
                wa_webhook_events_collection.insert_one({"eventId": event_id, "at": now})
            except DuplicateKeyError:
                print(f"[wa-webhook] duplicate event {event_id} ignored")
                wa_log_update(log_id, "duplicate_ignored", "Same event_id was already received (provider retry)")
                return jsonify({"success": True, "duplicate": True}), 200

        msg_type = msg.get("type")
        sender_phone = body.get("from")
        sender_name = body.get("contact_name")
        recipient_phone_id = body.get("phone_number_id")
        # message.text = the text OR the caption OR the tapped button title
        text = str(msg.get("text") or "").strip()

        if not sender_phone:
            print("[wa-webhook] message ignored - no 'from' number in payload")
            wa_log_update(log_id, "skipped", "No 'from' number in webhook payload")
        elif str(msg_type or "").lower() == "reaction":
            wa_log_update(log_id, "skipped", "Emoji reaction - nothing to reply to")
        else:
            # image / voice / sticker / document with no caption: STILL save the lead and reply
            if not text:
                text = f"[Customer sent a {msg_type or 'non-text'} message]"
            threading.Thread(
                target=wa_inbound_worker,
                args=(log_id, sender_phone, sender_name, text, msg_type, recipient_phone_id),
                daemon=True,
                name="wa-ai-handler"
            ).start()

    except Exception as _wh_err:
        import traceback
        traceback.print_exc()
        wa_log_update(locals().get("log_id"), "error", f"Webhook crashed before processing: {_wh_err}")
        return jsonify({"success": False}), 200   # never trigger a retry storm

    return jsonify({"success": True}), 200


# =====================================================================
# PRAVAAHAI WEBHOOK LOGS API (last 2 days, search by number)
# =====================================================================
@app.route("/api/inbox/pravaah-logs", methods=["GET"])
def inbox_pravaah_logs():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    try:
        q = (request.args.get("q") or "").strip()
        outcome = (request.args.get("outcome") or "all").strip()
        try:
            limit = max(1, min(int(request.args.get("limit", 150)), 300))
        except ValueError:
            limit = 150

        base = {"receivedAt": {"$gte": datetime.utcnow() - timedelta(seconds=WA_WEBHOOK_LOG_KEEP_SECONDS)}}
        if q:
            compact = re.sub(r"[\s+\-]", "", q)
            if compact.isdigit():
                base["phone"] = {"$regex": re.escape(compact)}
            else:
                rx = {"$regex": re.escape(q), "$options": "i"}
                base["$or"] = [{"name": rx}, {"text": rx}]

        counts = {}
        for r in wa_webhook_logs_collection.aggregate([
            {"$match": base}, {"$group": {"_id": "$outcome", "c": {"$sum": 1}}}
        ]):
            counts[r["_id"] or "received"] = r["c"]

        query = dict(base)
        if outcome == "problems":
            query["outcome"] = {"$nin": list(WA_LOG_GOOD_OUTCOMES)}
        elif outcome != "all":
            query["outcome"] = outcome

        docs = list(wa_webhook_logs_collection.find(query, {"raw": 0}).sort("receivedAt", -1).limit(limit))
        data = [{
            "id": str(d["_id"]),
            "at": format_ist(d.get("receivedAt")),
            "phone": d.get("phone", ""),
            "name": d.get("name", ""),
            "msgType": d.get("msgType") or "",
            "text": d.get("text", ""),
            "outcome": d.get("outcome", "received"),
            "reason": d.get("reason", ""),
            "signatureOk": bool(d.get("signatureOk")),
            "replyPreview": d.get("replyPreview", ""),
            "leadId": d.get("leadId", ""),
        } for d in docs]

        return jsonify({"success": True, "count": len(data), "total": sum(counts.values()),
                        "counts": counts, "data": data}), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/inbox/pravaah-logs/<log_id>", methods=["GET"])
def inbox_pravaah_log_detail(log_id):
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    try:
        d = wa_webhook_logs_collection.find_one({"_id": ObjectId(log_id)})
    except Exception:
        return jsonify({"success": False, "message": "Invalid id"}), 400
    if not d:
        return jsonify({"success": False, "message": "Log expired or not found"}), 404
    raw = d.get("raw") or ""
    try:
        raw = json.dumps(json.loads(raw), indent=2, ensure_ascii=False)
    except Exception:
        pass
    return jsonify({"success": True, "raw": raw, "reason": d.get("reason", ""),
                    "reply": d.get("replyPreview", "")}), 200


# =====================================================================
# INBOX API — WhatsApp-style conversation view for staff
# =====================================================================
@app.route("/api/inbox/leads", methods=["GET"])
def inbox_leads():
    if not session.get("user_id"):
        return jsonify({"success": False}), 401

    try:
        dai_phones = set(d.get("Phone Number") for d in dai_collection.find({}, {"Phone Number": 1}))

        results = []
        for coll_name in WA_LEAD_COLLECTIONS:
            cursor = db[coll_name].find(
                {"$or": [
                    {"Lastusermgs": {"$exists": True, "$ne": ""}},
                    {"AIreply": {"$exists": True, "$ne": ""}}
                ]},
                {
                    "Phone Number": 1, "Lead Name": 1, "Lastusermgs": 1,
                    "lastUserMsgAt": 1, "lastUserMsgAtUTC": 1, "AIreply": 1, "LeadType": 1
                }
            ).sort("lastUserMsgAtUTC", -1).limit(300)
            for d in cursor:
                sort_key = d.get("lastUserMsgAtUTC")
                sort_key = sort_key.isoformat() if isinstance(sort_key, datetime) else (d.get("lastUserMsgAt") or "")
                results.append({
                    "id": str(d["_id"]),
                    "collection": coll_name,
                    "name": d.get("Lead Name") or "Unknown",
                    "phone": d.get("Phone Number", ""),
                    "lastMessage": d.get("Lastusermgs", ""),
                    "lastMessageAt": d.get("lastUserMsgAt", "-"),
                    "leadType": d.get("LeadType", "unidentified"),
                    "aiDisabled": d.get("Phone Number") in dai_phones,
                    "_sortKey": sort_key
                })

        results.sort(key=lambda x: x["_sortKey"], reverse=True)
        for r in results:
            r.pop("_sortKey", None)

        return jsonify({"success": True, "data": results}), 200

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/inbox/messages/<lead_id>", methods=["GET"])
def inbox_messages(lead_id):
    if not session.get("user_id"):
        return jsonify({"success": False}), 401

    try:
        docs = list(wa_chat_collection.find({"leadId": lead_id}).sort("at", 1))
        data = [{
            "role": d.get("role"),
            "text": d.get("text", ""),
            "at": format_ist(d.get("at")) if isinstance(d.get("at"), datetime) else "-"
        } for d in docs]
        return jsonify({"success": True, "data": data}), 200
    except Exception as e:
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/inbox/send", methods=["POST"])
def inbox_send():
    if not session.get("user_id"):
        return jsonify({"success": False}), 401

    try:
        data = request.json or {}
        lead_id = data.get("leadId")
        phone = data.get("phone")
        message = (data.get("message") or "").strip()

        if not lead_id or not phone or not message:
            return jsonify({"success": False, "message": "leadId, phone and message are required"}), 400

        send_whatsapp_text(phone, message)
        save_chat_message(lead_id, phone, "agent", message)

        # NEW: Activity Tracker — WhatsApp Engagement (Inbox reply)
        log_activity(
            activity_type="WHATSAPP",
            source_platform="WhatsApp API / Export",
            caller_number=session.get("employee_number"),
            caller_name=session.get("employee_name"),
            mobile=phone,
            lead_id=lead_id,
            status="sent"
        )

        return jsonify({"success": True}), 200

    except requests.exceptions.HTTPError as e:
        return jsonify({"success": False, "message": f"Send failed: {e}"}), 502
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500 


#team whatsapp tracking system


team_webhooks_collection = db["teamWebhooks"]
team_webhooks_collection.create_index("token", unique=True)
team_webhooks_collection.create_index("employeeNumber")
 
team_webhook_messages_collection = db["teamWebhookMessages"]
team_webhook_messages_collection.create_index([("token", 1), ("number", 1), ("timestamp", 1)])
team_webhook_messages_collection.create_index([("token", 1), ("messageId", 1)], unique=True, sparse=True)
team_webhook_messages_collection.create_index([("employeeNumber", 1), ("timestamp", 1)])
 
LEAD_FLAG_COLLECTIONS = ["Leads", "RentalLeads", "sellingLeads", "agentLeads"]
 
 
def generate_webhook_token():
    """Short, URL-safe, hard-to-guess token used in the public webhook path."""
    return secrets.token_urlsafe(24).replace("_", "").replace("-", "")[:32]
 
 
def find_lead_by_phone_number(raw_number):
    """
    Matches an inbound WhatsApp sender number against the 4 lead
    collections. Matches on the last 10 digits (not full normalized
    string) since 'Phone Number' is stored in mixed formats across this
    app (with/without country code, with/without '+', etc) — the last
    10 digits are the one thing that's always the actual mobile number.
    Returns {"collection", "leadId", "name", "leadType"} or None.
    """
    digits = re.sub(r"\D", "", str(raw_number or ""))
    if not digits:
        return None
    last10 = digits[-10:] if len(digits) >= 10 else digits
    if len(last10) < 10:
        return None
 
    variants = phone_variants(last10)
    if not variants:
        return None
    for coll_name in LEAD_FLAG_COLLECTIONS:
        try:
            lead = db[coll_name].find_one({"Phone Number": {"$in": variants}})
        except Exception:
            lead = None
        if lead:
            return {
                "collection": coll_name,
                "leadId": str(lead["_id"]),
                "name": lead.get("Lead Name") or lead.get("Name") or "Unknown",
                "leadType": _normalize_lead_type_field(lead.get("LeadType"))
            }
    return None
 
 
def _parse_wa_timestamp(ts_raw, fallback):
    """Parses the ISO timestamp shape used by this WhatsApp provider,
    e.g. '2026-08-26T07:08:15.000Z'. Falls back to server time."""
    if not ts_raw:
        return fallback
    for fmt in ("%Y-%m-%dT%H:%M:%S.%fZ", "%Y-%m-%dT%H:%M:%SZ"):
        try:
            return datetime.strptime(str(ts_raw).strip(), fmt)
        except ValueError:
            continue
    return fallback
 
 
@app.route("/team-webhooks")
def team_webhooks_page():
    if not session.get("user_id") or session.get("role") not in ("admin", "emp"):
        return redirect("/")
    return render_template(
        "team_webhooks.html",
        employee_name=session.get("employee_name"),
        employee_number=session.get("employee_number"),
        role=session.get("role")
    )
 
 
@app.route("/api/team-webhooks/members", methods=["GET"])
def team_webhooks_members():
    """Every teamAssign member, flagged with webhook status + quick stats."""
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
 
    try:
        members = list(db["teamAssign"].find(
            {},
            {"Employee name": 1, "Employee number": 1, "roll": 1, "Active": 1}
        ).sort("Employee name", 1))
 
        existing = {w["employeeNumber"]: w for w in team_webhooks_collection.find()}
 
        data = []
        for m in members:
            num = m.get("Employee number")
            if num is None:
                continue
            wh = existing.get(num)
            entry = {
                "name": m.get("Employee name", "Unknown"),
                "number": num,
                "role": (m.get("roll") or "").strip().lower(),
                "active": m.get("Active", True),
                "hasWebhook": bool(wh),
                "waStatus": wh.get("waStatus") if wh else None,
                "hasInstance": bool(wh and wh.get("instanceId")),                
                
                "token": wh.get("token") if wh else None,
                "lastReceivedAt": None,
                "conversationCount": 0,
                "leadConversationCount": 0
            }
            if wh:
                token = wh.get("token")
                entry["lastReceivedAt"] = (
                    format_ist(wh.get("lastReceivedAt"))
                    if isinstance(wh.get("lastReceivedAt"), datetime) else None
                )
                numbers = team_webhook_messages_collection.distinct("number", {"token": token})
                entry["conversationCount"] = len(numbers)
                entry["leadConversationCount"] = len(
                    team_webhook_messages_collection.distinct("number", {"token": token, "isLead": True})
                )
            data.append(entry)
 
        return jsonify({"success": True, "data": data}), 200
 
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500
 
 
@app.route("/api/team-webhooks/generate", methods=["POST"])
def team_webhooks_generate():
    """
    Creates (or re-uses) a unique webhook token for one employee number.
    Pass {"number": <employee number>, "regenerate": true} to force a
    brand-new token (invalidates the old URL immediately).
    """
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
 
    try:
        data = request.json or {}
        raw_number = data.get("number")
        if raw_number is None:
            return jsonify({"success": False, "message": "number is required"}), 400
 
        try:
            number = int(str(raw_number).strip())
        except ValueError:
            return jsonify({"success": False, "message": "Invalid employee number"}), 400
 
        member = db["teamAssign"].find_one({"Employee number": number})
        if not member:
            return jsonify({"success": False, "message": "Team member not found"}), 404
 
        existing = team_webhooks_collection.find_one({"employeeNumber": number})
        if existing and not data.get("regenerate"):
            return jsonify({
                "success": True,
                "token": existing["token"],
                "webhookUrl": f"/webhook/team/{existing['token']}",
                "regenerated": False
            }), 200
 
        old_token = existing.get("token") if existing else None
        token = generate_webhook_token()
        now = datetime.utcnow()
 
        team_webhooks_collection.update_one(
            {"employeeNumber": number},
            {
                "$set": {
                    "employeeNumber": number,
                    "employeeName": member.get("Employee name", "Unknown"),
                    "token": token,
                    "regeneratedAt": now
                },
                "$setOnInsert": {"createdAt": now, "lastPayload": None, "lastReceivedAt": None}
            },
            upsert=True
        )
 
        # Regenerating orphans old messages under the dead token — drop them
        # so the new inbox starts clean instead of carrying stale history
        # under a token that no longer routes anywhere.
        if old_token:
            team_webhook_messages_collection.delete_many({"token": old_token})
 
        return jsonify({
            "success": True,
            "token": token,
            "webhookUrl": f"/webhook/team/{token}",
            "regenerated": bool(existing)
        }), 200
 
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500
 
 
@app.route("/api/team-webhooks/delete/<token>", methods=["DELETE"])
def team_webhooks_delete(token):
    """Admin-only — permanently kills a webhook URL and its message history."""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    team_webhooks_collection.delete_one({"token": token})
    team_webhook_messages_collection.delete_many({"token": token})
    return jsonify({"success": True}), 200
 
 
# ---------------------------------------------------------------------
# PUBLIC INBOUND ENDPOINT — no session/auth check on purpose. Paste this
# URL into your unofficial WhatsApp API per team member. Every inbound
# 1:1 message becomes its own stored message; group messages update the
# webhook's raw lastPayload for debugging but aren't turned into a chat.
# ---------------------------------------------------------------------
@app.route("/webhook/team/<token>", methods=["GET", "POST"])
def team_webhook_receiver(token):
    wh = team_webhooks_collection.find_one({"token": token})
    if not wh:
        return jsonify({"success": False, "message": "Invalid webhook token"}), 404
 
    if request.method == "GET":
        challenge = request.args.get("hub.challenge")
        if challenge:
            return challenge, 200
        return jsonify({"success": True, "message": "Webhook is live"}), 200
 
    try:
        raw_body = request.get_data() or b""
        body = request.get_json(silent=True)
        if body is None:
            body = request.form.to_dict() or {}

        # ---- Wirebase Developer API: verify signature + normalize payload ----
        sig_header = request.headers.get("X-Wirebase-Signature", "")
        if sig_header and wh.get("webhookSecret"):
            ts_header = request.headers.get("X-Wirebase-Timestamp", "")
            expected = "sha256=" + hmac.new(
                wh["webhookSecret"].encode("utf-8"),
                f"{ts_header}.".encode("utf-8") + raw_body,
                hashlib.sha256
            ).hexdigest()
            if not hmac.compare_digest(sig_header, expected):
                return jsonify({"success": False, "message": "Bad signature"}), 401

        body = normalize_wirebase_event(body, token)
        if body is None:                       # instance.status event, already saved
            return jsonify({"success": True}), 200
 
        now = datetime.utcnow()
 
        team_webhooks_collection.update_one(
            {"token": token},
            {"$set": {
                "lastPayload": body,
                "lastReceivedAt": now,
                "lastReceivedFormatted": format_ist(now)
            }}
        )
 
        raw_number = body.get("number") if isinstance(body, dict) else None
        message_text = body.get("message") if isinstance(body, dict) else None
        is_group = bool(body.get("isGroup")) if isinstance(body, dict) else False
        # NEW: "in" = customer messaged the team member, "out" = team member
        # (or their WhatsApp Business app) replied. Defaults to "in" for any
        # older payload shape that doesn't send this field.
        direction = (body.get("direction") or "in").strip().lower()
        if direction not in ("in", "out"):
            direction = "in"
 
        if raw_number and message_text and not is_group:
            number = normalize_number(raw_number)
            if number and len(number) == 10:
                number = "91" + number
 
            message_id = body.get("messageId") or secrets.token_hex(12)
            msg_dt = _parse_wa_timestamp(body.get("timestamp"), now)
            lead_match = find_lead_by_phone_number(number)

            # NEW: pushName is always null on outgoing messages (per the
            # provider's payload shape) since it's the customer's WhatsApp
            # display name, not the employee's — so outgoing messages fall
            # back to the employee's own CRM name instead of the raw number.
            display_name = body.get("pushName") or (
                wh.get("employeeName") if direction == "out" else None
            ) or number

            is_new_msg = True
            try:
                _store_res = team_webhook_messages_collection.update_one(
                    {"token": token, "messageId": message_id},
                    {"$setOnInsert": {
                        "token": token,
                        "employeeNumber": wh.get("employeeNumber"),
                        "messageId": message_id,
                        "number": number,
                        "pushName": display_name,
                        "message": message_text,
                        "direction": direction,
                        "isGroup": is_group,
                        "groupId": body.get("groupId"),
                        "instanceId": body.get("instanceId"),
                        "instanceName": body.get("instanceName"),
                        "timestamp": msg_dt,
                        "receivedAt": now,
                        "isLead": bool(lead_match),
                        "leadName": lead_match.get("name") if lead_match else None,
                        "leadType": lead_match.get("leadType") if lead_match else None,
                        "leadCollection": lead_match.get("collection") if lead_match else None,
                    }},
                    upsert=True
                )
            except Exception as msg_err:
                print(f"[team-webhook] failed to store message for token={token}: {msg_err}")
            else:
                is_new_msg = _store_res.upserted_id is not None

            # NEW: team chat changed -> re-summarise + re-score this lead (45s delay groups bursts)
            if lead_match:
                schedule_ai_score_by_phone(number, delay=45)

            # NEW: Activity Tracker — only the employee's OWN outgoing
            # messages count as their WhatsApp Engagement activity;
            # inbound customer messages aren't a "caller" action.
            # NEW: customer said "stop / do not spam" -> stop their follow-ups
            if direction == "in":
                try:
                    if globals().get("fu90_on_inbound"):
                        fu90_on_inbound(number, message_text)
                except Exception as _fu_err:
                    print(f"[fu90] inbound hook failed: {_fu_err}")
                _lvl = detect_optout_level(message_text)
                if _lvl == "hard" or (_lvl == "soft" and OPTOUT_PURGE_NOT_INTERESTED):
                    purge_optout_number(number, message_text, "team-webhook")
                elif _lvl == "soft" and lead_match:
                    try:
                        mark_followup_opt_out(lead_match["collection"], ObjectId(lead_match["leadId"]), message_text)
                    except Exception as optout_err:
                        print(f"[team-webhook] soft opt-out failed for {number}: {optout_err}")

            if direction == "out" and is_new_msg:
                emp_doc = db["teamAssign"].find_one({"Employee number": wh.get("employeeNumber")})
                log_activity(
                    activity_type="WHATSAPP",
                    source_platform="WhatsApp API / Export",
                    caller_number=wh.get("employeeNumber"),
                    caller_name=emp_doc.get("Employee name") if emp_doc else wh.get("employeeName"),
                    mobile=number,
                    customer_name=display_name,
                    start_time=msg_dt,
                    status="sent"
                )
 
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500
 
    return jsonify({"success": True}), 200
 
 
@app.route("/api/team-webhooks/conversations/<token>", methods=["GET"])
def team_webhooks_conversations(token):
    """Chat-list data: one row per WhatsApp number this member has heard from."""
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
 
    wh = team_webhooks_collection.find_one({"token": token})
    if not wh:
        return jsonify({"success": False, "message": "Invalid token"}), 404
 
    try:
        pipeline = [
            {"$match": {"token": token}},
            {"$sort": {"timestamp": 1}},
            {"$group": {
                "_id": "$number",
                "pushName": {"$last": "$pushName"},
                "lastMessage": {"$last": "$message"},
                "lastDirection": {"$last": "$direction"},  # NEW
                "lastTimestamp": {"$last": "$timestamp"},
                "messageCount": {"$sum": 1},
                "isLead": {"$last": "$isLead"},
                "leadName": {"$last": "$leadName"},
                "leadType": {"$last": "$leadType"},
            }},
            {"$sort": {"lastTimestamp": -1}}
        ]
        rows = list(team_webhook_messages_collection.aggregate(pipeline))
        data = [{
            "number": r["_id"],
            "pushName": r.get("pushName") or r["_id"],
            "lastMessage": r.get("lastMessage", ""),
            "lastDirection": r.get("lastDirection") or "in",  # NEW: "in" | "out"
            "lastTimestamp": format_ist(r.get("lastTimestamp")) if isinstance(r.get("lastTimestamp"), datetime) else "-",
            "lastTimestampRaw": r["lastTimestamp"].isoformat() if isinstance(r.get("lastTimestamp"), datetime) else None,
            "messageCount": r.get("messageCount", 0),
            "isLead": bool(r.get("isLead")),
            "leadName": r.get("leadName"),
            "leadType": r.get("leadType"),
        } for r in rows]
 
        return jsonify({
            "success": True,
            "employeeName": wh.get("employeeName"),
            "employeeNumber": wh.get("employeeNumber"),
            "data": data
        }), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500
 
 
@app.route("/api/team-webhooks/messages/<token>/<number>", methods=["GET"])
def team_webhooks_messages(token, number):
    """Full message thread for one WhatsApp number under one member's webhook."""
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
 
    wh = team_webhooks_collection.find_one({"token": token})
    if not wh:
        return jsonify({"success": False, "message": "Invalid token"}), 404
 
    try:
        docs = list(team_webhook_messages_collection.find(
            {"token": token, "number": number}
        ).sort("timestamp", 1))
 
        data = [{
            "messageId": d.get("messageId"),
            "message": d.get("message", ""),
            "direction": d.get("direction") or "in",  # NEW: "in" | "out"
            "timestamp": format_ist(d.get("timestamp")) if isinstance(d.get("timestamp"), datetime) else "-",
            "timestampRaw": d["timestamp"].isoformat() if isinstance(d.get("timestamp"), datetime) else None,
        } for d in docs]
 
        latest = docs[-1] if docs else {}
        return jsonify({
            "success": True,
            "number": number,
            "pushName": latest.get("pushName") or number,
            "isLead": bool(latest.get("isLead")),
            "leadName": latest.get("leadName"),
            "leadType": latest.get("leadType"),
            "data": data
        }), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500
 
 
        
# =====================================================================
# ROUND ROBIN LEAD AUTO-ASSIGNMENT + WIREBASE WHATSAPP NOTIFICATIONS
# =====================================================================
WIREBASE_API_KEY = os.getenv("WIREBASE_API_KEY")
WIREBASE_INSTANCE_NAME = os.getenv("WIREBASE_INSTANCE_NAME") or "nishahome"
WIREBASE_API_URL = "https://wirebase.sanjivanitechno.com/api/public/send"

round_robin_collection = db["roundRobinSettings"]


def send_wirebase_message(to_phone, message, instance_name=None):
    """Sends a text via the SUPER ADMIN's Wirebase-API instance. Falls back to the
    old Wirebase key only if no super admin / not connected. Never raises."""
    if not to_phone:
        print("[wirebase] no destination phone — skipping notification")
        return None

    ok, err, data = wb_send_via_super_admin(to_phone, {"type": "text", "message": message})
    if ok:
        return data or {"success": True}
    print(f"[wirebase] super-admin send failed ({err})")

    # ---- legacy fallback (delete this block when fully migrated) ----
    if not WIREBASE_API_KEY:
        return None
    try:
        resp = requests.post(
            WIREBASE_API_URL,
            headers={"X-API-Key": WIREBASE_API_KEY},
            json={"instanceName": instance_name or WIREBASE_INSTANCE_NAME,
                  "to": to_phone, "type": "text", "message": message},
            timeout=15
        )
        resp.raise_for_status()
        return resp.json()
    except Exception as e:
        print(f"[wirebase] legacy send failed to {to_phone}: {e}")
        return None


def notify_employee_lead_assigned(employee_number, lead_name, lead_phone, assigned_by="Round Robin (Auto)", warm_ai=False, warm_source="AI Caller"):
    """Best-effort WhatsApp ping (Wirebase) to the ONE employee the lead
    landed on. Runs in a background thread so a slow Wirebase call never
    delays the lead being saved. warm_ai=True -> 'Warm Lead' message."""
    try:
        emp_phone = normalize_phone_91(employee_number)
        if not emp_phone:
            return

        lead_phone_clean = normalize_phone_91(lead_phone) if lead_phone else ""

        if warm_ai:
            lines = [f"🔥 WARM LEAD — Warmed by {warm_source}!", "", f"Name: {lead_name or 'Unknown'}"]
            if lead_phone_clean:
                lines.append(f"Phone: +{lead_phone_clean}")
            lines += ["",
                      f"Our {warm_source} reached this lead and marked it WARM (interested).",
                      "It has been assigned to you via Round Robin. Please follow up promptly.",
                      "", "— NishaHomes CRM"]
        else:
            lines = ["🔔 New Lead Assigned!", "", f"Name: {lead_name or 'Unknown'}"]
            if lead_phone_clean:
                lines.append(f"Phone: +{lead_phone_clean}")
            lines += ["", f"Assigned to you by {assigned_by}. Please follow up promptly.", "", "— NishaHomes CRM"]
        message = "\n".join(lines)

        threading.Thread(
            target=send_wirebase_message,
            args=(emp_phone, message),
            daemon=True,
            name="wirebase-notify"
        ).start()
    except Exception as e:
        print(f"[round-robin] notify_employee_lead_assigned failed: {e}")


def get_round_robin_config():
    return round_robin_collection.find_one({"_id": "config"}) or {
        "_id": "config", "enabled": False, "employees": [], "pointer": 0
    }


def get_next_round_robin_employee():
    """
    Atomically hands out the next employee in the rotation. The pointer is
    advanced with a single $inc, so two leads arriving at the same instant
    can never get the same slot. Inactive members are skipped.
    Returns an employee number, or None if round robin is off / empty.
    """
    config = round_robin_collection.find_one({"_id": "config"})
    if not config or not config.get("enabled") or not config.get("employees"):
        return None

    for _ in range(len(config["employees"])):
        doc = round_robin_collection.find_one_and_update(
            {"_id": "config"},
            {"$inc": {"pointer": 1}},
            return_document=ReturnDocument.BEFORE
        )
        if not doc or not doc.get("enabled"):
            return None

        employees = doc.get("employees") or []
        if not employees:
            return None

        candidate = employees[int(doc.get("pointer", 0)) % len(employees)]
        member = db["teamAssign"].find_one({"Employee number": candidate}, {"Active": 1})
        if member and member.get("Active", True):
            return candidate
        # inactive / removed member -> loop again, take the next slot

    return None



# =====================================================================
# DHOLERA RULE: leads whose location is Dholera skip round robin and go
# to the one team member selected on the Round Robin page.
# =====================================================================
DHOLERA_RE = re.compile(r"dhol[ae]ra", re.I)


def is_dholera_text(text):
    return bool(DHOLERA_RE.search(str(text or "")))


def lead_is_dholera(lead):
    for k in ("Location Interested In", "Property Location", "Operating City"):
        if is_dholera_text((lead or {}).get(k)):
            return True
    return False


def get_dholera_owner():
    """Employee number selected for Dholera leads (must exist + be Active), else None."""
    cfg = round_robin_collection.find_one({"_id": "config"}) or {}
    num = cfg.get("dholeraNumber")
    if num in (None, ""):
        return None
    try:
        num = int(num)
    except (TypeError, ValueError):
        return None
    member = db["teamAssign"].find_one({"Employee number": num}, {"Active": 1})
    if member and member.get("Active", True):
        return num
    return None

def auto_assign_round_robin(collection_name, lead_id, phone_number, lead_name):
    """
    Called right after a BRAND NEW lead is inserted (or when an unassigned lead
    mentions Dholera). Dholera leads -> the selected Dholera user.
    Everything else -> next person in round robin. Already-assigned leads are never touched.
    """
    try:
        lead = db[collection_name].find_one(
            {"_id": lead_id},
            {"AssignToNumber": 1, "Location Interested In": 1, "Property Location": 1, "Operating City": 1}
        )
        if not lead:
            return
        if lead.get("AssignToNumber") not in (None, ""):
            print(f"[round-robin] lead {lead_id} already assigned - skipping")
            return

        employee_number = None
        assigned_by = "Round Robin (Auto)"

        if lead_is_dholera(lead):
            employee_number = get_dholera_owner()
            if employee_number:
                assigned_by = "Dholera Rule (Auto)"
            else:
                print("[round-robin] Dholera lead but no Dholera user selected - using normal round robin")

        if not employee_number:
            employee_number = get_next_round_robin_employee()
        if not employee_number:
            return

        employee = db["teamAssign"].find_one({"Employee number": employee_number})
        if not employee:
            print(f"[round-robin] employee {employee_number} not found in teamAssign - skipping")
            return

        now = datetime.utcnow()
        history_entry = {
            "by": assigned_by,
            "byNumber": None,
            "to": employee.get("Employee name"),
            "toNumber": employee_number,
            "at": now
        }

        # Only assign if it is STILL unassigned (protects against a double-assign race)
        result = db[collection_name].update_one(
            {
                "_id": lead_id,
                "$or": [
                    {"AssignToNumber": {"$exists": False}},
                    {"AssignToNumber": None},
                    {"AssignToNumber": ""}
                ]
            },
            {
                "$set": {
                    "AssignTo": employee.get("Employee name"),
                    "AssignToNumber": employee_number,
                    "AssignedBy": assigned_by,
                    "AssignedByNumber": None,
                    "AssignedAt": now
                },
                "$push": {"AssignmentHistory": history_entry}
            }
        )

        if result.matched_count == 0:
            print(f"[round-robin] lead {lead_id} got assigned by someone else first - no notification sent")
            return

        notify_employee_lead_assigned(employee_number, lead_name, phone_number, assigned_by=assigned_by)
        print(f"[round-robin] lead {lead_id} -> {employee.get('Employee name')} ({employee_number}) via {assigned_by}")

    except Exception:
        import traceback
        traceback.print_exc()


# =====================================================================
# WARM LEAD (AI CALLER) -> ROUND ROBIN
# When the AI agent's call ends with lead status "warm", the lead goes to
# the next selected employee in Round Robin and that employee gets the
# "Warm Lead - Warmed by AI Caller" WhatsApp. Happens ONCE per lead.
# =====================================================================
AI_WARM_REASSIGN_IF_ASSIGNED = True     # True = warm lead moves to the next RR employee even if already assigned
                                        # False = only unassigned warm leads are assigned
AI_WARM_ASSIGNED_BY = "AI Caller (Warm Lead)"


def assign_warm_lead_round_robin(collection_name, lead_id, assigned_by=AI_WARM_ASSIGNED_BY, source_label="AI Caller"):
    try:
        lead = db[collection_name].find_one(
            {"_id": lead_id},
            {"AIWarmAssignedAt": 1, "AssignToNumber": 1, "Phone Number": 1,
             "Lead Name": 1, "Name": 1, "Location Interested In": 1,
             "Property Location": 1, "Operating City": 1}
        )
        if not lead:
            return
        if lead.get("AIWarmAssignedAt"):
            return                                   # already routed once - never reshuffle

        already_assigned = lead.get("AssignToNumber") not in (None, "")
        if already_assigned and not AI_WARM_REASSIGN_IF_ASSIGNED:
            return

        employee_number = None
        if lead_is_dholera(lead):                    # keep the existing Dholera rule
            employee_number = get_dholera_owner()
        if not employee_number:
            employee_number = get_next_round_robin_employee()
        if not employee_number:
            print("[warm-ai] round robin is off / empty - warm lead not assigned")
            return

        employee = db["teamAssign"].find_one({"Employee number": employee_number})
        if not employee:
            return

        now = datetime.utcnow()
        history_entry = {
            "by": assigned_by, "byNumber": None,
            "to": employee.get("Employee name"), "toNumber": employee_number, "at": now
        }
        # atomic claim: only ONE worker/thread can route this lead
        res = db[collection_name].update_one(
            {"_id": lead_id, "AIWarmAssignedAt": {"$exists": False}},
            {"$set": {
                "AssignTo": employee.get("Employee name"),
                "AssignToNumber": employee_number,
                "AssignedBy": assigned_by,
                "AssignedByNumber": None,
                "AssignedAt": now,
                "AIWarmAssignedAt": now
            },
             "$push": {"AssignmentHistory": history_entry}}
        )
        if res.modified_count == 0:
            return

        notify_employee_lead_assigned(
            employee_number,
            lead.get("Lead Name") or lead.get("Name") or "Unknown",
            lead.get("Phone Number"),
            assigned_by=assigned_by,
            warm_ai=True,
            warm_source=source_label
        )
        print(f"[warm-ai] lead {lead_id} -> {employee.get('Employee name')} ({employee_number})")
    except Exception:
        import traceback
        traceback.print_exc()

# =====================================================================
# WIREBASE DEVELOPER API (wirebaseapi)
# - every team member scans their OWN QR (one instance per member)
# - the Super Admin's instance sends all alerts / notifications / reports
# - instances forward incoming/outgoing messages to /webhook/team/<token>
# =====================================================================
import hmac
import hashlib

WIREBASE_DEV_BASE_URL = (os.getenv("WIREBASE_DEV_BASE_URL") or "").rstrip("/")
WIREBASE_APP_SECRET = os.getenv("WIREBASE_APP_SECRET")
CRM_WEBHOOK_BASE_URL = (
    os.getenv("nishahomes_PUBLIC_BASE_URL") or os.getenv("PUBLIC_BASE_URL") or "https://crm.nishahomes.com"
).rstrip("/")


def wb_dev(method, path, payload=None, timeout=25):
    """Calls the Wirebase Developer API. Returns (ok, data, status_code). Never raises."""
    if not WIREBASE_DEV_BASE_URL or not WIREBASE_APP_SECRET:
        return False, {"error": "WIREBASE_DEV_BASE_URL / WIREBASE_APP_SECRET not set in .env"}, 0
    try:
        resp = requests.request(
            method, f"{WIREBASE_DEV_BASE_URL}/api/v1/developer{path}",
            headers={"Authorization": f"Bearer {WIREBASE_APP_SECRET}"},
            json=payload, timeout=timeout
        )
    except requests.RequestException as e:
        return False, {"error": f"Network error: {e}"}, 0
    try:
        data = resp.json()
    except ValueError:
        data = {"raw": resp.text[:300]}
    return resp.ok, data, resp.status_code


def _wb_err(data):
    if isinstance(data, dict):
        return str(data.get("error") or data.get("message") or data)[:250]
    return str(data)[:250]


def _wb_list(data, key):
    if isinstance(data, list):
        return data
    if isinstance(data, dict):
        v = data.get(key)
        if isinstance(v, list):
            return v
    return []


def _wb_is_connected(d):
    if not isinstance(d, dict):
        return False
    flag = d.get("connected") is True or str(d.get("status", "")).lower() == "connected"
    return flag and bool(d.get("phoneNumber"))


def _extract_qr(d):
    """Returns (qr_value, is_image). Handles data-URL images or raw QR strings."""
    if not isinstance(d, dict):
        return None, False
    for k in ("qr", "qrCode", "qrcode", "qr_code", "base64", "image", "dataUrl"):
        v = d.get(k)
        if isinstance(v, str) and v:
            return v, v.startswith("data:image")
    for nested in ("data", "instance"):
        if isinstance(d.get(nested), dict):
            q, img = _extract_qr(d[nested])
            if q:
                return q, img
    return None, False


def get_super_admin_instance_id():
    sa = db["teamAssign"].find_one({"SuperAdmin": True}, {"Employee number": 1})
    if not sa:
        return None, "No Super Admin selected (Round Robin page)"
    wh = team_webhooks_collection.find_one({"employeeNumber": sa.get("Employee number")})
    if not wh or not wh.get("instanceId"):
        return None, "Super Admin has not connected WhatsApp yet"
    return wh["instanceId"], None


def wb_send_via_super_admin(to_phone, payload):
    """Sends a message from the Super Admin's connected WhatsApp. Returns (ok, err, data)."""
    instance_id, err = get_super_admin_instance_id()
    if not instance_id:
        return False, err, None
    ok, data, st = wb_dev("POST", f"/instances/{instance_id}/messages", {"to": to_phone, **payload})
    if ok:
        return True, None, data
    return False, f"HTTP {st}: {_wb_err(data)}", data


def ensure_wa_instance(member):
    """Makes sure this team member has a webhook token, a tenant and a Wirebase instance.
    Returns (webhook_doc, error_message)."""
    number = member["Employee number"]
    name = member.get("Employee name") or str(number)
    now = datetime.utcnow()

    wh = team_webhooks_collection.find_one({"employeeNumber": number})
    if not wh:
        team_webhooks_collection.insert_one({
            "employeeNumber": number, "employeeName": name,
            "token": generate_webhook_token(), "createdAt": now,
            "lastPayload": None, "lastReceivedAt": None
        })
        wh = team_webhooks_collection.find_one({"employeeNumber": number})

    webhook_url = f"{CRM_WEBHOOK_BASE_URL}/webhook/team/{wh['token']}"
    ext = str(number)

    ok, data, st = wb_dev("POST", "/tenants", {"externalUserId": ext, "name": name, "webhookUrl": webhook_url})
    if not ok:
        return None, f"Tenant error: {_wb_err(data)}"

    if not wh.get("instanceId"):
        inst_name = f"nh-{number}"
        ok, data, st = wb_dev("POST", f"/tenants/{ext}/instances", {"name": inst_name, "webhookUrl": webhook_url})
        inst = None
        if ok:
            inst = data.get("instance") or data
        elif st == 409:   # name already taken -> find the existing one
            ok2, d2, _ = wb_dev("GET", f"/tenants/{ext}/instances")
            for it in _wb_list(d2, "instances"):
                if it.get("name") == inst_name:
                    iid = str(it.get("id") or it.get("_id"))
                    ok3, d3, _ = wb_dev("GET", f"/instances/{iid}")
                    inst = (d3.get("instance") if ok3 and isinstance(d3.get("instance"), dict) else d3) if ok3 else it
                    break
        if not inst:
            return None, f"Instance error: {_wb_err(data)}"

        instance_id = str(inst.get("id") or inst.get("_id") or "")
        if not instance_id:
            return None, "Instance created but no id returned"
        team_webhooks_collection.update_one({"_id": wh["_id"]}, {"$set": {
            "instanceId": instance_id,
            "instanceName": inst_name,
            "webhookSecret": inst.get("webhookSecret") or wh.get("webhookSecret"),
            "employeeName": name
        }})
        wh = team_webhooks_collection.find_one({"_id": wh["_id"]})

    return wh, None


def _save_wa_state(wh, status_data):
    state = "connected" if _wb_is_connected(status_data) else str(status_data.get("status") or "disconnected").lower()
    team_webhooks_collection.update_one({"_id": wh["_id"]}, {"$set": {
        "waStatus": state, "waPhone": status_data.get("phoneNumber"), "waStatusAt": datetime.utcnow()
    }})
    return state


def _wa_member_from_request(number_raw):
    try:
        number = int(str(number_raw).strip())
    except (TypeError, ValueError):
        return None
    return db["teamAssign"].find_one({"Employee number": number})


@app.route("/api/wa/connect", methods=["POST"])
def wa_connect():
    """Creates (if needed) + connects the member's instance and returns the QR to scan."""
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    member = _wa_member_from_request((request.json or {}).get("number"))
    if not member:
        return jsonify({"success": False, "message": "Team member not found"}), 404

    wh, err = ensure_wa_instance(member)
    if err:
        return jsonify({"success": False, "message": err}), 502

    iid = wh["instanceId"]
    wb_dev("POST", f"/instances/{iid}/connect")          # ok to fail if already connected

    ok, st_data, _ = wb_dev("GET", f"/instances/{iid}/status")
    if ok and _wb_is_connected(st_data):
        _save_wa_state(wh, st_data)
        return jsonify({"success": True, "state": "connected", "phone": st_data.get("phoneNumber")}), 200

    ok, qr_data, st = wb_dev("GET", f"/instances/{iid}/qr")
    if not ok:
        return jsonify({"success": False, "message": f"QR error: {_wb_err(qr_data)}"}), 502
    qr, is_img = _extract_qr(qr_data)
    return jsonify({"success": True, "state": "waiting_scan", "qr": qr, "isImage": is_img}), 200


@app.route("/api/wa/qr/<number>", methods=["GET"])
def wa_qr(number):
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    member = _wa_member_from_request(number)
    wh = team_webhooks_collection.find_one({"employeeNumber": member.get("Employee number")}) if member else None
    if not wh or not wh.get("instanceId"):
        return jsonify({"success": False, "message": "Not set up"}), 404
    ok, d, _ = wb_dev("GET", f"/instances/{wh['instanceId']}/qr")
    if not ok:
        return jsonify({"success": False, "message": _wb_err(d)}), 502
    qr, is_img = _extract_qr(d)
    return jsonify({"success": True, "qr": qr, "isImage": is_img}), 200


@app.route("/api/wa/status/<number>", methods=["GET"])
def wa_status(number):
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    member = _wa_member_from_request(number)
    wh = team_webhooks_collection.find_one({"employeeNumber": member.get("Employee number")}) if member else None
    if not wh or not wh.get("instanceId"):
        return jsonify({"success": True, "state": "not_setup"}), 200
    ok, d, _ = wb_dev("GET", f"/instances/{wh['instanceId']}/status")
    if not ok:
        return jsonify({"success": False, "message": _wb_err(d)}), 502
    state = _save_wa_state(wh, d)
    return jsonify({"success": True, "state": state, "phone": d.get("phoneNumber")}), 200

@app.route("/api/wa/debug/<number>", methods=["GET"])
def wa_debug(number):
    """Shows the RAW Wirebase status + QR response for one member (admin only)."""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    member = _wa_member_from_request(number)
    wh = team_webhooks_collection.find_one({"employeeNumber": member.get("Employee number")}) if member else None
    if not wh or not wh.get("instanceId"):
        return jsonify({"success": True, "note": "no instance saved for this member"}), 200
    iid = wh["instanceId"]
    _, st, _ = wb_dev("GET", f"/instances/{iid}/status")
    _, qr, _ = wb_dev("GET", f"/instances/{iid}/qr")
    if isinstance(qr, dict):   # shorten long base64 so it is readable
        qr = {k: (v[:60] + "…" if isinstance(v, str) and len(v) > 60 else v) for k, v in qr.items()}
    return jsonify({"instanceId": iid, "status_raw": st, "qr_raw": qr}), 200

@app.route("/api/wa/logout", methods=["POST"])
def wa_logout():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    member = _wa_member_from_request((request.json or {}).get("number"))
    wh = team_webhooks_collection.find_one({"employeeNumber": member.get("Employee number")}) if member else None
    if not wh or not wh.get("instanceId"):
        return jsonify({"success": False, "message": "Not set up"}), 404
    ok, d, _ = wb_dev("POST", f"/instances/{wh['instanceId']}/logout")
    if not ok:
        return jsonify({"success": False, "message": _wb_err(d)}), 502
    team_webhooks_collection.update_one({"_id": wh["_id"]}, {"$set": {"waStatus": "logged_out", "waPhone": None}})
    return jsonify({"success": True}), 200


@app.route("/api/wa/delete", methods=["POST"])
def wa_delete():
    """Deletes a member's Wirebase instance and clears it from the CRM so they can
    scan a fresh QR. Admin can delete anyone's; staff only their own."""
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403

    member = _wa_member_from_request((request.json or {}).get("number"))
    if not member:
        return jsonify({"success": False, "message": "Team member not found"}), 404

    if session.get("role") != "admin" and member.get("Employee number") != session.get("employee_number"):
        return jsonify({"success": False, "message": "You can only delete your own connection"}), 403

    wh = team_webhooks_collection.find_one({"employeeNumber": member.get("Employee number")})
    if not wh or not wh.get("instanceId"):
        return jsonify({"success": True, "message": "Nothing to delete"}), 200

    ok, d, st = wb_dev("DELETE", f"/instances/{wh['instanceId']}")
    if not ok and st != 404:      # 404 = already gone on Wirebase, still clean up locally
        return jsonify({"success": False, "message": f"Wirebase error: {_wb_err(d)}"}), 502

    team_webhooks_collection.update_one(
        {"_id": wh["_id"]},
        {"$unset": {"instanceId": "", "instanceName": "", "webhookSecret": "",
                    "waStatus": "", "waPhone": "", "waStatusAt": ""}}
    )
    return jsonify({"success": True}), 200

def _wb_live_instances():
    """Wirebase instance list, cached 20s so the dashboard never waits on an external API."""
    def _load():
        ok, d, _ = wb_dev("GET", "/instances", timeout=8)
        out = {}
        if ok:
            for it in _wb_list(d, "instances"):
                iid = str(it.get("id") or it.get("_id") or it.get("instanceId") or "")
                if iid:
                    out[iid] = it
        return out
    return cached_swr("wb_live_instances", 20, _load, max_stale_seconds=600)


@app.route("/api/wa/dashboard-status", methods=["GET"])
def wa_dashboard_status():
    """Only people SELECTED in Round Robin (and the Super Admin) see anything.
    - Selected member      -> only their own connection
    - Super Admin          -> own connection + every selected member
    - Anyone else          -> nothing (section hidden)"""
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403

    my_num = session.get("employee_number")
    selected = set(get_round_robin_config().get("employees") or [])
    sa = db["teamAssign"].find_one({"SuperAdmin": True}, {"Employee number": 1, "Employee name": 1})
    sa_num = sa.get("Employee number") if sa else None
    is_super = bool(sa and sa_num == my_num)

    if not is_super and my_num not in selected:
        return jsonify({"success": True, "show": False, "data": []}), 200

    whs = {w["employeeNumber"]: w for w in team_webhooks_collection.find()}
    live = _wb_live_instances()

    def state_for(num):
        wh = whs.get(num)
        if not wh or not wh.get("instanceId"):
            return "not_setup", None
        it = live.get(wh["instanceId"])
        if it is not None:
            state = "connected" if _wb_is_connected(it) else "disconnected"
            phone = it.get("phoneNumber")
            if wh.get("waStatus") != state:
                team_webhooks_collection.update_one({"_id": wh["_id"]}, {"$set": {
                    "waStatus": state, "waPhone": phone, "waStatusAt": datetime.utcnow()}})
            return state, phone
        stored = wh.get("waStatus")
        return ("connected" if stored == "connected" else "disconnected"), wh.get("waPhone")

    if is_super:
        wanted = set(selected)
        wanted.add(sa_num)
    else:
        wanted = {my_num}

    members = list(db["teamAssign"].find(
        {"Employee number": {"$in": list(wanted)}, "Active": {"$ne": False}},
        {"Employee name": 1, "Employee number": 1, "roll": 1}))

    rows = []
    for m in members:
        num = m.get("Employee number")
        state, phone = state_for(num)
        rows.append({
            "name": m.get("Employee name", "Unknown"), "number": num,
            "role": (m.get("roll") or "").lower(), "state": state, "phone": phone,
            "isSelf": num == my_num, "isSuper": num == sa_num
        })
    order = {"disconnected": 0, "not_setup": 1, "connected": 2}
    rows.sort(key=lambda r: (order.get(r["state"], 3), r["name"].lower()))

    sa_info = None
    if sa:
        s_state, _ = state_for(sa_num)
        sa_info = {"name": sa.get("Employee name"), "state": s_state}

    return jsonify({"success": True, "show": True, "isSuperAdmin": is_super,
                    "superAdmin": sa_info, "data": rows}), 200


@app.route("/api/round-robin/super-admin", methods=["POST"])
def round_robin_set_super_admin():
    """Admin only. Only ONE member can be Super Admin at a time — making someone
    Super Admin automatically removes it from everyone else."""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    data = request.json or {}
    try:
        number = int(str(data.get("number")).strip())
    except ValueError:
        return jsonify({"success": False, "message": "Invalid employee number"}), 400

    member = db["teamAssign"].find_one({"Employee number": number})
    if not member:
        return jsonify({"success": False, "message": "Team member not found"}), 404

    if bool(data.get("enabled", True)):
        if (member.get("roll") or "").lower() not in ("admin", "emp"):
            return jsonify({"success": False, "message": "Only admin/emp can be Super Admin"}), 400
        db["teamAssign"].update_many({"Employee number": {"$ne": number}, "SuperAdmin": True},
                                     {"$unset": {"SuperAdmin": ""}})
        db["teamAssign"].update_one({"Employee number": number}, {"$set": {"SuperAdmin": True}})
        return jsonify({"success": True, "superAdmin": True}), 200

    db["teamAssign"].update_one({"Employee number": number}, {"$unset": {"SuperAdmin": ""}})
    return jsonify({"success": True, "superAdmin": False}), 200


def normalize_wirebase_event(body, token):
    """Converts a Wirebase Developer-API webhook (message.received / message.sent /
    instance.status) into the legacy flat shape the receiver already understands.
    Returns None for events that are fully handled here (instance.status)."""
    if not isinstance(body, dict) or not str(body.get("event", "")).startswith(("message.", "instance.")):
        return body    # legacy payload, pass through untouched

    event = body["event"]
    if event == "instance.status":
        team_webhooks_collection.update_one({"token": token}, {"$set": {
            "waStatus": str(body.get("status") or "").lower(),
            "waPhone": body.get("phoneNumber"),
            "waStatusAt": datetime.utcnow()
        }})
        return None

    m = body.get("message") or {}
    direction = body.get("direction") or ("out" if event == "message.sent" else "in")
    number = (m.get("to") if direction == "out" else m.get("from")) or m.get("from") or m.get("to")
    return {
        "number": number,
        "message": m.get("text") or (f"[{m.get('type')}]" if m.get("type") and str(m.get("type")).lower() != "text" else None),
        "messageId": m.get("id"),
        "timestamp": m.get("timestamp"), "direction": direction,
        "isGroup": bool(body.get("isGroup")), "groupId": body.get("groupId"),
        "pushName": body.get("pushName"), "instanceId": body.get("instanceId"),
        "instanceName": body.get("instanceName"),
    }

@app.route("/round-robin")
def round_robin_page():
    if not session.get("user_id") or session.get("role") != "admin":
        return redirect("/")
    return render_template(
        "round_robin.html",
        employee_name=session.get("employee_name"),
        employee_number=session.get("employee_number"),
        role=session.get("role")
    )


def get_assigned_lead_counts():
    """
    Counts every lead currently assigned to each employee number, across
    all 4 lead collections — regardless of HOW it was assigned (manual
    assign, bulk assign, or round-robin auto-assign). Powers the "Lead
    Workload" view on the Round Robin page.
    """
    counts = {}
    for coll_name in ("Leads", "RentalLeads", "sellingLeads", "agentLeads"):
        try:
            pipeline = [
                {"$match": {"AssignToNumber": {"$exists": True, "$ne": None}}},
                {"$group": {"_id": "$AssignToNumber", "count": {"$sum": 1}}}
            ]
            for row in db[coll_name].aggregate(pipeline):
                num = row["_id"]
                if num is None:
                    continue
                counts[num] = counts.get(num, 0) + row["count"]
        except Exception as e:
            print(f"[round-robin] assigned count aggregation failed for {coll_name}: {e}")
    return counts


@app.route("/api/round-robin/config", methods=["GET"])
def get_round_robin_config_api():
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403

    config = get_round_robin_config()
    employees_list = config.get("employees", [])

    members = list(db["teamAssign"].find(
        {"roll": {"$in": ["admin", "emp"]}},
        {"Employee name": 1, "Employee number": 1, "roll": 1, "Active": 1, "HideAllLeads": 1, "SuperAdmin": 1}
    ).sort("Employee name", 1))

    next_up = None
    if config.get("enabled") and employees_list:
        pointer = config.get("pointer", 0) % len(employees_list)
        next_number = employees_list[pointer]
        next_emp = db["teamAssign"].find_one({"Employee number": next_number})
        next_up = {
            "number": next_number,
            "name": next_emp.get("Employee name") if next_emp else "Unknown"
        }

    assigned_counts = get_assigned_lead_counts()

    return jsonify({
        "success": True,
        "enabled": config.get("enabled", False),
        "employees": employees_list,
        "dholeraNumber": config.get("dholeraNumber"),
        "nextUp": next_up,
        "members": [{
            "name": m.get("Employee name", "Unknown"),
            "number": m.get("Employee number"),
            "role": (m.get("roll") or "").strip().lower(),
            "active": m.get("Active", True),
            "hideAllLeads": bool(m.get("HideAllLeads", False)),
            "superAdmin": bool(m.get("SuperAdmin", False)),
            "assignedLeadsCount": assigned_counts.get(m.get("Employee number"), 0)
        } for m in members if m.get("Employee number") is not None]
    }), 200


@app.route("/api/round-robin/config", methods=["POST"])
def save_round_robin_config_api():
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403

    data = request.json or {}
    enabled = bool(data.get("enabled", False))
    employees_raw = data.get("employees", [])

    # only registered admin/emp members are allowed in the rotation
    valid_numbers = {
        m.get("Employee number")
        for m in db["teamAssign"].find({"roll": {"$in": ["admin", "emp"]}}, {"Employee number": 1})
    }

    employees = []
    for e in employees_raw:
        try:
            num = int(e)
        except (TypeError, ValueError):
            continue
        if num in valid_numbers and num not in employees:
            employees.append(num)

    # keep "who is next" stable when the list is edited
    existing = round_robin_collection.find_one({"_id": "config"}) or {}
    old_employees = existing.get("employees") or []
    old_pointer = int(existing.get("pointer", 0))

    pointer = 0
    if employees and old_employees:
        prev_next = old_employees[old_pointer % len(old_employees)]
        if prev_next in employees:
            pointer = employees.index(prev_next)

    round_robin_collection.update_one(
        {"_id": "config"},
        {"$set": {"enabled": enabled, "employees": employees, "pointer": pointer}},
        upsert=True
    )
    return jsonify({"success": True}), 200

@app.route("/api/round-robin/dholera", methods=["POST"])
def round_robin_set_dholera():
    """Admin only. Choose which team member receives all Dholera leads. number=null clears it."""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403

    data = request.json or {}
    raw = data.get("number")

    if raw in (None, ""):
        round_robin_collection.update_one({"_id": "config"}, {"$unset": {"dholeraNumber": ""}}, upsert=True)
        return jsonify({"success": True, "dholeraNumber": None}), 200

    try:
        number = int(str(raw).strip())
    except ValueError:
        return jsonify({"success": False, "message": "Invalid employee number"}), 400

    member = db["teamAssign"].find_one({"Employee number": number, "roll": {"$in": ["admin", "emp"]}})
    if not member:
        return jsonify({"success": False, "message": "Team member not found"}), 404

    round_robin_collection.update_one({"_id": "config"}, {"$set": {"dholeraNumber": number}}, upsert=True)
    return jsonify({"success": True, "dholeraNumber": number}), 200


# =====================================================================
# DASHBOARD: leads assigned to Round-Robin-selected employees
# GET /api/dashboard/rr-assignments?period=today|yesterday|week|this_month|last_7|lifetime|custom
#     &from=YYYY-MM-DD&to=YYYY-MM-DD      (from/to only for custom)
#     &number=<employee number>           (optional -> returns that employee's lead list)
# Period is matched on the lead's AssignedAt, using IST day boundaries.
# =====================================================================
def _rr_period_range_utc(period, from_s=None, to_s=None):
    off = timedelta(hours=5, minutes=30)
    ist_now = get_ist_now()
    today0 = ist_now.replace(hour=0, minute=0, second=0, microsecond=0)
    day = timedelta(days=1)

    if period == "today":
        s, e = today0, today0 + day
    elif period == "yesterday":
        s, e = today0 - day, today0
    elif period == "week":
        s, e = today0 - timedelta(days=today0.weekday()), today0 + day
    elif period == "last_7":
        s, e = today0 - timedelta(days=6), today0 + day
    elif period == "this_month":
        s, e = today0.replace(day=1), today0 + day
    elif period == "custom":
        try:
            s = datetime.strptime(from_s, "%Y-%m-%d")
            e = datetime.strptime(to_s, "%Y-%m-%d") + day
        except Exception:
            raise ValueError("Invalid custom date range")
        if e <= s:
            raise ValueError("'To' date must be after 'From' date")
    else:  # lifetime
        return None, None
    return s - off, e - off


@app.route("/api/dashboard/rr-assignments", methods=["GET"])
def dashboard_rr_assignments():
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    try:
        period = request.args.get("period", "today")
        try:
            start, end = _rr_period_range_utc(period, request.args.get("from"), request.args.get("to"))
        except ValueError as ve:
            return jsonify({"success": False, "message": str(ve)}), 400

        config = get_round_robin_config()
        emp_numbers = list(config.get("employees") or [])
        if not emp_numbers:
            return jsonify({"success": True, "enabled": bool(config.get("enabled")),
                            "data": [], "total": 0}), 200

        def _time_filter():
            if start is None:
                return {"AssignedAt": {"$exists": True}}
            return {"AssignedAt": {"$gte": start, "$lt": end}}

        # ---------- DETAIL: one employee's leads ----------
        number_arg = request.args.get("number")
        if number_arg:
            try:
                num = int(str(number_arg).strip())
            except ValueError:
                return jsonify({"success": False, "message": "Invalid employee number"}), 400

            type_map = {"Leads": "buying", "RentalLeads": "rental",
                        "sellingLeads": "selling", "agentLeads": "agent"}
            rows = []
            for coll_name, lt in type_map.items():
                q = {"AssignToNumber": num, **_time_filter()}
                for d in db[coll_name].find(q).sort("AssignedAt", -1).limit(1000):
                    rows.append((coll_name, lt, d))

            phones = set()
            for _, _, d in rows:
                p = normalize_phone_91(d.get("Phone Number"))
                if p:
                    phones.add(p)
            end_map = {}
            if phones:
                for ed in db["endData"].find({"Number": {"$in": list(phones)}},
                                             {"Number": 1, "Call Status": 1, "Interest Level": 1}):
                    end_map[ed.get("Number")] = ed

            out = []
            for coll_name, lt, d in rows:
                p = normalize_phone_91(d.get("Phone Number"))
                ed = end_map.get(p, {})
                at = d.get("AssignedAt")
                out.append({
                    "id": str(d["_id"]), "collection": coll_name, "leadType": lt,
                    "warmedByAI": bool(d.get("WarmedByAI")),
                    "name": d.get("Lead Name") or d.get("Name") or "Unknown",
                    "phone": p or str(d.get("Phone Number") or ""),
                    "status": ed.get("Call Status") or "Not called yet",
                    "interest": ed.get("Interest Level") or "",
                    "assignedBy": d.get("AssignedBy") or "",
                    "assignedAt": format_ist(at) if isinstance(at, datetime) else "-",
                    "_sort": at if isinstance(at, datetime) else datetime.min
                })
            out.sort(key=lambda x: x["_sort"], reverse=True)
            for o in out:
                o.pop("_sort", None)
            return jsonify({"success": True, "count": len(out), "data": out}), 200

        # ---------- SUMMARY: count per selected employee ----------
        members = {m["Employee number"]: m.get("Employee name", "Unknown")
                   for m in db["teamAssign"].find({"Employee number": {"$in": emp_numbers}},
                                                  {"Employee name": 1, "Employee number": 1})}
        counts = {n: 0 for n in emp_numbers}
        for coll_name in ("Leads", "RentalLeads", "sellingLeads", "agentLeads"):
            q = {"AssignToNumber": {"$in": emp_numbers}, **_time_filter()}
            for r in db[coll_name].aggregate([
                {"$match": q},
                {"$group": {"_id": "$AssignToNumber", "count": {"$sum": 1}}}
            ]):
                if r["_id"] in counts:
                    counts[r["_id"]] += r["count"]

        data = [{"name": members.get(n, "Unknown"), "number": n, "count": counts[n]} for n in emp_numbers]
        return jsonify({"success": True, "enabled": bool(config.get("enabled")),
                        "data": data, "total": sum(counts.values())}), 200

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/round-robin/reset-pointer", methods=["POST"])
def reset_round_robin_pointer():
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    round_robin_collection.update_one({"_id": "config"}, {"$set": {"pointer": 0}}, upsert=True)
    return jsonify({"success": True}), 200


@app.route("/api/round-robin/assigned-leads/<number>", methods=["GET"])
def get_assigned_leads_for_employee(number):
    """Full list of leads currently assigned to one employee, across all
    4 lead collections — includes leads assigned manually, via bulk
    assign, or by round robin. Powers the 'View' button on the Round
    Robin page's Lead Workload card."""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403

    try:
        employee_number = int(str(number).strip())
    except ValueError:
        return jsonify({"success": False, "message": "Invalid employee number"}), 400

    collection_type_map = {
        "Leads": "buying", "RentalLeads": "rental",
        "sellingLeads": "selling", "agentLeads": "agent"
    }

    def _clean(v, default="-"):
        if v is None or v == "":
            return default
        if isinstance(v, float) and math.isnan(v):
            return default
        return v

    out = []
    try:
        for coll_name, lead_type in collection_type_map.items():
            for d in db[coll_name].find({"AssignToNumber": employee_number}):
                out.append({
                    "id": str(d["_id"]),
                    "collection": coll_name,
                    "leadType": lead_type,
                    "name": _clean(d.get("Lead Name") or d.get("Name"), "Unknown"),
                    "phone": _clean(d.get("Phone Number")),
                    "location": _clean(d.get("Location Interested In") or d.get("Property Location")),
                    "budget": _clean(d.get("Budget Range") or d.get("Expected Price")),
                    "assignedBy": _clean(d.get("AssignedBy")),
                    "assignedAt": format_ist(d.get("AssignedAt")) if isinstance(d.get("AssignedAt"), datetime) else "-",
                })
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500

    out.sort(key=lambda x: x.get("assignedAt") or "", reverse=True)
    return jsonify({"success": True, "count": len(out), "data": out}), 200


# =====================================================================
# ACTIVITY TRACKER — page, summary/list APIs, manual Square Yards entry,
# and the "publish extracted property into real inventory" endpoint used
# by the WhatsApp Inventory Intelligence tool.
# =====================================================================
ACTIVITY_TYPES = [
    "CALLING", "WHATSAPP", "SQUARE_YARDS_LISTING",
    "NISHA_HOMES_LISTING", "SQUARE_YARDS_LEAD_CLAIM", "CRM", "SITE_VISIT"
]   # these 7 = the columns of the 3 PM / 10 PM report image (UI unchanged)

# Tracker-only types (shown on the Activity Tracker page, NOT in the report image)
TRACKER_EXTRA_TYPES = [
    "LISTING_EDIT", "LISTING_DELETE", "LISTING_APPROVAL", "STAGE_UPDATE",
    "REQUIREMENT", "LEAD_UPDATE", "LEAD_ASSIGN", "SITE_VISIT_SCHEDULE"
]
ALL_TRACKER_TYPES = ACTIVITY_TYPES + TRACKER_EXTRA_TYPES

# Weekly site-visit target (Monday to Saturday, IST)
WEEKLY_VISIT_TARGET = 5


def get_ist_week_range_utc():
    """Returns (week_start_utc, week_end_utc, days_left).
    Week = Monday 00:00 IST -> Sunday 00:00 IST (i.e. Mon-Sat working week).
    days_left = working days left INCLUDING today (Mon=6 ... Sat=1, Sun=0)."""
    ist_now = get_ist_now()
    monday_ist = ist_now.replace(hour=0, minute=0, second=0, microsecond=0) - timedelta(days=ist_now.weekday())
    start_utc = monday_ist - timedelta(hours=5, minutes=30)
    end_utc = start_utc + timedelta(days=6)
    days_left = max(0, 6 - ist_now.weekday())
    return start_utc, end_utc, days_left


def get_weekly_visit_stats(emp_number, emp_name):
    """Visits logged this week (Mon-Sat IST) vs the weekly target."""
    start_utc, end_utc, days_left = get_ist_week_range_utc()
    q = {"activity_type": "SITE_VISIT", "start_time": {"$gte": start_utc, "$lt": end_utc}}
    if emp_number is not None:
        clauses = [{"caller_number": emp_number}]
        if emp_name:
            clauses.append({"caller_name": emp_name})
        q["$or"] = clauses
    count = activity_collection.count_documents(q)
    return {
        "weekCount": count,
        "weekTarget": WEEKLY_VISIT_TARGET,
        "weekRemaining": max(0, WEEKLY_VISIT_TARGET - count),
        "daysLeft": days_left
    }


def get_activity_period_range(period):
    """Day / week / month windows are IST based (same as the 3 PM / 10 PM reports).
    Returns naive-UTC (start, end) or (None, None) for lifetime."""
    now = datetime.utcnow()
    off = timedelta(hours=5, minutes=30)
    ist_midnight = (now + off).replace(hour=0, minute=0, second=0, microsecond=0)
    if period == "today":
        return ist_midnight - off, now
    if period == "this_week":
        return ist_midnight - timedelta(days=ist_midnight.weekday()) - off, now
    month_start_ist = ist_midnight.replace(day=1)
    if period == "this_month":
        return month_start_ist - off, now
    if period == "last_month":
        prev_end_ist = month_start_ist - timedelta(seconds=1)
        prev_start_ist = prev_end_ist.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
        return prev_start_ist - off, prev_end_ist - off
    return None, None  # lifetime


def get_wa_message_stats(emp_number, start, end):
    """Wirebase DM stats: received / sent / how many different customers (1-to-1 chats only).
    emp_number None = all team members."""
    q = {"isGroup": {"$ne": True}}
    if emp_number is not None:
        q["employeeNumber"] = emp_number
    if start is not None:
        q["timestamp"] = {"$gte": start, "$lte": end}
    incoming = outgoing = 0
    contacts = set()
    try:
        for r in team_webhook_messages_collection.aggregate([
            {"$match": q},
            {"$group": {"_id": {"n": "$number", "d": {"$ifNull": ["$direction", "in"]}},
                        "c": {"$sum": 1}}}
        ], allowDiskUse=True):
            k = r["_id"]
            contacts.add(k["n"])
            if k["d"] == "out":
                outgoing += r["c"]
            else:
                incoming += r["c"]
    except Exception as e:
        print(f"[activity] wa stats failed: {e}")
    return {"incoming": incoming, "outgoing": outgoing, "contacts": len(contacts)}


@app.route("/activity-tracker")
def activity_tracker_page():
    if not session.get("user_id") or session.get("role") not in ("admin", "emp"):
        return redirect("/")
    return render_template(
        "activity_tracker.html",
        employee_name=session.get("employee_name"),
        employee_number=session.get("employee_number"),
        role=session.get("role")
    )


@app.route("/api/activity/callers", methods=["GET"])
def activity_callers():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    members = list(db["teamAssign"].find(
        {"roll": {"$in": ["admin", "emp", "partner"]}},
        {"Employee name": 1, "Employee number": 1, "roll": 1}
    ).sort("Employee name", 1))
    return jsonify({"success": True, "data": [
        {"name": m.get("Employee name", "Unknown"), "number": m.get("Employee number"),
         "role": (m.get("roll") or "").strip().lower()}
        for m in members if m.get("Employee number") is not None
    ]}), 200


def _resolve_activity_employee(raw_number):
    """Returns (employee_number, employee_name) for the selected caller.
    (None, None) means 'all team members'. Name is looked up so we can
    match logs by number OR name — the same way Team Status does."""
    if not raw_number:
        return None, None
    try:
        num = int(str(raw_number).strip())
    except ValueError:
        return raw_number, None
    member = db["teamAssign"].find_one({"Employee number": num}, {"Employee name": 1})
    return num, (member.get("Employee name") if member else None)


def _employee_or_clause(num_field, name_field, number, name):
    clauses = [{num_field: number}]
    if name:
        clauses.append({name_field: name})
    return clauses


def _calling_query(start, end, emp_number, emp_name):
    """Only SAVED call logs count (Call + WhatsApp Call), not button clicks."""
    q = {"CallAttemptOnly": {"$ne": True}}
    if start is not None:
        q["CreatedAt"] = {"$gte": start, "$lte": end}
    if emp_number is not None:
        q["$or"] = _employee_or_clause("CalledByNumber", "CalledBy", emp_number, emp_name)
    return q


def _other_activity_query(start, end, emp_number, emp_name):
    """Everything except CALLING comes from activityLog."""
    q = {"activity_type": {"$ne": "CALLING"}}
    if start is not None:
        q["start_time"] = {"$gte": start, "$lte": end}
    if emp_number is not None:
        q["$or"] = _employee_or_clause("caller_number", "caller_name", emp_number, emp_name)
    return q


@app.route("/api/activity/summary", methods=["GET"])
def activity_summary():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403

    period = request.args.get("period", "today")
    raw_number = request.args.get("number")
    start, end = get_activity_period_range(period)
    emp_number, emp_name = _resolve_activity_employee(raw_number)

    try:
        summary = {t: {"count": 0, "totalDuration": 0, "connected": 0, "notConnected": 0,
                       "newCount": 0, "duplicateCount": 0} for t in ALL_TRACKER_TYPES}

        # ---- everything except CALLING: from activityLog ----
        pipeline = [
            {"$match": _other_activity_query(start, end, emp_number, emp_name)},
            {"$group": {
                "_id": "$activity_type",
                "count": {"$sum": 1},
                "totalDuration": {"$sum": {"$ifNull": ["$duration_seconds", 0]}},
                "connected": {"$sum": {"$cond": [{"$eq": ["$status", "connected"]}, 1, 0]}},
                "notConnected": {"$sum": {"$cond": [{"$eq": ["$status", "not_connected"]}, 1, 0]}},
                "newCount": {"$sum": {"$cond": [{"$eq": ["$status", "new"]}, 1, 0]}},
                "duplicateCount": {"$sum": {"$cond": [{"$eq": ["$status", "duplicate"]}, 1, 0]}},
            }}
        ]
        for r in activity_collection.aggregate(pipeline):
            t = r["_id"]
            if t in summary:
                summary[t] = {
                    "count": r["count"],
                    "totalDuration": r.get("totalDuration", 0),
                    "connected": r.get("connected", 0),
                    "notConnected": r.get("notConnected", 0),
                    "newCount": r.get("newCount", 0),
                    "duplicateCount": r.get("duplicateCount", 0),
                }

        # ---- CALLING: from callLogs (same source as Team Status). Every Call-button click is a row ----
        call_pipeline = [
            {"$match": _calling_query(start, end, emp_number, emp_name)},
            {"$group": {
                "_id": None,
                "total": {"$sum": 1},
                "attemptOnly": {"$sum": {"$cond": [{"$eq": ["$CallAttemptOnly", True]}, 1, 0]}},
                "lost": {"$sum": {"$cond": [
                    {"$in": [{"$ifNull": ["$CallStatus", ""]}, list(LOST_CALL_STATUSES)]}, 1, 0
                ]}},
            }}
        ]
        call_rows = list(call_logs_collection.aggregate(call_pipeline))
        if call_rows:
            c = call_rows[0]
            summary["CALLING"] = {
                "count": c["total"],
                "totalDuration": 0,
                "connected": max(0, c["total"] - c["attemptOnly"] - c["lost"]),
                "notConnected": c["lost"],
                "waCalls": call_logs_collection.count_documents(
                    {**_calling_query(start, end, emp_number, emp_name), "CallMode": "WhatsApp Call"}),
                "newCount": 0,
                "duplicateCount": 0,
            }

        # ---- WhatsApp via Wirebase: received / sent / customers talked to ----
        summary["WHATSAPP"].update(get_wa_message_stats(emp_number, start, end))

        summary["SITE_VISIT"].update(get_weekly_visit_stats(emp_number, emp_name))
        return jsonify({"success": True, "period": period, "data": summary}), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/activity/call-targets", methods=["GET"])
def activity_call_targets():
    """Saved call logs per team member for one IST day, against the daily target."""
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    try:
        day = "yesterday" if request.args.get("day") == "yesterday" else "today"
        start, end = get_wa_report_range(day)

        member_query = {"roll": {"$in": ["admin", "emp"]}, "Active": {"$ne": False}}
        emp_number, _ = _resolve_activity_employee(request.args.get("number"))
        if emp_number is not None:
            member_query["Employee number"] = emp_number

        data = []
        for m in db["teamAssign"].find(member_query, {"Employee name": 1, "Employee number": 1}):
            num, name = m.get("Employee number"), m.get("Employee name")
            if num is None:
                continue
            q = _calling_query(start, end, num, name)
            total = call_logs_collection.count_documents(q)
            wa = call_logs_collection.count_documents({**q, "CallMode": "WhatsApp Call"})
            data.append({"name": name or "Unknown", "total": total, "phone": total - wa, "whatsapp": wa})

        data.sort(key=lambda x: (-x["total"], x["name"].lower()))
        return jsonify({"success": True, "target": ACTIVITY_REPORT_TARGETS["CALLING"], "data": data}), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/activity/list", methods=["GET"])
def activity_list():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403

    period = request.args.get("period", "today")
    raw_number = request.args.get("number")
    activity_type = request.args.get("type") or "ALL"
    start, end = get_activity_period_range(period)
    emp_number, emp_name = _resolve_activity_employee(raw_number)

    try:
        rows = []  # (sort_datetime, dict)

        # ---- non-calling rows from activityLog ----
        if activity_type != "CALLING":
            q = _other_activity_query(start, end, emp_number, emp_name)
            if activity_type != "ALL":
                q["activity_type"] = activity_type
            for d in activity_collection.find(q).sort("start_time", -1).limit(500):
                st = d.get("start_time")
                rows.append((st if isinstance(st, datetime) else datetime.min, {
                    "activityId": d.get("activity_id"),
                    "callerName": d.get("caller_name"),
                    "callerNumber": d.get("caller_number"),
                    "activityType": d.get("activity_type"),
                    "sourcePlatform": d.get("source_platform"),
                    "customerName": d.get("customer_name"),
                    "mobile": d.get("mobile"),
                    "propertyName": d.get("property_name"),
                    "leadId": d.get("lead_id"),
                    "status": d.get("status"),
                    "durationSeconds": d.get("duration_seconds"),
                    "startTime": format_ist(st) if isinstance(st, datetime) else "-",
                    "extra": d.get("extra", {})
                }))

        # ---- CALLING rows from callLogs ----
        if activity_type in ("ALL", "CALLING"):
            for c in call_logs_collection.find(
                _calling_query(start, end, emp_number, emp_name)
            ).sort("CreatedAt", -1).limit(500):
                created = c.get("CreatedAt")
                if c.get("CallAttemptOnly"):
                    status = "attempted"
                elif (c.get("CallStatus") or "") in LOST_CALL_STATUSES:
                    status = "not_connected"
                else:
                    status = "connected"
                rows.append((created if isinstance(created, datetime) else datetime.min, {
                    "activityId": str(c["_id"]),
                    "callerName": c.get("CalledBy"),
                    "callerNumber": c.get("CalledByNumber"),
                    "activityType": "CALLING",
                    "sourcePlatform": "Calling System",
                    "customerName": c.get("Name"),
                    "mobile": c.get("Number"),
                    "propertyName": None,
                    "leadId": None,
                    "status": status,
                    "durationSeconds": None,
                    "startTime": format_ist(created) if isinstance(created, datetime) else "-",
                    "extra": {
                        "callStatus": c.get("CallStatus", ""),
                        "interestLevel": c.get("InterestLevel", ""),
                        "detail": " · ".join(filter(None, [c.get("CallMode") or "Call", c.get("CallStatus")]))
                    }
                }))

        rows.sort(key=lambda r: r[0], reverse=True)
        data = [r[1] for r in rows[:500]]
        return jsonify({"success": True, "count": len(data), "data": data}), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


# =====================================================================
# WHATSAPP MESSAGING REPORT - team members connected via Wirebase
# received / sent / unique customers, per member, for a time window
# =====================================================================
def get_wa_report_range(period):
    """(start_utc, end_utc). Day windows use IST midnight."""
    now = datetime.utcnow()
    off = timedelta(hours=5, minutes=30)
    if period == "last_24h":
        return now - timedelta(hours=24), now
    if period == "last_48h":
        return now - timedelta(hours=48), now
    if period == "last_7d":
        return now - timedelta(days=7), now
    ist_midnight = get_ist_now().replace(hour=0, minute=0, second=0, microsecond=0)
    if period == "yesterday":
        return ist_midnight - timedelta(days=1) - off, ist_midnight - off
    if period == "this_month":
        return ist_midnight.replace(day=1) - off, now
    return ist_midnight - off, now          # "today"


def _wa_connected_members(connected_only=True):
    """Active admin/emp members that have a Wirebase instance."""
    whs = list(team_webhooks_collection.find(
        {"instanceId": {"$exists": True, "$nin": [None, ""]}},
        {"employeeNumber": 1, "waStatus": 1, "waPhone": 1}
    ))
    if not whs:
        return []
    team = {m["Employee number"]: m for m in db["teamAssign"].find(
        {"Employee number": {"$in": [w["employeeNumber"] for w in whs]},
         "roll": {"$in": ["admin", "emp"]}, "Active": {"$ne": False}},
        {"Employee name": 1, "Employee number": 1}
    )}
    out = []
    for w in whs:
        m = team.get(w["employeeNumber"])
        if not m:
            continue
        state = "connected" if w.get("waStatus") == "connected" else "disconnected"
        if connected_only and state != "connected":
            continue
        out.append({"number": w["employeeNumber"], "name": m.get("Employee name") or "Unknown",
                    "state": state, "phone": w.get("waPhone")})
    out.sort(key=lambda x: x["name"].lower())
    return out


@app.route("/api/activity/whatsapp-report", methods=["GET"])
def activity_whatsapp_report():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    try:
        period = request.args.get("period", "today")
        connected_only = request.args.get("connected_only", "1") == "1"
        start, end = get_wa_report_range(period)
        members = _wa_connected_members(connected_only)

        stats = {m["number"]: {"incoming": 0, "outgoing": 0, "contacts": set(),
                               "replied": set(), "last": None} for m in members}
        team_contacts = set()

        if stats:
            pipeline = [
                {"$match": {"employeeNumber": {"$in": list(stats.keys())},
                            "timestamp": {"$gte": start, "$lte": end},
                            "isGroup": {"$ne": True}}},
                {"$group": {"_id": {"e": "$employeeNumber", "n": "$number",
                                    "d": {"$ifNull": ["$direction", "in"]}},
                            "c": {"$sum": 1}, "last": {"$max": "$timestamp"}}}
            ]
            for r in team_webhook_messages_collection.aggregate(pipeline, allowDiskUse=True):
                k = r["_id"]
                s = stats.get(k["e"])
                if not s:
                    continue
                s["contacts"].add(k["n"])
                team_contacts.add(k["n"])
                if k["d"] == "out":
                    s["outgoing"] += r["c"]
                else:
                    s["incoming"] += r["c"]
                    s["replied"].add(k["n"])
                if r.get("last") and (s["last"] is None or r["last"] > s["last"]):
                    s["last"] = r["last"]

        data = []
        for m in members:
            s = stats[m["number"]]
            data.append({
                "number": m["number"], "name": m["name"], "state": m["state"], "phone": m["phone"],
                "incoming": s["incoming"], "outgoing": s["outgoing"],
                "total": s["incoming"] + s["outgoing"],
                "contacts": len(s["contacts"]), "replied": len(s["replied"]),
                "lastAt": format_ist(s["last"]) if s["last"] else None
            })
        data.sort(key=lambda x: (-x["total"], x["name"].lower()))

        return jsonify({
            "success": True, "period": period,
            "rangeText": f"{format_ist(start)}  →  {format_ist(end)} (IST)",
            "totals": {"incoming": sum(d["incoming"] for d in data),
                       "outgoing": sum(d["outgoing"] for d in data),
                       "contacts": len(team_contacts), "members": len(data)},
            "data": data
        }), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/activity/whatsapp-report/<int:emp_number>", methods=["GET"])
def activity_whatsapp_report_detail(emp_number):
    """Per-customer breakdown for ONE member."""
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    try:
        start, end = get_wa_report_range(request.args.get("period", "today"))
        pipeline = [
            {"$match": {"employeeNumber": emp_number,
                        "timestamp": {"$gte": start, "$lte": end},
                        "isGroup": {"$ne": True}}},
            {"$group": {
                "_id": "$number",
                "incoming": {"$sum": {"$cond": [{"$eq": ["$direction", "out"]}, 0, 1]}},
                "outgoing": {"$sum": {"$cond": [{"$eq": ["$direction", "out"]}, 1, 0]}},
                "last": {"$max": "$timestamp"},
                "pushName": {"$max": {"$cond": [{"$eq": ["$direction", "out"]}, None, "$pushName"]}},
                "leadName": {"$max": "$leadName"},
                "isLead": {"$max": "$isLead"}
            }},
            {"$sort": {"last": -1}},
            {"$limit": 500}
        ]
        customers = []
        for r in team_webhook_messages_collection.aggregate(pipeline, allowDiskUse=True):
            customers.append({
                "number": r["_id"],
                "name": r.get("leadName") or r.get("pushName") or r["_id"],
                "isLead": bool(r.get("isLead")),
                "incoming": r["incoming"], "outgoing": r["outgoing"],
                "lastAt": format_ist(r["last"]) if r.get("last") else "-"
            })
        return jsonify({"success": True, "count": len(customers), "customers": customers}), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500

@app.route("/api/activity/site-visit", methods=["POST"])
def activity_site_visit():
    """Logs a customer site visit. Stores the visitor's name + number.
    Counts toward the employee's weekly visit target (5 / Mon-Sat).
    Admin can log on behalf of another employee by sending employeeNumber."""
    if not session.get("user_id"):
        return jsonify({"success": False, "message": "Login required"}), 401

    data = request.json or {}
    visitor_name = (data.get("visitorName") or "").strip()
    visitor_mobile = (data.get("visitorMobile") or "").strip()
    if not visitor_name or not visitor_mobile:
        return jsonify({"success": False, "message": "Visitor name and mobile number are required"}), 400

    emp_number = session.get("employee_number")
    emp_name = session.get("employee_name")
    if session.get("role") == "admin" and data.get("employeeNumber"):
        try:
            num = int(str(data.get("employeeNumber")).strip())
            member = db["teamAssign"].find_one({"Employee number": num})
            if member:
                emp_number = num
                emp_name = member.get("Employee name")
        except ValueError:
            pass

    # Visit date (optional, YYYY-MM-DD, IST). Default = right now.
    visit_dt = datetime.utcnow()
    if data.get("visitDate"):
        try:
            d = datetime.strptime(str(data["visitDate"]).strip(), "%Y-%m-%d")
            visit_dt = d.replace(hour=12) - timedelta(hours=5, minutes=30)   # noon IST
        except ValueError:
            pass

    mobile = normalize_phone_91(visitor_mobile) if phone_last10(visitor_mobile) else visitor_mobile

    log_activity(
        activity_type="SITE_VISIT",
        source_platform="Site Visit",
        caller_number=emp_number,
        caller_name=emp_name,
        customer_name=visitor_name,
        mobile=mobile,
        property_name=data.get("propertyName", ""),
        start_time=visit_dt,
        status="completed",
        extra={"notes": data.get("notes", "")}
    )

    stats = get_weekly_visit_stats(emp_number, emp_name)
    return jsonify({"success": True, "weekly": stats}), 200

@app.route("/api/activity/square-yards-listing", methods=["POST"])
def activity_square_yards_listing():
    """Manual entry — Square Yards has no API integration here, so this
    is the one activity type staff log by hand, per the tracking brief."""
    if not session.get("user_id"):
        return jsonify({"success": False, "message": "Login required"}), 401
    data = request.json or {}
    log_activity(
        activity_type="SQUARE_YARDS_LISTING",
        source_platform="Square Yards",
        caller_number=session.get("employee_number"),
        caller_name=session.get("employee_name"),
        property_id=data.get("listingReference"),
        property_name=data.get("propertyName"),
        status=data.get("status", "new"),
        duration_seconds=data.get("durationSeconds"),
        extra={"notes": data.get("notes", "")}
    )
    return jsonify({"success": True}), 200


@app.route("/api/activity/square-yards-lead-claim", methods=["POST"])
def activity_square_yards_lead_claim():
    """Manual entry — Square Yards Lead Claim is a SEPARATE activity from
    Square Yards Listing, per rule #1 of the tracking brief."""
    if not session.get("user_id"):
        return jsonify({"success": False, "message": "Login required"}), 401
    data = request.json or {}
    log_activity(
        activity_type="SQUARE_YARDS_LEAD_CLAIM",
        source_platform="Square Yards",
        caller_number=session.get("employee_number"),
        caller_name=session.get("employee_name"),
        customer_name=data.get("customerName"),
        mobile=data.get("mobile"),
        lead_id=data.get("squareYardsLeadId"),
        property_name=data.get("propertyName"),
        status=data.get("status", "claimed"),
        duration_seconds=data.get("durationSeconds"),
        extra={"notes": data.get("notes", "")}
    )
    return jsonify({"success": True}), 200


@app.route("/api/inventory-intel/publish", methods=["POST"])
def inventory_intel_publish():
    """
    Publishes ONE extracted property record from the WhatsApp Inventory
    Intelligence tool (templates/whatsapp-inventory.html) into the real
    CRM inventory (projects_collection) — same shape as
    /api/projects/upload-inventory but with no file upload (photos stay
    on the staff member's phone in that browser-only tool). Logs a
    NISHA_HOMES_LISTING activity for the Activity Tracker.
    """
    if not session.get("user_id"):
        return jsonify({"success": False, "message": "Login required"}), 401

    try:
        data = request.json or {}
        name = (data.get("title") or "").strip()
        if not name:
            return jsonify({"success": False, "message": "title is required"}), 400

        inventory_data = {
            "listingBasis": "Individual property",
            "dealType": "For Sale" if (data.get("transaction") or "sale") == "sale" else "For Rent",
            "category": data.get("property_type", ""),
            "name": name,
            "location": ", ".join(filter(None, [data.get("location"), data.get("sector"), data.get("city")])),
            "configuration": data.get("bhk", ""),
            "furnishing": data.get("furnishing", ""),
            "areaUnit": data.get("area_unit", "sqft"),
            "carpetArea": data.get("area", ""),
            "superArea": "",
            "floor": data.get("floor", ""),
            "facing": data.get("facing", ""),
            "parking": data.get("parking", ""),
            "budget": data.get("price", ""),
            "quickNotes": data.get("usp", ""),
            "description": data.get("summary", ""),
            "img": None,
            "bannerUrl": None,
            "mediaUrls": [],
            "mediaPublicIds": [],
            "pdfUrl": None,
            "type": "inventory",
            "uniqueId": generate_unique_id(),
            "status": "pending" if session.get("role") == "partner" else "approved",
            "ownerNumber": session.get("employee_number"),
            "ownerName": session.get("employee_name"),
            "ownerRole": session.get("role"),
            "createdAt": datetime.utcnow(),
            "source": "whatsapp-inventory-intelligence",
            "dealerName": data.get("dealer_name", ""),
            "dealerPhone": data.get("dealer_phone", "")
        }

        # Media comes straight from the group webhook (already hosted) — keep the URLs as-is
        image_urls = [u for u in (data.get("image_urls") or []) if isinstance(u, str) and u.startswith("http")]
        video_urls = [u for u in (data.get("video_urls") or []) if isinstance(u, str) and u.startswith("http")]
        if image_urls or video_urls:
            inventory_data["img"] = image_urls[0] if image_urls else None
            inventory_data["bannerUrl"] = image_urls[0] if image_urls else None
            inventory_data["mediaUrls"] = image_urls + video_urls
            inventory_data["mediaStatus"] = "done"
        inventory_data["sourceGroup"] = data.get("sourceGroup", "")
        inventory_data["sourceMessageIds"] = data.get("msgIds") or []

        embed_and_attach(inventory_data)
        result = projects_collection.insert_one(inventory_data)
        invalidate_cache("inventory_dashboard_stats")

        log_activity(
            activity_type="NISHA_HOMES_LISTING",
            source_platform="WhatsApp Inventory Intelligence",
            caller_number=session.get("employee_number"),
            caller_name=session.get("employee_name"),
            property_id=str(result.inserted_id),
            property_name=name,
            status="new",
            extra={"dealerName": data.get("dealer_name", ""), "dealerPhone": data.get("dealer_phone", "")}
        )

        return jsonify({"success": True, "id": str(result.inserted_id)}), 201

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


#Autonotification to team 

# =====================================================================
# HIDE "ALL LEADS" SECTION — per-user toggle (Round Robin page)
# =====================================================================
@app.route("/api/round-robin/hide-all-leads", methods=["POST"])
def round_robin_hide_all_leads():
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403

    data = request.json or {}
    try:
        number = int(str(data.get("number")).strip())
    except ValueError:
        return jsonify({"success": False, "message": "Invalid employee number"}), 400

    hidden = bool(data.get("hidden", False))
    result = db["teamAssign"].update_one(
        {"Employee number": number},
        {"$set": {"HideAllLeads": hidden}}
    )
    if result.matched_count == 0:
        return jsonify({"success": False, "message": "Team member not found"}), 404

    return jsonify({"success": True, "hidden": hidden}), 200


# =====================================================================
# DAILY ACTIVITY REPORT (PNG) -> WhatsApp via Wirebase
# Sent to every member currently SELECTED in Round Robin, at 3 PM and
# 10 PM IST. Un-select a member and no report is generated for them.
# Image is saved in ./activity_reports, sent, then deleted on success.
# On failure: auto-retry, then an alert appears on the admin dashboard.
# =====================================================================
ACTIVITY_REPORT_DIR = os.path.join(DATA_DIR or os.path.dirname(os.path.abspath(__file__)), "activity_reports")
os.makedirs(ACTIVITY_REPORT_DIR, exist_ok=True)

# (slot key, hour in IST 24h, title shown on the report)
ACTIVITY_REPORT_SLOTS = [
    ("3PM", 15, "Afternoon Update - 3:00 PM"),
    ("10PM", 22, "Final Update - 10:00 PM"),
]
ACTIVITY_REPORT_CATCHUP_MINUTES = 60      # if server was down at slot time, still send within this window
ACTIVITY_REPORT_MAX_ATTEMPTS = 3          # send attempts per report before it is marked failed
ACTIVITY_REPORT_RETRY_WAITS = [30, 90]    # seconds to wait between attempts

ACTIVITY_REPORT_LABELS = {
    "CALLING": "Calling",
    "WHATSAPP": "WhatsApp Engagement",
    "SQUARE_YARDS_LISTING": "Square Yards Listing",
    "NISHA_HOMES_LISTING": "Nisha Homes Portal Listing",
    "SQUARE_YARDS_LEAD_CLAIM": "Square Yards Lead Claim",
    "CRM": "CRM Lead Addition",
    "SITE_VISIT": "Site Visits (Weekly)",
}
ACTIVITY_REPORT_SUBTEXT = {
    "WHATSAPP": "Messages sent",
    "SQUARE_YARDS_LISTING": "Listings logged",
    "NISHA_HOMES_LISTING": "Properties listed",
    "SQUARE_YARDS_LEAD_CLAIM": "Leads claimed",
}
# Daily target per activity. Colour of the number is based on this:
# 0 = RED, under 40% of target = BLACK, 40-99% = BROWN, target or more = GREEN.
ACTIVITY_REPORT_TARGETS = {
    "CALLING": 60,
    "WHATSAPP": 30,
    "SQUARE_YARDS_LISTING": 5,
    "NISHA_HOMES_LISTING": 5,
    "SQUARE_YARDS_LEAD_CLAIM": 5,
    "CRM": 5,
    "SITE_VISIT": WEEKLY_VISIT_TARGET,
}

REPORT_RED = (220, 38, 38)
REPORT_BLACK = (17, 24, 39)
REPORT_BROWN = (146, 84, 14)
REPORT_GREEN = (22, 163, 74)

activity_report_logs_collection = db["activityReportLogs"]


def _safe_remove(path):
    try:
        if path and os.path.exists(path):
            os.remove(path)
    except Exception as e:
        print(f"[activity-report] could not delete {path}: {e}")


def _set_report_log(log_id, **fields):
    fields["updatedAt"] = datetime.utcnow()
    activity_report_logs_collection.update_one(
        {"_id": log_id},
        {"$set": fields, "$setOnInsert": {"createdAt": datetime.utcnow()}},
        upsert=True
    )


def get_ist_day_range_utc():
    """Start of TODAY in IST (as naive UTC) -> now. This is the 'morning to now' window."""
    ist_now = get_ist_now()
    ist_midnight = ist_now.replace(hour=0, minute=0, second=0, microsecond=0)
    return ist_midnight - timedelta(hours=5, minutes=30), datetime.utcnow(), ist_now


def compute_activity_summary(emp_number, emp_name, start, end):
    """Same numbers the Activity Tracker page shows, for one employee."""
    summary = {t: {"count": 0, "connected": 0, "notConnected": 0,
                   "newCount": 0, "duplicateCount": 0} for t in ACTIVITY_TYPES}

    pipeline = [
        {"$match": _other_activity_query(start, end, emp_number, emp_name)},
        {"$group": {
            "_id": "$activity_type",
            "count": {"$sum": 1},
            "newCount": {"$sum": {"$cond": [{"$eq": ["$status", "new"]}, 1, 0]}},
            "duplicateCount": {"$sum": {"$cond": [{"$eq": ["$status", "duplicate"]}, 1, 0]}},
        }}
    ]
    for r in activity_collection.aggregate(pipeline):
        t = r["_id"]
        if t in summary:
            summary[t]["count"] = r["count"]
            summary[t]["newCount"] = r.get("newCount", 0)
            summary[t]["duplicateCount"] = r.get("duplicateCount", 0)

    call_pipeline = [
        {"$match": _calling_query(start, end, emp_number, emp_name)},
        {"$group": {
            "_id": None,
            "total": {"$sum": 1},
            "attemptOnly": {"$sum": {"$cond": [{"$eq": ["$CallAttemptOnly", True]}, 1, 0]}},
            "lost": {"$sum": {"$cond": [
                {"$in": [{"$ifNull": ["$CallStatus", ""]}, list(LOST_CALL_STATUSES)]}, 1, 0
            ]}},
        }}
    ]
    rows = list(call_logs_collection.aggregate(call_pipeline))
    if rows:
        c = rows[0]
        summary["CALLING"]["count"] = c["total"]
        summary["CALLING"]["notConnected"] = c["lost"]
        summary["CALLING"]["connected"] = max(0, c["total"] - c["attemptOnly"] - c["lost"])
        summary["CALLING"]["waCalls"] = call_logs_collection.count_documents(
            {**_calling_query(start, end, emp_number, emp_name), "CallMode": "WhatsApp Call"})

    summary["SITE_VISIT"].update(get_weekly_visit_stats(emp_number, emp_name))
    summary["WHATSAPP"].update(get_wa_message_stats(emp_number, start, end))
    return summary


def _activity_level_color(count, target):
    if count <= 0:
        return REPORT_RED
    ratio = count / float(target or 1)
    if ratio >= 1:
        return REPORT_GREEN
    if ratio >= 0.4:
        return REPORT_BROWN
    return REPORT_BLACK


# ---------------------------------------------------------------------
# TEAM COMPARISON DASHBOARD (one image, same for everyone)
# ---------------------------------------------------------------------
ACTIVITY_REPORT_COLS = {
    "CALLING": ("Calling", ""),
    "WHATSAPP": ("WhatsApp", "Msgs"),
    "SQUARE_YARDS_LISTING": ("Sq.Yards", "Listing"),
    "NISHA_HOMES_LISTING": ("Nisha", "Listing"),
    "SQUARE_YARDS_LEAD_CLAIM": ("Sq.Yards", "Claim"),
    "CRM": ("CRM", "Leads"),
    "SITE_VISIT": ("Site", "Visits"),
}


def _level_tint(color):
    return {
        REPORT_RED: (254, 226, 226),
        REPORT_GREEN: (220, 252, 231),
        REPORT_BROWN: (254, 243, 199),
    }.get(color, (243, 244, 246))


def _score_color(score):
    if score >= 75:
        return REPORT_GREEN
    if score >= 40:
        return REPORT_BROWN
    if score > 0:
        return REPORT_BLACK
    return REPORT_RED


def _draw_star(d, cx, cy, r, fill):
    pts = []
    for i in range(10):
        ang = -math.pi / 2 + i * math.pi / 5
        rad = r if i % 2 == 0 else r * 0.45
        pts.append((cx + rad * math.cos(ang), cy + rad * math.sin(ang)))
    d.polygon(pts, fill=fill)


def _fit_text(d, text, font, max_w):
    text = str(text or "")
    if d.textlength(text, font=font) <= max_w:
        return text
    while text and d.textlength(text + "...", font=font) > max_w:
        text = text[:-1]
    return text.rstrip() + "..."


def _center_text(d, cx, y, text, font, fill):
    w = d.textlength(str(text), font=font)
    d.text((cx - w / 2, y), str(text), font=font, fill=fill)


def build_team_report_rows(emp_numbers, start, end):
    """One row per selected + active employee, ranked by overall target achievement."""
    rows = []
    for num in emp_numbers:
        member = db["teamAssign"].find_one({"Employee number": num}, {"Employee name": 1, "Active": 1})
        if not member or member.get("Active", True) is False:
            continue
        name = member.get("Employee name") or "Unknown"
        summary = compute_activity_summary(num, name, start, end)

        vals, parts = {}, []
        for t in ACTIVITY_TYPES:
            s = summary.get(t, {})
            if t == "SITE_VISIT":
                count = s.get("weekCount", 0)
                target = s.get("weekTarget", WEEKLY_VISIT_TARGET)
            else:
                count = s.get("count", 0)
                target = ACTIVITY_REPORT_TARGETS.get(t, 5)
            vals[t] = {"count": count, "target": target}
            parts.append(min(count / float(target or 1), 1.0))

        rows.append({
            "number": num,
            "name": name,
            "wa": summary.get("WHATSAPP", {}),
            "calls": summary.get("CALLING", {}),
            "vals": vals,
            "score": int(round(sum(parts) / len(parts) * 100)) if parts else 0,
            "total": sum(summary.get(t, {}).get("count", 0) for t in ACTIVITY_TYPES),
        })

    rows.sort(key=lambda r: (-r["score"], -r["total"], r["name"].lower()))
    for i, r in enumerate(rows, 1):
        r["rank"] = i
    return rows


def build_activity_comparison_image(rows, slot_title, ist_now):
    """Returns PNG bytes of the team comparison dashboard."""
    W, pad = 1600, 40
    col_rank, col_name, col_act, col_score = 80, 330, 128, 214
    acts = ACTIVITY_TYPES
    header_h, kpi_h, thead_h = 220, 180, 104
    row_h, row_gap, team_h, footer_h = 100, 10, 100, 130
    n = max(1, len(rows))
    H = header_h + kpi_h + thead_h + 12 + n * (row_h + row_gap) + 10 + team_h + footer_h

    img = Image.new("RGB", (W, H), (245, 243, 238))
    d = ImageDraw.Draw(img)

    # ---------- HEADER ----------
    d.rectangle([0, 0, W, header_h], fill=BRAND_NAVY_SOLID)
    d.text((pad, 40), "NISHA HOMES", font=_font("bold", 40), fill=BRAND_GOLD)
    d.text((pad, 98), "Team Performance Comparison", font=_font("bold", 64), fill="white")
    d.text((pad, 176), "Your Trusted Real Estate Advisor", font=_font("regular", 24), fill=(200, 204, 214))

    f_date = _font("bold", 44)
    date_txt = ist_now.strftime("%d %b %Y")
    d.text((W - pad - d.textlength(date_txt, font=f_date), 44), date_txt, font=f_date, fill=BRAND_ORANGE)
    f_sub = _font("regular", 28)
    d.text((W - pad - d.textlength(slot_title, font=f_sub), 110), slot_title, font=f_sub, fill="white")
    win_txt = f"Today 12:00 AM to {ist_now.strftime('%I:%M %p')} IST"
    f_win = _font("regular", 24)
    d.text((W - pad - d.textlength(win_txt, font=f_win), 156), win_txt, font=f_win, fill=(200, 204, 214))
    d.line([(0, header_h), (W, header_h)], fill=BRAND_GOLD, width=5)

    # ---------- KPI CARDS ----------
    total_calls = sum(r["vals"]["CALLING"]["count"] for r in rows)
    total_acts = sum(r["total"] for r in rows)
    avg_score = int(round(sum(r["score"] for r in rows) / len(rows))) if rows else 0
    top = rows[0] if rows else None

    cards = [
        ("TEAM CALLS TODAY", str(total_calls), f"across {len(rows)} members", BRAND_ORANGE),
        ("TOTAL ACTIVITIES", str(total_acts), "all categories today", BRAND_GOLD),
        ("TOP PERFORMER", (top["name"] if top else "-"), (f"Score {top['score']}%" if top else ""), REPORT_GREEN),
        ("TEAM AVG SCORE", f"{avg_score}%", "average target achievement", _score_color(avg_score)),
    ]
    gap = 24
    cw = (W - 2 * pad - 3 * gap) // 4
    cy, ch = header_h + 26, kpi_h - 44
    for i, (label, value, sub, col) in enumerate(cards):
        cx = pad + i * (cw + gap)
        d.rounded_rectangle([cx, cy, cx + cw, cy + ch], radius=18, fill="white", outline=(225, 222, 214), width=2)
        d.rounded_rectangle([cx, cy + 14, cx + 10, cy + ch - 14], radius=5, fill=col)
        d.text((cx + 30, cy + 14), label, font=_font("bold", 20), fill=(107, 114, 128))
        f_val = _font("bold", 52 if i != 2 else 40)
        d.text((cx + 30, cy + 42 if i != 2 else cy + 48),
               _fit_text(d, value, f_val, cw - 60), font=f_val, fill=col if i != 1 else REPORT_BLACK)
        d.text((cx + 30, cy + ch - 34), sub, font=_font("regular", 20), fill=(150, 150, 150))

    # ---------- TABLE HEADER ----------
    name_x = pad + col_rank
    act_x0 = name_x + col_name
    score_x = act_x0 + len(acts) * col_act
    y0 = header_h + kpi_h
    d.rounded_rectangle([pad, y0, W - pad, y0 + thead_h - 8], radius=16, fill=BRAND_NAVY_SOLID)
    f_h = _font("bold", 20)
    f_ht = _font("regular", 17)
    _center_text(d, pad + col_rank / 2, y0 + 34, "#", _font("bold", 26), BRAND_GOLD)
    d.text((name_x + 10, y0 + 34), "EMPLOYEE", font=_font("bold", 24), fill=BRAND_GOLD)
    for i, t in enumerate(acts):
        cx = act_x0 + i * col_act + col_act / 2
        l1, l2 = ACTIVITY_REPORT_COLS.get(t, (t, ""))
        _center_text(d, cx, y0 + 10, _fit_text(d, l1, f_h, col_act - 8), f_h, "white")
        if l2:
            _center_text(d, cx, y0 + 34, _fit_text(d, l2, f_h, col_act - 8), f_h, "white")
        tgt = ACTIVITY_REPORT_TARGETS.get(t, 5)
        tgt_txt = f"tgt {tgt}/wk" if t == "SITE_VISIT" else f"tgt {tgt}"
        _center_text(d, cx, y0 + 62, tgt_txt, f_ht, BRAND_GOLD)
    _center_text(d, score_x + col_score / 2, y0 + 34, "SCORE", _font("bold", 24), BRAND_GOLD)

    # ---------- ROWS ----------
    best = {t: max([r["vals"][t]["count"] for r in rows] or [0]) for t in acts}
    badge_cols = {1: (212, 175, 55), 2: (156, 163, 175), 3: (180, 110, 60)}
    y = y0 + thead_h + 12
    f_name = _font("bold", 30)
    f_small = _font("regular", 21)
    f_cnt = _font("bold", 40)
    f_tg = _font("regular", 18)
    f_pct = _font("bold", 38)

    for r in rows:
        d.rounded_rectangle([pad, y, W - pad, y + row_h], radius=18, fill="white",
                            outline=(225, 222, 214), width=2)

        # rank badge
        bc = badge_cols.get(r["rank"], (209, 213, 219))
        bx, by = pad + col_rank / 2, y + row_h / 2
        d.ellipse([bx - 27, by - 27, bx + 27, by + 27], fill=bc)
        _center_text(d, bx, by - 17, r["rank"], _font("bold", 28),
                     "white" if r["rank"] <= 3 else REPORT_BLACK)

        # name + total
        d.text((name_x + 10, y + 16), _fit_text(d, r["name"], f_name, col_name - 24), font=f_name, fill=REPORT_BLACK)
        d.text((name_x + 10, y + 58), f"Total today: {r['total']}", font=f_small, fill=(107, 114, 128))

        # activity cells
        for i, t in enumerate(acts):
            v = r["vals"][t]
            count, target = v["count"], v["target"]
            if t == "CALLING" and not slot_title.startswith("Afternoon"):
                color = REPORT_GREEN if count >= target else REPORT_RED   # night report: 60+ green, else red
            else:
                color = _activity_level_color(count, target)
            cx0 = act_x0 + i * col_act
            ry = y + 10
            d.rounded_rectangle([cx0 + 6, ry, cx0 + col_act - 6, y + row_h - 10], radius=12, fill=_level_tint(color))
            _center_text(d, cx0 + col_act / 2, ry + 4, count, f_cnt, color)
            _center_text(d, cx0 + col_act / 2, ry + 54, f"/ {target}", f_tg, (130, 130, 130))
            if best[t] > 0 and count == best[t]:
                _draw_star(d, cx0 + col_act - 20, ry + 16, 9, (212, 175, 55))

        # score + progress bar
        sc = _score_color(r["score"])
        d.text((score_x + 18, y + 12), f"{r['score']}%", font=f_pct, fill=sc)
        bar_x1, bar_x2, bar_y = score_x + 18, score_x + col_score - 18, y + 66
        d.rounded_rectangle([bar_x1, bar_y, bar_x2, bar_y + 14], radius=7, fill=(229, 231, 235))
        fill_w = int((bar_x2 - bar_x1) * min(r["score"], 100) / 100)
        if fill_w > 0:
            d.rounded_rectangle([bar_x1, bar_y, bar_x1 + max(fill_w, 14), bar_y + 14], radius=7, fill=sc)

        y += row_h + row_gap

    # ---------- TEAM TOTAL ROW ----------
    y += 10
    d.rounded_rectangle([pad, y, W - pad, y + team_h - 12], radius=18, fill=BRAND_NAVY_SOLID)
    d.text((name_x - 50, y + 30), "TEAM TOTAL", font=_font("bold", 30), fill=BRAND_GOLD)
    for i, t in enumerate(acts):
        s = sum(r["vals"][t]["count"] for r in rows)
        _center_text(d, act_x0 + i * col_act + col_act / 2, y + 22, s, _font("bold", 40), "white")
    _center_text(d, score_x + col_score / 2, y + 22, f"{avg_score}%", _font("bold", 40), BRAND_ORANGE)
    y += team_h

    # ---------- LEGEND + FOOTER ----------
    f_leg = _font("regular", 22)
    x = pad
    for label, col in (("None", REPORT_RED), ("Low", REPORT_BLACK),
                       ("Medium", REPORT_BROWN), ("On target", REPORT_GREEN)):
        d.ellipse([x, y + 14, x + 20, y + 34], fill=col)
        d.text((x + 30, y + 10), label, font=f_leg, fill=(107, 114, 128))
        x += 30 + d.textlength(label, font=f_leg) + 40
    _draw_star(d, x + 10, y + 24, 10, (212, 175, 55))
    d.text((x + 28, y + 10), "Best in category", font=f_leg, fill=(107, 114, 128))
    d.text((pad, y + 52),
           "Score = average target achievement across all 7 activities (site visits counted weekly).",
           font=f_leg, fill=(150, 150, 150))
    d.text((pad, y + 84),
           f"Generated {ist_now.strftime('%I:%M %p')} IST  |  nishahomes.com",
           font=f_leg, fill=(150, 150, 150))

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def prepare_shared_activity_report(slot_title, emp_numbers):
    """Builds the ONE comparison PNG, saves it, returns everything needed to send it."""
    start, end, ist_now = get_ist_day_range_utc()
    rows = build_team_report_rows(emp_numbers, start, end)
    if not rows:
        raise RuntimeError("No active selected members to compare")

    png_bytes = build_activity_comparison_image(rows, slot_title, ist_now)
    filename = f"team_report_{ist_now.strftime('%Y-%m-%d')}_{secrets.token_hex(8)}.png"
    path = os.path.join(ACTIVITY_REPORT_DIR, filename)
    with open(path, "wb") as fh:
        fh.write(png_bytes)

    base_url = os.getenv("PUBLIC_BASE_URL", "https://crm.nishahomes.com")
    return {
        "rows": rows, "filename": filename, "path": path,
        "image_url": f"{base_url}/activity-reports/{filename}",
        "ist_now": ist_now,
    }


def build_activity_report_caption(shared, emp_number, slot_title):
    rows, ist_now = shared["rows"], shared["ist_now"]
    lines = [
        "📊 Team Performance Comparison",
        f"📅 {ist_now.strftime('%d %b %Y')} | {slot_title}",
    ]
    if rows:
        lines.append(f"🏆 Top performer: {rows[0]['name']} ({rows[0]['score']}%)")
    me = next((r for r in rows if r["number"] == emp_number), None)
    if me:
        lines.append(f"👤 You: rank #{me['rank']} of {len(rows)} | score {me['score']}%")
        calls = me["vals"]["CALLING"]
        wa_calls = me.get("calls", {}).get("waCalls", 0)
        mark = "🟢" if calls["count"] >= calls["target"] else "🔴"
        lines.append(f"{mark} Calls today: {calls['count']}/{calls['target']} "
                     f"(📞 {calls['count'] - wa_calls} call · 💬 {wa_calls} WhatsApp)")
        wa = me.get("wa") or {}
        if wa.get("incoming") or wa.get("outgoing"):
            lines.append(f"💬 WhatsApp today: ↓{wa.get('incoming', 0)} received · ↑{wa.get('outgoing', 0)} sent · {wa.get('contacts', 0)} customers")
        idle = [ACTIVITY_REPORT_LABELS[t] for t in ACTIVITY_TYPES if me["vals"][t]["count"] == 0]
        if idle:
            lines.append("⚠️ No activity yet: " + ", ".join(idle))
        sv = me["vals"]["SITE_VISIT"]
        left = max(0, sv["target"] - sv["count"])
        if left == 0:
            lines.append(f"✅ Site visits this week: {sv['count']}/{sv['target']} - target achieved")
        else:
            lines.append(f"🏠 Site visits this week: {sv['count']}/{sv['target']} - {left} more needed (Mon-Sat)")
    return "\n".join(lines)[:1000]


def send_wirebase_image(to_phone, image_url, caption, instance_name=None):
    """Sends an image via the SUPER ADMIN's instance. Returns (ok, error_message, response_json)."""
    ok, err, data = wb_send_via_super_admin(
        to_phone, {"type": "image", "url": image_url, "caption": caption})
    if ok:
        return True, None, data

    # ---- legacy fallback (delete this block when fully migrated) ----
    if not WIREBASE_API_KEY:
        return False, err, None
    try:
        resp = requests.post(
            WIREBASE_API_URL,
            headers={"X-API-Key": WIREBASE_API_KEY},
            json={"instanceName": instance_name or WIREBASE_INSTANCE_NAME,
                  "to": to_phone, "type": "image", "url": image_url, "caption": caption},
            timeout=60
        )
    except Exception as e:
        return False, f"{err} | legacy network error: {e}", None
    try:
        body = resp.json()
    except ValueError:
        body = {}
    if resp.ok and body.get("success"):
        return True, None, body
    return False, (body.get("error") or f"HTTP {resp.status_code}"), body


def deliver_activity_report(emp_number, slot_key, slot_title, log_id, shared=None):
    """Sends the team comparison image to ONE employee (with retries).
    `shared` = the already-built image for this slot. If None (admin Retry button),
    a fresh comparison image is built. On failure the PNG is kept and the log is
    marked 'failed' so the admin dashboard shows it with a Retry button."""
    ist_date = get_ist_now().strftime("%Y-%m-%d")
    base_fields = {
        "employeeNumber": emp_number, "slot": slot_key,
        "slotTitle": slot_title, "dateIST": ist_date
    }

    prev = activity_report_logs_collection.find_one({"_id": log_id}) or {}
    if prev.get("imageFile"):
        _safe_remove(os.path.join(ACTIVITY_REPORT_DIR, prev["imageFile"]))

    owns_file = shared is None
    emp_name = "Unknown"
    filename = None
    attempts = 0
    last_error = None

    try:
        member = db["teamAssign"].find_one({"Employee number": emp_number}) or {}
        emp_name = member.get("Employee name") or "Unknown"

        if shared is None:
            selected = get_activity_report_recipients()
            if emp_number not in selected:
                selected.append(emp_number)
            shared = prepare_shared_activity_report(slot_title, selected)

        filename = shared["filename"]
        caption = build_activity_report_caption(shared, emp_number, slot_title)
        to_phone = normalize_phone_91(emp_number)

        for attempt in range(1, ACTIVITY_REPORT_MAX_ATTEMPTS + 1):
            attempts = attempt
            ok, err, _ = send_wirebase_image(to_phone, shared["image_url"], caption)
            if ok:
                if owns_file:
                    _safe_remove(shared["path"])   # shared file is deleted by run_activity_report_slot
                _set_report_log(
                    log_id, status="sent", resolved=True, error=None,
                    attempts=attempts, employeeName=emp_name, imageFile=None, **base_fields
                )
                print(f"[activity-report] sent {slot_key} comparison report to {emp_name} ({emp_number})")
                return True

            last_error = err
            print(f"[activity-report] attempt {attempt} failed for {emp_name} ({emp_number}): {err}")
            if attempt < ACTIVITY_REPORT_MAX_ATTEMPTS:
                wait = ACTIVITY_REPORT_RETRY_WAITS[min(attempt - 1, len(ACTIVITY_REPORT_RETRY_WAITS) - 1)]
                time.sleep(wait)

    except Exception as e:
        import traceback
        traceback.print_exc()
        last_error = f"Report generation failed: {e}"

    _set_report_log(
        log_id, status="failed", resolved=False, error=last_error,
        attempts=attempts, employeeName=emp_name, imageFile=filename, **base_fields
    )
    return False


def get_wa_connected_numbers():
    """Employee numbers whose WhatsApp is connected to Wirebase RIGHT NOW
    (live check against Wirebase, falls back to the stored status if Wirebase is unreachable)."""
    out = []
    try:
        whs = list(team_webhooks_collection.find(
            {"instanceId": {"$exists": True, "$nin": [None, ""]}},
            {"employeeNumber": 1, "instanceId": 1, "waStatus": 1}
        ))
        if not whs:
            return []

        live = {}
        ok, d, _ = wb_dev("GET", "/instances")
        if ok:
            for it in _wb_list(d, "instances"):
                iid = str(it.get("id") or it.get("_id") or it.get("instanceId") or "")
                if iid:
                    live[iid] = it

        active = {m["Employee number"] for m in db["teamAssign"].find(
            {"Employee number": {"$in": [w["employeeNumber"] for w in whs]},
             "roll": {"$in": ["admin", "emp"]}, "Active": {"$ne": False}},
            {"Employee number": 1}
        )}

        for w in whs:
            num = w["employeeNumber"]
            if num not in active or num in out:
                continue
            it = live.get(w["instanceId"])
            connected = _wb_is_connected(it) if it is not None else (w.get("waStatus") == "connected")
            if connected:
                out.append(num)
    except Exception as e:
        print(f"[activity-report] wa connected lookup failed: {e}")
    return out


def get_activity_report_recipients():
    """Round Robin members + everyone with WhatsApp connected to Wirebase (no duplicates)."""
    nums = list(get_round_robin_config().get("employees") or [])
    for n in get_wa_connected_numbers():
        if n not in nums:
            nums.append(n)
    return nums


def run_activity_report_slot(slot_key, slot_title, manual=False):
    """Builds ONE comparison image and sends it to everyone CURRENTLY selected in Round Robin."""
    date_ist = get_ist_now().strftime("%Y-%m-%d")
    rr_selected = list(get_round_robin_config().get("employees") or [])
    wa_connected = get_wa_connected_numbers()      # everyone connected to Wirebase right now
    selected = rr_selected + [n for n in wa_connected if n not in rr_selected]
    if not selected:
        print(f"[activity-report] {slot_key}: nobody in Round Robin / connected to Wirebase - nothing to send")
        return

    shared = None          # built lazily, only AFTER we win a claim (scheduler loops every 30s)
    all_ok = True

    for emp in selected:
        # Re-check right before each send: still in Round Robin OR still WhatsApp-connected
        current = get_round_robin_config().get("employees") or []
        if emp not in current and emp not in wa_connected:
            continue

        member = db["teamAssign"].find_one({"Employee number": emp}, {"Active": 1})
        if not member or member.get("Active", True) is False:
            continue

        log_id = f"{date_ist}_{slot_key}_{emp}"
        if manual:
            log_id += f"_{int(time.time())}"

        # Atomic claim: only ONE gunicorn worker can send a given slot to a given person
        try:
            activity_report_logs_collection.insert_one({
                "_id": log_id, "status": "sending", "resolved": False,
                "employeeNumber": emp, "slot": slot_key, "slotTitle": slot_title,
                "dateIST": date_ist, "createdAt": datetime.utcnow(), "updatedAt": datetime.utcnow()
            })
        except DuplicateKeyError:
            continue

        # First successful claim -> build the single shared comparison image
        if shared is None:
            try:
                current_rr = get_round_robin_config().get("employees") or []
                current_selected = [n for n in selected if n in current_rr or n in wa_connected]
                shared = prepare_shared_activity_report(slot_title, current_selected)
            except Exception as build_err:
                import traceback
                traceback.print_exc()
                _set_report_log(
                    log_id, status="failed", resolved=False,
                    error=f"Report generation failed: {build_err}", attempts=0,
                    employeeNumber=emp, slot=slot_key, slotTitle=slot_title,
                    dateIST=date_ist, imageFile=None
                )
                all_ok = False
                continue

        try:
            ok = deliver_activity_report(emp, slot_key, slot_title, log_id, shared=shared)
            all_ok = all_ok and ok
        except Exception:
            import traceback
            traceback.print_exc()
            all_ok = False
        time.sleep(3)

    # Everyone got it -> delete the shared PNG. If anyone failed, keep it for the Retry button.
    if shared and all_ok:
        _safe_remove(shared["path"])


def activity_report_scheduler_loop():
    print("[activity-report] scheduler loop started (IST slots: "
          + ", ".join(f"{k}@{h}:00" for k, h, _ in ACTIVITY_REPORT_SLOTS) + ")")
    while True:
        try:
            ist_now = get_ist_now()
            for slot_key, hour, title in ACTIVITY_REPORT_SLOTS:
                slot_dt = ist_now.replace(hour=hour, minute=0, second=0, microsecond=0)
                if slot_dt <= ist_now < slot_dt + timedelta(minutes=ACTIVITY_REPORT_CATCHUP_MINUTES):
                    run_activity_report_slot(slot_key, title)
        except Exception:
            import traceback
            traceback.print_exc()
        time.sleep(30)


_activity_report_thread_started = False


def start_activity_report_scheduler():
    global _activity_report_thread_started
    if _activity_report_thread_started:
        return
    if os.environ.get("WERKZEUG_RUN_MAIN") == "true" or not app.debug:
        threading.Thread(target=activity_report_scheduler_loop, daemon=True,
                         name="activity-report-scheduler").start()
        _activity_report_thread_started = True
        print("[activity-report] scheduler thread launched")


start_activity_report_scheduler()


# Public (unguessable filename) — Wirebase has to be able to download the PNG.
@app.route("/activity-reports/<path:filename>")
def serve_activity_report(filename):
    return send_from_directory(ACTIVITY_REPORT_DIR, filename)


@app.route("/api/activity-report/failures", methods=["GET"])
def activity_report_failures():
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    docs = list(activity_report_logs_collection.find(
        {"status": "failed", "resolved": {"$ne": True}}
    ).sort("updatedAt", -1).limit(50))
    data = [{
        "id": d["_id"],
        "employeeName": d.get("employeeName") or "Unknown",
        "employeeNumber": d.get("employeeNumber"),
        "slot": d.get("slotTitle") or d.get("slot"),
        "date": d.get("dateIST"),
        "error": d.get("error") or "Unknown error",
        "attempts": d.get("attempts", 0),
        "at": format_ist(d.get("updatedAt")) if isinstance(d.get("updatedAt"), datetime) else "-"
    } for d in docs]
    return jsonify({"success": True, "count": len(data), "data": data}), 200


@app.route("/api/activity-report/retry/<log_id>", methods=["POST"])
def activity_report_retry(log_id):
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    doc = activity_report_logs_collection.find_one({"_id": log_id})
    if not doc or doc.get("status") != "failed":
        return jsonify({"success": False, "message": "No failed report found"}), 404

    activity_report_logs_collection.update_one(
        {"_id": log_id}, {"$set": {"status": "sending", "updatedAt": datetime.utcnow()}}
    )
    threading.Thread(
        target=deliver_activity_report,
        args=(doc["employeeNumber"], doc.get("slot", "RETRY"), doc.get("slotTitle", "Activity Report"), log_id),
        daemon=True, name="activity-report-retry"
    ).start()
    return jsonify({"success": True, "message": "Retry started"}), 200


@app.route("/api/activity-report/dismiss/<log_id>", methods=["POST"])
def activity_report_dismiss(log_id):
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    doc = activity_report_logs_collection.find_one({"_id": log_id})
    if doc and doc.get("imageFile"):
        _safe_remove(os.path.join(ACTIVITY_REPORT_DIR, doc["imageFile"]))
    activity_report_logs_collection.update_one(
        {"_id": log_id}, {"$set": {"resolved": True, "dismissed": True, "imageFile": None}}
    )
    return jsonify({"success": True}), 200


@app.route("/api/activity-report/send-now", methods=["POST"])
def activity_report_send_now():
    """Admin test button — sends a report right now to everyone selected in Round Robin."""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    threading.Thread(
        target=run_activity_report_slot,
        args=("MANUAL", "Manual Report", True),
        daemon=True, name="activity-report-manual"
    ).start()
    return jsonify({"success": True, "message": "Reports are being generated and sent"}), 200

# =====================================================================
# AI OUTBOUND CALLING (PravaahAI)
# Flow per lead (strictly ONE call at a time):
#   place AI call -> wait until Pravaah says "ready" (summary + recording +
#   transcript) -> fill lead fields -> send best matching property on
#   WhatsApp -> only THEN place the next call.
# Calls only run inside business hours (9 AM - 10 PM IST, same as Pravaah).
# =====================================================================
PRAVAAH_API_KEY = os.getenv("PRAVAAH_API_KEY")
PRAVAAH_BASE_URL = os.getenv("PRAVAAH_BASE_URL", "https://pravahai.sanjivanitechno.com/api/public/v1")
PRAVAAH_AGENT_ID = os.getenv("PRAVAAH_AGENT_ID", "")

AI_CALL_RESULT_MAX_WAIT_SEC = 25 * 60   # max wait for a finished call + summary + recording
AI_CALL_POLL_INTERVAL_SEC = 12
AI_CALL_GAP_SECONDS = 3                 # wait 3 sec after a finished call before the next one
AI_CALL_DAILY_LIMIT_DEFAULT = int(os.getenv("AI_CALL_DAILY_LIMIT", "100"))   # editable from the AI Call page                # pause between one finished lead and the next call
AI_CALL_STALE_MINUTES = 40              # job stuck longer than this (crash/restart) -> failed
AI_CALL_LOCK_TTL_SEC = 600
_AI_CALL_OWNER = f"{socket.gethostname()}-{os.getpid()}"

ai_call_queue_collection = db["aiCallQueue"]
try:
    ai_call_queue_collection.create_index([("status", 1), ("createdAt", 1)])
    ai_call_queue_collection.create_index("phone10")
except Exception as _aq_err:
    print(f"[startup] aiCallQueue index warning: {_aq_err}")


class PravaahError(Exception):
    def __init__(self, message, status_code=None):
        super().__init__(message)
        self.status_code = status_code

# ---------------------------------------------------------------------
# AUTO AI-CALL ON NEW LEADS (buyer leads only)
# ---------------------------------------------------------------------
AI_CALLING_DEFAULT_ENABLED = os.getenv("AI_CALLING_DEFAULT_ENABLED", "true").strip().lower() in ("1", "true", "yes", "on")
AI_CALL_AUTO_ON_NEW_LEAD = os.getenv("AI_CALL_AUTO_ON_NEW_LEAD", "true").strip().lower() in ("1", "true", "yes", "on")
AI_CALL_ALLOWED_LEAD_TYPES = {
    t.strip() for t in os.getenv("AI_CALL_ALLOWED_LEAD_TYPES", "buyer_purchase").split(",") if t.strip()
}
# WhatsApp leads are also called when the lead type is not defined yet
AI_CALL_TYPES_WHATSAPP = {"buyer_purchase", "unidentified", ""}

NEW_LEAD_WELCOME_TEXT = (
    "Thank you for contacting Nisha Homes 🙏\n\n"
    "Our virtual assistant will contact you soon.\n\n"
    "🌐 https://nishahomes.com"
)
NEW_LEAD_WELCOME_TEXT_OFFHOURS = (
    "Thank you for contacting Nisha Homes 🙏\n\n"
    "Our virtual assistant will contact you soon, during business hours (9:00 AM – 6:00 PM IST).\n\n"
    "🌐 https://nishahomes.com"
)
AI_CALL_START_HOUR = int(os.getenv("AI_CALL_START_HOUR", "9"))     # calls only from 9:00 AM IST
AI_CALL_END_HOUR = int(os.getenv("AI_CALL_END_HOUR", "18"))        # ...until 6:00 PM IST (no evening / night calls)


def is_within_ai_call_hours():
    return AI_CALL_START_HOUR <= get_ist_now().hour < AI_CALL_END_HOUR


def ai_call_lead_is_eligible(doc, allowed_types=None, followup=False, end_doc=None):
    """(True, "") if this lead may be auto-called, else (False, reason).
    followup=True -> lead was already called by AI; apply follow-up rules instead of 'already called'."""
    allowed = set(allowed_types) if allowed_types is not None else AI_CALL_ALLOWED_LEAD_TYPES
    lt = (doc.get("LeadType") or "").strip()
    if lt not in allowed:
        return False, f"lead type '{lt or 'blank'}' is not a buyer lead"
    p10 = phone_last10(doc.get("Phone Number"))
    if not p10:
        return False, "invalid phone number"
    if is_number_blocked(p10):
        return False, "blocked number"
    if doc.get("followup_optout"):
        return False, "lead asked not to be contacted"
    if is_ai_disabled_for_phone("91" + p10):
        return False, "AI disabled for this lead (DAI)"
    if followup:
        return ai_followup_skip_check(doc, end_doc)
    if doc.get("AICallCount"):
        return False, "already called by AI"
    return True, ""


def auto_queue_ai_call(coll_name, lead_id, source="new-lead", delay_seconds=0, allowed_types=None):
    """Puts a freshly-added lead into the AI call queue. Never raises.
    The worker places calls strictly one at a time, only inside calling hours."""
    try:
        _cfg = settings_collection.find_one({"_id": "ai_calling"}) or {}
        if not _cfg.get("autoNewLeads", AI_CALL_AUTO_ON_NEW_LEAD):
            return False
        if not PRAVAAH_API_KEY:
            print("[ai-call] PRAVAAH_API_KEY not set - lead not queued")
            return False
        if coll_name not in LEAD_COLLECTIONS_ALL:
            return False

        doc = db[coll_name].find_one({"_id": lead_id})
        if not doc:
            return False

        ok, why = ai_call_lead_is_eligible(doc, allowed_types)
        if not ok:
            print(f"[ai-call] auto-queue skipped ({source}): {why}")
            return False

        p10 = phone_last10(doc.get("Phone Number"))
        if ai_call_queue_collection.find_one(
                {"phone10": p10, "status": {"$in": ["queued", "calling", "waiting_result"]}}):
            return False

        now = datetime.utcnow()
        ai_call_queue_collection.insert_one({
            "leadId": str(lead_id), "collection": coll_name,
            "name": doc.get("Lead Name") or doc.get("Name") or "",
            "phone10": p10, "status": "queued",
            "autoQueued": True, "queuedBy": f"Auto ({source})", "priority": AI_NEW_LEAD_PRIORITY,
            "allowedTypes": sorted(allowed_types) if allowed_types is not None else None,
            "runAfter": now + timedelta(seconds=delay_seconds),
            "createdAt": now, "updatedAt": now
        })
        print(f"[ai-call] auto-queued {p10} from {source}")
        return True
    except Exception as e:
        print(f"[ai-call] auto_queue_ai_call failed (non-fatal): {e}")
        return False


# =====================================================================
# AI FOLLOW-UP CALLS (daily top-up)
# When the call queue runs empty inside calling hours, the worker fills
# it with follow-up leads until today's quota (dailyLimit) is reached:
#   1) callback    - lead said "call later" / follow-up date is due
#   2) high_score  - AI score >= minScore (retry every 3 days)
#   3) not_picked  - call not answered / cut (retry after 1-2 days)
# =====================================================================
AI_FOLLOWUP_DEFAULT_ENABLED = os.getenv("AI_FOLLOWUP_DEFAULT_ENABLED", "true").strip().lower() in ("1", "true", "yes", "on")
AI_FOLLOWUP_MIN_SCORE = int(os.getenv("AI_FOLLOWUP_MIN_SCORE", "50"))
AI_FOLLOWUP_MAX_ATTEMPTS = int(os.getenv("AI_FOLLOWUP_MAX_ATTEMPTS", "6"))       # total AI calls per lead
AI_FOLLOWUP_HUMAN_QUIET_DAYS = int(os.getenv("AI_FOLLOWUP_HUMAN_QUIET_DAYS", "3"))  # skip if a team member called within N days
AI_FOLLOWUP_LEAD_TYPES = set(AI_CALL_ALLOWED_LEAD_TYPES) | {"unidentified"}
AI_FOLLOWUP_SCAN_LIMIT = 20000

AI_FOLLOWUP_END_PROJECTION = {
    "_id": 0, "Number": 1, "Call Status": 1, "Customer Response": 1,
    "Next Call Date": 1, "lastCallBy": 1, "lastCallAt": 1,
}
_AI_CB_OUTCOME_RE = re.compile(r"call.?back|later|resched|busy|revert|follow", re.I)
_AI_CB_SUMMARY_RE = re.compile(
    r"call(ed)?\s*(me\s*|him\s*|her\s*|them\s*)?(back|later|tomorrow)|callback|call back|busy|in a meeting|not a good time|ring later",
    re.I)
_AI_CB_RESPONSES = {"call later", "asked for callback", "will revert"}


def get_ai_followup_settings():
    cfg = settings_collection.find_one({"_id": "ai_calling"}) or {}

    def _num(key, default, lo, hi):
        try:
            return max(lo, min(int(cfg.get(key)), hi))
        except (TypeError, ValueError):
            return default

    return {
        "enabled": bool(cfg.get("followupEnabled", AI_FOLLOWUP_DEFAULT_ENABLED)),
        "minScore": _num("followupMinScore", AI_FOLLOWUP_MIN_SCORE, 1, 100),
        "maxAttempts": _num("followupMaxAttempts", AI_FOLLOWUP_MAX_ATTEMPTS, 2, 30),
    }


def _ai_parse_date(s):
    if not s:
        return None
    s = str(s).strip()[:10]
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def _ai_followup_end_map(phones91, chunk=1500):
    out = {}
    phones91 = list(phones91)
    for i in range(0, len(phones91), chunk):
        for ed in db["endData"].find({"Number": {"$in": phones91[i:i + chunk]}}, AI_FOLLOWUP_END_PROJECTION):
            out[str(ed.get("Number"))] = ed
    return out


def ai_followup_skip_check(doc, ed=None, max_attempts=None):
    """(True, "") if this already-AI-called lead may get another AI call, else (False, reason)."""
    if max_attempts is None:
        max_attempts = get_ai_followup_settings()["maxAttempts"]

    try:
        attempts = int(doc.get("AICallCount") or 0)
    except (TypeError, ValueError):
        attempts = 0
    if attempts >= max_attempts:
        return False, f"max AI attempts ({max_attempts}) reached"
    if str(doc.get("AICallLastOutcome") or "").strip().lower() == "not_interested":
        return False, "lead said not interested"
    if doc.get("SiteVisitStatus") in ("scheduled", "done"):
        return False, "site visit already booked / done"
    if doc.get("AIWarmAssignedAt"):
        return False, "already handed to team (interested)"

    today_start, _, _ = get_ist_day_range_utc()
    last_at = doc.get("AICallLastAt")
    if isinstance(last_at, datetime) and last_at >= today_start:
        return False, "already called by AI today"

    if ed is None:
        p10 = phone_last10(doc.get("Phone Number"))
        ed = {}
        if p10:
            ed = db["endData"].find_one({"Number": "91" + p10}, AI_FOLLOWUP_END_PROJECTION) or {}

    resp = str(ed.get("Customer Response") or "").strip().lower()
    status = str(ed.get("Call Status") or "").strip().lower()
    if resp in ("not interested", "wrong lead"):
        return False, "customer said not interested / wrong lead"
    if status in ("wrong number", "invalid number"):
        return False, "wrong / invalid number"

    by, at = ed.get("lastCallBy"), ed.get("lastCallAt")
    if by and by not in ("AI Agent", "IVR") and isinstance(at, datetime) \
            and at >= datetime.utcnow() - timedelta(days=AI_FOLLOWUP_HUMAN_QUIET_DAYS):
        return False, "team member called recently"
    return True, ""


def build_ai_followup_candidates(settings=None):
    """Returns (candidates_sorted, counts_by_reason, skipped_reasons)."""
    s = settings or get_ai_followup_settings()
    today_start, _, ist_now = get_ist_day_range_utc()
    today = ist_now.date()

    active = {j.get("phone10") for j in ai_call_queue_collection.find(
        {"status": {"$in": ["queued", "calling", "waiting_result"]}}, {"phone10": 1})}
    tried_today = {j.get("phone10") for j in ai_call_queue_collection.find(
        {"$or": [{"createdAt": {"$gte": today_start}}, {"startedAt": {"$gte": today_start}}],
         "status": {"$ne": "cancelled"}}, {"phone10": 1})}
    blocked = {d.get("key") for d in blocked_numbers_collection.find({}, {"key": 1})}
    dai = {str(d.get("Phone Number")) for d in dai_collection.find({}, {"Phone Number": 1})}

    query = {
        "AICallCount": {"$gte": 1},
        "LeadType": {"$in": sorted(AI_FOLLOWUP_LEAD_TYPES)},
        "followup_optout": {"$ne": True},
        "AICallLastAt": {"$lt": today_start},
    }
    proj = {"Lead Name": 1, "Name": 1, "Phone Number": 1, "AICallCount": 1, "AICallLastAt": 1,
            "AICallLastResult": 1, "AICallLastOutcome": 1, "AICallSummary": 1, "AIScore": 1,
            "SiteVisitStatus": 1, "AIWarmAssignedAt": 1}
    docs = list(db["Leads"].find(query, proj).limit(AI_FOLLOWUP_SCAN_LIMIT))

    skipped, seen, pre = {}, set(), []

    def _skip(why):
        skipped[why] = skipped.get(why, 0) + 1

    for doc in docs:
        p10 = phone_last10(doc.get("Phone Number"))
        if not p10:
            _skip("invalid phone"); continue
        if p10 in seen or p10 in active or p10 in tried_today:
            _skip("already queued / duplicate / tried today"); continue
        if p10 in blocked or ("91" + p10) in dai:
            _skip("blocked or AI disabled (DAI)"); continue
        seen.add(p10)
        pre.append((doc, p10))

    end_map = _ai_followup_end_map("91" + p10 for _, p10 in pre)

    cands = []
    counts = {"callback": 0, "high_score": 0, "not_picked": 0}

    for doc, p10 in pre:
        ed = end_map.get("91" + p10, {})
        ok, why = ai_followup_skip_check(doc, ed, s["maxAttempts"])
        if not ok:
            _skip(why); continue

        next_call = _ai_parse_date(ed.get("Next Call Date"))
        if next_call and next_call > today:
            _skip("follow-up date is set for a later day"); continue

        try:
            attempts = int(doc.get("AICallCount") or 0)
        except (TypeError, ValueError):
            attempts = 0
        try:
            score = int(doc.get("AIScore") or 0)
        except (TypeError, ValueError):
            score = 0

        result = str(doc.get("AICallLastResult") or "").strip().lower()
        outcome = str(doc.get("AICallLastOutcome") or "").strip().lower()
        summary = str(doc.get("AICallSummary") or "")
        resp = str(ed.get("Customer Response") or "").strip().lower()
        last_at = doc.get("AICallLastAt") if isinstance(doc.get("AICallLastAt"), datetime) else datetime.min

        callback_signal = bool(
            _AI_CB_OUTCOME_RE.search(outcome)
            or resp in _AI_CB_RESPONSES
            or (result == "answered" and _AI_CB_SUMMARY_RE.search(summary))
        )
        callback_due = callback_signal or (next_call is not None and next_call <= today)

        picks = []   # (reason, gap_days, queue_priority)
        if callback_due:
            picks.append(("callback", 1, 2))
        if score >= s["minScore"]:
            picks.append(("high_score", 3, 0))
        if result and result != "answered":
            picks.append(("not_picked", 1 if attempts <= 2 else 2, -1))

        chosen = None
        for reason, gap, prio in picks:
            if last_at < today_start - timedelta(days=gap - 1):   # calendar-day gap (IST)
                chosen = (reason, prio)
                break
        if not chosen:
            _skip("no follow-up reason yet / waiting for gap days"); continue

        counts[chosen[0]] += 1
        cands.append({
            "leadId": str(doc["_id"]), "p10": p10,
            "name": doc.get("Lead Name") or doc.get("Name") or "",
            "reason": chosen[0], "priority": chosen[1],
            "score": score, "attempts": attempts, "lastAt": last_at,
        })

    cands.sort(key=lambda c: (-c["priority"], -c["score"], c["attempts"], c["lastAt"]))
    return cands, counts, skipped


def queue_ai_followups(limit=None, dry_run=False):
    """Puts follow-up leads into the AI call queue. limit=None -> fill today's remaining quota."""
    s = get_ai_followup_settings()
    daily = get_ai_daily_limit()
    used = ai_calls_started_today()
    queued_now = ai_call_queue_collection.count_documents({"status": "queued", "mode": {"$ne": "ivr"}})
    need = daily - used - queued_now if limit is None else int(limit)

    info = {"dailyLimit": daily, "usedToday": used, "queuedNow": queued_now, "need": max(0, need)}
    if need <= 0 and not dry_run:
        return {**info, "queued": 0, "eligible": 0, "byReason": {}, "skipped": {}}

    cands, counts, skipped = build_ai_followup_candidates(s)
    if dry_run:
        return {**info, "queued": 0, "eligible": len(cands), "byReason": counts, "skipped": skipped,
                "sample": [{"name": c["name"], "phone": c["p10"], "reason": c["reason"],
                            "score": c["score"], "attempts": c["attempts"]} for c in cands[:15]]}

    picked = cands[:max(need, 0)]
    base = datetime.utcnow()
    jobs = []
    for i, c in enumerate(picked):
        jobs.append({
            "leadId": c["leadId"], "collection": "Leads", "name": c["name"],
            "phone10": c["p10"], "status": "queued",
            "autoQueued": True, "followup": True,
            "followupReason": c["reason"], "followupScore": c["score"],
            "followupAttempt": c["attempts"] + 1,
            "queuedBy": f"Auto (follow-up: {c['reason']})",
            "priority": c["priority"],
            "allowedTypes": sorted(AI_FOLLOWUP_LEAD_TYPES),
            "createdAt": base + timedelta(milliseconds=i), "updatedAt": base,
        })
    for i in range(0, len(jobs), 500):
        ai_call_queue_collection.insert_many(jobs[i:i + 500])

    print(f"[ai-followup] queued {len(jobs)} follow-up call(s) "
          f"(eligible={len(cands)}, need={need}, by reason={counts})")
    return {**info, "queued": len(jobs), "eligible": len(cands), "byReason": counts, "skipped": skipped}


_ai_followup_next_try = 0.0


def maybe_queue_ai_followups():
    """Called by the call worker whenever the queue is empty. Throttled, never raises."""
    global _ai_followup_next_try
    if not ai_followup_phase_open():
        return          # IVR window (10 AM - 1 PM) or outside calling hours
    if time.time() < _ai_followup_next_try:
        return
    _ai_followup_next_try = time.time() + 600
    try:
        if not get_ai_followup_settings()["enabled"]:
            return
        res = queue_ai_followups()
        _ai_followup_next_try = time.time() + (600 if res.get("queued") else 1800)
    except Exception:
        import traceback
        traceback.print_exc()


def ai_followup_overview():
    s = get_ai_followup_settings()
    start_utc, _, _ = get_ist_day_range_utc()
    return {
        **s,
        "queuedNow": ai_call_queue_collection.count_documents({"status": "queued", "followup": True}),
        "calledToday": ai_call_queue_collection.count_documents({
            "followup": True, "startedAt": {"$gte": start_utc},
            "status": {"$in": ["calling", "waiting_result", "done", "failed"]}}),
    }

# =====================================================================
# IVR FOLLOW-UP AUTOMATION  (10 AM - 1 PM IST)
# - Admin selects a lead date window (Created At from/to) + turns IVR on.
# - Inside the IVR window the worker places IVR calls (mode=ivr) on that window's leads
#   (not-reached / not-interested-yet only), up to ivrDailyLimit per day.
# - IVR calls are NOT waited for: placed -> status "ivr_placed" -> results collected later.
# - New incoming leads (priority 3) still get an AI call first, even inside the IVR window.
# - Interested lead (IVR or AI) -> next Round Robin employee (selected ones).
# =====================================================================
PRAVAAH_IVR_AGENT_ID = os.getenv("PRAVAAH_IVR_AGENT_ID", "")   # agent whose IVR recording is played
AI_IVR_START_HOUR = int(os.getenv("AI_IVR_START_HOUR", "10"))
AI_IVR_END_HOUR = int(os.getenv("AI_IVR_END_HOUR", "13"))
AI_FOLLOWUP_START_HOUR = int(os.getenv("AI_FOLLOWUP_START_HOUR", "13"))   # AI follow-up top-up starts here
AI_NEW_LEAD_PRIORITY = 3                                                  # new incoming leads always go first
IVR_DEFAULT_DAILY_LIMIT = int(os.getenv("IVR_DAILY_LIMIT", "300"))
IVR_DEFAULT_GAP_DAYS = 3
IVR_DEFAULT_MAX_ATTEMPTS = 3
IVR_GAP_SECONDS = int(os.getenv("IVR_GAP_SECONDS", "20"))                 # pause between two IVR calls
IVR_RESULT_MAX_WAIT_SEC = 15 * 60
IVR_COLLECT_BATCH = 25


def is_within_ivr_hours():
    return is_within_ai_call_hours() and AI_IVR_START_HOUR <= get_ist_now().hour < AI_IVR_END_HOUR


def ai_followup_phase_open():
    """AI follow-up top-up only runs from 1 PM (outside the IVR window, inside calling hours)."""
    return (is_within_ai_call_hours() and not is_within_ivr_hours()
            and get_ist_now().hour >= AI_FOLLOWUP_START_HOUR)


def get_ivr_settings():
    cfg = settings_collection.find_one({"_id": "ai_calling"}) or {}

    def _num(key, default, lo, hi):
        try:
            return max(lo, min(int(cfg.get(key)), hi))
        except (TypeError, ValueError):
            return default

    return {
        "enabled": bool(cfg.get("ivrEnabled", False)),
        "from": str(cfg.get("ivrFrom") or ""),
        "to": str(cfg.get("ivrTo") or ""),
        "dailyLimit": _num("ivrDailyLimit", IVR_DEFAULT_DAILY_LIMIT, 1, 5000),
        "gapDays": _num("ivrGapDays", IVR_DEFAULT_GAP_DAYS, 1, 30),
        "maxAttempts": _num("ivrMaxAttempts", IVR_DEFAULT_MAX_ATTEMPTS, 1, 20),
        "pausedReason": cfg.get("ivrPausedReason", ""),
    }


def ivr_calls_started_today():
    start_utc, _, _ = get_ist_day_range_utc()
    return ai_call_queue_collection.count_documents({
        "mode": "ivr", "startedAt": {"$gte": start_utc},
        "status": {"$in": ["calling", "ivr_placed", "done", "failed"]}
    })


def ai_call_shows_interest(call):
    """True when the call result means the lead WANTS something (-> give to an employee)."""
    outcome = str(call.get("outcome") or "").strip().lower()
    status_after = str(call.get("lead_status_after") or "").strip().lower()
    if outcome == "not_interested":
        return False
    return status_after in ("warm", "hot") or outcome in ("interested", "callback_requested")


def ivr_skip_check(doc, ed, s, today_start):
    """(True, "") if this lead may get an IVR call, else (False, reason)."""
    try:
        attempts = int(doc.get("IVRCallCount") or 0)
    except (TypeError, ValueError):
        attempts = 0
    if attempts >= s["maxAttempts"]:
        return False, f"max IVR attempts ({s['maxAttempts']}) reached"

    last = doc.get("IVRCallLastAt")
    if isinstance(last, datetime) and last >= today_start - timedelta(days=s["gapDays"] - 1):
        return False, "IVR called recently (waiting gap days)"

    ai_last = doc.get("AICallLastAt")
    if isinstance(ai_last, datetime) and ai_last >= today_start:
        return False, "already called by AI today"

    if doc.get("WarmedByAI") or doc.get("WarmedByIVR") or doc.get("AIWarmAssignedAt"):
        return False, "already interested / handed to team"
    if str(doc.get("AICallLastOutcome") or "").strip().lower() == "not_interested":
        return False, "lead said not interested"
    if doc.get("SiteVisitStatus") in ("scheduled", "done"):
        return False, "site visit booked or done"

    resp = str(ed.get("Customer Response") or "").strip().lower()
    status = str(ed.get("Call Status") or "").strip().lower()
    if resp in ("not interested", "wrong lead"):
        return False, "customer said not interested / wrong lead"
    if status in ("wrong number", "invalid number"):
        return False, "wrong / invalid number"

    by, at = ed.get("lastCallBy"), ed.get("lastCallAt")
    if by and by not in ("AI Agent", "IVR") and isinstance(at, datetime) \
            and at >= datetime.utcnow() - timedelta(days=AI_FOLLOWUP_HUMAN_QUIET_DAYS):
        return False, "team member called recently"
    return True, ""


def build_ivr_candidates(s):
    """Returns (candidates, skipped_reasons). Leads come from the selected Created-At window."""
    skipped = {}

    def _skip(why):
        skipped[why] = skipped.get(why, 0) + 1

    if not s["from"] or not s["to"]:
        return [], {"no date range selected": 1}
    try:
        f = datetime.strptime(s["from"], "%Y-%m-%d")
        t = datetime.strptime(s["to"], "%Y-%m-%d").replace(hour=23, minute=59, second=59)
    except ValueError:
        return [], {"invalid date range": 1}

    fmt = "%Y-%m-%d %H:%M:%S"
    today_start, _, _ = get_ist_day_range_utc()

    active = {j.get("phone10") for j in ai_call_queue_collection.find(
        {"status": {"$in": ["queued", "calling", "waiting_result", "ivr_placed"]}}, {"phone10": 1})}
    tried_today = {j.get("phone10") for j in ai_call_queue_collection.find(
        {"$or": [{"createdAt": {"$gte": today_start}}, {"startedAt": {"$gte": today_start}}],
         "status": {"$ne": "cancelled"}}, {"phone10": 1})}
    blocked = {d.get("key") for d in blocked_numbers_collection.find({}, {"key": 1})}
    dai = {str(d.get("Phone Number")) for d in dai_collection.find({}, {"Phone Number": 1})}

    query = {
        "Created At": {"$gte": f.strftime(fmt), "$lte": t.strftime(fmt)},
        "LeadType": {"$in": sorted(AI_FOLLOWUP_LEAD_TYPES)},
        "followup_optout": {"$ne": True},
    }
    proj = {"Lead Name": 1, "Name": 1, "Phone Number": 1, "IVRCallCount": 1, "IVRCallLastAt": 1,
            "AICallLastAt": 1, "AICallLastOutcome": 1, "WarmedByAI": 1, "WarmedByIVR": 1,
            "AIWarmAssignedAt": 1, "SiteVisitStatus": 1, "AIScore": 1}
    docs = list(db["Leads"].find(query, proj).sort("Created At", -1).limit(AI_FOLLOWUP_SCAN_LIMIT))

    seen, pre = set(), []
    for doc in docs:
        p10 = phone_last10(doc.get("Phone Number"))
        if not p10:
            _skip("invalid phone"); continue
        if p10 in seen or p10 in active or p10 in tried_today:
            _skip("already queued / duplicate / tried today"); continue
        if p10 in blocked or ("91" + p10) in dai:
            _skip("blocked or AI disabled (DAI)"); continue
        seen.add(p10)
        pre.append((doc, p10))

    end_map = _ai_followup_end_map("91" + p10 for _, p10 in pre)

    cands = []
    for doc, p10 in pre:
        ok, why = ivr_skip_check(doc, end_map.get("91" + p10, {}), s, today_start)
        if not ok:
            _skip(why); continue
        try:
            score = int(doc.get("AIScore") or 0)
        except (TypeError, ValueError):
            score = 0
        cands.append({"leadId": str(doc["_id"]), "p10": p10, "score": score,
                      "name": doc.get("Lead Name") or doc.get("Name") or ""})

    cands.sort(key=lambda c: -c["score"])    # stable: higher AI score first, newest first inside the same score
    return cands, skipped


def queue_ivr_followups(limit=None, dry_run=False):
    """Puts IVR jobs into the queue. limit=None -> fill today's remaining IVR quota."""
    s = get_ivr_settings()
    used = ivr_calls_started_today()
    queued_now = ai_call_queue_collection.count_documents({"status": "queued", "mode": "ivr"})
    need = s["dailyLimit"] - used - queued_now if limit is None else int(limit)
    info = {"dailyLimit": s["dailyLimit"], "usedToday": used, "queuedNow": queued_now, "need": max(0, need)}

    if need <= 0 and not dry_run:
        return {**info, "queued": 0, "eligible": 0, "skipped": {}}

    cands, skipped = build_ivr_candidates(s)
    if dry_run:
        return {**info, "queued": 0, "eligible": len(cands), "skipped": skipped,
                "sample": [{"name": c["name"], "phone": c["p10"], "score": c["score"]} for c in cands[:15]]}

    picked = cands[:max(need, 0)]
    base = datetime.utcnow()
    jobs = [{
        "leadId": c["leadId"], "collection": "Leads", "name": c["name"],
        "phone10": c["p10"], "status": "queued", "mode": "ivr", "ivrFollowup": True,
        "queuedBy": "Auto (IVR follow-up)", "priority": 0,
        "createdAt": base + timedelta(milliseconds=i), "updatedAt": base,
    } for i, c in enumerate(picked)]
    for i in range(0, len(jobs), 500):
        ai_call_queue_collection.insert_many(jobs[i:i + 500])

    print(f"[ivr] queued {len(jobs)} IVR call(s) (eligible={len(cands)}, need={need})")
    return {**info, "queued": len(jobs), "eligible": len(cands), "skipped": skipped}


_ivr_next_try = 0.0


def maybe_queue_ivr_followups():
    """Called by the worker inside the IVR window when no IVR job is waiting. Throttled, never raises."""
    global _ivr_next_try
    if time.time() < _ivr_next_try:
        return
    _ivr_next_try = time.time() + 300
    try:
        s = get_ivr_settings()
        if not s["enabled"] or not s["from"] or not s["to"]:
            return
        res = queue_ivr_followups()
        _ivr_next_try = time.time() + (300 if res.get("queued") else 1200)
    except Exception:
        import traceback
        traceback.print_exc()


def process_ivr_job(job):
    """Places ONE IVR call and moves on (result is collected later by collect_ivr_results).
    Returns None, "defer" (outside hours) or "stop" (IVR limit reached)."""
    job_id = job["_id"]

    def _upd(**fields):
        fields["updatedAt"] = datetime.utcnow()
        ai_call_queue_collection.update_one({"_id": job_id}, {"$set": fields})

    phone10 = job.get("phone10")
    phone91 = "91" + str(phone10)
    coll_name = job.get("collection") or "Leads"
    try:
        lead_id = ObjectId(job.get("leadId"))
        if is_number_blocked(phone10) or is_ai_disabled_for_phone(phone91):
            _upd(status="skipped", error="number blocked or AI disabled for this lead")
            return None

        chk = db[coll_name].find_one({"_id": lead_id}, {
            "followup_optout": 1, "WarmedByAI": 1, "WarmedByIVR": 1,
            "AIWarmAssignedAt": 1, "SiteVisitStatus": 1})
        if not chk:
            _upd(status="skipped", error="lead no longer exists")
            return None
        if (chk.get("followup_optout") or chk.get("WarmedByAI") or chk.get("WarmedByIVR")
                or chk.get("AIWarmAssignedAt") or chk.get("SiteVisitStatus") in ("scheduled", "done")):
            _upd(status="skipped", error="lead state changed (opted out / warm / site visit)")
            return None

        try:
            placed = place_pravaah_ai_call(phone10, job.get("name"), reference_id=str(job_id), mode="ivr")
        except PravaahError as e:
            if e.status_code == 409:
                _upd(status="queued", error="Outside calling hours - will retry")
                return "defer"
            if e.status_code == 402:
                _upd(status="failed", error=f"IVR limit reached: {e}")
                settings_collection.update_one(
                    {"_id": "ai_calling"},
                    {"$set": {"ivrEnabled": False, "ivrPausedReason": f"Pravaah IVR limit reached: {e}"}},
                    upsert=True)
                return "stop"
            _upd(status="failed", error=str(e))
            return None

        now = datetime.utcnow()
        _upd(status="ivr_placed", callId=placed.get("call_id"), placedAt=now, error=None)
        db[coll_name].update_one({"_id": lead_id}, {"$set": {"IVRCallLastAt": now}, "$inc": {"IVRCallCount": 1}})
        print(f"[ivr] placed {placed.get('call_id')} to {phone10}")
        return None

    except Exception as e:
        import traceback
        traceback.print_exc()
        _upd(status="failed", error=str(e))
        return None


def apply_ivr_call_to_lead(coll_name, lead_id, phone91, name, call):
    """Saves an IVR result on the lead. Returns True if the lead showed interest (and was given to Round Robin)."""
    now = datetime.utcnow()
    interested = ai_call_shows_interest(call)
    answered = bool(call.get("answered") or call.get("call_result") == "answered")

    set_fields = {
        "IVRCallLastId": call.get("call_id"),
        "IVRCallLastAt": now,
        "IVRCallLastResult": call.get("call_result") or "",
        "IVRCallLastOutcome": call.get("outcome") or "",
        "IVRCallLastDurationSecs": call.get("duration_secs"),
        "IVRCallRecordingUrl": call.get("recording_url") or "",
        "IVRCallInterested": interested,
    }
    if interested:
        set_fields["WarmedByIVR"] = True
        set_fields["WarmedByIVRAt"] = now
    history_entry = {
        "callId": call.get("call_id"), "at": now,
        "result": call.get("call_result"), "outcome": call.get("outcome"),
        "durationSecs": call.get("duration_secs"), "interested": interested,
        "recordingUrl": call.get("recording_url") or "",
    }
    db[coll_name].update_one(
        {"_id": lead_id},
        {"$set": set_fields,
         "$push": {"IVRCallHistory": {"$each": [history_entry], "$slice": -20}}}
    )

    if answered or interested:
        try:
            ed = db["endData"].find_one({"Number": phone91}, {"Interest Level": 1}) or {}
            fields = {
                "Call Status": _AI_CALL_STATUS_MAP.get(call.get("call_result") or ""),
                "lastCallBy": "IVR", "lastCallAt": now,
                "lastCallAtFormatted": format_ist(now), "lastUpdatedAt": now,
                "LeadId": str(lead_id),
            }
            if interested:
                fields["Customer Response"] = "Interested"
                if not ed.get("Interest Level"):
                    fields["Interest Level"] = "Medium"
            fields = {k: v for k, v in fields.items() if v not in (None, "")}
            db["endData"].update_one(
                {"Number": phone91},
                {"$set": fields, "$inc": {"Call_attempt": 1}, "$setOnInsert": {"Number": phone91}},
                upsert=True)
        except Exception as ed_err:
            print(f"[ivr] endData sync failed: {ed_err}")

    log_activity(
        activity_type="CALLING", source_platform="IVR Calling (Pravaah)",
        caller_number=None, caller_name="IVR", mobile=phone91, customer_name=name,
        lead_id=str(lead_id), duration_seconds=call.get("duration_secs"),
        status="connected" if answered else "not_connected",
        extra={"callId": call.get("call_id"), "outcome": call.get("outcome", "")}
    )

    if interested:
        try:
            assign_warm_lead_round_robin(coll_name, lead_id,
                                         assigned_by="IVR (Interested Lead)", source_label="IVR Call")
        except Exception as rr_err:
            print(f"[ivr] round robin assign failed (non-fatal): {rr_err}")
    return interested


def finalize_ivr_job(job, call, partial=False):
    now = datetime.utcnow()
    coll_name = job.get("collection") or "Leads"
    phone91 = "91" + str(job.get("phone10"))
    interested = False
    try:
        lead_id = ObjectId(job.get("leadId"))
        if db[coll_name].find_one({"_id": lead_id}, {"_id": 1}):
            interested = apply_ivr_call_to_lead(coll_name, lead_id, phone91, job.get("name"), call)
    except Exception:
        import traceback
        traceback.print_exc()

    ai_call_queue_collection.update_one({"_id": job["_id"]}, {"$set": {
        "status": "done", "partial": partial, "error": None, "interested": interested,
        "callResult": call.get("call_result"), "outcome": call.get("outcome"),
        "durationSecs": call.get("duration_secs"), "leadStatusAfter": call.get("lead_status_after") or "",
        "recordingUrl": call.get("recording_url") or "",
        "call": call, "completedAt": now, "updatedAt": now,
    }})
    print(f"[ivr] done {job.get('phone10')}: result={call.get('call_result')} interested={interested}")


def collect_ivr_results():
    """Non-blocking: checks every IVR call that was placed and saves the ones that are ready."""
    try:
        jobs = list(ai_call_queue_collection.find({"status": "ivr_placed"}).sort("placedAt", 1).limit(IVR_COLLECT_BATCH))
    except Exception as e:
        print(f"[ivr] collect query failed: {e}")
        return
    now = datetime.utcnow()
    for job in jobs:
        try:
            call_id = job.get("callId")
            if not call_id:
                ai_call_queue_collection.update_one(
                    {"_id": job["_id"]}, {"$set": {"status": "failed", "error": "No call id", "updatedAt": now}})
                continue

            call = None
            resp = requests.get(f"{PRAVAAH_BASE_URL}/calls/{call_id}", headers=_pravaah_headers(), timeout=30)
            if resp.ok:
                body = resp.json() or {}
                c = body.get("call") if isinstance(body.get("call"), dict) else body
                if isinstance(c, dict):
                    call = c

            placed = job.get("placedAt") if isinstance(job.get("placedAt"), datetime) else now
            timed_out = (now - placed).total_seconds() > IVR_RESULT_MAX_WAIT_SEC

            if call and call.get("ready"):
                finalize_ivr_job(job, call, partial=False)
            elif timed_out:
                if call and (call.get("call_result") or "") not in ("", "in_progress"):
                    finalize_ivr_job(job, call, partial=True)
                else:
                    ai_call_queue_collection.update_one(
                        {"_id": job["_id"]},
                        {"$set": {"status": "failed", "error": "No IVR result from Pravaah (timeout)",
                                  "updatedAt": now}})
        except Exception as e:
            print(f"[ivr] collect error for job {job.get('_id')}: {e}")


def _claim_call_job(extra_filter, now):
    """Atomically takes the next queued job (highest priority first, then oldest)."""
    q = {"status": "queued",
         "$or": [{"runAfter": {"$exists": False}}, {"runAfter": {"$lte": now}}]}
    q.update(extra_filter)
    return ai_call_queue_collection.find_one_and_update(
        q, {"$set": {"status": "calling", "startedAt": now, "updatedAt": now}},
        sort=[("priority", -1), ("createdAt", 1)], return_document=ReturnDocument.AFTER)


def ivr_overview():
    s = get_ivr_settings()
    start_utc, _, _ = get_ist_day_range_utc()
    return {
        **s,
        "inWindow": is_within_ivr_hours(),
        "windowText": f"{_fmt_hour_ampm(AI_IVR_START_HOUR)} – {_fmt_hour_ampm(AI_IVR_END_HOUR)} IST",
        "usedToday": ivr_calls_started_today(),
        "queuedNow": ai_call_queue_collection.count_documents({"status": "queued", "mode": "ivr"}),
        "placedWaiting": ai_call_queue_collection.count_documents({"status": "ivr_placed"}),
        "doneToday": ai_call_queue_collection.count_documents(
            {"mode": "ivr", "status": "done", "completedAt": {"$gte": start_utc}}),
        "interestedToday": ai_call_queue_collection.count_documents(
            {"mode": "ivr", "status": "done", "interested": True, "completedAt": {"$gte": start_utc}}),
    }


@app.route("/api/ai-calls/ivr/config", methods=["POST"])
def ai_calls_ivr_config():
    """Admin: select the date window + switch IVR automation on/off.
    Body: {"enabled":true,"from":"2026-10-01","to":"2026-11-30","dailyLimit":300,"gapDays":3,"maxAttempts":3}"""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    data = request.json or {}
    sets = {}

    for key, field in (("from", "ivrFrom"), ("to", "ivrTo")):
        if key in data:
            v = str(data[key] or "").strip()
            if v:
                try:
                    datetime.strptime(v, "%Y-%m-%d")
                except ValueError:
                    return jsonify({"success": False, "message": f"Invalid '{key}' date (use YYYY-MM-DD)"}), 400
            sets[field] = v

    for key, field, lo, hi in (("dailyLimit", "ivrDailyLimit", 1, 5000),
                               ("gapDays", "ivrGapDays", 1, 30),
                               ("maxAttempts", "ivrMaxAttempts", 1, 20)):
        if key in data:
            try:
                sets[field] = max(lo, min(int(data[key]), hi))
            except (TypeError, ValueError):
                return jsonify({"success": False, "message": f"Invalid {key}"}), 400

    if "enabled" in data:
        sets["ivrEnabled"] = bool(data["enabled"])
        if sets["ivrEnabled"]:
            sets["ivrPausedReason"] = ""
    if not sets:
        return jsonify({"success": False, "message": "Nothing to save"}), 400

    cur = get_ivr_settings()
    m_from = sets.get("ivrFrom", cur["from"])
    m_to = sets.get("ivrTo", cur["to"])
    if m_from and m_to and m_to < m_from:
        return jsonify({"success": False, "message": "'To' date must be after 'From' date"}), 400
    if sets.get("ivrEnabled") and not (m_from and m_to):
        return jsonify({"success": False, "message": "Select the From / To date range first"}), 400
    if sets.get("ivrEnabled") and not PRAVAAH_API_KEY:
        return jsonify({"success": False, "message": "PRAVAAH_API_KEY is not set in .env"}), 503

    settings_collection.update_one({"_id": "ai_calling"}, {"$set": sets}, upsert=True)
    return jsonify({"success": True, "ivr": ivr_overview()}), 200


@app.route("/api/ai-calls/ivr/run", methods=["POST"])
def ai_calls_ivr_run():
    """Admin: preview (dryRun) or queue IVR calls now from the saved date window.
    Body: {"dryRun": true}  or  {"limit": 300}. Calls are still only placed inside the IVR window."""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    if not PRAVAAH_API_KEY:
        return jsonify({"success": False, "message": "PRAVAAH_API_KEY is not set in .env"}), 503
    data = request.json or {}
    limit = None
    if data.get("limit") not in (None, ""):
        try:
            limit = max(1, min(int(data["limit"]), 5000))
        except (TypeError, ValueError):
            return jsonify({"success": False, "message": "Invalid limit"}), 400
    try:
        res = queue_ivr_followups(limit=limit, dry_run=bool(data.get("dryRun")))
        return jsonify({"success": True, "inIvrWindow": is_within_ivr_hours(), **res}), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/ai-calls/ivr/status", methods=["GET"])
def ai_calls_ivr_status():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    return jsonify({"success": True, **ivr_overview()}), 200



def _pravaah_headers():
    if not PRAVAAH_API_KEY:
        raise PravaahError("PRAVAAH_API_KEY not configured in .env")
    return {"X-API-Key": PRAVAAH_API_KEY, "Content-Type": "application/json"}


def place_pravaah_ai_call(phone10, name, reference_id, mode="ai"):
    """POST /calls/place with mode=ai (live AI conversation) or mode=ivr (plays the agent's IVR recording).
    Returns the 202 body (call_id, result_url...)."""
    payload = {"phone": phone10, "mode": mode, "reference_id": reference_id}
    if name:
        payload["name"] = name
    if mode == "ivr":
        payload["tag"] = "ivr"
        agent = PRAVAAH_IVR_AGENT_ID or PRAVAAH_AGENT_ID
    else:
        agent = PRAVAAH_AGENT_ID
    if agent:
        payload["agent_id"] = agent
    try:
        resp = requests.post(f"{PRAVAAH_BASE_URL}/calls/place",
                             headers=_pravaah_headers(), json=payload, timeout=30)
    except requests.RequestException as e:
        raise PravaahError(f"Network error: {e}")
    try:
        body = resp.json()
    except ValueError:
        body = {}
    if resp.status_code not in (200, 201, 202) or not body.get("success", True):
        raise PravaahError(body.get("error") or body.get("message") or f"HTTP {resp.status_code}",
                           resp.status_code)
    return body


def _acquire_ai_call_lock(owner, ttl_seconds):
    """Mongo lock so only ONE gunicorn worker ever runs the calling loop."""
    now = datetime.utcnow()
    expires = now + timedelta(seconds=ttl_seconds)
    res = system_locks_collection.find_one_and_update(
        {"_id": "ai_call_worker", "$or": [{"lockedUntil": {"$lt": now}}, {"lockedBy": owner}]},
        {"$set": {"lockedUntil": expires, "lockedBy": owner, "lockedAt": now}}
    )
    if res is not None:
        return True
    try:
        system_locks_collection.insert_one({
            "_id": "ai_call_worker", "lockedUntil": expires, "lockedBy": owner, "lockedAt": now
        })
        return True
    except Exception:
        return False


def poll_pravaah_call_result(call_id):
    """Waits (polling result_url) until Pravaah returns ready=true.
    Returns the call dict (or the last partial one on timeout, or None)."""
    deadline = time.time() + AI_CALL_RESULT_MAX_WAIT_SEC
    last = None
    while time.time() < deadline:
        _acquire_ai_call_lock(_AI_CALL_OWNER, AI_CALL_LOCK_TTL_SEC)   # keep lock alive while waiting
        try:
            resp = requests.get(f"{PRAVAAH_BASE_URL}/calls/{call_id}", headers=_pravaah_headers(), timeout=30)
            if resp.ok:
                body = resp.json() or {}
                call = body.get("call") if isinstance(body.get("call"), dict) else body
                if isinstance(call, dict):
                    last = call
                    if call.get("ready"):
                        return call
        except Exception as e:
            print(f"[ai-call] poll error for {call_id}: {e}")
        time.sleep(AI_CALL_POLL_INTERVAL_SEC)
    return last


# ---------------------------------------------------------------------
# REQUIREMENTS: parse Pravaah's "budget: 1.2 Cr\nlocation: Gurgaon" text
# ---------------------------------------------------------------------
_AI_REQ_KEY_MAP = {
    "budget": "budget", "budget range": "budget",
    "location": "location", "city": "location", "area": "location",
    "locality": "location", "preferred location": "location",
    "type": "type", "property type": "type",
    "bhk": "bhk", "configuration": "bhk", "config": "bhk",
    "timeline": "timeline", "buying timeline": "timeline",
    "purpose": "purpose",
}
_AI_BHK_RE = re.compile(r"\d+(\.\d+)?\s*(bhk|rk)|studio", re.I)


def _empty_reqs():
    return {"budget": "", "location": "", "property_type": "", "bhk": "",
            "timeline": "", "purpose": "", "extra": {}}


def parse_ai_call_requirements(raw_text):
    out = _empty_reqs()
    for line in re.split(r"[\n;]+", str(raw_text or "")):
        if ":" not in line:
            continue
        k, v = line.split(":", 1)
        k = k.strip().lower().replace("_", " ")
        v = v.strip()
        if not k or not v:
            continue
        target = _AI_REQ_KEY_MAP.get(k)
        if target == "type":
            if _AI_BHK_RE.search(v) and not out["bhk"]:
                out["bhk"] = v
            else:
                out["property_type"] = v
        elif target:
            key = "property_type" if target == "property_type" else target
            out[key] = v
        else:
            safe_key = re.sub(r"[^A-Za-z0-9 _-]", "", k)[:40].strip()
            if safe_key:
                out["extra"][safe_key] = v
    return out


def _normalize_transcript(transcript):
    out = []
    for t in (transcript or []):
        if isinstance(t, dict) and t.get("text"):
            out.append({"role": t.get("role", ""), "text": t.get("text", "")})
    return out


def get_ai_call_requirements(call):
    """Pravaah's own 'requirements' first; if it is empty on an answered call,
    ask the LLM to pull them out of the summary + transcript."""
    reqs = parse_ai_call_requirements(call.get("requirements"))
    has_core = reqs["budget"] or reqs["location"] or reqs["property_type"] or reqs["bhk"]
    if has_core or not (call.get("answered") or call.get("call_result") == "answered"):
        return reqs

    transcript = _normalize_transcript(call.get("transcript"))
    summary = call.get("ai_summary") or ""
    if not transcript and not summary:
        return reqs
    try:
        convo = "\n".join(f"{t['role']}: {t['text']}" for t in transcript)[:8000]
        system_prompt = (
            "You extract real-estate requirements from a phone call between a Nisha Homes AI agent "
            "and a lead. Return ONLY a JSON object with keys: budget, location, property_type, bhk, "
            "timeline, purpose. Use only what the LEAD explicitly said; empty string if unknown. "
            "No markdown, no commentary."
        )
        content = call_llm_chat(system_prompt, json.dumps({"summary": summary, "transcript": convo}),
                                temperature=0.1, timeout=40)
        res = _extract_json_from_llm(content) or {}
        for k in ("budget", "location", "property_type", "bhk", "timeline", "purpose"):
            if not reqs[k] and res.get(k):
                reqs[k] = str(res[k]).strip()
    except Exception as e:
        print(f"[ai-call] LLM requirement extraction failed: {e}")
    return reqs


# ---------------------------------------------------------------------
# SAVE RESULT -> lead doc (existing fields for requirements, NEW fields for the rest)
# ---------------------------------------------------------------------
def apply_ai_call_to_lead(coll_name, lead_id, call, reqs):
    now = datetime.utcnow()
    set_fields = {
        # ---- NEW fields (call data) ----
        "AICallLastId": call.get("call_id"),
        "AICallLastAt": now,
        "AICallLastResult": call.get("call_result") or "",
        "AICallLastOutcome": call.get("outcome") or "",
        "AICallLastDurationSecs": call.get("duration_secs"),
        "AICallSummary": call.get("ai_summary") or "",
        "AICallRecordingUrl": call.get("recording_url") or "",
        "AICallTranscript": _normalize_transcript(call.get("transcript")),
        "AICallRequirementsRaw": call.get("requirements") or "",
        "AICallStatusAfter": call.get("lead_status_after") or "",
    }

    # ---- EXISTING requirement fields (only overwritten when the call gave a value) ----
    if reqs["location"]:
        set_fields["Location Interested In"] = reqs["location"]
    if reqs["budget"]:
        set_fields["Budget Range"] = reqs["budget"]
    if reqs["property_type"]:
        set_fields["Property Type"] = reqs["property_type"]
    if reqs["bhk"]:
        set_fields["Configuration"] = reqs["bhk"]
    if reqs["timeline"]:
        set_fields["Buying Timeline"] = reqs["timeline"]
    if reqs["purpose"]:
        set_fields["Size_Purpose_Note"] = f"Size: , purpose: {reqs['purpose']}, note: "

    # ---- any other requirement the AI captured -> NEW "AI Req - <name>" field ----
    for k, v in reqs["extra"].items():
        set_fields[f"AI Req - {k}"] = v

    history_entry = {
        "callId": call.get("call_id"), "at": now,
        "result": call.get("call_result"), "outcome": call.get("outcome"),
        "durationSecs": call.get("duration_secs"),
        "summary": call.get("ai_summary") or "",
        "recordingUrl": call.get("recording_url") or "",
    }
    # ---- WARM tag: "Warmed by AI Caller" ----
    status_after = str(call.get("lead_status_after") or "").strip().lower()
    if status_after:
        set_fields["WarmedByAI"] = (status_after == "warm")
        if status_after == "warm":
            set_fields["WarmedByAIAt"] = now

    db[coll_name].update_one(
        {"_id": lead_id},
        {"$set": set_fields,
         "$inc": {"AICallCount": 1},
         "$push": {"AICallHistory": {"$each": [history_entry], "$slice": -20}}}
    )
    schedule_ai_score(coll_name, lead_id)   # NEW: re-score with the new transcript/summary

    # ---- interested lead (warm / hot / interested / callback) -> next Round Robin employee + WhatsApp ----
    if ai_call_shows_interest(call):
        try:
            assign_warm_lead_round_robin(coll_name, lead_id)
        except Exception as warm_err:
            print(f"[warm-ai] assignment failed (non-fatal): {warm_err}")


_AI_CALL_STATUS_MAP = {
    "answered": "Connected", "answered_no_reply": "No Response",
    "cut_by_user": "Call Disconnected", "not_answered": "Call Not Picked",
    "failed": "Call Disconnected",
}
_AI_INTEREST_MAP = {"hot": "High", "warm": "Medium", "cold": "Cold"}


def sync_ai_call_to_end_data(phone91, lead_id, call, reqs):
    """Keeps the dashboard (Hot/Warm/Cold, Lost, Follow-ups) in sync with the AI call."""
    now = datetime.utcnow()
    outcome = (call.get("outcome") or "").lower()
    fields = {
        "Call Status": _AI_CALL_STATUS_MAP.get(call.get("call_result") or ""),
        "Customer Response": "Not Interested" if outcome == "not_interested"
                             else ("Interested" if outcome == "interested" else None),
        "Interest Level": _AI_INTEREST_MAP.get((call.get("lead_status_after") or "").lower()),
        "Caller Remarks": call.get("ai_summary") or None,
        "Location Interested In": reqs["location"] or None,
        "Budget Range": reqs["budget"] or None,
        "Property Type": reqs["property_type"] or None,
        "Configuration": reqs["bhk"] or None,
        "LeadId": str(lead_id),
        "WarmedByAI": ((call.get("lead_status_after") or "").strip().lower() == "warm") if call.get("lead_status_after") else None,
        "lastCallBy": "AI Agent",
        "lastCallAt": now,
        "lastCallAtFormatted": format_ist(now),
        "lastUpdatedAt": now,
    }
    fields = {k: v for k, v in fields.items() if v not in (None, "")}
    db["endData"].update_one(
        {"Number": phone91},
        {"$set": fields, "$inc": {"Call_attempt": 1}, "$setOnInsert": {"Number": phone91}},
        upsert=True
    )


# ---------------------------------------------------------------------
# WHATSAPP: send best-matching property from inventory (existing infra)
# ---------------------------------------------------------------------
def send_property_after_ai_call(coll_name, lead_doc, phone91, call, reqs):
    if not (call.get("answered") or call.get("call_result") == "answered"):
        return {"status": "skipped", "reason": "call not answered"}
    if (call.get("outcome") or "").lower() == "not_interested":
        return {"status": "skipped", "reason": "lead not interested"}

    lead_type = (lead_doc.get("LeadType") or "").strip()
    raw_req = str(call.get("requirements") or "").lower()
    if lead_type in ("buyer_rental", "seller", "agent", "marketing") or re.search(r"\brent(al)?\b", raw_req):
        return {"status": "skipped", "reason": f"not a buy lead ({lead_type or 'rent requirement'})"}

    location = reqs["location"]
    if (location or "").strip().lower() in ("ncr", "delhi ncr", "ncr region"):
        return {"status": "skipped", "reason": "location too vague (NCR only)"}
    if not ((reqs["property_type"] or reqs["bhk"]) and location and reqs["budget"]):
        return {"status": "skipped", "reason": "requirements incomplete (need type + location + budget)"}

    query = " ".join(filter(None, [reqs["bhk"], reqs["property_type"], "in", location, "budget", reqs["budget"]]))
    results = run_property_vector_search(
        query_text=query, deal_type="For Sale", location=location, budget=reqs["budget"],
        property_type=reqs["property_type"], bhk=reqs["bhk"], limit=3
    )
    best = None
    for p in (results or []):
        reasons = p.get("_matchReasons") or []
        if "location_mismatch" in reasons or "budget_mismatch" in reasons:
            continue
        best = p
        break
    if not best:
        return {"status": "skipped", "reason": "no inventory matches location + budget"}

    if best.get("name") and best.get("name") == lead_doc.get("AIPropertySentName"):
        return {"status": "skipped", "reason": "same property already sent earlier"}

    caption = build_property_caption(best)
    banner = best.get("bannerUrl")
    if banner:
        send_whatsapp_image(phone91, banner, caption=caption)
    else:
        send_whatsapp_text(phone91, caption)

    save_chat_message(lead_doc["_id"], phone91, "assistant", caption)
    db[coll_name].update_one({"_id": lead_doc["_id"]}, {"$set": {
        "LastMatchedProperties": [best.get("name")],
        "AIPropertySentName": best.get("name"),
        "AIPropertySentAt": datetime.utcnow()
    }})
    return {"status": "sent", "property": best.get("name"), "uniqueId": best.get("uniqueId")}


# ---------------------------------------------------------------------
# ONE JOB = place call -> wait -> save -> WhatsApp property
# Returns None (normal), "defer" (outside hours, retry later) or "stop"
# ---------------------------------------------------------------------
def process_ai_call_job(job):
    job_id = job["_id"]

    def _upd(**fields):
        fields["updatedAt"] = datetime.utcnow()
        ai_call_queue_collection.update_one({"_id": job_id}, {"$set": fields})

    phone10 = job.get("phone10")
    phone91 = "91" + phone10
    coll_name = job.get("collection")

    try:
        lead_id = ObjectId(job.get("leadId"))
        if is_number_blocked(phone10) or is_ai_disabled_for_phone(phone91):
            _upd(status="skipped", error="number blocked or AI disabled for this lead")
            return None

        # Auto-queued jobs: lead type may have changed since it was queued
        # (e.g. WhatsApp AI later marked it rental/seller) -> re-check right now.
        if job.get("autoQueued"):
            _chk = db[coll_name].find_one({"_id": lead_id})
            if not _chk:
                _upd(status="skipped", error="lead no longer exists")
                return None
            _ok, _why = ai_call_lead_is_eligible(_chk, job.get("allowedTypes"),
                                                 followup=bool(job.get("followup")))
            if not _ok:
                _upd(status="skipped", error=_why)
                return None

        try:
            placed = place_pravaah_ai_call(phone10, job.get("name"), reference_id=str(job_id))
        except PravaahError as e:
            if e.status_code == 409:      # outside calling hours -> put back, retry later
                _upd(status="queued", error="Outside calling hours - will retry")
                return "defer"
            if e.status_code == 402:      # plan / limit reached -> stop the whole queue
                _upd(status="failed", error=f"Plan/limit reached: {e}")
                settings_collection.update_one(
                    {"_id": "ai_calling"},
                    {"$set": {"enabled": False, "pausedReason": f"Pravaah limit reached: {e}"}},
                    upsert=True
                )
                return "stop"
            _upd(status="failed", error=str(e))
            return None

        call_id = placed.get("call_id")
        _upd(status="waiting_result", callId=call_id, placedAt=datetime.utcnow())
        print(f"[ai-call] placed call {call_id} to {phone10} - waiting for result...")

        # ---- WAIT until Pravaah has summary + recording + transcript ----
        call = poll_pravaah_call_result(call_id)
        if not call:
            _upd(status="failed", error="No result received from Pravaah (timeout)")
            return None
        partial = not call.get("ready")

        lead_doc = db[coll_name].find_one({"_id": lead_id})
        property_result = {"status": "skipped", "reason": "lead not found"}
        reqs = get_ai_call_requirements(call)

        if lead_doc:
            apply_ai_call_to_lead(coll_name, lead_id, call, reqs)
            try:
                sync_ai_call_to_end_data(phone91, lead_id, call, reqs)
            except Exception as ed_err:
                print(f"[ai-call] endData sync failed: {ed_err}")

            answered = bool(call.get("answered") or call.get("call_result") == "answered")
            log_activity(
                activity_type="CALLING", source_platform="AI Calling (Pravaah)",
                caller_number=None, caller_name="AI Agent", mobile=phone91,
                customer_name=job.get("name"), lead_id=str(lead_id),
                duration_seconds=call.get("duration_secs"),
                status="connected" if answered else "not_connected",
                extra={"callId": call_id, "outcome": call.get("outcome", "")}
            )

            # ---- WhatsApp the best property BEFORE the next call is placed ----
            try:
                property_result = send_property_after_ai_call(coll_name, lead_doc, phone91, call, reqs)
            except Exception as wa_err:
                print(f"[ai-call] property WhatsApp failed for {phone91}: {wa_err}")
                property_result = {"status": "send_failed", "error": str(wa_err)}

        _upd(
            status="done", partial=partial, error=None,
            callResult=call.get("call_result"), outcome=call.get("outcome"),
            durationSecs=call.get("duration_secs"),
            aiSummary=call.get("ai_summary") or "", recordingUrl=call.get("recording_url") or "",
            leadStatusAfter=call.get("lead_status_after") or "",
            propertyResult=property_result, call=call, completedAt=datetime.utcnow()
        )
        print(f"[ai-call] done {phone10}: result={call.get('call_result')} property={property_result.get('status')}")
        return None

    except Exception as e:
        import traceback
        traceback.print_exc()
        _upd(status="failed", error=str(e))
        return None


def ai_calls_started_today():
    """Calls placed so far today (IST day). Used for the daily quota."""
    start_utc, _, _ = get_ist_day_range_utc()
    return ai_call_queue_collection.count_documents({
        "mode": {"$ne": "ivr"},
        "startedAt": {"$gte": start_utc},
        "status": {"$in": ["calling", "waiting_result", "done", "failed"]}
    })


def get_ai_daily_limit():
    cfg = settings_collection.find_one({"_id": "ai_calling"}) or {}
    try:
        return max(1, int(cfg.get("dailyLimit") or AI_CALL_DAILY_LIMIT_DEFAULT))
    except (TypeError, ValueError):
        return AI_CALL_DAILY_LIMIT_DEFAULT


def ai_call_worker_loop():
    print("[ai-call] worker loop started")
    while True:
        try:
            cfg = settings_collection.find_one({"_id": "ai_calling"}) or {}
            ai_enabled = bool(cfg.get("enabled", AI_CALLING_DEFAULT_ENABLED))
            ivr_enabled = bool(cfg.get("ivrEnabled", False))
            if not (ai_enabled or ivr_enabled):
                time.sleep(20)
                continue
            # 9 AM - 6 PM IST only. Evening / night / early morning = silence.
            if not is_within_ai_call_hours():
                time.sleep(300)
                continue
            if not _acquire_ai_call_lock(_AI_CALL_OWNER, AI_CALL_LOCK_TTL_SEC):
                time.sleep(30)
                continue

            now = datetime.utcnow()
            ai_call_queue_collection.update_many(
                {"status": {"$in": ["calling", "waiting_result"]},
                 "updatedAt": {"$lt": now - timedelta(minutes=AI_CALL_STALE_MINUTES)}},
                {"$set": {"status": "failed", "error": "Interrupted (restart / timeout)"}}
            )

            collect_ivr_results()                      # save results of IVR calls placed earlier (non-blocking)

            in_ivr_window = is_within_ivr_hours()
            job = None

            # 1) AI jobs. Inside the IVR window ONLY new incoming leads (priority 3) are allowed.
            if ai_enabled and ai_calls_started_today() < get_ai_daily_limit():
                ai_filter = {"mode": {"$ne": "ivr"}}
                if in_ivr_window:
                    ai_filter["priority"] = {"$gte": AI_NEW_LEAD_PRIORITY}
                job = _claim_call_job(ai_filter, now)

            # 2) IVR jobs, only 10 AM - 1 PM
            if not job and ivr_enabled and in_ivr_window \
                    and ivr_calls_started_today() < get_ivr_settings()["dailyLimit"]:
                job = _claim_call_job({"mode": "ivr"}, now)

            if not job:
                if ai_enabled:
                    maybe_queue_ai_followups()         # only acts from 1 PM (see ai_followup_phase_open)
                if ivr_enabled and in_ivr_window:
                    maybe_queue_ivr_followups()        # fills today's IVR quota from the selected date window
                time.sleep(15)
                continue

            if job.get("mode") == "ivr":
                outcome = process_ivr_job(job)         # places the IVR call and moves on
                time.sleep(300 if outcome == "defer" else IVR_GAP_SECONDS)
            else:
                outcome = process_ai_call_job(job)     # places call, WAITS for result, saves it
                time.sleep(300 if outcome == "defer" else AI_CALL_GAP_SECONDS)   # 3 sec, then next lead

        except Exception:
            import traceback
            traceback.print_exc()
            time.sleep(30)

_ai_call_thread_started = False


def start_ai_call_worker():
    global _ai_call_thread_started
    if _ai_call_thread_started:
        return
    if os.environ.get("WERKZEUG_RUN_MAIN") == "true" or not app.debug:
        threading.Thread(target=ai_call_worker_loop, daemon=True, name="ai-call-worker").start()
        _ai_call_thread_started = True
        print("[ai-call] worker thread launched")


start_ai_call_worker()


# ---------------------------------------------------------------------
# API: queue leads / status / pause-resume / cancel
# POST /api/ai-calls/queue  {"leads":[{"id":"<mongo _id>","collection":"Leads"}], "phones":["9876543210"]}
# ---------------------------------------------------------------------
@app.route("/api/ai-calls/queue", methods=["POST"])
def ai_calls_queue():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403

    data = request.json or {}
    targets, skipped = [], []

    for it in (data.get("leads") or []):
        it = it or {}
        coll = str(it.get("collection") or "Leads").strip()
        if coll not in WA_LEAD_COLLECTIONS:
            skipped.append({"id": it.get("id"), "reason": "invalid collection"})
            continue
        try:
            doc = db[coll].find_one({"_id": ObjectId(str(it.get("id")))})
        except Exception:
            doc = None
        if doc:
            targets.append((coll, doc))
        else:
            skipped.append({"id": it.get("id"), "reason": "lead not found"})

    for p in (data.get("phones") or []):
        coll, doc = find_lead_by_any_phone(p)
        if doc:
            targets.append((coll, doc))
        else:
            skipped.append({"phone": p, "reason": "not in CRM"})

    queued = 0
    for coll, doc in targets:
        name = doc.get("Lead Name") or doc.get("Name") or ""
        p10 = phone_last10(doc.get("Phone Number"))
        if not p10:
            skipped.append({"name": name, "reason": "invalid phone"}); continue
        if is_number_blocked(p10):
            skipped.append({"name": name, "reason": "blocked number"}); continue
        if doc.get("followup_optout"):
            skipped.append({"name": name, "reason": "lead asked not to be contacted"}); continue
        if is_ai_disabled_for_phone("91" + p10):
            skipped.append({"name": name, "reason": "AI disabled for this lead"}); continue
        if ai_call_queue_collection.find_one({"phone10": p10, "status": {"$in": ["queued", "calling", "waiting_result"]}}):
            skipped.append({"name": name, "reason": "already in queue"}); continue

        now = datetime.utcnow()
        ai_call_queue_collection.insert_one({
            "leadId": str(doc["_id"]), "collection": coll, "name": name,
            "phone10": p10, "status": "queued",
            "queuedBy": session.get("employee_name"), "createdAt": now, "updatedAt": now
        })
        queued += 1

    return jsonify({"success": True, "queued": queued, "skipped": skipped}), 200


@app.route("/api/ai-calls/status", methods=["GET"])
def ai_calls_status():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    cfg = settings_collection.find_one({"_id": "ai_calling"}) or {}
    counts = {s: ai_call_queue_collection.count_documents({"status": s})
              for s in ("queued", "calling", "waiting_result", "done", "failed", "skipped", "cancelled")}
    jobs = list(ai_call_queue_collection.find({}, {"call": 0}).sort("createdAt", -1).limit(100))
    return jsonify({
        "success": True,
        "enabled": bool(cfg.get("enabled", AI_CALLING_DEFAULT_ENABLED)),
        "pausedReason": cfg.get("pausedReason", ""),
        "inCallingHours": is_within_ai_call_hours(),
        "counts": counts,
        "jobs": [serialize_doc(j) for j in jobs]
    }), 200


@app.route("/api/ai-calls/toggle", methods=["POST"])
def ai_calls_toggle():
    """Admin only — start / pause the auto-dialer. Default is OFF (paused)."""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    enabled = bool((request.json or {}).get("enabled", False))
    settings_collection.update_one(
        {"_id": "ai_calling"},
        {"$set": {"enabled": enabled, "pausedReason": ""}}, upsert=True
    )
    return jsonify({"success": True, "enabled": enabled}), 200


@app.route("/api/ai-calls/cancel/<job_id>", methods=["POST"])
def ai_calls_cancel(job_id):
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    try:
        res = ai_call_queue_collection.update_one(
            {"_id": ObjectId(job_id), "status": "queued"},
            {"$set": {"status": "cancelled", "updatedAt": datetime.utcnow()}}
        )
    except Exception:
        return jsonify({"success": False, "message": "Invalid id"}), 400
    if res.matched_count == 0:
        return jsonify({"success": False, "message": "Only queued calls can be cancelled"}), 404
    return jsonify({"success": True}), 200


# =====================================================================
# AI CALL AGENT PAGE: campaign / overview / results / settings
# =====================================================================
ai_call_campaigns_collection = db["aiCallCampaigns"]
try:
    for _c in LEAD_COLLECTIONS_ALL:
        db[_c].create_index("AICallLastAt")
except Exception as _ai_idx_err:
    print(f"[startup] AICallLastAt index warning: {_ai_idx_err}")


def _ai_period_range_utc(period):
    """(start, end) in naive UTC for an IST-based period. (None, None) = all time."""
    off = timedelta(hours=5, minutes=30)
    day = timedelta(days=1)
    today0 = get_ist_now().replace(hour=0, minute=0, second=0, microsecond=0)
    if period == "today":
        s, e = today0, today0 + day
    elif period == "yesterday":
        s, e = today0 - day, today0
    elif period == "week":
        s, e = today0 - timedelta(days=today0.weekday()), today0 + day
    elif period == "month":
        s, e = today0.replace(day=1), today0 + day
    else:
        return None, None
    return s - off, e - off


def _ai_queue_leads_in_range(from_s, to_s, campaign_id, priority=0):
    """Queues every eligible, never-AI-called buyer lead created between two
    'Created At' strings. Newest first. Returns (queued_count, skipped_dict)."""
    query = {
        "Created At": {"$gte": from_s, "$lte": to_s},
        "LeadType": {"$in": list(AI_CALL_ALLOWED_LEAD_TYPES)},
        "followup_optout": {"$ne": True},
    }
    proj = {"Lead Name": 1, "Name": 1, "Phone Number": 1, "LeadType": 1,
            "AICallCount": 1, "followup_optout": 1, "Created At": 1}
    docs = list(db["Leads"].find(query, proj).sort("Created At", -1))

    active = {j.get("phone10") for j in ai_call_queue_collection.find(
        {"status": {"$in": ["queued", "calling", "waiting_result"]}}, {"phone10": 1})}

    skipped, seen, jobs = {}, set(), []
    base = datetime.utcnow()
    for d in docs:
        ok, why = ai_call_lead_is_eligible(d)
        if not ok:
            skipped[why] = skipped.get(why, 0) + 1
            continue
        p10 = phone_last10(d.get("Phone Number"))
        if p10 in active or p10 in seen:
            skipped["already in queue / duplicate"] = skipped.get("already in queue / duplicate", 0) + 1
            continue
        seen.add(p10)
        jobs.append({
            "leadId": str(d["_id"]), "collection": "Leads",
            "name": d.get("Lead Name") or d.get("Name") or "",
            "phone10": p10, "status": "queued",
            "autoQueued": True,                       # lead is re-checked right before it is called
            "queuedBy": session.get("employee_name") or "Campaign",
            "campaignId": campaign_id, "priority": priority,
            "createdAt": base + timedelta(milliseconds=len(jobs)),   # keeps newest-first order
            "updatedAt": base,
        })

    for i in range(0, len(jobs), 500):
        ai_call_queue_collection.insert_many(jobs[i:i + 500])
    return len(jobs), skipped


@app.route("/api/ai-calls/campaign", methods=["POST"])
def ai_calls_campaign():
    """Admin: start an outbound AI call campaign.
    mode='new'      -> auto-call every new buyer lead from now on + today's uncalled leads
    mode='timeline' -> queue buyer leads from the last N months (months=2) or from/to dates"""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    if not PRAVAAH_API_KEY:
        return jsonify({"success": False, "message": "PRAVAAH_API_KEY is not set in .env"}), 503

    data = request.json or {}
    mode = data.get("mode")
    if mode not in ("new", "timeline"):
        return jsonify({"success": False, "message": "Invalid mode"}), 400

    sets = {"enabled": True, "pausedReason": ""}
    try:
        if data.get("dailyLimit") not in (None, ""):
            sets["dailyLimit"] = max(1, min(int(data["dailyLimit"]), 2000))
    except (TypeError, ValueError):
        return jsonify({"success": False, "message": "Invalid daily limit"}), 400

    now = datetime.utcnow()
    fmt = "%Y-%m-%d %H:%M:%S"
    priority = 0

    if mode == "new":
        sets["autoNewLeads"] = True
        priority = 1
        start_utc, _, _ = get_ist_day_range_utc()
        from_s, to_s = start_utc.strftime(fmt), now.strftime(fmt)
        range_text = "New leads (auto-call as they arrive)"
    else:
        try:
            if data.get("from") and data.get("to"):
                f = datetime.strptime(str(data["from"]), "%Y-%m-%d")
                t = datetime.strptime(str(data["to"]), "%Y-%m-%d")
                if t < f:
                    return jsonify({"success": False, "message": "'To' date must be after 'From' date"}), 400
                from_s = f.strftime(fmt)
                to_s = t.replace(hour=23, minute=59, second=59).strftime(fmt)
                range_text = f"{data['from']} to {data['to']}"
            else:
                months = max(1, min(int(data.get("months") or 2), 24))
                from_s = (now - timedelta(days=30 * months)).strftime(fmt)
                to_s = now.strftime(fmt)
                range_text = f"Last {months} month{'s' if months != 1 else ''}"
        except ValueError:
            return jsonify({"success": False, "message": "Invalid date"}), 400

    settings_collection.update_one({"_id": "ai_calling"}, {"$set": sets}, upsert=True)

    camp_id = ai_call_campaigns_collection.insert_one({
        "mode": mode, "range": range_text, "createdAt": now,
        "createdBy": session.get("employee_name") or "Admin", "total": 0
    }).inserted_id

    queued, skipped = _ai_queue_leads_in_range(from_s, to_s, str(camp_id), priority)
    ai_call_campaigns_collection.update_one({"_id": camp_id}, {"$set": {"total": queued}})

    limit = get_ai_daily_limit()
    days = int(math.ceil(queued / float(limit))) if queued else 0
    return jsonify({
        "success": True, "campaignId": str(camp_id), "queued": queued,
        "skipped": skipped, "dailyLimit": limit, "daysNeeded": days,
        "inCallingHours": is_within_ai_call_hours()
    }), 200


@app.route("/api/ai-calls/settings", methods=["POST"])
def ai_calls_settings():
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    data = request.json or {}
    sets = {}
    if "dailyLimit" in data:
        try:
            sets["dailyLimit"] = max(1, min(int(data["dailyLimit"]), 2000))
        except (TypeError, ValueError):
            return jsonify({"success": False, "message": "Invalid daily limit"}), 400
    if "autoNewLeads" in data:
        sets["autoNewLeads"] = bool(data["autoNewLeads"])
    if "followupEnabled" in data:
        sets["followupEnabled"] = bool(data["followupEnabled"])
    if "followupMinScore" in data:
        try:
            sets["followupMinScore"] = max(1, min(int(data["followupMinScore"]), 100))
        except (TypeError, ValueError):
            return jsonify({"success": False, "message": "Invalid minimum score"}), 400
    if "followupMaxAttempts" in data:
        try:
            sets["followupMaxAttempts"] = max(2, min(int(data["followupMaxAttempts"]), 30))
        except (TypeError, ValueError):
            return jsonify({"success": False, "message": "Invalid max attempts"}), 400
    if not sets:
        return jsonify({"success": False, "message": "Nothing to save"}), 400
    settings_collection.update_one({"_id": "ai_calling"}, {"$set": sets}, upsert=True)
    return jsonify({"success": True}), 200

@app.route("/api/ai-calls/followup-run", methods=["POST"])
def ai_calls_followup_run():
    """Admin: preview (dryRun) or immediately queue follow-up calls.
    Body: {"dryRun": true}  or  {"limit": 100}  (no limit = fill today's remaining quota)"""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    if not PRAVAAH_API_KEY:
        return jsonify({"success": False, "message": "PRAVAAH_API_KEY is not set in .env"}), 503
    data = request.json or {}
    limit = None
    if data.get("limit") not in (None, ""):
        try:
            limit = max(1, min(int(data["limit"]), 2000))
        except (TypeError, ValueError):
            return jsonify({"success": False, "message": "Invalid limit"}), 400
    try:
        res = queue_ai_followups(limit=limit, dry_run=bool(data.get("dryRun")))
        return jsonify({"success": True, "inCallingHours": is_within_ai_call_hours(), **res}), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/ai-calls/cancel-queued", methods=["POST"])

@app.route("/api/ai-calls/cancel-queued", methods=["POST"])
def ai_calls_cancel_queued():
    """Admin: cancel every still-waiting call (optionally only one campaign)."""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    q = {"status": "queued"}
    cid = (request.json or {}).get("campaignId")
    if cid:
        q["campaignId"] = str(cid)
    res = ai_call_queue_collection.update_many(
        q, {"$set": {"status": "cancelled", "updatedAt": datetime.utcnow()}})
    return jsonify({"success": True, "cancelled": res.modified_count}), 200


@app.route("/api/ai-calls/overview", methods=["GET"])
def ai_calls_overview():
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    try:
        cfg = settings_collection.find_one({"_id": "ai_calling"}) or {}
        limit = get_ai_daily_limit()
        used = ai_calls_started_today()
        queued = ai_call_queue_collection.count_documents({"status": "queued", "mode": {"$ne": "ivr"}})

        cur = ai_call_queue_collection.find_one(
            {"status": {"$in": ["calling", "waiting_result"]}}, {"name": 1, "phone10": 1, "status": 1})

        # today's results come from the leads themselves (also covers webhook-synced calls)
        start_utc, _, _ = get_ist_day_range_utc()
        today = {"total": 0, "answered": 0, "notAnswered": 0, "hot": 0, "warm": 0, "cold": 0}
        for coll in LEAD_COLLECTIONS_ALL:
            for r in db[coll].aggregate([
                {"$match": {"AICallLastAt": {"$gte": start_utc}}},
                {"$group": {"_id": {"r": "$AICallLastResult",
                                    "i": {"$toLower": {"$ifNull": ["$AICallStatusAfter", ""]}}},
                            "c": {"$sum": 1}}}
            ]):
                c = r["c"]
                today["total"] += c
                if (r["_id"].get("r") or "") == "answered":
                    today["answered"] += c
                else:
                    today["notAnswered"] += c
                intent = r["_id"].get("i")
                if intent in ("hot", "warm", "cold"):
                    today[intent] += c

        camps = []
        for c in ai_call_campaigns_collection.find().sort("createdAt", -1).limit(5):
            cid = str(c["_id"])
            left = ai_call_queue_collection.count_documents({"campaignId": cid, "status": "queued"})
            done = ai_call_queue_collection.count_documents({"campaignId": cid, "status": "done"})
            camps.append({
                "id": cid, "mode": c.get("mode"), "range": c.get("range"),
                "total": c.get("total", 0), "left": left, "done": done,
                "createdAt": format_ist(c.get("createdAt")), "createdBy": c.get("createdBy", "")
            })

        return jsonify({
            "success": True,
            "enabled": bool(cfg.get("enabled", AI_CALLING_DEFAULT_ENABLED)),
            "pausedReason": cfg.get("pausedReason", ""),
            "inCallingHours": is_within_ai_call_hours(),
            "windowText": f"{_fmt_hour_ampm(AI_CALL_START_HOUR)} – {_fmt_hour_ampm(AI_CALL_END_HOUR)} IST",
            "dailyLimit": limit, "usedToday": used, "remainingToday": max(0, limit - used),
            "queued": queued,
            "daysLeft": int(math.ceil(queued / float(limit))) if queued else 0,
            "autoNewLeads": bool(cfg.get("autoNewLeads", AI_CALL_AUTO_ON_NEW_LEAD)),
            "current": ({"name": cur.get("name") or "Lead", "phone": cur.get("phone10"),
                         "status": cur.get("status")} if cur else None),
            "today": today, "campaigns": camps,
            "followup": ai_followup_overview(),
            "ivr": ivr_overview()
        }), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/ai-calls/results", methods=["GET"])
def ai_calls_results():
    """Leads that the AI agent has called, with its response.
    ?period=today|yesterday|week|month|all  &intent=all|hot|warm|cold|none
    &result=all|answered|not_answered|...   &q=search   &page=1"""
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    try:
        period = request.args.get("period", "today")
        intent = (request.args.get("intent") or "all").lower()
        result = request.args.get("result") or "all"
        q = (request.args.get("q") or "").strip()
        try:
            page = max(1, int(request.args.get("page", 1)))
            limit = max(1, min(int(request.args.get("limit", 20)), 100))
        except ValueError:
            page, limit = 1, 20

        start, end = _ai_period_range_utc(period)
        base = [{"AICallLastAt": {"$gte": start, "$lt": end}} if start else {"AICallLastAt": {"$exists": True}}]
        if q:
            rx = {"$regex": re.escape(q), "$options": "i"}
            base.append({"$or": [{"Lead Name": rx}, {"Name": rx}, {"Phone Number": rx}]})
        if result != "all":
            base.append({"AICallLastResult": result})
        period_query = {"$and": base}

        full = list(base)
        if intent in ("hot", "warm", "cold"):
            full.append({"AICallStatusAfter": {"$regex": f"^{intent}$", "$options": "i"}})
        elif intent == "none":
            full.append({"$or": [{"AICallStatusAfter": {"$exists": False}}, {"AICallStatusAfter": ""},
                                 {"AICallStatusAfter": None}]})
        full_query = {"$and": full}

        counts = {"all": 0, "hot": 0, "warm": 0, "cold": 0, "none": 0}
        total = 0
        rows = []
        proj = {"Lead Name": 1, "Name": 1, "Phone Number": 1, "LeadType": 1, "AssignTo": 1,
                "Location Interested In": 1, "Budget Range": 1, "Property Type": 1,
                "AICallLastAt": 1, "AICallLastResult": 1, "AICallLastOutcome": 1,
                "AICallLastDurationSecs": 1, "AICallStatusAfter": 1, "AICallSummary": 1,
                "AICallRecordingUrl": 1, "AICallCount": 1, "WarmedByAI": 1}

        for coll in LEAD_COLLECTIONS_ALL:
            for r in db[coll].aggregate([
                {"$match": period_query},
                {"$group": {"_id": {"$toLower": {"$ifNull": ["$AICallStatusAfter", ""]}}, "c": {"$sum": 1}}}
            ]):
                key = r["_id"] if r["_id"] in ("hot", "warm", "cold") else "none"
                counts[key] += r["c"]
                counts["all"] += r["c"]
            total += db[coll].count_documents(full_query)
            for d in db[coll].find(full_query, proj).sort("AICallLastAt", -1).limit(page * limit):
                rows.append((coll, d))

        rows.sort(key=lambda x: x[1].get("AICallLastAt") if isinstance(x[1].get("AICallLastAt"), datetime) else datetime.min,
                  reverse=True)
        rows = rows[(page - 1) * limit: page * limit]

        data = []
        for coll, d in rows:
            at = d.get("AICallLastAt")
            summary = d.get("AICallSummary") or ""
            data.append({
                "id": str(d["_id"]), "collection": coll,
                "name": d.get("Lead Name") or d.get("Name") or "Unknown",
                "phone": normalize_phone_91(d.get("Phone Number")),
                "leadType": _normalize_lead_type_field(d.get("LeadType")),
                "assignedTo": d.get("AssignTo") or "",
                "location": d.get("Location Interested In") or "",
                "budget": d.get("Budget Range") or "",
                "propertyType": d.get("Property Type") or "",
                "callAt": format_ist(at) if isinstance(at, datetime) else "-",
                "result": d.get("AICallLastResult") or "",
                "outcome": d.get("AICallLastOutcome") or "",
                "intent": (d.get("AICallStatusAfter") or "").strip().lower(),
                "durationSecs": d.get("AICallLastDurationSecs"),
                "summary": summary[:260] + ("…" if len(summary) > 260 else ""),
                "hasRecording": bool(d.get("AICallRecordingUrl")),
                "callCount": d.get("AICallCount", 0),
                "warmedByAI": bool(d.get("WarmedByAI")),
            })

        return jsonify({"success": True, "total": total, "page": page, "limit": limit,
                        "intentCounts": counts, "data": data}), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500

# =================================================================
# LEAD AI-CALL DETAILS (recording / summary / transcript)
# + PRAVAAH AI -> CRM WEBHOOK (hourly lead/call sync)
# =====================================================================
import hashlib

PRAVAAH_WEBHOOK_SECRET = os.getenv("PRAVAAH_WEBHOOK_SECRET")


@app.route("/api/lead-ai-call", methods=["GET"])
def get_lead_ai_call():
    """Powers the 'AI Call Recording / Summary / Transcript' popup
    (3-dot menu in All Leads + Assigned Leads)."""
    if not session.get("user_id"):
        return jsonify({"success": False, "message": "Login required"}), 401

    coll_name = (request.args.get("collection") or "").strip()
    lead_id = (request.args.get("id") or "").strip()
    if coll_name not in LEAD_COLLECTIONS_ALL:
        return jsonify({"success": False, "message": "Invalid collection"}), 400
    try:
        oid = ObjectId(lead_id)
    except Exception:
        return jsonify({"success": False, "message": "Invalid lead id"}), 400

    doc = db[coll_name].find_one({"_id": oid}, {
        "Lead Name": 1, "Name": 1, "Phone Number": 1,
        "AICallLastId": 1, "AICallLastAt": 1, "AICallLastResult": 1,
        "AICallLastOutcome": 1, "AICallLastDurationSecs": 1,
        "AICallSummary": 1, "AICallRecordingUrl": 1, "AICallTranscript": 1,
        "AICallRequirementsRaw": 1, "AICallStatusAfter": 1,
        "AICallHistory": 1, "AICallCount": 1
    })
    if not doc:
        return jsonify({"success": False, "message": "Lead not found"}), 404

    history = []
    for h in reversed(doc.get("AICallHistory") or []):
        if not isinstance(h, dict):
            continue
        history.append({
            "callId": h.get("callId"),
            "at": format_ist(h.get("at")),
            "result": h.get("result") or "",
            "outcome": h.get("outcome") or "",
            "durationSecs": h.get("durationSecs"),
            "summary": h.get("summary") or "",
            "recordingUrl": h.get("recordingUrl") or "",
        })

    transcript = doc.get("AICallTranscript") or []
    has_call = bool(doc.get("AICallLastId") or doc.get("AICallSummary")
                    or doc.get("AICallRecordingUrl") or transcript or history)

    return jsonify({
        "success": True,
        "hasCall": has_call,
        "name": doc.get("Lead Name") or doc.get("Name") or "",
        "phone": doc.get("Phone Number") or "",
        "callCount": doc.get("AICallCount", 0),
        "last": {
            "callId": doc.get("AICallLastId"),
            "at": format_ist(doc.get("AICallLastAt")),
            "result": doc.get("AICallLastResult") or "",
            "outcome": doc.get("AICallLastOutcome") or "",
            "durationSecs": doc.get("AICallLastDurationSecs"),
            "statusAfter": doc.get("AICallStatusAfter") or "",
            "summary": doc.get("AICallSummary") or "",
            "recordingUrl": doc.get("AICallRecordingUrl") or "",
            "transcript": transcript,
            "requirements": doc.get("AICallRequirementsRaw") or "",
        },
        "history": history
    }), 200


# ---------------------------------------------------------------------
# WEBHOOK HELPERS
# ---------------------------------------------------------------------
_WH_PHONE_KEYS = ("phone", "phone_number", "mobile", "mobile_number", "number",
                  "to", "to_number", "contact_number", "customer_number")
_WH_NAME_KEYS = ("name", "lead_name", "customer_name", "contact_name")


def _wh_pick(d, keys, default=""):
    for k in keys:
        v = d.get(k)
        if v is not None and v != "" and v != [] and v != {}:
            return v
    return default


def _wh_flatten(item):
    """Lets Pravaah nest things as {"lead": {...}, "call": {...}} or send them flat."""
    base = dict(item)
    for nested_key in ("call", "lead", "contact", "customer"):
        nested = item.get(nested_key)
        if isinstance(nested, dict):
            for k, v in nested.items():
                base.setdefault(k, v)
    return base


def _wh_extract_items(body):
    if isinstance(body, list):
        return [b for b in body if isinstance(b, dict)]
    if isinstance(body, dict):
        for key in ("leads", "calls", "data", "items", "results", "records"):
            v = body.get(key)
            if isinstance(v, list):
                return [b for b in v if isinstance(b, dict)]
            if isinstance(v, dict):
                return [v]
        return [body]
    return []


def _wh_requirements_text(base):
    """Turns requirements (string / dict / list / loose top-level keys) into
    the 'budget: 1.2 Cr\\nlocation: Gurgaon' text parse_ai_call_requirements() reads."""
    req = _wh_pick(base, ("requirements", "requirement"), "")
    lines = []
    if isinstance(req, dict):
        lines = [f"{k}: {v}" for k, v in req.items() if v not in (None, "")]
    elif isinstance(req, list):
        lines = [str(r) for r in req if r]
    elif req:
        lines = [str(req)]

    existing = "\n".join(lines).lower()
    for key in ("budget", "location", "property_type", "bhk", "timeline", "purpose"):
        val = base.get(key)
        if val not in (None, "") and not isinstance(val, (dict, list)) and (key + ":") not in existing:
            lines.append(f"{key}: {val}")
    return "\n".join(lines)


def _wh_transcript(raw):
    out = []
    if isinstance(raw, str):
        txt = raw.strip()
        if not txt:
            return []
        try:
            parsed = json.loads(txt)
            if isinstance(parsed, list):
                raw = parsed
        except Exception:
            pass
        if isinstance(raw, str):
            for line in txt.splitlines():
                line = line.strip()
                if not line:
                    continue
                if ":" in line and len(line.split(":", 1)[0]) <= 20:
                    role, text = line.split(":", 1)
                    out.append({"role": role.strip().lower(), "text": text.strip()})
                else:
                    out.append({"role": "", "text": line})
            return out

    if isinstance(raw, list):
        for t in raw:
            if isinstance(t, dict):
                text = t.get("text") or t.get("message") or t.get("content") or ""
                role = t.get("role") or t.get("speaker") or ""
                if text:
                    out.append({"role": str(role), "text": str(text)})
            elif isinstance(t, str) and t.strip():
                out.append({"role": "", "text": t.strip()})
    return out


def _wh_refresh_existing_call(coll_name, lead, call):
    """Same call_id already stored (e.g. hourly resend, or recording/summary
    became ready later) -> only fill in what's new. Never double-counts the call."""
    cid = call["call_id"]
    entry = next((h for h in (lead.get("AICallHistory") or [])
                  if isinstance(h, dict) and h.get("callId") == cid), {})
    sets, hist_sets = {}, {}

    if call.get("recording_url") and entry.get("recordingUrl") != call["recording_url"]:
        hist_sets["AICallHistory.$[h].recordingUrl"] = call["recording_url"]
    if call.get("ai_summary") and entry.get("summary") != call["ai_summary"]:
        hist_sets["AICallHistory.$[h].summary"] = call["ai_summary"]

    if lead.get("AICallLastId") == cid:
        if call.get("recording_url") and lead.get("AICallRecordingUrl") != call["recording_url"]:
            sets["AICallRecordingUrl"] = call["recording_url"]
        if call.get("ai_summary") and lead.get("AICallSummary") != call["ai_summary"]:
            sets["AICallSummary"] = call["ai_summary"]
        if call.get("transcript") and lead.get("AICallTranscript") != call["transcript"]:
            sets["AICallTranscript"] = call["transcript"]
        if call.get("outcome") and lead.get("AICallLastOutcome") != call["outcome"]:
            sets["AICallLastOutcome"] = call["outcome"]
        if call.get("lead_status_after") and lead.get("AICallStatusAfter") != call["lead_status_after"]:
            sets["AICallStatusAfter"] = call["lead_status_after"]

    if not sets and not hist_sets:
        return False

    kwargs = {"array_filters": [{"h.callId": cid}]} if hist_sets else {}
    db[coll_name].update_one({"_id": lead["_id"]}, {"$set": {**sets, **hist_sets}}, **kwargs)
    return True


def _wh_log_call_activity(lead_id, phone91, name, call):
    try:
        log_activity(
            activity_type="CALLING", source_platform="AI Calling (Pravaah)",
            caller_number=None, caller_name="AI Agent", mobile=phone91,
            customer_name=name, lead_id=str(lead_id),
            duration_seconds=call.get("duration_secs"),
            status="connected" if call.get("answered") else "not_connected",
            extra={"callId": call.get("call_id"), "outcome": call.get("outcome", "")}
        )
    except Exception as e:
        print(f"[pravaah-webhook] activity log failed: {e}")


def process_pravaah_webhook_item(item):
    base = _wh_flatten(item)

    raw_phone = str(_wh_pick(base, _WH_PHONE_KEYS, "")).strip()
    p10 = phone_last10(raw_phone)
    if not p10:
        return {"phone": raw_phone, "action": "skipped", "reason": "missing or invalid phone number"}
    if is_number_blocked(p10):
        return {"phone": p10, "action": "skipped", "reason": "number is blocked in CRM"}

    phone91 = "91" + p10
    name = str(_wh_pick(base, _WH_NAME_KEYS, "")).strip()
    call_result = str(_wh_pick(base, ("call_result", "result", "call_status"), "")).strip().lower()
    outcome = str(_wh_pick(base, ("outcome",), "")).strip().lower()
    status_after = str(_wh_pick(base, ("lead_status_after", "lead_status"), "")).strip().lower()
    summary = str(_wh_pick(base, ("ai_summary", "summary", "call_summary"), "")).strip()
    recording = str(_wh_pick(base, ("recording_url", "recording", "recordingUrl"), "")).strip()
    called_at = str(_wh_pick(base, ("called_at", "started_at", "created_at", "timestamp"), "")).strip()
    try:
        duration = int(float(_wh_pick(base, ("duration_secs", "duration_seconds", "duration"), 0) or 0))
    except (TypeError, ValueError):
        duration = None

    answered = base.get("answered")
    if isinstance(answered, str):
        answered = answered.strip().lower() in ("true", "1", "yes")
    elif answered is None:
        answered = (call_result == "answered")

    nested_call = item.get("call") if isinstance(item.get("call"), dict) else {}
    call_id = str(_wh_pick(base, ("call_id", "callId"), "") or nested_call.get("id") or "").strip()
    if not call_id:
        fp = f"{p10}|{called_at}|{duration}|{call_result}"
        call_id = "wh_" + hashlib.sha1(fp.encode("utf-8")).hexdigest()[:16]

    req_text = _wh_requirements_text(base)
    reqs = parse_ai_call_requirements(req_text)

    call = {
        "call_id": call_id, "call_result": call_result, "outcome": outcome,
        "duration_secs": duration, "ai_summary": summary, "recording_url": recording,
        "transcript": _wh_transcript(_wh_pick(base, ("transcript", "transcription"), [])),
        "requirements": req_text, "lead_status_after": status_after, "answered": bool(answered),
    }

    # Does this number already exist in ANY lead collection (any phone format)?
    coll_name, lead = find_or_claim_lead(raw_phone)

    # ================= EXISTING LEAD -> UPDATE =================
    if lead:
        history = lead.get("AICallHistory") or []
        already = any(isinstance(h, dict) and h.get("callId") == call_id for h in history)

        if already:
            changed = _wh_refresh_existing_call(coll_name, lead, call)
            return {"phone": phone91, "action": "updated" if changed else "unchanged",
                    "collection": coll_name, "leadId": str(lead["_id"]), "callId": call_id}

        apply_ai_call_to_lead(coll_name, lead["_id"], call, reqs)
        if name and not (lead.get("Lead Name") or lead.get("Name")):
            db[coll_name].update_one({"_id": lead["_id"]}, {"$set": {"Lead Name": name}})
        try:
            sync_ai_call_to_end_data(phone91, lead["_id"], call, reqs)
        except Exception as ed_err:
            print(f"[pravaah-webhook] endData sync failed: {ed_err}")
        _wh_log_call_activity(lead["_id"], phone91, name or lead.get("Lead Name"), call)

        return {"phone": phone91, "action": "updated", "collection": coll_name,
                "leadId": str(lead["_id"]), "callId": call_id}

    # ================= NEW LEAD -> CREATE =================
    is_rental = bool(re.search(r"\brent(al)?\b", req_text, re.I))
    new_coll = "RentalLeads" if is_rental else "Leads"
    now = datetime.utcnow()

    new_doc = {
        "Phone Number": normalize_phone_91(raw_phone),
        "Lead Name": name,
        "LeadType": "buyer_rental" if is_rental else "buyer_purchase",
        "Lead Source": "Pravaah AI",
        "Created At": now.strftime("%Y-%m-%d %H:%M:%S"),
        "Date": now.strftime("%d-%m-%Y"),
        "DateObj": now,
    }
    insert_res = db[new_coll].insert_one(new_doc)
    new_id = insert_res.inserted_id

    apply_ai_call_to_lead(new_coll, new_id, call, reqs)
    try:
        sync_ai_call_to_end_data(phone91, new_id, call, reqs)
    except Exception as ed_err:
        print(f"[pravaah-webhook] endData sync failed: {ed_err}")

    try:
        create_contact(name, phone91)
    except Exception as contact_err:
        print(f"[pravaah-webhook] create_contact failed (non-fatal): {contact_err}")

    auto_assign_round_robin(new_coll, new_id, phone91, name)

    log_activity(
        activity_type="CRM", source_platform="Pravaah AI Webhook",
        caller_number=None, caller_name="Pravaah AI", customer_name=name,
        mobile=phone91, lead_id=str(new_id), status="new",
        extra={"collection": new_coll, "callId": call_id}
    )
    _wh_log_call_activity(new_id, phone91, name, call)

    return {"phone": phone91, "action": "created", "collection": new_coll,
            "leadId": str(new_id), "callId": call_id}


@app.route("/webhook/pravaah-ai", methods=["GET", "POST"])
def pravaah_ai_webhook():
    """
    Pravaah AI -> CRM. Meant to be hit once an hour with lead/call data.
    Auth: header  X-Webhook-Secret: <PRAVAAH_WEBHOOK_SECRET>
          or      ?secret=<PRAVAAH_WEBHOOK_SECRET>
          or      Authorization: Bearer <PRAVAAH_WEBHOOK_SECRET>
    """
    if request.method == "GET":
        return jsonify({"status": "ok", "message": "Pravaah AI webhook is live"}), 200

    if not PRAVAAH_WEBHOOK_SECRET:
        return jsonify({"success": False, "message": "PRAVAAH_WEBHOOK_SECRET not configured on server"}), 503

    provided = (request.headers.get("X-Webhook-Secret")
                or request.headers.get("X-API-Key")
                or request.args.get("secret") or "")
    auth = request.headers.get("Authorization", "")
    if not provided and auth.lower().startswith("bearer "):
        provided = auth[7:].strip()
    try:
        ok = secrets.compare_digest(provided.encode("utf-8"), PRAVAAH_WEBHOOK_SECRET.encode("utf-8"))
    except Exception:
        ok = False
    if not ok:
        return jsonify({"success": False, "message": "Invalid or missing secret"}), 401

    body = request.get_json(silent=True, force=True)
    if body is None:
        body = request.form.to_dict() or {}

    try:
        print(f"[pravaah-webhook] RAW BODY: {json.dumps(body, default=str)[:1500]}")
    except Exception:
        pass

    items = _wh_extract_items(body)[:1000]
    if not items:
        return jsonify({"success": False, "message": "No leads found in request body"}), 400

    counts = {"created": 0, "updated": 0, "unchanged": 0, "skipped": 0, "errors": 0}
    results = []
    for item in items:
        try:
            res = process_pravaah_webhook_item(item)
        except Exception as e:
            import traceback
            traceback.print_exc()
            res = {"phone": str(item.get("phone") or item.get("number") or ""),
                   "action": "error", "reason": str(e)}
        key = "errors" if res["action"] == "error" else res["action"]
        counts[key] = counts.get(key, 0) + 1
        results.append(res)

    invalidate_cache("followup_stats")
    print(f"[pravaah-webhook] processed {len(items)} item(s): {counts}")
    return jsonify({"success": True, "received": len(items), **counts, "results": results}), 200

# =====================================================================
# AI LEAD SCORE (1-100)
# Inputs: call transcript (AI calls), caller remarks, requirements,
# interest level, call outcomes, WhatsApp chat.
# Saved on the lead as AIScore / AIScoreReason / AIScoreSource / AIScoreAt.
# =====================================================================
import queue as _queue

_score_queue = _queue.Queue()
_score_pending = set()


def _clamp_score(v):
    try:
        return max(1, min(100, int(round(float(v)))))
    except (TypeError, ValueError):
        return 1


# =====================================================================
# TEAM WHATSAPP CHAT -> SUMMARY (feeds AI Summary popup + AI Score)
# Reads teamWebhookMessages (1:1 chats only), summarises with the LLM,
# caches the result on the lead and only regenerates when the message
# count changes.
# =====================================================================
def _team_chat_query(phone91):
    p10 = str(phone91)[-10:]
    return {"number": {"$in": [phone91, p10]}, "isGroup": {"$ne": True}}


def refresh_team_chat_summary(coll_name, lead, force=False):
    empty = {"summary": "", "count": 0, "customerCount": 0}
    try:
        phone91 = normalize_phone_91(lead.get("Phone Number"))
        if not phone91:
            return empty

        q = _team_chat_query(phone91)
        total = team_webhook_messages_collection.count_documents(q)
        if total == 0:
            return empty
        cust_total = team_webhook_messages_collection.count_documents({**q, "direction": {"$ne": "out"}})

        cached = lead.get("TeamChatSummary")
        if not force and cached and lead.get("TeamChatMsgCount") == total:
            return {"summary": cached, "count": total,
                    "customerCount": lead.get("TeamChatCustomerCount", cust_total)}

        docs = list(team_webhook_messages_collection.find(
            q, {"message": 1, "direction": 1, "timestamp": 1}
        ).sort("timestamp", -1).limit(80))
        docs.reverse()

        lines = []
        for d in docs:
            who = "Team" if d.get("direction") == "out" else "Customer"
            txt = str(d.get("message") or "").strip()[:400]
            if txt:
                lines.append(f"{who}: {txt}")
        convo = "\n".join(lines)[-6000:]

        summary = ""
        if LLM_API_KEY and convo:
            try:
                system_prompt = (
                    "You summarise a WhatsApp conversation between a Nisha Homes (Delhi NCR real estate) "
                    "team member and a customer. 'Team' = Nisha Homes staff, 'Customer' = the lead. "
                    "Write 3-6 short bullet lines in English (start each with '- '): what the customer wants "
                    "(budget, location, property type, timeline), objections or concerns, how interested they "
                    "sound (hot / warm / cold), what the team promised or shared, and the next step. "
                    "Use only what is in the chat, never invent. Plain text only, no markdown headers."
                )
                summary = (call_llm_chat(system_prompt, convo, temperature=0.2, timeout=40) or "").strip()
            except Exception as e:
                print(f"[team-chat-summary] LLM failed: {e}")

        if not summary:
            return {"summary": "", "count": total, "customerCount": cust_total}

        db[coll_name].update_one({"_id": lead["_id"]}, {"$set": {
            "TeamChatSummary": summary,
            "TeamChatMsgCount": total,
            "TeamChatCustomerCount": cust_total,
            "TeamChatSummaryAt": datetime.utcnow(),
        }})
        return {"summary": summary, "count": total, "customerCount": cust_total}
    except Exception as e:
        print(f"[team-chat-summary] failed: {e}")
        return empty


@app.route("/api/lead-team-chat-summary", methods=["GET"])
def lead_team_chat_summary():
    """Powers the 'Team WhatsApp Chat Summary' part of the AI Summary popup."""
    if not session.get("user_id"):
        return jsonify({"success": False, "message": "Login required"}), 401

    coll_name = (request.args.get("collection") or "").strip()
    lead_id = (request.args.get("id") or "").strip()
    phone = (request.args.get("phone") or "").strip()
    force = request.args.get("refresh") == "1"

    lead = None
    try:
        if coll_name in LEAD_COLLECTIONS_ALL and lead_id:
            lead = db[coll_name].find_one({"_id": ObjectId(lead_id)})
    except Exception:
        lead = None
    if not lead and phone:
        coll_name, lead = find_lead_by_any_phone(phone)
    if not lead:
        return jsonify({"success": True, "hasChat": False, "summary": "", "count": 0}), 200

    res = refresh_team_chat_summary(coll_name, lead, force=force)
    return jsonify({
        "success": True,
        "hasChat": res["count"] > 0,
        "summary": res["summary"],
        "count": res["count"],
    }), 200

def _build_score_inputs(lead):
    phone91 = normalize_phone_91(lead.get("Phone Number"))
    ed = db["endData"].find_one({"Number": phone91}) or {}

    logs = list(call_logs_collection.find(
        {"Number": phone91, "CallAttemptOnly": {"$ne": True}}
    ).sort("CreatedAt", -1).limit(6))
    remarks = [l.get("CallerRemarks") for l in logs if l.get("CallerRemarks")]
    if ed.get("Caller Remarks") and ed.get("Caller Remarks") not in remarks:
        remarks.insert(0, ed.get("Caller Remarks"))

    transcript = "\n".join(
        f"{t.get('role', '')}: {t.get('text', '')}"
        for t in (lead.get("AICallTranscript") or []) if isinstance(t, dict)
    )[:3000]

    chats = get_recent_chat_messages(lead["_id"], limit=12)
    chat_text = format_chat_history_for_prompt(chats)[:2000] if chats else ""

    return {
        "requirements": {
            "budget": lead.get("Budget Range") or ed.get("Budget Range") or "",
            "location": lead.get("Location Interested In") or ed.get("Location Interested In") or "",
            "propertyType": lead.get("Property Type") or ed.get("Property Type") or "",
            "configuration": lead.get("Configuration") or ed.get("Configuration") or "",
            "timeline": lead.get("Buying Timeline") or "",
        },
        "interestLevel": ed.get("Interest Level") or "",
        "callStatus": ed.get("Call Status") or "",
        "customerResponse": ed.get("Customer Response") or "",
        "objection": ed.get("Objection / Reason") or "",
        "callAttempts": ed.get("Call_attempt") if isinstance(ed.get("Call_attempt"), int) else 0,
        "callerRemarks": remarks[:6],
        "aiCallSummary": lead.get("AICallSummary") or "",
        "aiCallOutcome": lead.get("AICallLastOutcome") or "",
        "aiCallIntent": lead.get("AICallStatusAfter") or "",
        "aiCallTranscript": transcript,
        "whatsappChat": chat_text,
        "teamChatSummary": lead.get("TeamChatSummary") or "",
        "teamChatMessages": lead.get("TeamChatMsgCount") or 0,
        "teamChatCustomerMsgs": lead.get("TeamChatCustomerCount") or 0,
    }


def _rules_score(inp):
    """Fallback score when the LLM is unavailable / there is nothing to read."""
    score = 20
    req = inp["requirements"]
    if req.get("budget"): score += 8
    if req.get("location"): score += 7
    if req.get("propertyType") or req.get("configuration"): score += 6
    tl = str(req.get("timeline") or "").lower()
    if tl:
        score += 12 if re.search(r"immed|urgent|asap|now|this month|1 month|week|15 days|ready", tl) else 5

    score += {"very high": 25, "high": 18, "medium": 8, "cold": -10}.get(inp["interestLevel"].strip().lower(), 0)

    st = inp["callStatus"].strip().lower()
    if st in ("site visit scheduled", "site visit completed", "meeting fixed"): score += 15
    elif st in ("call back requested", "follow-up required", "call rescheduled"): score += 6
    elif st in ("call not picked", "no response", "line busy", "number switched off"): score -= 4

    rs = inp["customerResponse"].strip().lower()
    if rs in ("interested", "shortlisted property", "budget confirmed", "asked for callback"): score += 10
    elif rs in ("price negotiation", "comparing options", "thinking / considering", "will revert", "call later"): score += 4
    elif rs in ("budget mismatch", "requirement changed"): score -= 5

    if str(inp["aiCallOutcome"]).lower() == "interested": score += 8
    score += {"hot": 10, "warm": 4, "cold": -6}.get(str(inp["aiCallIntent"]).lower(), 0)

    customer_msgs = inp["whatsappChat"].count("Customer:") if inp["whatsappChat"] else 0
    score += min(10, customer_msgs * 2)
    if inp.get("teamChatMessages"):
        score += 2 + min(8, int(inp.get("teamChatCustomerMsgs") or 0) * 2)
    if inp["callerRemarks"]: score += 3
    if inp["callAttempts"] >= 6 and inp["interestLevel"].strip().lower() in ("", "cold"): score -= 5

    return score, "Rule-based estimate from requirements, interest level, call outcome and chat activity"


def _apply_score_caps(score, inp):
    st = inp["callStatus"].strip().lower()
    rs = inp["customerResponse"].strip().lower()
    if st in ("wrong number", "invalid number") or rs == "wrong lead":
        return min(score, 5)
    if rs == "not interested":
        return min(score, 15)
    return score


def _llm_score(inp):
    if not LLM_API_KEY:
        return None
    has_signal = any([
        inp["callerRemarks"], inp["aiCallSummary"], inp["aiCallTranscript"],
        inp["whatsappChat"], inp["interestLevel"], any(inp["requirements"].values()),
        inp.get("teamChatSummary")
    ])
    if not has_signal:
        return None

    system_prompt = (
        "You are a real-estate CRM lead-scoring assistant for Nisha Homes (Delhi NCR). "
        "Given a lead's requirements, caller remarks, call outcomes, AI call transcript/summary and "
        "WhatsApp chat, give ONE integer score from 1 to 100 for how likely this lead is to buy/rent soon. "
        "Rubric: 85-100 = ready to move, budget + location + timeline clear, site visit/meeting or strong interest. "
        "60-84 = genuinely interested, some details missing or comparing options. "
        "30-59 = lukewarm, vague requirement, slow replies, budget mismatch. "
        "10-29 = cold, unreachable or barely responsive. 1-9 = wrong number / explicitly not interested. "
        "Judge from what the customer actually said, not from the agent's wording. "
        "'teamChatSummary' is a summary of the real WhatsApp conversation between the Nisha Homes team and "
        "the customer - weigh it strongly (site visit talk, budget confirmed, quick replies = higher; "
        "ghosting, objections, 'not interested' = lower). "
        "Return ONLY JSON: {\"score\": <int 1-100>, \"reason\": \"<max 15 words>\"}. No markdown."
    )
    try:
        content = call_llm_chat(system_prompt, json.dumps(inp, default=str)[:9000], temperature=0.1, timeout=40)
        res = _extract_json_from_llm(content) or {}
        return {"score": _clamp_score(res.get("score")), "reason": str(res.get("reason", ""))[:200], "source": "ai"}
    except Exception as e:
        print(f"[ai-score] LLM scoring failed: {e}")
        return None


def compute_and_save_ai_score(coll_name, lead_id, use_llm=True):
    lead = db[coll_name].find_one({"_id": lead_id})
    if not lead:
        return None
    tc = refresh_team_chat_summary(coll_name, lead)
    lead["TeamChatSummary"] = tc.get("summary") or ""
    lead["TeamChatMsgCount"] = tc.get("count") or 0
    lead["TeamChatCustomerCount"] = tc.get("customerCount") or 0
    inp = _build_score_inputs(lead)

    res = _llm_score(inp) if use_llm else None
    if not res:
        s, why = _rules_score(inp)
        res = {"score": s, "reason": why, "source": "rules"}

    res["score"] = _clamp_score(_apply_score_caps(res["score"], inp))
    db[coll_name].update_one({"_id": lead_id}, {"$set": {
        "AIScore": res["score"],
        "AIScoreReason": res["reason"],
        "AIScoreSource": res["source"],
        "AIScoreAt": datetime.utcnow(),
    }})
    return res


def schedule_ai_score(coll_name, lead_id, delay=3):
    """Queues a re-score (de-duplicated, runs on ONE background thread)."""
    try:
        key = (coll_name, str(lead_id))
        if key in _score_pending:
            return
        _score_pending.add(key)
        _score_queue.put((key, time.time() + delay))
    except Exception as e:
        print(f"[ai-score] schedule failed: {e}")


def schedule_ai_score_by_phone(raw_phone, delay=3):
    try:
        coll, doc = find_lead_by_any_phone(raw_phone)
        if doc:
            schedule_ai_score(coll, doc["_id"], delay=delay)
    except Exception as e:
        print(f"[ai-score] schedule by phone failed: {e}")


def _ai_score_worker():
    print("[ai-score] worker started")
    while True:
        key, run_at = _score_queue.get()
        try:
            wait = run_at - time.time()
            if wait > 0:
                time.sleep(wait)
            compute_and_save_ai_score(key[0], ObjectId(key[1]))
        except Exception:
            import traceback
            traceback.print_exc()
        finally:
            _score_pending.discard(key)


threading.Thread(target=_ai_score_worker, daemon=True, name="ai-score-worker").start()


@app.route("/api/lead-score/refresh", methods=["POST"])
def lead_score_refresh():
    """Re-scores one lead right now (used when staff click the score badge)."""
    if not session.get("user_id"):
        return jsonify({"success": False, "message": "Login required"}), 401
    data = request.json or {}
    coll = str(data.get("collection") or "").strip()
    if coll not in LEAD_COLLECTIONS_ALL:
        return jsonify({"success": False, "message": "Invalid collection"}), 400
    try:
        res = compute_and_save_ai_score(coll, ObjectId(str(data.get("id"))))
        if not res:
            return jsonify({"success": False, "message": "Lead not found"}), 404
        return jsonify({"success": True, "score": res["score"], "reason": res["reason"], "source": res["source"]}), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


def _backfill_scores(use_llm, only_missing):
    for coll in LEAD_COLLECTIONS_ALL:
        q = {"AIScore": {"$exists": False}} if only_missing else {}
        ids = [d["_id"] for d in db[coll].find(q, {"_id": 1})]
        print(f"[ai-score] backfill {coll}: {len(ids)} lead(s)")
        for lid in ids:
            try:
                compute_and_save_ai_score(coll, lid, use_llm=use_llm)
            except Exception as e:
                print(f"[ai-score] backfill error {lid}: {e}")
            if use_llm:
                time.sleep(0.5)
    print("[ai-score] backfill finished")


@app.route("/api/admin/rescore-leads", methods=["POST"])
def admin_rescore_leads():
    """Admin: score every lead in the background.
    Body: {"use_llm": false, "only_missing": true}  (defaults: rules-only, only leads with no score yet)"""
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    data = request.json or {}
    threading.Thread(
        target=_backfill_scores,
        args=(bool(data.get("use_llm", False)), bool(data.get("only_missing", True))),
        daemon=True, name="ai-score-backfill"
    ).start()
    return jsonify({"success": True, "message": "Scoring started in background - check server logs"}), 200


# =====================================================================
# OWNER LEADS  (LeadType = "owner")
# Separate collection "OwnerLeads" — never mixes with Buying/Rental/
# Selling/Agent leads, the dashboard KPIs or follow-up engines.
# Calls + call logs reuse /api/call-attempt and /api/call-log
# (leadType "owner" -> OwnerLeads via COLLECTION_MAP).
# =====================================================================
owner_leads_collection = db["OwnerLeads"]
try:
    owner_leads_collection.create_index("Phone10")
    owner_leads_collection.create_index("Status")
    owner_leads_collection.create_index("createdAt")
except Exception as _ow_idx_err:
    print(f"[startup] OwnerLeads index warning: {_ow_idx_err}")

OWNER_TARGET_FIELDS = [
    {"key": "Lead Name",       "label": "Owner Name",       "required": True},
    {"key": "Phone Number",    "label": "Phone Number",     "required": True},
    {"key": "WhatsApp Number", "label": "WhatsApp Number",  "required": False},
    {"key": "Owner Type",      "label": "Type",             "required": False},
    {"key": "Properties",      "label": "Properties",       "required": False},
    {"key": "Locations",       "label": "Locations",        "required": False},
    {"key": "City",            "label": "City",             "required": False},
    {"key": "Status",          "label": "Status",           "required": False},
    {"key": "Note",            "label": "Note / Remarks",   "required": False},
]
OWNER_OPTIONAL_TEXT_KEYS = ["Owner Type", "Properties", "Locations", "City", "Status", "Note"]
OWNER_EDITABLE = {"Lead Name", "WhatsApp Number", "Owner Type", "Properties",
                  "Locations", "City", "Status", "Note"}

_OWNER_MAP_KEYWORDS = {
    "Lead Name":       ["owner", "owner name", "name", "lead name", "full name", "customer name"],
    "Phone Number":    ["phone", "phone number", "mobile", "mobile number", "contact", "contact number", "number"],
    "WhatsApp Number": ["whatsapp", "whatsapp number", "whatsapp no", "wa", "wa number"],
    "Owner Type":      ["type", "owner type", "category"],
    "Properties":      ["properties", "property", "property type", "inventory"],
    "Locations":       ["locations", "location", "area", "locality"],
    "City":            ["city"],
    "Status":          ["status"],
    "Note":            ["note", "notes", "remarks", "comment", "comments"],
}


def _owner_staff_only():
    if not session.get("user_id") or session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    return None


def _owner_oid(raw):
    try:
        return ObjectId(str(raw))
    except Exception:
        return None


def _owner_hist(action, remark=""):
    return {"at": datetime.utcnow(), "action": action,
            "by": session.get("employee_name") or "System", "remark": remark or ""}


def _owner_pick_phone(raw):
    """First valid Indian mobile from a cell that may hold several numbers
    ('98xxxxxxx0, 97xxxxxxx1') or Excel '9876543210.0' style values."""
    for part in re.split(r"[,/;|\n]+", str(raw or "")):
        part = re.sub(r"\.0+$", "", part.strip())
        if phone_last10(part):
            return part
    return ""


def _owner_cell(row, mapping, key):
    col = mapping.get(key)
    if not col:
        return ""
    v = row.get(col, "")
    return "" if v is None else str(v).strip()


def _owner_auto_guess(headers):
    lower = {}
    for h in headers:
        lower.setdefault(str(h).strip().lower(), h)
    guesses, used = {}, set()
    for target, kws in _OWNER_MAP_KEYWORDS.items():
        for kw in kws:
            h = lower.get(kw)
            if h is not None and h not in used:
                guesses[target] = h
                used.add(h)
                break
    return guesses


@app.route("/api/owner-leads/import/parse", methods=["POST"])
def owner_leads_import_parse():
    """Step 1: upload file -> headers + preview + auto-suggested mapping."""
    denied = _owner_staff_only()
    if denied:
        return denied
    try:
        if "file" not in request.files:
            return jsonify({"success": False, "message": "No file uploaded"}), 400
        file = request.files["file"]
        if not file.filename:
            return jsonify({"success": False, "message": "No file selected"}), 400

        ext = file.filename.rsplit(".", 1)[-1].lower() if "." in file.filename else ""
        if ext not in ("csv", "xlsx", "xls"):
            return jsonify({"success": False, "message": "Only .csv, .xlsx or .xls files are supported"}), 400

        _cleanup_old_imports()
        import_id = uuid.uuid4().hex
        saved_path = os.path.join(IMPORT_TEMP_DIR, f"{import_id}.{ext}")
        file.save(saved_path)

        try:
            df = _read_import_file(saved_path, ext)
        except Exception as parse_err:
            try:
                os.remove(saved_path)
            except Exception:
                pass
            return jsonify({"success": False, "message": f"Could not read file: {parse_err}"}), 400

        df.columns = [str(c).strip() for c in df.columns]
        df = df.dropna(how="all")
        if df.empty or len(df.columns) == 0:
            os.remove(saved_path)
            return jsonify({"success": False, "message": "File has no readable data"}), 400

        headers = list(df.columns)
        preview_rows = df.head(5).fillna("").astype(str).to_dict(orient="records")
        _import_cache[import_id] = {"path": saved_path, "ext": ext, "createdAt": time.time()}

        return jsonify({
            "success": True, "importId": import_id, "fileName": file.filename,
            "headers": headers, "previewRows": preview_rows, "totalRows": int(len(df)),
            "targetFields": OWNER_TARGET_FIELDS, "autoMapping": _owner_auto_guess(headers)
        }), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/owner-leads/import/commit", methods=["POST"])
def owner_leads_import_commit():
    """Step 2: user-mapped columns -> insert / update owner leads.
    Name + a valid phone are mandatory. Same number = same owner (no duplicates)."""
    denied = _owner_staff_only()
    if denied:
        return denied
    try:
        data = request.json or {}
        import_id = data.get("importId")
        mapping = data.get("mapping") or {}

        if not mapping.get("Lead Name") or not mapping.get("Phone Number"):
            return jsonify({"success": False, "message": "Owner Name and Phone Number must be mapped"}), 400

        entry = _import_cache.get(import_id)
        if not entry or not os.path.exists(entry["path"]):
            return jsonify({"success": False, "message": "Import session expired — please re-upload the file"}), 400

        df = _read_import_file(entry["path"], entry["ext"])
        df.columns = [str(c).strip() for c in df.columns]
        df = df.dropna(how="all")

        now = datetime.utcnow()
        batch = secrets.token_hex(4)
        by = session.get("employee_name") or "Unknown"
        inserted = updated = skipped = 0
        errors = []

        for idx, row in df.iterrows():
            try:
                name = _owner_cell(row, mapping, "Lead Name")
                raw_phone = _owner_pick_phone(_owner_cell(row, mapping, "Phone Number"))

                if not name or not raw_phone:
                    skipped += 1
                    errors.append(f"Row {idx + 2}: owner name or valid phone number missing")
                    continue
                if is_number_blocked(raw_phone):
                    skipped += 1
                    errors.append(f"Row {idx + 2}: number is blocked in CRM")
                    continue

                p10 = phone_last10(raw_phone)
                phone91 = normalize_phone_91(raw_phone)
                wa_raw = _owner_pick_phone(_owner_cell(row, mapping, "WhatsApp Number"))
                wa91 = normalize_phone_91(wa_raw) if wa_raw else phone91

                extra = {}
                for k in OWNER_OPTIONAL_TEXT_KEYS:
                    v = _owner_cell(row, mapping, k)
                    if v:
                        extra[k] = v

                existing = owner_leads_collection.find_one({"Phone10": p10}, {"_id": 1})
                if existing:
                    # re-import: fill details only — never overwrite the team's Status / name
                    upd = {k: v for k, v in extra.items() if k != "Status"}
                    if wa_raw:
                        upd["WhatsApp Number"] = wa91
                    upd["updatedAt"] = now
                    owner_leads_collection.update_one(
                        {"_id": existing["_id"]},
                        {"$set": upd,
                         "$push": {"History": {"$each": [{"at": now, "action": "Re-imported (details refreshed)",
                                                          "by": by, "remark": f"Batch {batch}"}],
                                               "$slice": -100}}}
                    )
                    updated += 1
                else:
                    doc = {
                        "Lead Name": name,
                        "Phone Number": phone91,
                        "Phone10": p10,
                        "WhatsApp Number": wa91,
                        "LeadType": "owner",
                        "Owner Type": extra.get("Owner Type", ""),
                        "Properties": extra.get("Properties", ""),
                        "Locations": extra.get("Locations", ""),
                        "City": extra.get("City", ""),
                        "Status": extra.get("Status") or "New",
                        "Note": extra.get("Note", ""),
                        "Source": "Excel Import",
                        "ImportBatch": batch,
                        "ImportedBy": by,
                        "Created At": now.strftime("%Y-%m-%d %H:%M:%S"),
                        "Date": now.strftime("%d-%m-%Y"),
                        "createdAt": now,
                        "updatedAt": now,
                        "History": [{"at": now, "action": "Imported from Excel", "by": by,
                                     "remark": f"Batch {batch}"}],
                    }
                    owner_leads_collection.insert_one(doc)
                    inserted += 1

            except Exception as row_err:
                skipped += 1
                errors.append(f"Row {idx + 2}: {row_err}")

        try:
            os.remove(entry["path"])
        except Exception:
            pass
        _import_cache.pop(import_id, None)

        return jsonify({
            "success": True, "totalRows": int(len(df)),
            "inserted": inserted, "updated": updated, "skipped": skipped,
            "errors": errors[:25]
        }), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/owner-leads", methods=["GET"])
def owner_leads_list():
    """Paginated owner list (+ merged call info from endData) + status counts."""
    denied = _owner_staff_only()
    if denied:
        return denied
    try:
        q = (request.args.get("q") or "").strip()
        status = (request.args.get("status") or "all").strip()
        try:
            page = max(1, int(request.args.get("page", 1)))
            limit = max(1, min(int(request.args.get("limit", 18)), 100))
        except ValueError:
            page, limit = 1, 18

        query = {}
        if status != "all":
            query["Status"] = status
        if q:
            rx = {"$regex": re.escape(q), "$options": "i"}
            query["$or"] = [{"Lead Name": rx}, {"Phone Number": rx}, {"WhatsApp Number": rx},
                            {"Properties": rx}, {"Locations": rx}, {"City": rx}, {"Owner Type": rx}]

        total = owner_leads_collection.count_documents(query)
        docs = list(owner_leads_collection.find(query, {"History": 0})
                    .sort("createdAt", -1).skip((page - 1) * limit).limit(limit))

        phones = [d.get("Phone Number") for d in docs if d.get("Phone Number")]
        end_map = {}
        if phones:
            for ed in db["endData"].find({"Number": {"$in": phones}}):
                end_map[ed.get("Number")] = ed

        def _c(v):
            if v is None or (isinstance(v, float) and math.isnan(v)):
                return ""
            return v

        items = []
        for d in docs:
            ed = end_map.get(d.get("Phone Number"), {})
            items.append({
                "id": str(d["_id"]),
                "name": d.get("Lead Name", ""),
                "phone": d.get("Phone Number", ""),
                "whatsapp": d.get("WhatsApp Number") or d.get("Phone Number", ""),
                "ownerType": d.get("Owner Type", ""),
                "properties": d.get("Properties", ""),
                "locations": d.get("Locations", ""),
                "city": d.get("City", ""),
                "status": d.get("Status") or "New",
                "note": d.get("Note", ""),
                "createdAt": format_ist(d.get("createdAt")) if isinstance(d.get("createdAt"), datetime) else "-",
                "importedBy": d.get("ImportedBy", ""),
                "callStatus": _c(ed.get("Call Status", "")),
                "interestLevel": _c(ed.get("Interest Level", "")),
                "nextCallDate": _c(ed.get("Next Call Date", "")),
                "nextFollowup": _c(ed.get("Next Follow-up Timeline", "")),
                "callerRemarks": _c(ed.get("Caller Remarks", "")),
                "callAttempts": ed.get("Call_attempt") if isinstance(ed.get("Call_attempt"), int) else 0,
                "lastCallBy": _c(ed.get("lastCallBy", "")),
                "lastCallAt": _c(ed.get("lastCallAtFormatted", "")),
            })

        stats = {}
        for r in owner_leads_collection.aggregate([{"$group": {"_id": "$Status", "count": {"$sum": 1}}}]):
            key = r["_id"] or "New"
            stats[key] = stats.get(key, 0) + r["count"]

        return jsonify({"success": True, "total": total, "page": page, "limit": limit,
                        "stats": stats, "statsTotal": sum(stats.values()), "data": items}), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/owner-leads/update", methods=["POST"])
def owner_leads_update():
    """Edit details and/or status. Every change is written to the lead's History."""
    denied = _owner_staff_only()
    if denied:
        return denied
    try:
        data = request.json or {}
        oid = _owner_oid(data.get("id"))
        if not oid:
            return jsonify({"success": False, "message": "Invalid lead id"}), 400

        incoming = data.get("set") or {}
        set_fields = {}
        for k in OWNER_EDITABLE:
            if k in incoming:
                v = incoming[k]
                set_fields[k] = "" if v is None else str(v).strip()

        if "Lead Name" in set_fields and not set_fields["Lead Name"]:
            return jsonify({"success": False, "message": "Owner name cannot be empty"}), 400
        if set_fields.get("WhatsApp Number"):
            wa = _owner_pick_phone(set_fields["WhatsApp Number"])
            if not wa:
                return jsonify({"success": False, "message": "Invalid WhatsApp number"}), 400
            set_fields["WhatsApp Number"] = normalize_phone_91(wa)
        if "Status" in set_fields and not set_fields["Status"]:
            set_fields["Status"] = "New"
        if not set_fields:
            return jsonify({"success": False, "message": "Nothing to update"}), 400

        doc = owner_leads_collection.find_one({"_id": oid})
        if not doc:
            return jsonify({"success": False, "message": "Lead not found"}), 404

        old_status = doc.get("Status") or "New"
        actions = []
        if "Status" in set_fields and set_fields["Status"] != old_status:
            actions.append(f"Status: {old_status} → {set_fields['Status']}")
        changed_keys = [k for k, v in set_fields.items()
                        if k != "Status" and str(doc.get(k) or "") != v]
        if changed_keys:
            actions.append("Details edited (" + ", ".join(changed_keys) + ")")

        if not actions:
            return jsonify({"success": True, "unchanged": True}), 200

        set_fields["updatedAt"] = datetime.utcnow()
        owner_leads_collection.update_one(
            {"_id": oid},
            {"$set": set_fields,
             "$push": {"History": {"$each": [_owner_hist("; ".join(actions), data.get("remark", ""))],
                                   "$slice": -100}}}
        )
        return jsonify({"success": True}), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/owner-leads/activity", methods=["POST"])
def owner_leads_activity():
    """Records a WhatsApp action on an owner lead in the Activity Tracker
    (counts as WhatsApp Engagement) + the lead's own History."""
    denied = _owner_staff_only()
    if denied:
        return denied
    try:
        data = request.json or {}
        oid = _owner_oid(data.get("id"))
        if not oid or data.get("type") != "whatsapp":
            return jsonify({"success": False, "message": "Invalid request"}), 400

        doc = owner_leads_collection.find_one({"_id": oid})
        if not doc:
            return jsonify({"success": False, "message": "Lead not found"}), 404

        log_activity(
            activity_type="WHATSAPP",
            source_platform="Owner Leads",
            caller_number=session.get("employee_number"),
            caller_name=session.get("employee_name"),
            customer_name=doc.get("Lead Name"),
            mobile=doc.get("WhatsApp Number") or doc.get("Phone Number"),
            lead_id=str(oid),
            status="sent",
            extra={"leadType": "owner"}
        )
        owner_leads_collection.update_one(
            {"_id": oid},
            {"$push": {"History": {"$each": [_owner_hist("WhatsApp message opened")], "$slice": -100}}}
        )
        return jsonify({"success": True}), 200
    except Exception as e:
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/owner-leads/<lead_id>/history", methods=["GET"])
def owner_leads_history(lead_id):
    denied = _owner_staff_only()
    if denied:
        return denied
    oid = _owner_oid(lead_id)
    if not oid:
        return jsonify({"success": False, "message": "Invalid id"}), 400
    doc = owner_leads_collection.find_one({"_id": oid}, {"History": 1})
    if not doc:
        return jsonify({"success": False, "message": "Not found"}), 404
    items = []
    for h in reversed(doc.get("History") or []):
        at = h.get("at")
        items.append({
            "atIso": at.isoformat() if isinstance(at, datetime) else "",
            "atText": format_ist(at) if isinstance(at, datetime) else "-",
            "action": h.get("action", ""), "by": h.get("by", ""), "remark": h.get("remark", "")
        })
    return jsonify({"success": True, "items": items}), 200


@app.route("/api/owner-leads/<lead_id>", methods=["DELETE"])
def owner_leads_delete(lead_id):
    if session.get("role") != "admin":
        return jsonify({"success": False, "message": "Admin only"}), 403
    oid = _owner_oid(lead_id)
    if not oid:
        return jsonify({"success": False, "message": "Invalid id"}), 400
    res = owner_leads_collection.delete_one({"_id": oid})
    if res.deleted_count == 0:
        return jsonify({"success": False, "message": "Lead not found"}), 404
    return jsonify({"success": True}), 200


# =====================================================================
# OWNER LEADS — IMPORT FROM GOOGLE SHEET (published-to-web CSV)
# Everything runs on the SERVER in a background thread, so it keeps
# going even if the browser tab is slow / closed. Optional auto-sync.
# Reuses: _owner_pick_phone, _owner_cell, _owner_auto_guess, _owner_hist
# helpers, OWNER_TARGET_FIELDS, OWNER_OPTIONAL_TEXT_KEYS above.
# =====================================================================
OWNER_SHEET_CFG_ID = "owner_sheet"          # saved config lives in `settings`
OWNER_SHEET_LOCK_ID = "owner_sheet_sync"    # one sync at a time (all workers)
OWNER_SHEET_LOCK_TTL = 600                  # seconds, renewed while running

owner_sheet_jobs_collection = db["ownerSheetJobs"]
try:
    owner_sheet_jobs_collection.create_index("createdAt")
except Exception as _osj_err:
    print(f"[startup] ownerSheetJobs index warning: {_osj_err}")


def _owner_sheet_csv_url(raw):
    """Turns whatever the user pasted into a direct CSV URL. Google Sheets only."""
    u = (raw or "").strip()
    if not u:
        raise ValueError("Paste the Google Sheet link first")
    if not re.match(r"^https://docs\.google\.com/spreadsheets/", u):
        raise ValueError("Only Google Sheets links (https://docs.google.com/spreadsheets/...) are allowed")

    # Published-to-web link: .../d/e/<id>/pubhtml  or  .../pub?output=csv
    if re.search(r"/d/e/[^/]+/pub", u):
        u = u.replace("/pubhtml", "/pub")
        if re.search(r"output=\w+", u):
            u = re.sub(r"output=\w+", "output=csv", u)
        else:
            u += ("&" if "?" in u else "?") + "output=csv"
        return u

    # Normal sheet link (works only if the sheet is shared/published publicly)
    m = re.search(r"/spreadsheets/d/([A-Za-z0-9_-]+)", u)
    if m:
        out = f"https://docs.google.com/spreadsheets/d/{m.group(1)}/export?format=csv"
        g = re.search(r"[#&?]gid=(\d+)", u)
        if g:
            out += f"&gid={g.group(1)}"
        return out

    raise ValueError("Could not understand this Google Sheet link")


def _owner_sheet_fetch_df(csv_url):
    """Downloads + parses the published CSV. Raises ValueError with a friendly message."""
    resp = requests.get(csv_url, timeout=60, headers={"User-Agent": "NishaHomesCRM/1.0"})
    if resp.status_code in (401, 403, 404):
        raise ValueError("Google denied access — publish the sheet to the web as CSV (File → Share → Publish to web)")
    resp.raise_for_status()

    text = resp.content.decode("utf-8-sig", errors="replace")
    ctype = (resp.headers.get("Content-Type") or "").lower()
    if "text/html" in ctype or text.lstrip()[:15].lower().startswith(("<!doctype", "<html")):
        raise ValueError("This link returned a web page, not CSV — use Publish to web → choose the tab → format CSV")

    try:
        df = pd.read_csv(io.StringIO(text), dtype=str, keep_default_na=False)
    except pd.errors.EmptyDataError:
        raise ValueError("The sheet is empty")

    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how="all")
    df = df[df.apply(lambda r: any(str(v).strip() for v in r), axis=1)]
    if df.empty or len(df.columns) == 0:
        raise ValueError("The sheet has no readable rows")
    return df


def _owner_sheet_clean_mapping(raw):
    valid = {f["key"] for f in OWNER_TARGET_FIELDS}
    return {k: str(v).strip() for k, v in (raw or {}).items()
            if k in valid and v and str(v).strip()}


# ---- single global lock (works across gunicorn workers) ----
def _owner_sheet_lock_acquire(owner):
    now = datetime.utcnow()
    exp = now + timedelta(seconds=OWNER_SHEET_LOCK_TTL)
    res = system_locks_collection.find_one_and_update(
        {"_id": OWNER_SHEET_LOCK_ID, "lockedUntil": {"$lt": now}},
        {"$set": {"lockedUntil": exp, "lockedBy": owner, "lockedAt": now}}
    )
    if res is not None:
        return True
    try:
        system_locks_collection.insert_one(
            {"_id": OWNER_SHEET_LOCK_ID, "lockedUntil": exp, "lockedBy": owner, "lockedAt": now})
        return True
    except Exception:
        return False


def _owner_sheet_lock_renew(owner):
    try:
        system_locks_collection.update_one(
            {"_id": OWNER_SHEET_LOCK_ID, "lockedBy": owner},
            {"$set": {"lockedUntil": datetime.utcnow() + timedelta(seconds=OWNER_SHEET_LOCK_TTL)}})
    except Exception as e:
        print(f"[owner-sheet] lock renew failed: {e}")


def _owner_sheet_lock_release(owner):
    try:
        system_locks_collection.update_one(
            {"_id": OWNER_SHEET_LOCK_ID, "lockedBy": owner},
            {"$set": {"lockedUntil": datetime.utcnow() - timedelta(seconds=1)}})
    except Exception as e:
        print(f"[owner-sheet] lock release failed: {e}")


def _owner_sheet_process_row(row, mapping, now, batch, by):
    """Returns (result, reason). result: inserted | updated | unchanged | skipped."""
    name = _owner_cell(row, mapping, "Lead Name")
    phone_cell = _owner_cell(row, mapping, "Phone Number")
    if not name and not phone_cell:
        return "skipped", ""                      # blank row, no noise
    raw_phone = _owner_pick_phone(phone_cell)
    if not name or not raw_phone:
        return "skipped", "owner name or valid phone number missing"
    if is_number_blocked(raw_phone):
        return "skipped", "number is blocked in CRM"

    p10 = phone_last10(raw_phone)
    phone91 = normalize_phone_91(raw_phone)
    wa_raw = _owner_pick_phone(_owner_cell(row, mapping, "WhatsApp Number"))
    wa91 = normalize_phone_91(wa_raw) if wa_raw else phone91

    extra = {}
    for k in OWNER_OPTIONAL_TEXT_KEYS:
        v = _owner_cell(row, mapping, k)
        if v:
            extra[k] = v

    existing = owner_leads_collection.find_one({"Phone10": p10})
    if existing:
        # refresh details only — never overwrite the team's Status or name
        upd = {k: v for k, v in extra.items() if k != "Status"}
        if wa_raw:
            upd["WhatsApp Number"] = wa91
        changed = [k for k, v in upd.items() if str(existing.get(k) or "") != str(v)]
        if not changed:
            return "unchanged", ""
        upd["updatedAt"] = now
        owner_leads_collection.update_one(
            {"_id": existing["_id"]},
            {"$set": upd,
             "$push": {"History": {"$each": [{
                 "at": now, "by": by,
                 "action": "Google Sheet sync - details updated (" + ", ".join(changed) + ")",
                 "remark": f"Batch {batch}"}], "$slice": -100}}}
        )
        return "updated", ""

    owner_leads_collection.insert_one({
        "Lead Name": name,
        "Phone Number": phone91,
        "Phone10": p10,
        "WhatsApp Number": wa91,
        "LeadType": "owner",
        "Owner Type": extra.get("Owner Type", ""),
        "Properties": extra.get("Properties", ""),
        "Locations": extra.get("Locations", ""),
        "City": extra.get("City", ""),
        "Status": extra.get("Status") or "New",
        "Note": extra.get("Note", ""),
        "Source": "Google Sheet",
        "ImportBatch": batch,
        "ImportedBy": by,
        "Created At": now.strftime("%Y-%m-%d %H:%M:%S"),
        "Date": now.strftime("%d-%m-%Y"),
        "createdAt": now,
        "updatedAt": now,
        "History": [{"at": now, "action": "Imported from Google Sheet", "by": by,
                     "remark": f"Batch {batch}"}],
    })
    return "inserted", ""


def _owner_sheet_run_job(job_id, csv_url, mapping, by, lock_owner):
    """Runs in a background thread. Fetches the sheet, upserts every row,
    writes live progress to ownerSheetJobs, always releases the lock."""
    def upd(**fields):
        fields["updatedAt"] = datetime.utcnow()
        owner_sheet_jobs_collection.update_one({"_id": job_id}, {"$set": fields})

    counts = {"inserted": 0, "updated": 0, "unchanged": 0, "skipped": 0}
    errors = []
    final_text = ""
    try:
        df = _owner_sheet_fetch_df(csv_url)

        missing = [c for c in set(mapping.values()) if c not in df.columns]
        if missing:
            raise ValueError("Mapped column(s) no longer exist in the sheet: " + ", ".join(missing))

        records = df.to_dict(orient="records")
        total = len(records)
        upd(total=total, processed=0)
        batch = secrets.token_hex(4)

        for i, row in enumerate(records):
            try:
                result, why = _owner_sheet_process_row(row, mapping, datetime.utcnow(), batch, by)
            except Exception as row_err:
                result, why = "skipped", str(row_err)
            counts[result] += 1
            if result == "skipped" and why and len(errors) < 25:
                errors.append(f"Row {i + 2}: {why}")

            if (i + 1) % 20 == 0:
                upd(processed=i + 1, errors=errors, **counts)
                _owner_sheet_lock_renew(lock_owner)

        upd(status="done", processed=total, errors=errors,
            finishedAt=datetime.utcnow(), **counts)
        final_text = (f"done: {counts['inserted']} new, {counts['updated']} updated, "
                      f"{counts['skipped']} skipped")
        print(f"[owner-sheet] job {job_id} {final_text}")

    except requests.RequestException as net_err:
        upd(status="failed", error=f"Could not reach Google Sheets: {net_err}"[:300],
            errors=errors, finishedAt=datetime.utcnow(), **counts)
        final_text = "failed: could not reach Google"
    except Exception as e:
        import traceback
        traceback.print_exc()
        upd(status="failed", error=str(e)[:300], errors=errors,
            finishedAt=datetime.utcnow(), **counts)
        final_text = f"failed: {str(e)[:120]}"
    finally:
        try:
            settings_collection.update_one(
                {"_id": OWNER_SHEET_CFG_ID},
                {"$set": {"lastSyncAt": datetime.utcnow(), "lastStatus": final_text,
                          "lastJobId": str(job_id)}}
            )
        except Exception as cfg_err:
            print(f"[owner-sheet] could not save last sync: {cfg_err}")
        _owner_sheet_lock_release(lock_owner)   # release AFTER lastSyncAt is saved


def _owner_sheet_launch(trigger, by, csv_url, mapping, background=True):
    """Takes the lock, creates the job doc, runs it. Returns (job_id, error)."""
    owner = f"{socket.gethostname()}-{os.getpid()}-{secrets.token_hex(4)}"
    if not _owner_sheet_lock_acquire(owner):
        return None, "A Google Sheet import is already running - please wait for it to finish"

    now = datetime.utcnow()
    job_id = owner_sheet_jobs_collection.insert_one({
        "status": "running", "trigger": trigger, "by": by, "csvUrl": csv_url,
        "total": 0, "processed": 0,
        "inserted": 0, "updated": 0, "unchanged": 0, "skipped": 0,
        "errors": [], "error": None,
        "createdAt": now, "updatedAt": now, "finishedAt": None
    }).inserted_id

    args = (job_id, csv_url, mapping, by, owner)
    if background:
        threading.Thread(target=_owner_sheet_run_job, args=args, daemon=True,
                         name="owner-sheet-import").start()
    else:
        _owner_sheet_run_job(*args)
    return job_id, None


def _owner_sheet_job_view(j):
    if not j:
        return None
    return {
        "id": str(j["_id"]), "status": j.get("status"), "trigger": j.get("trigger"),
        "by": j.get("by"), "total": j.get("total", 0), "processed": j.get("processed", 0),
        "inserted": j.get("inserted", 0), "updated": j.get("updated", 0),
        "unchanged": j.get("unchanged", 0), "skipped": j.get("skipped", 0),
        "errors": j.get("errors") or [], "error": j.get("error"),
        "startedAt": format_ist(j.get("createdAt")),
        "finishedAt": format_ist(j.get("finishedAt")) if j.get("finishedAt") else None,
    }


@app.route("/api/owner-leads/sheet/preview", methods=["POST"])
def owner_sheet_preview():
    """Step 1: fetch the sheet server-side, return headers + sample rows + suggested mapping."""
    denied = _owner_staff_only()
    if denied:
        return denied
    try:
        csv_url = _owner_sheet_csv_url((request.json or {}).get("url"))
        df = _owner_sheet_fetch_df(csv_url)
        headers = list(df.columns)

        mapping = _owner_auto_guess(headers)
        cfg = settings_collection.find_one({"_id": OWNER_SHEET_CFG_ID}) or {}
        if cfg.get("csvUrl") == csv_url:                       # same sheet -> reuse saved mapping
            for k, v in (cfg.get("mapping") or {}).items():
                if v in headers:
                    mapping[k] = v

        return jsonify({
            "success": True, "csvUrl": csv_url, "headers": headers,
            "previewRows": df.head(5).fillna("").astype(str).to_dict(orient="records"),
            "totalRows": int(len(df)),
            "targetFields": OWNER_TARGET_FIELDS, "autoMapping": mapping
        }), 200
    except ValueError as ve:
        return jsonify({"success": False, "message": str(ve)}), 400
    except requests.RequestException as net_err:
        return jsonify({"success": False, "message": f"Could not reach Google Sheets: {net_err}"}), 502
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/owner-leads/sheet/start", methods=["POST"])
def owner_sheet_start():
    """Step 2: save sheet + mapping, then start the background import. Returns immediately."""
    denied = _owner_staff_only()
    if denied:
        return denied
    try:
        data = request.json or {}
        raw_url = (data.get("url") or "").strip()
        csv_url = _owner_sheet_csv_url(raw_url)
        mapping = _owner_sheet_clean_mapping(data.get("mapping"))
        if not mapping.get("Lead Name") or not mapping.get("Phone Number"):
            return jsonify({"success": False, "message": "Owner Name and Phone Number must be mapped"}), 400

        try:
            interval = max(5, min(int(data.get("intervalMinutes") or 60), 1440))
        except (TypeError, ValueError):
            interval = 60

        by = session.get("employee_name") or "Unknown"
        job_id, err = _owner_sheet_launch("manual", by, csv_url, mapping)
        if err:
            return jsonify({"success": False, "message": err}), 409

        settings_collection.update_one(
            {"_id": OWNER_SHEET_CFG_ID},
            {"$set": {"url": raw_url, "csvUrl": csv_url, "mapping": mapping,
                      "autoSync": bool(data.get("autoSync", False)),
                      "intervalMinutes": interval,
                      "connectedBy": by, "connectedAt": datetime.utcnow()}},
            upsert=True
        )
        return jsonify({"success": True, "jobId": str(job_id)}), 200
    except ValueError as ve:
        return jsonify({"success": False, "message": str(ve)}), 400
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/owner-leads/sheet/sync-now", methods=["POST"])
def owner_sheet_sync_now():
    """Re-runs the import using the saved sheet + mapping."""
    denied = _owner_staff_only()
    if denied:
        return denied
    cfg = settings_collection.find_one({"_id": OWNER_SHEET_CFG_ID}) or {}
    if not cfg.get("csvUrl") or not cfg.get("mapping"):
        return jsonify({"success": False, "message": "No Google Sheet connected yet"}), 400
    job_id, err = _owner_sheet_launch(
        "manual", session.get("employee_name") or "Unknown", cfg["csvUrl"], cfg["mapping"])
    if err:
        return jsonify({"success": False, "message": err}), 409
    return jsonify({"success": True, "jobId": str(job_id)}), 200


@app.route("/api/owner-leads/sheet/config", methods=["POST"])
def owner_sheet_config():
    """Turn auto-sync on/off and change its interval."""
    denied = _owner_staff_only()
    if denied:
        return denied
    data = request.json or {}
    try:
        interval = max(5, min(int(data.get("intervalMinutes") or 60), 1440))
    except (TypeError, ValueError):
        interval = 60
    res = settings_collection.update_one(
        {"_id": OWNER_SHEET_CFG_ID},
        {"$set": {"autoSync": bool(data.get("autoSync", False)), "intervalMinutes": interval}}
    )
    if res.matched_count == 0:
        return jsonify({"success": False, "message": "No Google Sheet connected yet"}), 404
    return jsonify({"success": True}), 200


@app.route("/api/owner-leads/sheet/disconnect", methods=["POST"])
def owner_sheet_disconnect():
    denied = _owner_staff_only()
    if denied:
        return denied
    settings_collection.delete_one({"_id": OWNER_SHEET_CFG_ID})
    return jsonify({"success": True}), 200


@app.route("/api/owner-leads/sheet/status", methods=["GET"])
def owner_sheet_status():
    """Saved config + live progress of the latest (or a given) import job."""
    denied = _owner_staff_only()
    if denied:
        return denied
    try:
        # a job whose thread died (server restart) must not look "running" forever
        owner_sheet_jobs_collection.update_many(
            {"status": "running", "updatedAt": {"$lt": datetime.utcnow() - timedelta(minutes=10)}},
            {"$set": {"status": "failed", "error": "Interrupted (server restarted)",
                      "finishedAt": datetime.utcnow()}}
        )

        job = None
        job_id = request.args.get("jobId")
        if job_id:
            try:
                job = owner_sheet_jobs_collection.find_one({"_id": ObjectId(job_id)})
            except Exception:
                job = None
        else:
            job = owner_sheet_jobs_collection.find_one(sort=[("createdAt", -1)])

        cfg = settings_collection.find_one({"_id": OWNER_SHEET_CFG_ID})
        config = None
        if cfg and cfg.get("csvUrl"):
            last = cfg.get("lastSyncAt")
            config = {
                "url": cfg.get("url") or cfg.get("csvUrl"),
                "mapping": cfg.get("mapping") or {},
                "autoSync": bool(cfg.get("autoSync")),
                "intervalMinutes": cfg.get("intervalMinutes", 60),
                "lastSyncAt": format_ist(last) if isinstance(last, datetime) else None,
                "lastStatus": cfg.get("lastStatus") or "",
                "connectedBy": cfg.get("connectedBy") or "",
            }

        return jsonify({"success": True, "hasConfig": bool(config), "config": config,
                        "job": _owner_sheet_job_view(job)}), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


# ---------------------------------------------------------------------
# AUTO-SYNC SCHEDULER (only runs if "Auto-sync" is switched on in the UI)
# ---------------------------------------------------------------------
def owner_sheet_scheduler_loop():
    print("[owner-sheet] auto-sync scheduler started")
    time.sleep(45)
    while True:
        try:
            cfg = settings_collection.find_one({"_id": OWNER_SHEET_CFG_ID}) or {}
            if cfg.get("csvUrl") and cfg.get("mapping") and cfg.get("autoSync"):
                interval = max(5, int(cfg.get("intervalMinutes") or 60))
                last = cfg.get("lastSyncAt")
                due = (not isinstance(last, datetime)
                       or (datetime.utcnow() - last) >= timedelta(minutes=interval))
                if due:
                    # runs inline in this thread; the DB lock stops other workers duplicating it
                    _owner_sheet_launch("auto", "Auto-sync", cfg["csvUrl"], cfg["mapping"], background=False)
        except Exception:
            import traceback
            traceback.print_exc()
        time.sleep(60)


_owner_sheet_thread_started = False


def start_owner_sheet_scheduler():
    global _owner_sheet_thread_started
    if _owner_sheet_thread_started:
        return
    if os.environ.get("WERKZEUG_RUN_MAIN") == "true" or not app.debug:
        threading.Thread(target=owner_sheet_scheduler_loop, daemon=True,
                         name="owner-sheet-scheduler").start()
        _owner_sheet_thread_started = True


start_owner_sheet_scheduler()

# =====================================================================
# SITE VISITS  (mark visit on any lead -> dashboard schedule -> WhatsApp reminders)
# =====================================================================
site_visits_collection = db["siteVisits"]
try:
    site_visits_collection.create_index([("callerNumber", 1), ("visitAt", 1)])
    site_visits_collection.create_index([("status", 1), ("visitAt", 1)])
    site_visits_collection.create_index("leadId")
except Exception as _sv_idx_err:
    print(f"[startup] siteVisits index warning: {_sv_idx_err}")

SV_START_MIN = 9 * 60          # 9:00 AM
SV_END_MIN = 20 * 60           # 8:00 PM (last allowed slot)
SV_REMINDER_MAX_TRIES = 10
_SV_OFF = timedelta(hours=5, minutes=30)   # IST offset

# key, send-when-this-long-before, grace window, wording, who gets it
SV_REMINDER_STEPS = [
    ("rem_1d",  timedelta(days=1),     timedelta(hours=6),    "tomorrow",             "lead"),
    ("rem_1h",  timedelta(hours=1),    timedelta(minutes=20), "in about 1 hour",      "lead"),
    ("rem_10m", timedelta(minutes=10), timedelta(minutes=8),  "in about 10 minutes",  "lead"),
    ("rem_emp", timedelta(minutes=15), timedelta(minutes=10), None,                   "employee"),
]


def _sv_day_starts_utc():
    """(start of today IST, start of tomorrow IST, start of day-after) as naive UTC."""
    ist_now = get_ist_now()
    today0 = ist_now.replace(hour=0, minute=0, second=0, microsecond=0) - _SV_OFF
    return today0, today0 + timedelta(days=1), today0 + timedelta(days=2)


def _sv_fmt_parts(dt_utc):
    ist = dt_utc + _SV_OFF
    return (ist.strftime("%a, %d %b %Y"), ist.strftime("%I:%M %p").lstrip("0"),
            ist.strftime("%Y-%m-%d"), ist.strftime("%H:%M"))


def _sv_view(v, now):
    date_text, time_text, date_iso, time_iso = _sv_fmt_parts(v["visitAt"])
    done_at = v.get("doneAt")
    return {
        "id": str(v["_id"]),
        "leadId": v.get("leadId"),
        "collection": v.get("collection"),
        "name": v.get("leadName") or "Unknown",
        "phone": v.get("phone") or "",
        "leadType": v.get("leadType") or "",
        "property": v.get("propertyName") or "",
        "notes": v.get("notes") or "",
        "status": v.get("status"),
        "dateText": date_text, "timeText": time_text,
        "dateIso": date_iso, "timeIso": time_iso,
        "callerName": v.get("callerName") or "",
        "callerNumber": v.get("callerNumber"),
        "isOverdue": v.get("status") == "scheduled" and v["visitAt"] < now,
        "reminders": [k for k in ("rem_1d", "rem_1h", "rem_10m")
                      if v.get(k) and not v.get(k + "_skipped")],
        "doneAt": format_ist(done_at) if isinstance(done_at, datetime) else None,
    }


@app.route("/api/site-visits/mark", methods=["POST"])
def site_visit_mark():
    """Schedule (or reschedule) a site visit for ANY lead."""
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    try:
        data = request.json or {}
        coll = str(data.get("collection") or "").strip()
        if coll not in LEAD_COLLECTIONS_ALL:
            return jsonify({"success": False, "message": "Invalid collection"}), 400
        try:
            oid = ObjectId(str(data.get("leadId") or "").strip())
        except Exception:
            return jsonify({"success": False, "message": "Invalid lead id"}), 400

        date_s = str(data.get("date") or "").strip()
        time_s = str(data.get("time") or "").strip()
        try:
            visit_utc = datetime.strptime(f"{date_s} {time_s}", "%Y-%m-%d %H:%M") - _SV_OFF
            h, m = [int(x) for x in time_s.split(":")]
        except ValueError:
            return jsonify({"success": False, "message": "Invalid date or time"}), 400

        if not (SV_START_MIN <= h * 60 + m <= SV_END_MIN):
            return jsonify({"success": False, "message": "Visit time must be between 9:00 AM and 8:00 PM"}), 400

        now = datetime.utcnow()
        if visit_utc <= now:
            return jsonify({"success": False, "message": "Please pick a future date and time"}), 400

        lead = db[coll].find_one({"_id": oid})
        if not lead:
            return jsonify({"success": False, "message": "Lead not found"}), 404
        if not phone_last10(lead.get("Phone Number")):
            return jsonify({"success": False, "message": "This lead has no valid phone number"}), 400

        phone91 = normalize_phone_91(lead.get("Phone Number"))
        name = lead.get("Lead Name") or lead.get("Name") or "Customer"

        fields = {
            "visitAt": visit_utc,
            "propertyName": str(data.get("propertyName") or "").strip(),
            "notes": str(data.get("notes") or "").strip(),
            "updatedAt": now,
        }

        existing = site_visits_collection.find_one({"leadId": str(oid), "status": "scheduled"})
        if existing:
            reset = {}
            for k in ("rem_1d", "rem_1h", "rem_10m", "rem_emp"):
                for suffix in ("", "_tries", "_skipped", "_error"):
                    reset[k + suffix] = ""
            site_visits_collection.update_one({"_id": existing["_id"]}, {"$set": fields, "$unset": reset})
            rescheduled = True
        else:
            site_visits_collection.insert_one({
                **fields,
                "leadId": str(oid), "collection": coll,
                "leadName": name, "phone": phone91,
                "leadType": _normalize_lead_type_field(lead.get("LeadType")),
                "callerNumber": session.get("employee_number"),
                "callerName": session.get("employee_name"),
                "status": "scheduled", "createdAt": now,
            })
            rescheduled = False

        try:
            db[coll].update_one({"_id": oid}, {"$set": {"SiteVisitStatus": "scheduled", "SiteVisitAt": visit_utc}})
            db["endData"].update_one(
                {"Number": phone91},
                {"$set": {"Call Status": "Site Visit Scheduled", "LeadId": str(oid), "lastUpdatedAt": now},
                 "$setOnInsert": {"Number": phone91}},
                upsert=True
            )
        except Exception as side_err:
            print(f"[site-visit] side-effect update failed: {side_err}")

        invalidate_cache("followup_stats")
        _vd, _vt, _, _ = _sv_fmt_parts(visit_utc)
        track_user_action("SITE_VISIT_SCHEDULE", "Site Visit",
                          detail=f"{'Rescheduled' if rescheduled else 'Scheduled'} for {_vd}, {_vt}",
                          customer_name=name, mobile=phone91, lead_id=str(oid),
                          property_name=fields["propertyName"],
                          status="rescheduled" if rescheduled else "scheduled")
        return jsonify({"success": True, "rescheduled": rescheduled}), 200

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


def _sv_get_for_action(visit_id):
    """Returns (visit, None) or (None, error_response)."""
    if session.get("role") not in ("admin", "emp"):
        return None, (jsonify({"success": False, "message": "Staff only"}), 403)
    try:
        oid = ObjectId(visit_id)
    except Exception:
        return None, (jsonify({"success": False, "message": "Invalid id"}), 400)
    v = site_visits_collection.find_one({"_id": oid})
    if not v:
        return None, (jsonify({"success": False, "message": "Site visit not found"}), 404)
    if session.get("role") != "admin" and v.get("callerNumber") != session.get("employee_number"):
        return None, (jsonify({"success": False, "message": "Only the owner of this visit (or an admin) can change it"}), 403)
    if v.get("status") != "scheduled":
        return None, (jsonify({"success": False, "message": f"This visit is already {v.get('status')}"}), 409)
    return v, None


@app.route("/api/site-visits/done/<visit_id>", methods=["POST"])
def site_visit_done(visit_id):
    v, err = _sv_get_for_action(visit_id)
    if err:
        return err
    try:
        now = datetime.utcnow()
        res = site_visits_collection.update_one(
            {"_id": v["_id"], "status": "scheduled"},
            {"$set": {"status": "done", "doneAt": now, "doneBy": session.get("employee_name"), "updatedAt": now}}
        )
        if res.modified_count == 0:
            return jsonify({"success": False, "message": "Already closed"}), 409

        try:
            db[v["collection"]].update_one(
                {"_id": ObjectId(v["leadId"])},
                {"$set": {"SiteVisitStatus": "done", "SiteVisitDoneAt": now}}
            )
            # lead status -> Done (this is what the dashboard 'Done' count reads)
            db["endData"].update_one(
                {"Number": v.get("phone")},
                {"$set": {"Status": "Done", "Call Status": "Site Visit Completed",
                          "LeadId": v["leadId"], "lastUpdatedAt": now},
                 "$setOnInsert": {"Number": v.get("phone")}},
                upsert=True
            )
        except Exception as side_err:
            print(f"[site-visit] done side-effect failed: {side_err}")

        # counts in weekly site-visit stats + Activity Tracker + 3PM/10PM reports
        log_activity(
            activity_type="SITE_VISIT", source_platform="Site Visit",
            caller_number=v.get("callerNumber"), caller_name=v.get("callerName"),
            customer_name=v.get("leadName"), mobile=v.get("phone"),
            lead_id=v.get("leadId"), property_name=v.get("propertyName", ""),
            start_time=now, status="completed",
            extra={"notes": v.get("notes", ""), "siteVisitId": str(v["_id"])}
        )
        invalidate_cache("followup_stats")
        return jsonify({"success": True}), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/site-visits/cancel/<visit_id>", methods=["POST"])
def site_visit_cancel(visit_id):
    v, err = _sv_get_for_action(visit_id)
    if err:
        return err
    now = datetime.utcnow()
    site_visits_collection.update_one(
        {"_id": v["_id"], "status": "scheduled"},
        {"$set": {"status": "cancelled", "cancelledAt": now, "updatedAt": now}}
    )
    try:
        db[v["collection"]].update_one({"_id": ObjectId(v["leadId"])}, {"$set": {"SiteVisitStatus": "cancelled"}})
    except Exception as e:
        print(f"[site-visit] cancel side-effect failed: {e}")
    return jsonify({"success": True}), 200


@app.route("/api/site-visits", methods=["GET"])
def site_visits_list():
    """Visits of ONE person. No ?number= -> the logged-in user's own visits."""
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    try:
        my_num = session.get("employee_number")
        raw = request.args.get("number")
        if raw:
            try:
                num = int(str(raw).strip())
            except ValueError:
                return jsonify({"success": False, "message": "Invalid employee number"}), 400
        else:
            num = my_num

        member = db["teamAssign"].find_one({"Employee number": num}, {"Employee name": 1})
        name = (member or {}).get("Employee name") or "Unknown"

        f = request.args.get("filter", "today")
        now = datetime.utcnow()
        today_s, tom_s, after_s = _sv_day_starts_utc()
        base = {"callerNumber": num}
        queries = {
            "today":    {**base, "status": "scheduled", "visitAt": {"$gte": today_s, "$lt": tom_s}},
            "tomorrow": {**base, "status": "scheduled", "visitAt": {"$gte": tom_s, "$lt": after_s}},
            "upcoming": {**base, "status": "scheduled", "visitAt": {"$gte": after_s}},
            "overdue":  {**base, "status": "scheduled", "visitAt": {"$lt": now}},
            "done":     {**base, "status": "done"},
        }
        if f not in queries:
            f = "today"

        sort = [("doneAt", -1)] if f == "done" else [("visitAt", 1)]
        docs = list(site_visits_collection.find(queries[f]).sort(sort).limit(300))
        counts = {k: site_visits_collection.count_documents(q) for k, q in queries.items()}

        return jsonify({
            "success": True, "filter": f, "counts": counts,
            "viewing": {"number": num, "name": name, "isMine": num == my_num},
            "data": [_sv_view(d, now) for d in docs]
        }), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/site-visits/summary", methods=["GET"])
def site_visits_summary():
    """Per-team-member counts for the dashboard widget."""
    if session.get("role") not in ("admin", "emp"):
        return jsonify({"success": False, "message": "Staff only"}), 403
    try:
        now = datetime.utcnow()
        today_s, tom_s, after_s = _sv_day_starts_utc()

        def bucket(cond):
            return {"$sum": {"$cond": [cond, 1, 0]}}

        rows = {}
        for r in site_visits_collection.aggregate([
            {"$match": {"status": "scheduled"}},
            {"$group": {
                "_id": "$callerNumber",
                "today": bucket({"$and": [{"$gte": ["$visitAt", today_s]}, {"$lt": ["$visitAt", tom_s]}]}),
                "tomorrow": bucket({"$and": [{"$gte": ["$visitAt", tom_s]}, {"$lt": ["$visitAt", after_s]}]}),
                "upcoming": bucket({"$gte": ["$visitAt", after_s]}),
                "overdue": bucket({"$lt": ["$visitAt", now]}),
            }}
        ]):
            rows[r["_id"]] = r

        members = db["teamAssign"].find(
            {"roll": {"$in": ["admin", "emp"]}, "Active": {"$ne": False}},
            {"Employee name": 1, "Employee number": 1}
        )
        data = []
        for m in members:
            n = m.get("Employee number")
            if n is None:
                continue
            r = rows.get(n, {})
            data.append({
                "name": m.get("Employee name", "Unknown"), "number": n,
                "today": r.get("today", 0), "tomorrow": r.get("tomorrow", 0),
                "upcoming": r.get("upcoming", 0), "overdue": r.get("overdue", 0),
            })
        return jsonify({"success": True, "myNumber": session.get("employee_number"), "data": data}), 200
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "message": str(e)}), 500


# ---------------------------------------------------------------------
# REMINDERS  (Wirebase, Super Admin's instance)
# lead: 1 day / 1 hour / 10 minutes before   |   employee: 15 minutes before
# ---------------------------------------------------------------------
def _sv_lead_message(v, when_text):
    date_text, time_text, _, _ = _sv_fmt_parts(v["visitAt"])
    lines = [
        f"Hello {v.get('leadName') or 'there'} 🙏",
        "",
        f"This is a gentle reminder from Nisha Homes — your site visit is scheduled {when_text}.",
        "",
        f"📅 {date_text}",
        f"⏰ {time_text}",
    ]
    if v.get("propertyName"):
        lines.append(f"🏡 {v['propertyName']}")
    adv = v.get("callerName") or ""
    adv_num = normalize_phone_91(v.get("callerNumber")) if v.get("callerNumber") else ""
    if adv:
        lines += ["", f"Your advisor {adv}{(' (+' + adv_num + ')') if adv_num else ''} will be glad to assist you."]
    lines += [
        "If you need to reschedule, just reply here and we'll arrange it. 😊",
        "",
        "We look forward to meeting you!",
        "",
        "— Nisha Homes",
        "📞 7303515710",
        "🌐 www.nishahomes.com",
    ]
    return "\n".join(lines)


def _sv_employee_message(v):
    date_text, time_text, _, _ = _sv_fmt_parts(v["visitAt"])
    lines = ["⏰ Site visit in 15 minutes!", "",
             f"Lead: {v.get('leadName') or 'Unknown'}",
             f"Phone: +{v.get('phone')}",
             f"When: {date_text}, {time_text}"]
    if v.get("propertyName"):
        lines.append(f"Property: {v['propertyName']}")
    if v.get("notes"):
        lines.append(f"Notes: {v['notes']}")
    lines += ["", "— NishaHomes CRM"]
    return "\n".join(lines)


def process_site_visit_reminders():
    now = datetime.utcnow()
    visits = list(site_visits_collection.find({
        "status": "scheduled",
        "visitAt": {"$gt": now, "$lte": now + timedelta(days=1, minutes=1)}
    }))

    for v in visits:
        for key, delta, grace, when_text, audience in SV_REMINDER_STEPS:
            due = v["visitAt"] - delta
            if not (due <= now < due + grace):
                continue
            if v.get(key) or v.get(key + "_tries", 0) >= SV_REMINDER_MAX_TRIES:
                continue

            # atomic claim -> only ONE worker/thread ever sends this reminder
            claim = site_visits_collection.update_one(
                {"_id": v["_id"], key: {"$exists": False}}, {"$set": {key: now}}
            )
            if claim.modified_count != 1:
                continue

            if audience == "lead":
                to, text = v.get("phone"), _sv_lead_message(v, when_text)
            else:
                to = normalize_phone_91(v.get("callerNumber")) if v.get("callerNumber") else ""
                text = _sv_employee_message(v)

            if not to or is_number_blocked(to):
                site_visits_collection.update_one({"_id": v["_id"]}, {"$set": {key + "_skipped": True}})
                continue

            ok, err, _ = wb_send_via_super_admin(to, {"type": "text", "message": text})
            if ok:
                print(f"[site-visit] {key} sent to {to}")
            else:
                print(f"[site-visit] {key} FAILED for {to}: {err}")
                site_visits_collection.update_one(
                    {"_id": v["_id"]},
                    {"$unset": {key: ""}, "$inc": {key + "_tries": 1}, "$set": {key + "_error": str(err)[:200]}}
                )
            time.sleep(2)


def site_visit_reminder_loop():
    print("[site-visit] reminder loop started")
    time.sleep(30)
    while True:
        try:
            process_site_visit_reminders()
        except Exception:
            import traceback
            traceback.print_exc()
        time.sleep(60)


_site_visit_thread_started = False


def start_site_visit_reminders():
    global _site_visit_thread_started
    if _site_visit_thread_started:
        return
    if os.environ.get("WERKZEUG_RUN_MAIN") == "true" or not app.debug:
        threading.Thread(target=site_visit_reminder_loop, daemon=True, name="site-visit-reminders").start()
        _site_visit_thread_started = True
        print("[site-visit] reminder thread launched")


start_site_visit_reminders()

# ---------------------------------------------------------------------
# PERF: one-time DateObj backfill + keep lead-list caches warm, so users
# never wait for a cold cache.
# ---------------------------------------------------------------------
def _perf_warmup_loop():
    time.sleep(5)
    for c in LEAD_COLLECTIONS_ALL:
        try:
            print(f"[perf] DateObj backfill {c}: {backfill_date_obj(c)}")
        except Exception as e:
            print(f"[perf] backfill failed for {c}: {e}")
    while True:
        for c in LEAD_COLLECTIONS_ALL:
            try:
                _leads_json_bytes(c)
            except Exception as e:
                print(f"[perf] warm failed for {c}: {e}")
        for p in ("lifetime", "today", "this_month"):
            try:
                cached_swr(f"dash_overview:{p}", 45,
                           lambda p=p: _compute_dashboard_overview(p), max_stale_seconds=1800)
            except Exception as e:
                print(f"[perf] dashboard warm failed ({p}): {e}")
        try:
            cached_swr("dash_followups:today", 45,
                       lambda: _compute_dashboard_followups("today"), max_stale_seconds=1800)
        except Exception as e:
            print(f"[perf] followups warm failed: {e}")
        time.sleep(40)


if os.environ.get("WERKZEUG_RUN_MAIN") == "true" or not app.debug:
    threading.Thread(target=_perf_warmup_loop, daemon=True, name="perf-warmup").start()

import followup90
followup90.register(globals())   # 90-day follow-up engine (routes + scheduler)

import ytauto
ytauto.register(globals())

import watchdog_api
watchdog_api.register(globals())   # read-only Watchdog API