import os
import io
import json
import uuid
import tempfile
import gzip
import re
from datetime import datetime, timedelta
from email.utils import parsedate_to_datetime
from zoneinfo import ZoneInfo
from urllib.request import urlopen
from urllib.error import HTTPError, URLError
from urllib.request import Request as URLRequest
import base64
import hashlib
import secrets
import time
import threading
from urllib.parse import urlencode
import pandas as pd
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl import load_workbook
from google import genai
from pydantic import BaseModel
from fastapi import FastAPI, UploadFile, File, HTTPException, Request, Depends, Response, BackgroundTasks
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from supabase import create_client, Client
from fastapi.responses import RedirectResponse
from google_auth_oauthlib.flow import Flow
from google.oauth2.credentials import Credentials
from google.auth.transport.requests import Request as GoogleAuthRequest
from googleapiclient.discovery import build
from starlette.middleware.sessions import SessionMiddleware
from pywebpush import webpush, WebPushException


NIGERIA_TIMEZONE = ZoneInfo("Africa/Lagos")

def to_nigeria_time(value: datetime) -> datetime:
    """Convert an aware meeting datetime to Nigeria time (WAT)."""
    if value.tzinfo is None:
        raise ValueError("A timezone-aware datetime is required for conversion.")
    return value.astimezone(NIGERIA_TIMEZONE)


MEETING_TZ_ALIASES = {
    "EST": "America/New_York", "EDT": "America/New_York",
    "PST": "America/Los_Angeles", "PDT": "America/Los_Angeles",
    "MST": "America/Denver", "MDT": "America/Denver",
    "CST": "America/Chicago", "CDT": "America/Chicago",
    "GMT": "Europe/London", "BST": "Europe/London",
    "WET": "Europe/Lisbon", "WEST": "Europe/Lisbon",
    "CET": "Europe/Paris", "CEST": "Europe/Paris",
    "EET": "Europe/Athens", "EEST": "Europe/Athens",
    "WAT": "Africa/Lagos", "CAT": "Africa/Harare", "SAST": "Africa/Johannesburg",
    "GST": "Asia/Dubai", "JST": "Asia/Tokyo", "KST": "Asia/Seoul",
    "HKT": "Asia/Hong_Kong", "SGT": "Asia/Singapore",
    "AEST": "Australia/Sydney", "AEDT": "Australia/Sydney",
    "NZST": "Pacific/Auckland", "NZDT": "Pacific/Auckland",
    "IST": "Asia/Kolkata",
}


def resolve_meeting_timezone(value, source_text=""):
    """Resolve an IANA zone or common email timezone abbreviation.

    If the invitation omits a timezone entirely, use the user's Nigeria timezone
    and explicitly mark that assumption in the extracted meeting details.
    """
    raw = str(value or "").strip()
    if raw and raw.lower() not in {"not specified", "none", "null", "unknown", "n/a"}:
        try:
            return ZoneInfo(raw), raw, False
        except Exception:
            alias = MEETING_TZ_ALIASES.get(raw.upper())
            if alias:
                return ZoneInfo(alias), alias, False
    text_value = str(source_text or "")
    # Use only distinctive/common abbreviations; IST is intentionally handled
    # by the model's IANA output where possible because it is globally ambiguous.
    for alias in sorted((k for k in MEETING_TZ_ALIASES if k != "IST"), key=len, reverse=True):
        if re.search(r"(?<![A-Za-z])" + re.escape(alias) + r"(?![A-Za-z])", text_value, re.I):
            zone_name = MEETING_TZ_ALIASES[alias]
            return ZoneInfo(zone_name), zone_name, False
    return NIGERIA_TIMEZONE, "Africa/Lagos", True


def enrich_meeting_times(meeting, source_text=""):
    """Add estimated duration and original/WAT display fields to a meeting."""
    item = dict(meeting or {})
    zone, zone_name, timezone_assumed = resolve_meeting_timezone(item.get("timezone"), source_text)
    item["timezone"] = zone_name
    item["timezone_assumed"] = bool(item.get("timezone_assumed", timezone_assumed))
    item["end_time_estimated"] = bool(item.get("end_time_estimated", False))
    item["duration_minutes"] = int(item.get("duration_minutes") or 60)
    date_value = str(item.get("date") or "").strip()
    start_value = str(item.get("start_time") or "").strip()
    if date_value in ("", "Not specified") or start_value in ("", "Not specified"):
        item["original_time_display"] = "Date or start time needs review"
        item["nigeria_time_display"] = "Cannot convert until date and start time are known"
        return item
    try:
        day = datetime.strptime(date_value, "%Y-%m-%d").date()
        start_clock = datetime.strptime(start_value, "%H:%M").time()
        start_dt = datetime.combine(day, start_clock, tzinfo=zone)
        end_value = str(item.get("end_time") or "").strip()
        if end_value in ("", "Not specified", "None", "null"):
            end_dt = start_dt + timedelta(minutes=60)
            item["end_time"] = end_dt.strftime("%H:%M")
            item["end_date"] = end_dt.strftime("%Y-%m-%d")
            item["end_time_estimated"] = True
        else:
            end_clock = datetime.strptime(end_value, "%H:%M").time()
            end_dt = datetime.combine(day, end_clock, tzinfo=zone)
            if end_dt <= start_dt:
                end_dt += timedelta(days=1)
                item["end_date"] = end_dt.strftime("%Y-%m-%d")
        start_wat = to_nigeria_time(start_dt)
        end_wat = to_nigeria_time(end_dt)
        item["original_time_display"] = (
            f"{start_dt.strftime('%Y-%m-%d %I:%M %p')} – {end_dt.strftime('%I:%M %p')} "
            f"({zone_name})" + (" — end estimated" if item["end_time_estimated"] else "")
        )
        item["nigeria_time_display"] = (
            f"{start_wat.strftime('%Y-%m-%d %I:%M %p')} – {end_wat.strftime('%I:%M %p')} WAT"
            + (" — end estimated" if item["end_time_estimated"] else "")
        )
        item["nigeria_start_time"] = start_wat.strftime("%H:%M")
        item["nigeria_end_time"] = end_wat.strftime("%H:%M")
        item["nigeria_date"] = start_wat.strftime("%Y-%m-%d")
    except Exception as exc:
        item["time_conversion_error"] = str(exc)
        item["original_time_display"] = "Meeting time needs review"
        item["nigeria_time_display"] = "Could not convert meeting time"
    return item

app = FastAPI(
    title="Demekaa AI Data Analyst",
    description="AI-powered data analysis assistant",
    version="1.0.0",
    telemetry={
        "tracing": False,
        "metrics": False,
        "logs": False
    }
)
app.mount("/static", StaticFiles(directory="static"), name="static")

app.add_middleware(
    SessionMiddleware,
    secret_key=os.getenv("SESSION_SECRET")
)

def get_supabase() -> Client:
    url = os.getenv("SUPABASE_URL")
    key = os.getenv("SUPABASE_KEY")

    if not url or not key:
        raise HTTPException(
            status_code=500,
            detail="Supabase credentials are missing"
        )

    return create_client(url, key)


def get_current_user(request: Request):
    access_token = request.cookies.get("da_access_token")

    if not access_token:
        authorization = request.headers.get("Authorization", "")
        if authorization.startswith("Bearer "):
            access_token = authorization.split(" ", 1)[1].strip()

    if not access_token:
        raise HTTPException(
            status_code=401,
            detail="Please log in to continue."
        )

    try:
        supabase = get_supabase()
        response = supabase.auth.get_user(access_token)

        if not response.user:
            raise HTTPException(
                status_code=401,
                detail="Your login session is invalid. Please log in again."
            )

        return response.user

    except HTTPException:
        raise

    except Exception:
        raise HTTPException(
            status_code=401,
            detail="Your login session could not be verified. Please log in again."
        )

class PushSubscriptionRequest(BaseModel):
    subscription: dict


class PushUnsubscribeRequest(BaseModel):
    endpoint: str


def get_request_access_token(request: Request):
    token = request.cookies.get("da_access_token")
    if not token:
        authorization = request.headers.get("Authorization", "")
        if authorization.startswith("Bearer "):
            token = authorization.split(" ", 1)[1].strip()
    if not token:
        raise HTTPException(status_code=401, detail="Please log in to manage notifications.")
    return token


def get_user_push_client(request: Request):
    client = get_supabase()
    client.postgrest.auth(get_request_access_token(request))
    return client


@app.get("/push/public-key")
def get_push_public_key():
    public_key = os.getenv("VAPID_PUBLIC_KEY")
    if not public_key:
        raise HTTPException(status_code=503, detail="Push notifications are not configured yet.")
    return {"public_key": public_key}


@app.get("/push/status")
def get_push_subscription_status(current_user=Depends(get_current_user)):
    """Report whether the signed-in account has any saved push subscriptions."""
    try:
        admin = get_supabase_admin()
        result = (
            admin.table("push_subscriptions")
            .select("endpoint")
            .eq("user_id", current_user.id)
            .execute()
        )
        subscriptions = result.data or []
        return {
            "status": "subscribed" if subscriptions else "not_subscribed",
            "subscription_count": len(subscriptions),
        }
    except Exception as error:
        print(f"PUSH_STATUS_ERROR user_id={current_user.id} type={type(error).__name__} message={str(error)[:300]}")
        raise HTTPException(status_code=500, detail="Could not check notification registration. Please refresh and try again.")


@app.post("/push/subscribe")
def save_push_subscription(
    data: PushSubscriptionRequest,
    request: Request,
    current_user=Depends(get_current_user)
):
    endpoint = data.subscription.get("endpoint")
    if not endpoint:
        raise HTTPException(status_code=400, detail="A valid push subscription is required.")
    try:
        # The endpoint column is globally unique. A browser may reuse the same
        # endpoint after an account switch, so replace its owner atomically using
        # the server-side admin client rather than delete-then-insert under RLS.
        admin = get_supabase_admin()
        admin.table("push_subscriptions").upsert({
            "user_id": current_user.id,
            "endpoint": endpoint,
            "subscription": data.subscription
        }, on_conflict="endpoint").execute()
        return {"status": "subscribed", "message": "This device is registered for D-Assist notifications."}
    except HTTPException:
        raise
    except Exception as error:
        raise HTTPException(status_code=500, detail="Could not save this device's notification subscription: " + str(error))


@app.post("/push/unsubscribe")
def remove_push_subscription(
    data: PushUnsubscribeRequest,
    request: Request,
    current_user=Depends(get_current_user)
):
    try:
        client = get_user_push_client(request)
        client.table("push_subscriptions").delete().eq("user_id", current_user.id).eq("endpoint", data.endpoint).execute()
        return {"status": "unsubscribed"}
    except HTTPException:
        raise
    except Exception as error:
        raise HTTPException(status_code=500, detail="Could not remove this device's notification subscription: " + str(error))


def send_push_to_user(user_id: str, request: Request, title: str, body: str, url: str = "/app"):
    """Send a web push to the signed-in user's registered devices."""
    public_key = os.getenv("VAPID_PUBLIC_KEY")
    private_key = os.getenv("VAPID_PRIVATE_KEY")
    subject = os.getenv("VAPID_SUBJECT")
    if not public_key or not private_key or not subject:
        return
    try:
        admin = get_supabase_admin()
        result = admin.table("push_subscriptions").select("endpoint, subscription").eq("user_id", user_id).execute()
        for row in result.data or []:
            try:
                webpush(
                    subscription_info=row["subscription"],
                    data=json.dumps({"title": title, "body": body, "url": url}),
                    vapid_private_key=private_key,
                    vapid_claims={"sub": subject}
                )
            except WebPushException as error:
                # Expired device subscriptions can be removed by the user from notification settings.
                print("Push delivery failed:", str(error))
    except Exception as error:
        # A notification failure must never break Gmail meeting extraction.
        print("Push notification error:", str(error))

@app.get("/auth/google/login")
def google_app_login(request: Request):
    """Start Google sign-in through Supabase without changing Google service connections."""
    supabase_url = os.getenv("SUPABASE_URL", "").rstrip("/")
    publishable_key = os.getenv("SUPABASE_PUBLISHABLE_KEY", "").strip()
    if not supabase_url or not publishable_key or not os.getenv("SUPABASE_KEY"):
        raise HTTPException(
            status_code=500,
            detail="Supabase URL, publishable key, or server key is missing."
        )

    # PKCE binds the authorization callback to the browser that started sign-in.
    code_verifier = secrets.token_urlsafe(64)
    code_challenge = base64.urlsafe_b64encode(
        hashlib.sha256(code_verifier.encode("utf-8")).digest()
    ).rstrip(b"=").decode("ascii")

    request.session["app_google_code_verifier"] = code_verifier
    redirect_to = "https://demekaa-ai.onrender.com/auth/google/app-callback"
    params = urlencode({
        "provider": "google",
        "redirect_to": redirect_to,
        # Only the publishable key may be exposed in the browser authorization URL.
        "apikey": publishable_key,
        "code_challenge": code_challenge,
        "code_challenge_method": "s256"
    })
    return RedirectResponse(f"{supabase_url}/auth/v1/authorize?{params}", status_code=302)


@app.get("/auth/google/app-callback")
def google_app_callback(request: Request):
    """Exchange Supabase's PKCE code and establish the app's normal login cookies."""
    auth_code = request.query_params.get("code")
    oauth_error = request.query_params.get("error_description") or request.query_params.get("error")
    code_verifier = request.session.pop("app_google_code_verifier", None)

    if oauth_error:
        return HTMLResponse(
            "Google sign-in was not completed. Please return to the app and try again.",
            status_code=400
        )

    if not auth_code or not code_verifier:
        # The browser may already have a valid D-Assist session (for example,
        # when Google redirects back without the PKCE session cookie). In that
        # case, return the user to the app instead of showing a false login error.
        # Log only presence flags; never log OAuth codes, tokens, or cookie values.
        has_session_cookie = bool(request.cookies.get("session"))
        has_access_cookie = bool(request.cookies.get("da_access_token"))
        print(
            "App Google callback incomplete:",
            f"has_code={bool(auth_code)}",
            f"has_verifier={bool(code_verifier)}",
            f"has_session_cookie={has_session_cookie}",
            f"has_access_cookie={has_access_cookie}"
        )

        if has_access_cookie:
            try:
                get_current_user(request)
                return RedirectResponse("/app", status_code=303)
            except Exception as session_error:
                print(
                    "Existing D-Assist session was not valid during Google callback:",
                    type(session_error).__name__
                )

        return HTMLResponse(
            "Google sign-in could not be completed. Please return to the app and try again.",
            status_code=400
        )

    supabase_url = os.getenv("SUPABASE_URL", "").rstrip("/")
    supabase_key = os.getenv("SUPABASE_KEY")
    if not supabase_url or not supabase_key:
        raise HTTPException(status_code=500, detail="Supabase credentials are missing.")

    token_url = f"{supabase_url}/auth/v1/token?grant_type=pkce"
    payload = json.dumps({
        "auth_code": auth_code,
        "code_verifier": code_verifier
    }).encode("utf-8")
    token_request = URLRequest(
        token_url,
        data=payload,
        headers={
            "apikey": supabase_key,
            "Content-Type": "application/json",
            "Accept": "application/json"
        },
        method="POST"
    )

    try:
        with urlopen(token_request, timeout=30) as token_response:
            token_data = json.loads(token_response.read().decode("utf-8"))

        access_token = token_data.get("access_token")
        refresh_token = token_data.get("refresh_token")
        if not access_token or not refresh_token:
            raise ValueError("Supabase did not return a complete login session.")

        redirect_response = RedirectResponse("/app", status_code=303)
        redirect_response.set_cookie(
            key="da_access_token",
            value=access_token,
            httponly=True,
            secure=True,
            samesite="lax",
            max_age=int(token_data.get("expires_in") or 3600),
            path="/"
        )
        redirect_response.set_cookie(
            key="da_refresh_token",
            value=refresh_token,
            httponly=True,
            secure=True,
            samesite="lax",
            max_age=60 * 60 * 24 * 30,
            path="/"
        )
        return redirect_response

    except Exception as e:
        print("App Google sign-in error:", str(e))
        if hasattr(e, "read"):
            try:
                error_body = e.read().decode("utf-8", errors="replace")
                print("Supabase error response:", error_body[:2000])
            except Exception:
                pass
        return HTMLResponse(
            "Google sign-in failed. Please return to the app and try again.",
            status_code=401
        )


@app.get("/auth/me")
def check_current_user(current_user=Depends(get_current_user)):
    return {
        "authenticated": True,
        "user_id": current_user.id,
        "email": current_user.email
    }

class SignupRequest(BaseModel):
    email: str
    password: str


class LoginRequest(BaseModel):
    email: str
    password: str


class PasswordResetRequest(BaseModel):
    email: str


@app.post("/auth/signup")
def signup(data: SignupRequest, response: Response):
    try:
        supabase = get_supabase()

        result = supabase.auth.sign_up({
            "email": data.email,
            "password": data.password
        })

        if result.session:
            response.set_cookie(
                key="da_access_token",
                value=result.session.access_token,
                httponly=True,
                secure=True,
                samesite="lax",
                max_age=int(result.session.expires_in or 3600),
                path="/"
            )
            response.set_cookie(
                key="da_refresh_token",
                value=result.session.refresh_token,
                httponly=True,
                secure=True,
                samesite="lax",
                max_age=60 * 60 * 24 * 30,
                path="/"
            )

            return {"message": "Account created successfully."}

        return {
            "message": "Account created. Please check your email to confirm your account."
        }

    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))


@app.post("/auth/login")
def login(data: LoginRequest, response: Response):
    try:
        supabase = get_supabase()

        result = supabase.auth.sign_in_with_password({
            "email": data.email,
            "password": data.password
        })

        if not result.session:
            raise HTTPException(
                status_code=401,
                detail="Login failed. Please check your email and password."
            )

        response.set_cookie(
            key="da_access_token",
            value=result.session.access_token,
            httponly=True,
            secure=True,
            samesite="lax",
            max_age=int(result.session.expires_in or 3600),
            path="/"
        )
        response.set_cookie(
            key="da_refresh_token",
            value=result.session.refresh_token,
            httponly=True,
            secure=True,
            samesite="lax",
            max_age=60 * 60 * 24 * 30,
            path="/"
        )

        return {"message": "Login successful."}

    except HTTPException:
        raise

    except Exception:
        raise HTTPException(
            status_code=401,
            detail="Login failed. Check your details or confirm your email."
        )


@app.post("/auth/password-reset")
def password_reset(data: PasswordResetRequest):
    try:
        supabase = get_supabase()
        supabase.auth.reset_password_email(data.email)

        return {
            "message": "If an account exists for this email, a password-reset link will be sent."
        }

    except Exception:
        raise HTTPException(
            status_code=400,
            detail="Unable to send the password-reset email. Please try again."
        )

@app.post("/auth/logout")
def logout(response: Response):
    response.delete_cookie(
        key="da_access_token",
        path="/",
        secure=True,
        httponly=True,
        samesite="lax"
    )
    response.delete_cookie(
        key="da_refresh_token",
        path="/",
        secure=True,
        httponly=True,
        samesite="lax"
    )

    return {"message": "Logged out successfully."}


@app.post("/auth/refresh")
def refresh_session(request: Request, response: Response):
    refresh_token = request.cookies.get("da_refresh_token")

    if not refresh_token:
        raise HTTPException(
            status_code=401,
            detail="Your session has expired. Please log in again."
        )

    try:
        supabase = get_supabase()
        result = supabase.auth.refresh_session(refresh_token)

        if not result.session:
            raise HTTPException(
                status_code=401,
                detail="Your session has expired. Please log in again."
            )

        response.set_cookie(
            key="da_access_token",
            value=result.session.access_token,
            httponly=True,
            secure=True,
            samesite="lax",
            max_age=int(result.session.expires_in or 3600),
            path="/"
        )
        response.set_cookie(
            key="da_refresh_token",
            value=result.session.refresh_token,
            httponly=True,
            secure=True,
            samesite="lax",
            max_age=60 * 60 * 24 * 30,
            path="/"
        )

        return {"message": "Session refreshed successfully."}

    except HTTPException:
        raise
    except Exception:
        raise HTTPException(
            status_code=401,
            detail="Unable to refresh your session. Please log in again."
        )


def save_google_credentials(credentials, user_id):
    credentials_data = json.loads(credentials.to_json())

    supabase = get_supabase()

    supabase.table("google_oauth_tokens").upsert(
        {
            "user_id": user_id,
            "credentials": credentials_data
        },
        on_conflict="user_id"
    ).execute()


def get_google_credentials(user_id):
    supabase = get_supabase()

    result = (
        supabase.table("google_oauth_tokens")
        .select("credentials")
        .eq("user_id", user_id)
        .limit(1)
        .execute()
    )

    if not result.data:
        return None

    credentials = Credentials.from_authorized_user_info(
        result.data[0]["credentials"],
        scopes=[
            "https://www.googleapis.com/auth/meetings.space.readonly"
        ]
    )

    if credentials.expired:
        if not credentials.refresh_token:
            return None

        credentials.refresh(GoogleAuthRequest())
        save_google_credentials(credentials, user_id)

    return credentials



def save_gmail_credentials(credentials, user_id):
    credentials_data = json.loads(credentials.to_json())

    supabase = get_supabase()

    supabase.table("gmail_oauth_tokens").upsert(
        {
            "user_id": user_id,
            "credentials": credentials_data
        },
        on_conflict="user_id"
    ).execute()


def get_gmail_credentials(user_id):
    supabase = get_supabase()

    result = (
        supabase.table("gmail_oauth_tokens")
        .select("credentials")
        .eq("user_id", user_id)
        .limit(1)
        .execute()
    )

    if not result.data:
        return None

    credentials = Credentials.from_authorized_user_info(
        result.data[0]["credentials"],
        scopes=[
            "https://www.googleapis.com/auth/gmail.readonly"
        ]
    )

    if credentials.expired:
        if not credentials.refresh_token:
            return None

        credentials.refresh(GoogleAuthRequest())
        save_gmail_credentials(credentials, user_id)

    return credentials
    
def save_calendar_credentials(credentials, user_id):
    credentials_data = json.loads(credentials.to_json())
    admin = get_supabase_admin()
    admin.table("calendar_oauth_tokens").upsert(
        {"user_id": user_id, "credentials": credentials_data},
        on_conflict="user_id"
    ).execute()


def get_calendar_credentials(user_id):
    admin = get_supabase_admin()

    result = (
        admin.table("calendar_oauth_tokens")
        .select("credentials")
        .eq("user_id", user_id)
        .limit(1)
        .execute()
    )

    if not result.data:
        return None

    credentials = Credentials.from_authorized_user_info(
        result.data[0]["credentials"],
        scopes=[
            "https://www.googleapis.com/auth/calendar.events.owned"
        ]
    )

    if credentials.expired:
        if not credentials.refresh_token:
            return None

        try:
            credentials.refresh(GoogleAuthRequest())
        except Exception as exc:
            print(f"Google Calendar token refresh failed for user {user_id}: {exc}")
            return None
        save_calendar_credentials(credentials, user_id)

    return credentials
    
# Read AI refresh coordination is intentionally isolated from other integrations.
_READ_AI_REFRESH_LOCKS = {}
_READ_AI_REFRESH_LOCKS_GUARD = threading.Lock()


def _read_ai_refresh_lock(user_id):
    key = str(user_id)
    with _READ_AI_REFRESH_LOCKS_GUARD:
        lock = _READ_AI_REFRESH_LOCKS.get(key)
        if lock is None:
            lock = threading.Lock()
            _READ_AI_REFRESH_LOCKS[key] = lock
        return lock


def save_read_ai_credentials(credentials, user_id):
    saved_credentials = dict(credentials or {})
    # Some OAuth refresh responses omit refresh_token. Do not erase a still-valid
    # stored token in that case; keep the rotated token whenever one is returned.
    if not saved_credentials.get("refresh_token"):
        try:
            existing = get_read_ai_credentials(user_id)
            if existing.get("refresh_token"):
                saved_credentials["refresh_token"] = existing["refresh_token"]
        except HTTPException:
            pass

    expires_in = int(saved_credentials.get("expires_in", 600))
    saved_credentials["expires_at"] = time.time() + max(expires_in - 60, 30)

    supabase = get_supabase()
    supabase.table("read_ai_oauth_tokens").upsert({
        "user_id": user_id,
        "credentials": saved_credentials
    }, on_conflict="user_id").execute()


def exchange_read_ai_code(code, code_verifier):
    client_id = os.getenv("READ_AI_CLIENT_ID")
    client_secret = os.getenv("READ_AI_CLIENT_SECRET")

    if not client_id or not client_secret:
        raise HTTPException(
            status_code=500,
            detail="Read AI credentials are not configured."
        )

    auth_string = f"{client_id}:{client_secret}"
    encoded_auth = base64.b64encode(
        auth_string.encode("utf-8")
    ).decode("utf-8")

    data = urlencode({
        "grant_type": "authorization_code",
        "code": code,
        "redirect_uri": "https://api.read.ai/oauth/ui",
        "code_verifier": code_verifier
    }).encode("utf-8")

    request = URLRequest(
        "https://authn.read.ai/oauth2/token",
        data=data,
        headers={
            "Authorization": f"Basic {encoded_auth}",
            "Content-Type": "application/x-www-form-urlencoded"
        },
        method="POST"
    )

    try:
        with urlopen(request, timeout=30) as response:
            return json.loads(response.read().decode("utf-8"))
    except Exception:
        raise HTTPException(
            status_code=502,
            detail="Read AI token exchange failed. Please check the authorization details and try again."
        )


def get_read_ai_credentials(user_id):
    supabase = get_supabase()

    result = (
        supabase.table("read_ai_oauth_tokens")
        .select("credentials")
        .eq("user_id", user_id)
        .limit(1)
        .execute()
    )

    if not result.data or not result.data[0].get("credentials"):
        raise HTTPException(
            status_code=401,
            detail="Read AI is not connected. Please connect Read AI again."
        )

    return result.data[0]["credentials"]


def refresh_read_ai_credentials(credentials, user_id):
    # Serialize refreshes per user in this application process. After acquiring
    # the lock, reread Supabase: another request may already have rotated tokens.
    with _read_ai_refresh_lock(user_id):
        latest_credentials = get_read_ai_credentials(user_id)
        latest_expires_at = float(latest_credentials.get("expires_at", 0) or 0)
        supplied_refresh_token = (credentials or {}).get("refresh_token")
        latest_refresh_token = latest_credentials.get("refresh_token")

        if latest_expires_at > time.time() + 15 and latest_credentials.get("access_token"):
            return latest_credentials
        if latest_refresh_token and supplied_refresh_token and latest_refresh_token != supplied_refresh_token:
            # A concurrent request has rotated the refresh token; never reuse the old one.
            if latest_credentials.get("access_token"):
                return latest_credentials

        client_id = os.getenv("READ_AI_CLIENT_ID")
        client_secret = os.getenv("READ_AI_CLIENT_SECRET")
        refresh_token = latest_refresh_token or supplied_refresh_token

        if not client_id or not client_secret or not refresh_token:
            raise HTTPException(
                status_code=401,
                detail="Read AI needs to be reconnected. Please reconnect Read AI."
            )

        auth_string = f"{client_id}:{client_secret}"
        encoded_auth = base64.b64encode(
            auth_string.encode("utf-8")
        ).decode("utf-8")

        data = urlencode({
            "grant_type": "refresh_token",
            "refresh_token": refresh_token
        }).encode("utf-8")

        request = URLRequest(
            "https://authn.read.ai/oauth2/token",
            data=data,
            headers={
                "Authorization": f"Basic {encoded_auth}",
                "Content-Type": "application/x-www-form-urlencoded"
            },
            method="POST"
        )

        try:
            with urlopen(request, timeout=30) as response:
                new_credentials = json.loads(response.read().decode("utf-8"))

            if not new_credentials.get("access_token"):
                raise HTTPException(
                    status_code=502,
                    detail="Read AI did not return a new access token."
                )

            if not new_credentials.get("refresh_token"):
                new_credentials["refresh_token"] = refresh_token
            save_read_ai_credentials(new_credentials, user_id)
            return new_credentials

        except HTTPException:
            raise
        except HTTPError as exc:
            try:
                error_body = exc.read().decode("utf-8", errors="replace")[:800]
            except Exception:
                error_body = "<response body unavailable>"
            print(f"READ_AI_TOKEN_REFRESH_HTTP_ERROR status={exc.code} body={error_body}")
            if "invalid_grant" in error_body.lower():
                raise HTTPException(
                    status_code=401,
                    detail="Read AI authorization has expired or been revoked. Please reconnect Read AI."
                )
            raise HTTPException(
                status_code=502,
                detail="Read AI token refresh failed. Check Render logs for READ_AI_TOKEN_REFRESH_HTTP_ERROR."
            )
        except URLError as exc:
            print(f"READ_AI_TOKEN_REFRESH_URL_ERROR reason={exc.reason}")
            raise HTTPException(
                status_code=502,
                detail="Could not reach Read AI token service. Check Render logs."
            )
        except Exception as exc:
            print(f"READ_AI_TOKEN_REFRESH_ERROR type={type(exc).__name__} message={str(exc)[:500]}")
            raise HTTPException(
                status_code=502,
                detail="Could not refresh Read AI connection. Check Render logs."
            )


def get_read_ai_access_token(user_id):
    credentials = get_read_ai_credentials(user_id)

    expires_at = float(credentials.get("expires_at", 0))

    if time.time() >= expires_at:
        credentials = refresh_read_ai_credentials(credentials, user_id)

    access_token = credentials.get("access_token")

    if not access_token:
        raise HTTPException(
            status_code=401,
            detail="Read AI access token is missing. Please reconnect Read AI."
        )

    return access_token


def read_ai_api_request(path, user_id, params=None):
    access_token = get_read_ai_access_token(user_id)

    query_string = urlencode(params or {}, doseq=True)
    url = f"https://api.read.ai{path}"

    if query_string:
        url += f"?{query_string}"

    request = URLRequest(
        url,
        headers={
            "Authorization": f"Bearer {access_token}",
            "Accept": "application/json"
        },
        method="GET"
    )

    try:
        with urlopen(request, timeout=30) as response:
            response_text = response.read().decode("utf-8", errors="replace")
            return json.loads(response_text)

    except HTTPError as exc:
        try:
            error_body = exc.read().decode("utf-8", errors="replace")[:800]
        except Exception:
            error_body = "<response body unavailable>"

        print(f"READ_AI_API_HTTP_ERROR status={exc.code} path={path} body={error_body}")

        # Read AI can list meetings while denying individual reports when the
        # account's free report quota has been exhausted. Preserve that reason.
        error_data = {}
        try:
            error_data = json.loads(error_body)
        except (TypeError, ValueError):
            pass

        error_reason = str(error_data.get("error_reason") or "")
        error_type = str(error_data.get("type") or "")
        if exc.code == 403 and (
            error_reason == "out_of_quota"
            or error_type == "MeetingException.out_of_quota"
        ):
            raise HTTPException(
                status_code=403,
                detail=(
                    "READ_AI_QUOTA: Your Read AI free report quota has been reached. "
                    "Your quota resets on 25 December 2026 at 4:35 PM "
                    "(Nigeria time). Your meetings will remain visible; try this "
                    "report again after the reset."
                )
            )

        raise HTTPException(
            status_code=502,
            detail=f"Read AI rejected the meetings request (HTTP {exc.code}). Check Render logs for details."
        )
    except URLError as exc:
        print(f"READ_AI_API_URL_ERROR path={path} reason={exc.reason}")
        raise HTTPException(
            status_code=502,
            detail="Could not reach the Read AI API. Check Render logs for details."
        )
    except json.JSONDecodeError as exc:
        print(f"READ_AI_API_JSON_ERROR path={path} message={str(exc)[:300]}")
        raise HTTPException(
            status_code=502,
            detail="Read AI returned an invalid response. Check Render logs."
        )
    except Exception as exc:
        print(f"READ_AI_API_ERROR path={path} type={type(exc).__name__} message={str(exc)[:500]}")
        raise HTTPException(
            status_code=502,
            detail="Could not retrieve meeting information from Read AI. Check Render logs."
        )


@app.get("/read-ai/meetings")
def get_read_ai_meetings(
    limit: int = 10,
    cursor: str = None,
    current_user=Depends(get_current_user)
):
    params = {
        "limit": min(max(limit, 1), 10)
    }

    if cursor:
        params["cursor"] = cursor

    return read_ai_api_request(
        "/v1/meetings",
        user_id=current_user.id,
        params=params
    )


@app.get("/read-ai/meetings/{meeting_id}")
def get_read_ai_meeting_details(
    meeting_id: str,
    current_user=Depends(get_current_user)
):
    return read_ai_api_request(
        f"/v1/meetings/{meeting_id}",
        user_id=current_user.id,
        params={
            "expand[]": [
                "transcript",
                "summary",
                "action_items",
                "topics"
            ]
        }
    )
    

def download_storage_file(supabase, storage_path, filename):
    signed_result = (
        supabase.storage
        .from_("datasets")
        .create_signed_url(storage_path, 3600)
    )

    signed_url = signed_result["signedURL"]

    if not signed_url.startswith("http"):
        signed_url = os.getenv("SUPABASE_URL").rstrip("/") + signed_url

    suffix = os.path.splitext(filename)[1]

    temporary_file = tempfile.NamedTemporaryFile(
        delete=False,
        suffix=suffix
    )

    try:
        with urlopen(signed_url, timeout=120) as response:
            while True:
                chunk = response.read(1024 * 1024)

                if not chunk:
                    break

                temporary_file.write(chunk)

        temporary_file.close()
        return temporary_file.name

    except Exception:
        temporary_file.close()
        if os.path.exists(temporary_file.name):
            os.remove(temporary_file.name)
        raise

def inspect_stored_file(supabase, storage_path, filename, extension):
    temporary_path = download_storage_file(
        supabase,
        storage_path,
        filename
    )

    try:
        if extension == "xlsx":
            workbook = load_workbook(
                temporary_path,
                read_only=True,
                data_only=True
            )

            sheet_names = workbook.sheetnames
            columns = []
            total_rows = 0

            for sheet_name in sheet_names:
                sheet = workbook[sheet_name]
                header_row = None
                headers = []

                for row_number, row in enumerate(
                    sheet.iter_rows(min_row=1, max_row=10, values_only=True),
                    start=1
                ):
                    filled = [value for value in row if value is not None]

                    if len(filled) > len(headers):
                        headers = list(filled)
                        header_row = row_number

                if not columns:
                    columns = [str(value) for value in headers]

                total_rows += max(
                    sheet.max_row - (header_row or 1),
                    0
                )

            workbook.close()

        else:
            import csv

            sheet_names = []
            with open(
                temporary_path,
                "r",
                newline="",
                encoding="utf-8-sig"
            ) as csv_file:
                reader = csv.reader(csv_file)
                columns = next(reader, [])
                total_rows = sum(1 for _ in reader)

        return {
            "columns": columns,
            "row_count": total_rows,
            "sheet_names": sheet_names
        }

    finally:
        if os.path.exists(temporary_path):
            os.remove(temporary_path)



def iter_stored_batches(supabase, storage_path, filename, extension, batch_size=5000):
    temporary_path = download_storage_file(
        supabase,
        storage_path,
        filename
    )

    try:
        if extension in ["csv", "csv.gz"]:
            compression = "gzip" if filename.lower().endswith(".gz") else None

            for batch in pd.read_csv(
                temporary_path,
                chunksize=batch_size,
                low_memory=False,
                compression=compression
            ):
                yield batch

        elif extension == "xlsx":
            workbook = load_workbook(
                temporary_path,
                read_only=True,
                data_only=True
            )

            try:
                for sheet_name in workbook.sheetnames:
                    sheet = workbook[sheet_name]
                    rows = sheet.iter_rows(values_only=True)
                    headers = next(rows, None)

                    if not headers:
                        continue

                    columns = [
                        str(value) if value is not None else f"Column_{i + 1}"
                        for i, value in enumerate(headers)
                    ]

                    batch = []

                    for row in rows:
                        batch.append(row)

                        if len(batch) >= batch_size:
                            yield pd.DataFrame(batch, columns=columns)
                            batch = []

                    if batch:
                        yield pd.DataFrame(batch, columns=columns)

            finally:
                workbook.close()

        else:
            raise ValueError("Unsupported file format")

    finally:
        if os.path.exists(temporary_path):
            os.remove(temporary_path)


def save_file_to_storage(supabase, file, filename, extension):
    storage_path = f"{uuid.uuid4()}/{filename}"

    if extension == "xlsx":
        content_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    else:
        content_type = "text/csv"

    file.file.seek(0)

    supabase.storage.from_("datasets").upload(
        path=storage_path,
        file=file.file,
        file_options={"content-type": content_type}
    )

    return storage_path

def inspect_excel_file(file):
    file.file.seek(0)

    workbook = load_workbook(
        file.file,
        read_only=True,
        data_only=True
    )

    sheet_names = workbook.sheetnames
    sheet_info = {}
    columns = []

    for sheet_name in sheet_names:
        sheet = workbook[sheet_name]

        header_row = None
        headers = []

        for row_number, row in enumerate(
            sheet.iter_rows(min_row=1, max_row=10, values_only=True),
            start=1
        ):
            filled = [value for value in row if value is not None]

            if len(filled) > len(headers):
                headers = list(filled)
                header_row = row_number

        sheet_info[sheet_name] = {
            "row_count": max(sheet.max_row - (header_row or 1), 0),
            "columns": [str(value) for value in headers]
        }

        if not columns:
            columns = [str(value) for value in headers]

    workbook.close()
    file.file.seek(0)

    return sheet_names, sheet_info, columns

@app.post("/prepare-upload")
def prepare_upload(
    filename: str,
    extension: str,
    current_user=Depends(get_current_user)
):
    try:
        if extension.lower() not in ["csv", "xlsx"]:
            raise HTTPException(
                status_code=400,
                detail="Only CSV and XLSX files are supported"
            )

        safe_filename = os.path.basename(filename)
        storage_path = f"{current_user.id}/{uuid.uuid4()}/{safe_filename}"

        supabase = get_supabase()

        signed_upload = (
            supabase.storage
            .from_("datasets")
            .create_signed_upload_url(storage_path)
        )

        print("SIGNED UPLOAD RESPONSE KEYS:", list(signed_upload.keys()))
        print("SIGNED UPLOAD TOKEN PRESENT:", bool(signed_upload.get("token")))

        project_url = os.getenv("SUPABASE_URL").rstrip("/")
        project_ref = project_url.replace("https://", "").split(".")[0]

        return {
            "path": storage_path,
            "token": signed_upload.get("token"),
            "upload_endpoint": (
                f"https://{project_ref}.storage.supabase.co/storage/v1/upload/resumable"
            ),
            "publishable_key": os.getenv("SUPABASE_PUBLISHABLE_KEY")
        }

    except HTTPException:
        raise

    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.get("/gmail/connect")
async def gmail_connect(
    request: Request,
    current_user=Depends(get_current_user)
):
    client_id = os.getenv("GMAIL_GOOGLE_CLIENT_ID")
    client_secret = os.getenv("GMAIL_GOOGLE_CLIENT_SECRET")
    redirect_uri = os.getenv("GMAIL_GOOGLE_REDIRECT_URI")

    if not client_id or not client_secret or not redirect_uri:
        raise HTTPException(
            status_code=500,
            detail="Gmail OAuth environment variables are missing."
        )

    flow = Flow.from_client_config(
        {
            "web": {
                "client_id": client_id,
                "client_secret": client_secret,
                "auth_uri": "https://accounts.google.com/o/oauth2/auth",
                "token_uri": "https://oauth2.googleapis.com/token",
                "redirect_uris": [redirect_uri]
            }
        },
        scopes=["https://www.googleapis.com/auth/gmail.readonly"],
        autogenerate_code_verifier=True,
        redirect_uri=redirect_uri
    )

    authorization_url, state = flow.authorization_url(
        access_type="offline",
        include_granted_scopes="false",
        prompt="consent"
    )

    request.session["gmail_oauth_state"] = state
    request.session["gmail_code_verifier"] = flow.code_verifier
    request.session["gmail_user_id"] = current_user.id

    return RedirectResponse(authorization_url)


@app.get("/gmail/callback")
async def gmail_callback(request: Request, state: str = None):
    saved_state = request.session.get("gmail_oauth_state")
    user_id = request.session.get("gmail_user_id")

    if not saved_state or state != saved_state:
        raise HTTPException(
            status_code=400,
            detail="Invalid Gmail authorization state."
        )

    if not user_id:
        raise HTTPException(
            status_code=401,
            detail="Your login session could not be verified. Please log in again."
        )

    client_id = os.getenv("GMAIL_GOOGLE_CLIENT_ID")
    client_secret = os.getenv("GMAIL_GOOGLE_CLIENT_SECRET")
    redirect_uri = os.getenv("GMAIL_GOOGLE_REDIRECT_URI")

    flow = Flow.from_client_config(
        {
            "web": {
                "client_id": client_id,
                "client_secret": client_secret,
                "auth_uri": "https://accounts.google.com/o/oauth2/auth",
                "token_uri": "https://oauth2.googleapis.com/token",
                "redirect_uris": [redirect_uri]
            }
        },
        scopes=["https://www.googleapis.com/auth/gmail.readonly"],
        autogenerate_code_verifier=True,
        state=saved_state,
        redirect_uri=redirect_uri
    )

    flow.code_verifier = request.session.get("gmail_code_verifier")

    code = request.query_params.get("code")

    if not code:
        raise HTTPException(
            status_code=400,
            detail="Google did not return an authorization code."
        )

    flow.fetch_token(code=code)

    save_gmail_credentials(flow.credentials, user_id)

    request.session.pop("gmail_oauth_state", None)
    request.session.pop("gmail_code_verifier", None)
    request.session.pop("gmail_user_id", None)

    return RedirectResponse(url="/app?tab=gmail", status_code=303)


@app.get("/gmail/status")
async def gmail_status(current_user=Depends(get_current_user)):
    credentials = get_gmail_credentials(current_user.id)

    if not credentials:
        return {
            "connected": False,
            "message": "Gmail is not connected."
        }

    return {
        "connected": True,
        "message": "Gmail is connected successfully."
    }


def extract_gmail_body(payload):
    body_text = []

    if payload.get("mimeType") == "text/plain":
        data = payload.get("body", {}).get("data")

        if data:
            decoded = base64.urlsafe_b64decode(
                data + "=" * (-len(data) % 4)
            )
            body_text.append(decoded.decode("utf-8", errors="replace"))

    for part in payload.get("parts", []):
        body_text.extend(extract_gmail_body(part))

    return body_text


@app.get("/gmail/messages")
async def gmail_messages(
    q: str = "in:inbox",
    max_results: int = 10,
    current_user=Depends(get_current_user)
):
    credentials = get_gmail_credentials(current_user.id)

    if not credentials:
        raise HTTPException(
            status_code=401,
            detail="Connect your Gmail account first."
        )

    if max_results < 1 or max_results > 50:
        raise HTTPException(
            status_code=400,
            detail="max_results must be between 1 and 50."
        )

    service = build(
        "gmail",
        "v1",
        credentials=credentials,
        cache_discovery=False
    )

    results = service.users().messages().list(
        userId="me",
        q=q,
        maxResults=max_results
    ).execute()

    messages = []

    for message in results.get("messages", []):
        details = service.users().messages().get(
            userId="me",
            id=message["id"],
            format="metadata",
            metadataHeaders=["From", "To", "Subject", "Date"]
        ).execute()

        headers = details.get("payload", {}).get("headers", [])

        email_data = {
            "id": message["id"],
            "snippet": details.get("snippet", ""),
            "from": "",
            "to": "",
            "subject": "",
            "date": ""
        }

        for header in headers:
            name = header.get("name", "").lower()

            if name in email_data:
                email_data[name] = header.get("value", "")

        messages.append(email_data)

    return {
        "total_returned": len(messages),
        "messages": messages
    }


@app.get("/gmail/message/{message_id}")
async def gmail_message(
    message_id: str,
    current_user=Depends(get_current_user)
):
    credentials = get_gmail_credentials(current_user.id)

    if not credentials:
        raise HTTPException(
            status_code=401,
            detail="Connect your Gmail account first."
        )

    service = build(
        "gmail",
        "v1",
        credentials=credentials,
        cache_discovery=False
    )

    try:
        message = service.users().messages().get(
            userId="me",
            id=message_id,
            format="full"
        ).execute()

    except Exception:
        raise HTTPException(
            status_code=404,
            detail="Email not found or could not be retrieved."
        )

    payload = message.get("payload", {})
    headers = payload.get("headers", [])

    email_data = {
        "id": message_id,
        "from": "",
        "to": "",
        "subject": "",
        "date": "",
        "body": "\n".join(extract_gmail_body(payload)),
        "snippet": message.get("snippet", "")
    }

    for header in headers:
        name = header.get("name", "").lower()

        if name in email_data:
            email_data[name] = header.get("value", "")

    return email_data


@app.get("/gmail/meeting-invitations")
async def gmail_meeting_invitations(
    max_results: int = 20,
    current_user=Depends(get_current_user)
):
    credentials = get_gmail_credentials(current_user.id)

    if not credentials:
        raise HTTPException(
            status_code=401,
            detail="Connect your Gmail account first."
        )

    if max_results < 1 or max_results > 50:
        raise HTTPException(
            status_code=400,
            detail="max_results must be between 1 and 50."
        )

    service = build(
        "gmail",
        "v1",
        credentials=credentials,
        cache_discovery=False
    )

    query = (
        'in:anywhere newer_than:2d '
        '{invitation invite meeting "Google Meet" "Microsoft Teams" Zoom '
        'session webinar orientation lecture seminar interview appointment}'
    )

    results = service.users().messages().list(
        userId="me",
        q=query,
        maxResults=max_results
    ).execute()

    invitations = []

    for message in results.get("messages", []):
        details = service.users().messages().get(
            userId="me",
            id=message["id"],
            format="metadata",
            metadataHeaders=["From", "Subject", "Date"]
        ).execute()

        headers = details.get("payload", {}).get("headers", [])

        email_data = {
            "id": message["id"],
            "from": "",
            "subject": "",
            "date": "",
            "snippet": details.get("snippet", "")
        }

        for header in headers:
            name = header.get("name", "").lower()

            if name in email_data:
                email_data[name] = header.get("value", "")

        invitations.append(email_data)

    return {
        "count": len(invitations),
        "invitations": invitations
    }


@app.get("/gmail/extract-meetings/{message_id}")
async def gmail_extract_meetings(
    message_id: str,
    request: Request,
    current_user=Depends(get_current_user)
):
    credentials = get_gmail_credentials(current_user.id)

    if not credentials:
        raise HTTPException(
            status_code=401,
            detail="Connect your Gmail account first."
        )

    try:
        service = build(
            "gmail",
            "v1",
            credentials=credentials,
            cache_discovery=False
        )

        message = service.users().messages().get(
            userId="me",
            id=message_id,
            format="full"
        ).execute()

        payload = message.get("payload", {})
        body_parts = extract_gmail_body(payload)
        email_body = "\n".join(body_parts)

        headers = payload.get("headers", [])
        email_date = ""
        email_subject = ""

        for header in headers:
            name = header.get("name", "").lower()

            if name == "date":
                email_date = header.get("value", "")

            elif name == "subject":
                email_subject = header.get("value", "")

        if not email_body.strip():
            raise HTTPException(
                status_code=400,
                detail="No readable email body was found."
            )

        client = genai.Client(
            api_key=os.environ["GEMINI_API_KEY"]
        )

        prompt = f"""
You are Demekaa AI Meeting Assistant.

Extract all actual scheduled meetings or sessions from this email.

EMAIL SUBJECT:
{email_subject}

EMAIL DATE:
{email_date}

EMAIL BODY:
{email_body}

Return ONLY valid JSON using this structure:

{{
    "meetings": [
        {{
            "title": "",
            "date": "",
            "start_time": "",
            "end_time": null,
            "timezone": "",
            "meeting_link": null,
            "platform": null
        }}
    ]
}}

Rules:
- Extract EVERY distinct actual scheduled meeting, class, lecture, webinar, orientation, interview, appointment, session or event in the email. Do not stop after the first one.
- Do not require the email to be titled "invitation". Read the complete body, including quoted schedule text where relevant.
- Use the actual meeting date, not the email sending date. Resolve words such as today, tomorrow and next Tuesday using EMAIL DATE as the reference; if the email date is unavailable, mark the date "Not specified".
- Preserve the time exactly as stated in the invitation and return it as 24-hour HH:MM.
- Return timezone as an IANA timezone name (for example America/New_York, Europe/London, Asia/Dubai, Asia/Kolkata, Asia/Tokyo, Africa/Lagos). Convert common labels such as EST/EDT, GMT/BST, PST/PDT, GST and JST to the appropriate regional IANA zone, applying the correct daylight-saving rules for the meeting date.
- If no timezone is stated, return "Not specified"; the application will explicitly mark its Nigeria-time fallback as an assumption.
- If an end time is missing, return null. The application will assign a 60-minute estimated duration and clearly label it as estimated.
- If no meeting link is present, return null. A missing link must NOT cause the meeting to be discarded.
- If a meeting has a date and start time but lacks an end time or link, still extract it.
- Do not invent a date or start time. If either is genuinely absent, still return the meeting with "Not specified" so it can be reviewed instead of silently omitted.
- Exclude only clearly past events and general announcements with no scheduled meeting.
- If one programme spans multiple days or has multiple sessions, return each distinct scheduled session separately.
"""

        result = client.models.generate_content(
            model="gemini-3.5-flash-lite",
            contents=prompt
        )

        response_text = (result.text or "").strip()

        if not response_text:
            raise HTTPException(
                status_code=502,
                detail="The AI returned an empty response."
            )

        if response_text.startswith("```"):
            response_text = response_text.replace(
                "```json", "", 1
            )
            response_text = response_text.replace(
                "```", ""
            ).strip()

        start = response_text.find("{")
        end = response_text.rfind("}")

        if start == -1 or end == -1:
            raise HTTPException(
                status_code=502,
                detail="The AI did not return valid meeting data."
            )

        extracted = json.loads(
            response_text[start:end + 1]
        )

        meetings = [enrich_meeting_times(item, email_body + "\n" + email_subject) for item in (extracted.get("meetings", []) or [])]
        for meeting_index, meeting in enumerate(meetings):
            meeting["meeting_index"] = meeting_index
        notifiable_meetings = [m for m in meetings if _is_recent_email(email_date) and _is_future_scheduled_meeting(m)]
        if notifiable_meetings:
            first_meeting = notifiable_meetings[0] or {}
            meeting_title = first_meeting.get("title") or email_subject or "Meeting invitation"
            meeting_date = first_meeting.get("date")
            count_text = f"{len(notifiable_meetings)} upcoming scheduled meeting(s) found. "
            send_push_to_user(
                current_user.id,
                request,
                "Meeting approval required",
                count_text + str(meeting_title) + " — " + str(meeting_date) + ". Open D-Assist to review before adding to Calendar.",
                "/app"
            )

        return {
            "message": "Meeting details extracted successfully.",
            "email_subject": email_subject,
            "meetings": meetings
        }

    except HTTPException:
        raise

    except json.JSONDecodeError:
        raise HTTPException(
            status_code=502,
            detail="The AI returned meeting data that could not be read."
        )

    except Exception as error:
        raise HTTPException(
            status_code=500,
            detail=f"Meeting extraction failed: {str(error)}"
        )


# --- Background Gmail meeting monitoring and one-tap approval ---
def get_supabase_admin():
    url = os.getenv("SUPABASE_URL")
    key = os.getenv("SUPABASE_SERVICE_ROLE_KEY")
    if not url or not key:
        raise RuntimeError("SUPABASE_URL or SUPABASE_SERVICE_ROLE_KEY is missing.")
    return create_client(url, key)


def _admin_google_credentials(table_name, user_id, scopes, admin):
    row = admin.table(table_name).select("credentials").eq("user_id", user_id).limit(1).execute()
    if not row.data:
        return None
    creds = Credentials.from_authorized_user_info(row.data[0]["credentials"], scopes=scopes)
    if creds.expired:
        if not creds.refresh_token:
            return None
        try:
            creds.refresh(GoogleAuthRequest())
        except Exception as exc:
            if table_name == "calendar_oauth_tokens":
                print(f"Google Calendar token refresh failed for user {user_id}: {exc}")
                return None
            raise
        admin.table(table_name).upsert({"user_id": user_id, "credentials": json.loads(creds.to_json())}, on_conflict="user_id").execute()
    return creds


def _is_recent_email(email_date, now=None, max_age=timedelta(days=2)):
    """Return True only for emails received within the last 48 hours."""
    if not email_date:
        return False
    try:
        received = parsedate_to_datetime(str(email_date))
        if received is None:
            return False
        if received.tzinfo is None:
            received = received.replace(tzinfo=NIGERIA_TIMEZONE)
        current = now or datetime.now(NIGERIA_TIMEZONE)
        if current.tzinfo is None:
            current = current.replace(tzinfo=NIGERIA_TIMEZONE)
        received = received.astimezone(NIGERIA_TIMEZONE)
        current = current.astimezone(NIGERIA_TIMEZONE)
        age = current - received
        return timedelta(0) <= age <= max_age
    except Exception:
        return False


def _is_future_scheduled_meeting(meeting, now=None):
    """Only allow notifications for a clearly dated, timed event that is still upcoming."""
    item = meeting or {}
    date_value = str(item.get("date") or "").strip()
    start_value = str(item.get("start_time") or "").strip()
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", date_value):
        return False
    if not re.fullmatch(r"(?:[01]\d|2[0-3]):[0-5]\d", start_value):
        return False
    try:
        zone, _, _ = resolve_meeting_timezone(item.get("timezone"))
        event_start = datetime.combine(
            datetime.strptime(date_value, "%Y-%m-%d").date(),
            datetime.strptime(start_value, "%H:%M").time(),
            tzinfo=zone
        )
        current = now or datetime.now(NIGERIA_TIMEZONE)
        if current.tzinfo is None:
            current = current.replace(tzinfo=NIGERIA_TIMEZONE)
        return event_start.astimezone(NIGERIA_TIMEZONE) > current.astimezone(NIGERIA_TIMEZONE) + timedelta(minutes=2)
    except Exception:
        return False


def _send_background_push(admin, user_id, title, body, token):
    public_key = os.getenv("VAPID_PUBLIC_KEY")
    private_key = os.getenv("VAPID_PRIVATE_KEY")
    subject = os.getenv("VAPID_SUBJECT")
    if not all([public_key, private_key, subject]):
        print("Background push skipped: VAPID settings are incomplete.")
        return 0
    rows = admin.table("push_subscriptions").select("endpoint,subscription").eq("user_id", user_id).execute().data or []
    sent = 0
    payload = {"title": title, "body": body, "url": "/app", "approval_token": token}
    for row in rows:
        try:
            webpush(subscription_info=row["subscription"], data=json.dumps(payload), vapid_private_key=private_key, vapid_claims={"sub": subject})
            sent += 1
        except WebPushException as exc:
            print("Background push delivery failed:", str(exc))
            status = getattr(getattr(exc, "response", None), "status_code", None)
            if status in (404, 410):
                admin.table("push_subscriptions").delete().eq("user_id", user_id).eq("endpoint", row["endpoint"]).execute()
        except Exception as exc:
            print("Background push error:", str(exc))
    return sent


def _extract_meetings_with_ai(subject, email_date, email_body):
    client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])
    prompt = f"""You are Demekaa AI Meeting Assistant. Extract only genuine, explicitly scheduled FUTURE meetings or sessions that this email is actually arranging or announcing. Do not treat an email as a meeting merely because it mentions the words meeting, session, webinar, lecture, interview, appointment, class, or event.
A valid result MUST have a specific future calendar date AND a specific start time supported by the email. If either is missing, unclear, historical, or only mentioned as a past example, do NOT return that item. Do not invent dates or times. Ignore old quoted email chains, past events, expired invitations, newsletters, generic programme descriptions, event recaps, and announcements that do not provide a future scheduled session.
Resolve relative dates only when the email's own sent date makes the meaning unambiguous. Return timezone as an IANA zone when stated or reliably inferable (EST/EDT=America/New_York, GMT/BST=Europe/London, PST/PDT=America/Los_Angeles, GST=Asia/Dubai, JST=Asia/Tokyo, WAT=Africa/Lagos); otherwise use 'Not specified'. Missing end time may be null and missing meeting link may be null; neither is required for a valid scheduled meeting. Return ONLY JSON: {{"meetings":[{{"title":"","date":"YYYY-MM-DD","start_time":"HH:MM","end_time":null,"timezone":"IANA zone or Not specified","meeting_link":null,"platform":null}}]}}
EMAIL SUBJECT: {subject}
EMAIL DATE: {email_date}
EMAIL BODY: {email_body}"""
    result = client.models.generate_content(model="gemini-3.5-flash-lite", contents=prompt)
    raw = (result.text or "").strip()
    if raw.startswith("```"):
        raw = raw.replace("```json", "", 1).replace("```", "").strip()
    a, b = raw.find("{"), raw.rfind("}")
    if a < 0 or b < a:
        raise ValueError("AI did not return valid JSON")
    meetings = json.loads(raw[a:b+1]).get("meetings", [])
    enriched = [enrich_meeting_times(item, email_body + "\n" + subject) for item in meetings]
    for meeting_index, meeting in enumerate(enriched):
        meeting["meeting_index"] = meeting_index
    return enriched


def _run_gmail_monitor_job():
    """Run Gmail scanning and Promise Tracker reminders after cron acknowledgement."""
    _run_promise_reminders()
    admin = get_supabase_admin()
    connected = admin.table("gmail_oauth_tokens").select("user_id").execute().data or []
    processed = created = notifications = errors = 0
    for account in connected:
        user_id = account.get("user_id")
        try:
            creds = _admin_google_credentials("gmail_oauth_tokens", user_id, ["https://www.googleapis.com/auth/gmail.readonly"], admin)
            if not creds:
                continue
            gmail = build("gmail", "v1", credentials=creds, cache_discovery=False)
            # Keep each run deliberately small so it does not overload the free Render instance.
            listed = gmail.users().messages().list(userId="me", q='newer_than:2d {invite invitation "Google Meet" "Microsoft Teams" Zoom}', maxResults=50).execute()
            for item in listed.get("messages", []):
                msg_id = item["id"]
                processed += 1
                existing = admin.table("meeting_approvals").select("id").eq("user_id", user_id).eq("source_message_id", msg_id).limit(1).execute()
                if existing.data:
                    continue
                full = gmail.users().messages().get(userId="me", id=msg_id, format="full").execute()
                payload = full.get("payload", {})
                headers = {h.get("name", "").lower(): h.get("value", "") for h in payload.get("headers", [])}
                # Reject old or unparseable messages even if Gmail search returns them.
                if not _is_recent_email(headers.get("date", "")):
                    continue
                body = "\n".join(extract_gmail_body(payload))
                if not body.strip():
                    continue
                meetings = _extract_meetings_with_ai(headers.get("subject", ""), headers.get("date", ""), body)
                # Never create approvals or push notifications for ordinary, historical,
                # undated, or untimed emails.
                meetings = [m for m in meetings if _is_future_scheduled_meeting(m)]
                if not meetings:
                    continue
                for idx, meeting in enumerate(meetings):
                    token = secrets.token_urlsafe(36)
                    digest = hashlib.sha256(token.encode()).hexdigest()
                    row = {"user_id": user_id, "source_message_id": msg_id, "meeting_index": idx, "meeting_data": meeting, "approval_token_hash": digest, "status": "pending", "expires_at": (datetime.utcnow() + timedelta(hours=48)).isoformat() + "Z"}
                    try:
                        admin.table("meeting_approvals").insert(row).execute()
                    except Exception as insert_error:
                        print("Approval record skipped:", str(insert_error))
                        continue
                    created += 1
                    label = meeting.get("title") or headers.get("subject") or "Meeting invitation"
                    date_label = meeting.get("date") or "date needs review"
                    notifications += _send_background_push(admin, user_id, "Meeting approval required", f"{label} — {date_label}. Approve or decline before it is added to Calendar.", token)
        except Exception as exc:
            errors += 1
            print("Gmail monitor failed for account", user_id, str(exc))
    print("GMAIL_MONITOR_RESULT", json.dumps({"messages_checked": processed, "approvals_created": created, "push_notifications_sent": notifications, "account_errors": errors}))


@app.post("/internal/monitor-gmail")
async def monitor_gmail_background(request: Request, background_tasks: BackgroundTasks):
    expected = os.getenv("GMAIL_MONITOR_SECRET")
    supplied = request.headers.get("Authorization", "")
    if not expected or not secrets.compare_digest(supplied, "Bearer " + expected):
        raise HTTPException(status_code=401, detail="Not authorised.")
    # Acknowledge cron immediately; Gmail and Gemini work continues in the background.
    background_tasks.add_task(_run_gmail_monitor_job)
    return {"status": "accepted", "message": "Gmail monitoring has started in the background."}


class MeetingApprovalAction(BaseModel):
    token: str
    action: str
    meeting_data: dict | None = None


@app.get("/meetings/approval/{token}")
async def get_meeting_approval_details(
    token: str,
    current_user=Depends(get_current_user)
):
    """Return the pending meeting and its source email to the signed-in owner."""
    if not token or len(token) < 30:
        raise HTTPException(status_code=400, detail="Invalid meeting approval link.")

    admin = get_supabase_admin()
    digest = hashlib.sha256(token.encode()).hexdigest()
    result = (
        admin.table("meeting_approvals")
        .select("id,user_id,source_message_id,meeting_data,status,expires_at")
        .eq("approval_token_hash", digest)
        .eq("user_id", current_user.id)
        .limit(1)
        .execute()
    )
    if not result.data:
        raise HTTPException(status_code=404, detail="This meeting approval was not found for your account.")

    approval = result.data[0]
    expires = datetime.fromisoformat(approval["expires_at"].replace("Z", "+00:00"))
    if expires <= datetime.now(expires.tzinfo) and approval.get("status") == "pending":
        admin.table("meeting_approvals").update({"status": "expired", "processed_at": datetime.utcnow().isoformat() + "Z"}).eq("id", approval["id"]).eq("user_id", current_user.id).execute()
        approval["status"] = "expired"

    email = {"id": approval.get("source_message_id"), "subject": "Source email unavailable", "from": "", "date": "", "body": ""}
    try:
        credentials = get_gmail_credentials(current_user.id)
        if credentials and approval.get("source_message_id"):
            service = build("gmail", "v1", credentials=credentials, cache_discovery=False)
            message = service.users().messages().get(userId="me", id=approval["source_message_id"], format="full").execute()
            payload = message.get("payload", {})
            headers = payload.get("headers", [])
            for header in headers:
                name = (header.get("name") or "").lower()
                if name == "subject": email["subject"] = header.get("value", "")
                elif name == "from": email["from"] = header.get("value", "")
                elif name == "date": email["date"] = header.get("value", "")
            email["body"] = "\n".join(extract_gmail_body(payload))[:20000]
    except Exception as exc:
        print("Could not load source email for meeting approval:", str(exc))

    return {
        "status": approval.get("status"),
        "meeting": approval.get("meeting_data") or {},
        "email": email,
        "expires_at": approval.get("expires_at")
    }


@app.post("/meetings/approval/action")
async def meeting_approval_action(data: MeetingApprovalAction):
    if data.action not in ("approve", "decline") or not data.token or len(data.token) < 30:
        raise HTTPException(status_code=400, detail="Invalid approval action.")
    admin = get_supabase_admin()
    digest = hashlib.sha256(data.token.encode()).hexdigest()
    result = admin.table("meeting_approvals").select("*").eq("approval_token_hash", digest).eq("status", "pending").limit(1).execute()
    if not result.data:
        raise HTTPException(status_code=404, detail="This approval link is invalid or has already been used.")
    approval = result.data[0]
    expires = datetime.fromisoformat(approval["expires_at"].replace("Z", "+00:00"))
    if expires <= datetime.now(expires.tzinfo):
        admin.table("meeting_approvals").update({"status": "expired", "processed_at": datetime.utcnow().isoformat() + "Z"}).eq("id", approval["id"]).execute()
        raise HTTPException(status_code=410, detail="This meeting approval has expired. Open D-Assist to review it.")
    if data.action == "decline":
        admin.table("meeting_approvals").update({"status": "declined", "processed_at": datetime.utcnow().isoformat() + "Z"}).eq("id", approval["id"]).eq("status", "pending").execute()
        return {"status": "declined", "message": "Meeting declined. Nothing was added to Calendar."}

    meeting = approval.get("meeting_data") or {}
    if data.meeting_data is not None:
        # Accept only the meeting fields shown in the review screen.
        allowed_fields = ("title", "date", "start_time", "end_time", "timezone", "meeting_link")
        updated_meeting = dict(meeting)
        for field in allowed_fields:
            if field in data.meeting_data:
                updated_meeting[field] = str(data.meeting_data[field] or "").strip()
        meeting = updated_meeting
        admin.table("meeting_approvals").update({"meeting_data": meeting}).eq("id", approval["id"]).eq("status", "pending").execute()
    try:
        title = str(meeting.get("title") or "Meeting")
        date_value = str(meeting.get("date") or "")
        start_value = str(meeting.get("start_time") or "")
        end_value = str(meeting.get("end_time") or "")
        tz, tz_value, timezone_assumed = resolve_meeting_timezone(meeting.get("timezone"))
        if date_value in ("", "Not specified") or start_value in ("", "Not specified"):
            return {"status": "needs_review", "message": "The email does not provide a usable meeting date or start time. D-Assist extracted the available details, but these must be confirmed before adding it to Calendar."}
        day = datetime.strptime(date_value, "%Y-%m-%d").date()
        start = datetime.combine(day, datetime.strptime(start_value, "%H:%M").time(), tzinfo=tz)
        if end_value in ("", "None", "Not specified", "null"):
            end = start + timedelta(minutes=60)
            meeting["end_time"] = end.strftime("%H:%M")
            meeting["end_time_estimated"] = True
            meeting["duration_minutes"] = 60
        else:
            end_day = datetime.strptime(meeting.get("end_date"), "%Y-%m-%d").date() if meeting.get("end_date") else day
            end = datetime.combine(end_day, datetime.strptime(end_value, "%H:%M").time(), tzinfo=tz)
            if end <= start:
                end += timedelta(days=1)
    except Exception:
        return {"status": "needs_review", "message": "Meeting details need review before adding to Calendar. Nothing was added."}

    cal_creds = _admin_google_credentials("calendar_oauth_tokens", approval["user_id"], ["https://www.googleapis.com/auth/calendar.events.owned"], admin)
    if not cal_creds:
        return {"status": "needs_review", "message": "Google Calendar is not connected or needs reconnection. Open D-Assist; nothing was added."}
    try:
        calendar = build("calendar", "v3", credentials=cal_creds, cache_discovery=False)
        source_id = approval["source_message_id"]
        meeting_key = f"{source_id}:{approval.get('meeting_index', 0)}"
        duplicates = calendar.events().list(calendarId="primary", privateExtendedProperty=f"d_assist_meeting_key={meeting_key}", maxResults=10).execute().get("items", [])
        if duplicates:
            admin.table("meeting_approvals").update({"status": "approved", "processed_at": datetime.utcnow().isoformat() + "Z", "calendar_event_id": duplicates[0].get("id")}).eq("id", approval["id"]).execute()
            return {"status": "already_added", "message": "This email's meeting is already in Google Calendar."}
        overlaps = calendar.events().list(calendarId="primary", timeMin=start.isoformat(), timeMax=end.isoformat(), singleEvents=True, maxResults=100).execute().get("items", [])
        conflicts = []
        for ev in overlaps:
            es = ev.get("start", {}).get("dateTime")
            ee = ev.get("end", {}).get("dateTime")
            if es and ee:
                es_dt = datetime.fromisoformat(es.replace("Z", "+00:00"))
                ee_dt = datetime.fromisoformat(ee.replace("Z", "+00:00"))
                if es_dt < end and ee_dt > start:
                    conflicts.append(ev.get("summary", "Existing event"))
        if conflicts:
            return {"status": "needs_review", "message": "There is a possible Calendar conflict: " + ", ".join(conflicts[:3]) + ". Open D-Assist to review; nothing was added."}
        start_wat = to_nigeria_time(start)
        end_wat = to_nigeria_time(end)
        event = {"summary": title, "start": {"dateTime": start_wat.isoformat(), "timeZone": "Africa/Lagos"}, "end": {"dateTime": end_wat.isoformat(), "timeZone": "Africa/Lagos"}, "extendedProperties": {"private": {"d_assist_message_id": source_id, "d_assist_meeting_key": meeting_key}}}
        link = meeting.get("meeting_link")
        if link:
            event["description"] = "Meeting link: " + str(link)
            event["location"] = str(link)
        created_event = calendar.events().insert(calendarId="primary", body=event).execute()
        admin.table("meeting_approvals").update({"status": "approved", "processed_at": datetime.utcnow().isoformat() + "Z", "calendar_event_id": created_event.get("id")}).eq("id", approval["id"]).eq("status", "pending").execute()
        estimated_note = " The end time was estimated using a 60-minute duration." if meeting.get("end_time_estimated") else ""
        return {"status": "approved", "message": "Approved. The meeting has been added to Google Calendar in Nigeria time (WAT)." + estimated_note, "calendar_start": start_wat.isoformat(), "calendar_end": end_wat.isoformat(), "end_time_estimated": bool(meeting.get("end_time_estimated"))}
    except Exception as exc:
        print("Calendar approval failed:", str(exc))
        raise HTTPException(status_code=500, detail="Could not add the meeting to Calendar. Open D-Assist to review.")


class CalendarEventRequest(BaseModel):
    title: str
    start_datetime: str
    end_datetime: str
    timezone: str
    meeting_link: str = ""


class InvitationCalendarRequest(BaseModel):
    title: str
    date: str
    start_time: str
    end_time: str | None = None
    timezone: str = "Africa/Lagos"
    end_time_estimated: bool = False
    timezone_assumed: bool = False
    end_date: str | None = None
    meeting_link: str = ""
    source_message_id: str
    meeting_index: int = 0
    confirm_conflicts: bool = False


@app.post("/calendar/create-from-invitation")
async def create_calendar_event_from_invitation(
    request: InvitationCalendarRequest,
    current_user=Depends(get_current_user)
):
    credentials = get_calendar_credentials(current_user.id)
    if not credentials:
        raise HTTPException(status_code=401, detail="Google Calendar is not connected. Connect it first.")

    try:
        meeting_timezone, resolved_timezone, timezone_assumed = resolve_meeting_timezone(request.timezone)
        timezone_assumed = bool(request.timezone_assumed or timezone_assumed)
        meeting_date = datetime.strptime(request.date, "%Y-%m-%d").date()
        start_time = datetime.strptime(request.start_time, "%H:%M").time()
        start_dt = datetime.combine(meeting_date, start_time, tzinfo=meeting_timezone)
        end_estimated = not bool(str(request.end_time or "").strip()) or request.end_time_estimated
        if end_estimated:
            end_dt = start_dt + timedelta(minutes=60)
        else:
            end_time = datetime.strptime(request.end_time, "%H:%M").time()
            end_day = datetime.strptime(request.end_date, "%Y-%m-%d").date() if request.end_date else meeting_date
            end_dt = datetime.combine(end_day, end_time, tzinfo=meeting_timezone)
            if end_dt <= start_dt:
                end_dt += timedelta(days=1)
        if end_dt <= start_dt:
            raise ValueError("Meeting end time must be after start time.")
    except Exception as error:
        raise HTTPException(status_code=400, detail="A clear date, start time, end time and valid timezone are required. " + str(error))

    try:
        service = build("calendar", "v3", credentials=credentials, cache_discovery=False)
        meeting_key = f"{request.source_message_id}:{request.meeting_index}"
        duplicates = service.events().list(
            calendarId="primary",
            privateExtendedProperty=f"d_assist_meeting_key={meeting_key}",
            maxResults=10
        ).execute().get("items", [])
        if not duplicates and request.meeting_index == 0:
            duplicates = service.events().list(
                calendarId="primary",
                privateExtendedProperty=f"d_assist_message_id={request.source_message_id}",
                maxResults=10
            ).execute().get("items", [])
        if duplicates:
            return {"status": "already_added", "message": "This invitation has already been added to Google Calendar.", "event_link": duplicates[0].get("htmlLink", "")}

        existing = service.events().list(
            calendarId="primary", timeMin=start_dt.isoformat(), timeMax=end_dt.isoformat(),
            singleEvents=True, maxResults=100, orderBy="startTime"
        ).execute()
        conflicts = []
        for event in existing.get("items", []):
            event_start = event.get("start", {}).get("dateTime") or event.get("start", {}).get("date")
            event_end = event.get("end", {}).get("dateTime") or event.get("end", {}).get("date")
            if not event_start or not event_end:
                continue
            current_start = datetime.fromisoformat(event_start.replace("Z", "+00:00"))
            current_end = datetime.fromisoformat(event_end.replace("Z", "+00:00"))
            if current_start.tzinfo is None:
                current_start = current_start.replace(tzinfo=meeting_timezone)
            if current_end.tzinfo is None:
                current_end = current_end.replace(tzinfo=meeting_timezone)
            if current_start < end_dt and current_end > start_dt:
                conflicts.append({"title": event.get("summary", "Untitled event"), "start": event_start, "end": event_end})

        if conflicts and not request.confirm_conflicts:
            return {"status": "possible_conflict", "message": "Existing events overlap with this meeting.", "conflicts": conflicts}
        if not request.confirm_conflicts:
            return {"status": "ready_for_confirmation", "message": "No overlapping events were found."}

        # Preserve the exact meeting instant while saving/displaying it in WAT.
        start_wat = to_nigeria_time(start_dt)
        end_wat = to_nigeria_time(end_dt)
        event_body = {
            "summary": request.title,
            "start": {"dateTime": start_wat.isoformat(), "timeZone": "Africa/Lagos"},
            "end": {"dateTime": end_wat.isoformat(), "timeZone": "Africa/Lagos"},
            "extendedProperties": {"private": {"d_assist_message_id": request.source_message_id, "d_assist_meeting_key": meeting_key}}
        }
        if request.meeting_link:
            event_body["description"] = "Meeting link: " + request.meeting_link
            event_body["location"] = request.meeting_link
        created = service.events().insert(calendarId="primary", body=event_body).execute()
        return {
            "status": "created",
            "message": "Meeting added to Google Calendar in Nigerian time (WAT).",
            "event_link": created.get("htmlLink", ""),
            "calendar_timezone": "Africa/Lagos",
            "calendar_start": start_wat.isoformat(),
            "calendar_end": end_wat.isoformat(),
            "end_time_estimated": end_estimated,
            "estimated_duration_minutes": 60 if end_estimated else None,
            "source_timezone": resolved_timezone,
            "timezone_assumed": timezone_assumed
        }
    except Exception as error:
        raise HTTPException(status_code=500, detail="Could not add the meeting to Google Calendar: " + str(error))


@app.post("/calendar/check-event")
async def check_calendar_event(
    request: CalendarEventRequest,
    current_user=Depends(get_current_user)
):
    credentials = get_calendar_credentials(current_user.id)

    if not credentials:
        raise HTTPException(
            status_code=401,
            detail="Google Calendar is not connected."
        )

    try:
        meeting_timezone = ZoneInfo(request.timezone)

        start_dt = datetime.fromisoformat(
            request.start_datetime.replace("Z", "+00:00")
        )
        end_dt = datetime.fromisoformat(
            request.end_datetime.replace("Z", "+00:00")
        )

        if start_dt.tzinfo is None:
            start_dt = start_dt.replace(tzinfo=meeting_timezone)
        else:
            start_dt = start_dt.astimezone(meeting_timezone)

        if end_dt.tzinfo is None:
            end_dt = end_dt.replace(tzinfo=meeting_timezone)
        else:
            end_dt = end_dt.astimezone(meeting_timezone)

        if end_dt <= start_dt:
            raise HTTPException(
                status_code=400,
                detail="Meeting end time must be after start time."
            )

        # All D-Assist-created calendar events use Nigeria time (WAT).
        start_dt = to_nigeria_time(start_dt)
        end_dt = to_nigeria_time(end_dt)

    except HTTPException:
        raise
    except Exception:
        raise HTTPException(
            status_code=400,
            detail="Invalid meeting date, time, or timezone."
        )

    try:
        service = build(
            "calendar",
            "v3",
            credentials=credentials,
            cache_discovery=False
        )

        existing = service.events().list(
            calendarId="primary",
            timeMin=start_dt.isoformat(),
            timeMax=end_dt.isoformat(),
            singleEvents=True,
            maxResults=100,
            orderBy="startTime"
        ).execute()

        conflicts = []

        for event in existing.get("items", []):
            event_start = event.get("start", {})
            event_end = event.get("end", {})

            existing_start_value = (
                event_start.get("dateTime")
                or event_start.get("date")
            )
            existing_end_value = (
                event_end.get("dateTime")
                or event_end.get("date")
            )

            if not existing_start_value or not existing_end_value:
                continue

            existing_start = datetime.fromisoformat(
                existing_start_value.replace("Z", "+00:00")
            )
            existing_end = datetime.fromisoformat(
                existing_end_value.replace("Z", "+00:00")
            )

            if existing_start.tzinfo is None:
                existing_start = existing_start.replace(
                    tzinfo=meeting_timezone
                )

            if existing_end.tzinfo is None:
                existing_end = existing_end.replace(
                    tzinfo=meeting_timezone
                )

            if (
                existing_start < end_dt
                and existing_end > start_dt
            ):
                conflicts.append({
                    "title": event.get("summary", "Untitled event"),
                    "start": existing_start_value,
                    "end": existing_end_value,
                    "event_id": event.get("id")
                })

        if conflicts:
            return {
                "status": "possible_conflict",
                "message": "An existing calendar event overlaps with this meeting. Review before creating it.",
                "proposed_meeting": request.title,
                "conflicts": conflicts
            }

        return {
            "status": "no_conflict",
            "message": "No overlapping calendar events were found.",
            "proposed_meeting": request.title
        }

    except Exception as error:
        raise HTTPException(
            status_code=500,
            detail=f"Calendar conflict check failed: {str(error)}"
        )

@app.get("/gmail/summarise/{message_id}")
async def summarise_gmail_message(
    message_id: str,
    current_user=Depends(get_current_user)
):
    credentials = get_gmail_credentials(current_user.id)

    if not credentials:
        raise HTTPException(
            status_code=401,
            detail="Connect your Gmail account first."
        )

    service = build(
        "gmail",
        "v1",
        credentials=credentials,
        cache_discovery=False
    )

    try:
        message = service.users().messages().get(
            userId="me",
            id=message_id,
            format="full"
        ).execute()

    except Exception:
        raise HTTPException(
            status_code=404,
            detail="Email not found or could not be retrieved."
        )

    payload = message.get("payload", {})
    headers = payload.get("headers", [])

    email_data = {
        "from": "",
        "subject": "",
        "date": "",
        "body": "\n".join(extract_gmail_body(payload))
    }

    for header in headers:
        name = header.get("name", "").lower()

        if name in email_data:
            email_data[name] = header.get("value", "")

    if not email_data["body"].strip():
        raise HTTPException(
            status_code=400,
            detail="This email has no readable text body."
        )

    client = genai.Client(
        api_key=os.environ["GEMINI_API_KEY"]
    )

    prompt = f"""
You are an email analysis assistant.

Analyse the email below and provide:

1. SUMMARY: Explain the main message briefly.
2. KEY INFORMATION: Highlight important details, dates, links or instructions.
3. ACTION ITEMS: State what the recipient needs to do, if anything.
4. SUGGESTED REPLY: Draft a suitable professional reply. If no reply is needed, say so.

Do not invent information.
If a date or detail is unclear, say so.
Do not send emails or create Gmail drafts.

SENDER: {email_data["from"]}
SUBJECT: {email_data["subject"]}
DATE: {email_data["date"]}

EMAIL BODY:
{email_data["body"][:20000]}
"""

    try:
        result = client.models.generate_content(
            model="gemini-3.5-flash-lite",
            contents=prompt
        )

        return {
            "message": "Email analysis completed successfully.",
            "email_subject": email_data["subject"],
            "analysis": result.text
        }

    except Exception as e:
        print("Gmail analysis error:", str(e))
        raise HTTPException(
            status_code=500,
            detail="Email analysis failed. Please try again."
        )



@app.get("/auth/google")
async def auth_google(
    request: Request,
    current_user=Depends(get_current_user)
):
    flow = Flow.from_client_config(
        {
            "web": {
                "client_id": os.getenv("GOOGLE_CLIENT_ID"),
                "client_secret": os.getenv("GOOGLE_CLIENT_SECRET"),
                "auth_uri": "https://accounts.google.com/o/oauth2/auth",
                "token_uri": "https://oauth2.googleapis.com/token",
                "redirect_uris": [os.getenv("GOOGLE_REDIRECT_URI")]
            }
        },
        scopes=[
            "https://www.googleapis.com/auth/meetings.space.readonly"
        ]
    )

    flow.redirect_uri = os.getenv("GOOGLE_REDIRECT_URI")

    authorization_url, state = flow.authorization_url(
        access_type="offline",
        include_granted_scopes="true",
        prompt="consent"
    )

    request.session["google_oauth_state"] = state
    request.session["google_code_verifier"] = flow.code_verifier
    request.session["google_user_id"] = current_user.id

    return RedirectResponse(authorization_url)


@app.get("/auth/google/callback")
async def auth_google_callback(request: Request):
    state = request.session.get("google_oauth_state")
    user_id = request.session.get("google_user_id")

    if (
        not state
        or not user_id
        or request.query_params.get("state") != state
    ):
        raise HTTPException(
            status_code=400,
            detail="Invalid Google OAuth state or user session."
        )

    flow = Flow.from_client_config(
        {
            "web": {
                "client_id": os.getenv("GOOGLE_CLIENT_ID"),
                "client_secret": os.getenv("GOOGLE_CLIENT_SECRET"),
                "auth_uri": "https://accounts.google.com/o/oauth2/auth",
                "token_uri": "https://oauth2.googleapis.com/token",
                "redirect_uris": [os.getenv("GOOGLE_REDIRECT_URI")]
            }
        },
        scopes=[
            "https://www.googleapis.com/auth/meetings.space.readonly"
        ],
        state=state,
        code_verifier=request.session.get("google_code_verifier")
    )

    flow.redirect_uri = os.getenv("GOOGLE_REDIRECT_URI")
    flow.fetch_token(code=request.query_params.get("code"))

    save_google_credentials(flow.credentials, user_id)

    request.session.pop("google_oauth_state", None)
    request.session.pop("google_code_verifier", None)
    request.session.pop("google_user_id", None)

    return HTMLResponse(
        "Google Meet connected successfully. You can close this page and return to Demekaa AI."
    )


@app.get("/calendar/connect")
async def calendar_connect(
    request: Request,
    current_user=Depends(get_current_user)
):
    client_id = os.getenv("CALENDAR_GOOGLE_CLIENT_ID")
    client_secret = os.getenv("CALENDAR_GOOGLE_CLIENT_SECRET")
    redirect_uri = os.getenv("CALENDAR_GOOGLE_REDIRECT_URI")

    if not client_id or not client_secret or not redirect_uri:
        raise HTTPException(
            status_code=500,
            detail="Calendar OAuth environment variables are missing."
        )

    flow = Flow.from_client_config(
        {
            "web": {
                "client_id": client_id,
                "client_secret": client_secret,
                "auth_uri": "https://accounts.google.com/o/oauth2/auth",
                "token_uri": "https://oauth2.googleapis.com/token",
                "redirect_uris": [redirect_uri]
            }
        },
        scopes=[
            "https://www.googleapis.com/auth/calendar.events.owned"
        ],
        autogenerate_code_verifier=True,
        redirect_uri=redirect_uri
    )

    authorization_url, state = flow.authorization_url(
        access_type="offline",
        include_granted_scopes="false",
        prompt="consent"
    )

    request.session["calendar_oauth_state"] = state
    request.session["calendar_code_verifier"] = flow.code_verifier
    request.session["calendar_user_id"] = current_user.id

    return RedirectResponse(authorization_url)

@app.get("/calendar/callback")
async def calendar_callback(request: Request, state: str = None):
    saved_state = request.session.get("calendar_oauth_state")
    user_id = request.session.get("calendar_user_id")

    if not saved_state or state != saved_state:
        raise HTTPException(
            status_code=400,
            detail="Invalid Calendar authorization state."
        )

    if not user_id:
        raise HTTPException(
            status_code=401,
            detail="Your login session could not be verified. Please log in again."
        )

    client_id = os.getenv("CALENDAR_GOOGLE_CLIENT_ID")
    client_secret = os.getenv("CALENDAR_GOOGLE_CLIENT_SECRET")
    redirect_uri = os.getenv("CALENDAR_GOOGLE_REDIRECT_URI")

    flow = Flow.from_client_config(
        {
            "web": {
                "client_id": client_id,
                "client_secret": client_secret,
                "auth_uri": "https://accounts.google.com/o/oauth2/auth",
                "token_uri": "https://oauth2.googleapis.com/token",
                "redirect_uris": [redirect_uri]
            }
        },
        scopes=[
            "https://www.googleapis.com/auth/calendar.events.owned"
        ],
        autogenerate_code_verifier=True,
        state=saved_state,
        redirect_uri=redirect_uri
    )

    flow.code_verifier = request.session.get("calendar_code_verifier")

    code = request.query_params.get("code")

    if not code:
        raise HTTPException(
            status_code=400,
            detail="Google did not return a Calendar authorization code."
        )

    try:
        flow.fetch_token(code=code)
    except Exception as exc:
        print("Google Calendar OAuth token exchange failed:", str(exc))
        raise HTTPException(status_code=502, detail="Google Calendar authorisation failed. Please try connecting again.")

    if not flow.credentials.refresh_token:
        raise HTTPException(status_code=502, detail="Google did not provide a refresh token. Please remove D-Assist access from your Google Account and connect Calendar again.")

    try:
        save_calendar_credentials(flow.credentials, user_id)
    except Exception as exc:
        print("Google Calendar credentials could not be saved:", str(exc))
        raise HTTPException(status_code=500, detail="Google Calendar connected with Google, but D-Assist could not save the connection. Please try again.")

    request.session.pop("calendar_oauth_state", None)
    request.session.pop("calendar_code_verifier", None)
    request.session.pop("calendar_user_id", None)

    return HTMLResponse(
        "Google Calendar connected successfully. You can return to Demekaa AI."
    )
    
@app.get("/calendar/status")
async def calendar_status(current_user=Depends(get_current_user)):
    credentials = get_calendar_credentials(current_user.id)

    if not credentials:
        return {
            "connected": False,
            "message": "Google Calendar is not connected."
        }

    return {
        "connected": True,
        "message": "Google Calendar is connected successfully."
    }


@app.get("/calendar/events")
async def get_calendar_events(current_user=Depends(get_current_user)):
    credentials = get_calendar_credentials(current_user.id)

    if not credentials:
        raise HTTPException(
            status_code=401,
            detail="Google Calendar is not connected."
        )

    service = build(
        "calendar",
        "v3",
        credentials=credentials,
        cache_discovery=False
    )

    now = time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime())

    future_limit = time.strftime(
        "%Y-%m-%dT%H:%M:%SZ",
        time.gmtime(time.time() + (30 * 24 * 60 * 60))
    )

    result = service.events().list(
        calendarId="primary",
        timeMin=now,
        timeMax=future_limit,
        maxResults=50,
        singleEvents=True,
        orderBy="startTime"
    ).execute()

    events = []

    for event in result.get("items", []):
        events.append({
            "id": event.get("id"),
            "title": event.get("summary", "Untitled meeting"),
            "start": event.get("start", {}).get("dateTime")
                     or event.get("start", {}).get("date"),
            "end": event.get("end", {}).get("dateTime")
                   or event.get("end", {}).get("date"),
            "meet_link": (
                event.get("hangoutLink")
                or next(
                    (
                        point.get("uri")
                        for point in event.get("conferenceData", {}).get("entryPoints", [])
                        if point.get("entryPointType") == "video"
                    ),
                    None
                )
            )
        })

    return {
        "count": len(events),
        "events": events
    }


@app.post("/calendar/create-event")
async def create_calendar_event(
    request: CalendarEventRequest,
    current_user=Depends(get_current_user)
):
    credentials = get_calendar_credentials(current_user.id)

    if not credentials:
        raise HTTPException(
            status_code=401,
            detail="Google Calendar is not connected."
        )

    try:
        meeting_timezone = ZoneInfo(request.timezone)

        start_dt = datetime.fromisoformat(
            request.start_datetime.replace("Z", "+00:00")
        )
        end_dt = datetime.fromisoformat(
            request.end_datetime.replace("Z", "+00:00")
        )

        if start_dt.tzinfo is None:
            start_dt = start_dt.replace(tzinfo=meeting_timezone)
        else:
            start_dt = start_dt.astimezone(meeting_timezone)

        if end_dt.tzinfo is None:
            end_dt = end_dt.replace(tzinfo=meeting_timezone)
        else:
            end_dt = end_dt.astimezone(meeting_timezone)

        if end_dt <= start_dt:
            raise HTTPException(
                status_code=400,
                detail="Meeting end time must be after start time."
            )

    except HTTPException:
        raise
    except Exception:
        raise HTTPException(
            status_code=400,
            detail="Invalid meeting date, time, or timezone."
        )

    service = build(
        "calendar",
        "v3",
        credentials=credentials,
        cache_discovery=False
    )

    try:
        existing = service.events().list(
            calendarId="primary",
            timeMin=(start_dt - timedelta(minutes=2)).isoformat(),
            timeMax=(start_dt + timedelta(minutes=2)).isoformat(),
            singleEvents=True,
            maxResults=50
        ).execute()

        for event in existing.get("items", []):
            existing_title = event.get("summary", "").strip().lower()

            existing_start = event.get("start", {}).get("dateTime")

            if existing_start:
                existing_start_dt = datetime.fromisoformat(
                    existing_start.replace("Z", "+00:00")
                )

                if (
                    existing_title == request.title.strip().lower()
                    and abs(
                        (existing_start_dt - start_dt).total_seconds()
                    ) <= 60
                ):
                    return {
                        "status": "already_exists",
                        "message": "A matching calendar event already exists.",
                        "event_id": event.get("id"),
                        "title": event.get("summary")
                    }

        event_body = {
            "summary": request.title.strip(),
            "start": {
                "dateTime": start_dt.isoformat(),
                "timeZone": "Africa/Lagos"
            },
            "end": {
                "dateTime": end_dt.isoformat(),
                "timeZone": "Africa/Lagos"
            }
        }

        if request.meeting_link.strip():
            event_body["description"] = (
                "Meeting link: " + request.meeting_link.strip()
            )

        created_event = service.events().insert(
            calendarId="primary",
            body=event_body
        ).execute()

        return {
            "status": "created",
            "message": "Meeting added to Google Calendar in Nigerian time (WAT).",
            "calendar_timezone": "Africa/Lagos",
            "event_id": created_event.get("id"),
            "title": created_event.get("summary"),
            "start": created_event.get("start", {}).get("dateTime"),
            "end": created_event.get("end", {}).get("dateTime")
        }

    except HTTPException:
        raise
    except Exception as error:
        raise HTTPException(
            status_code=500,
            detail=f"Could not create calendar event: {str(error)}"
        )


@app.get("/meeting/google/records")
async def get_google_meeting_records(
    current_user=Depends(get_current_user)
):
    credentials = get_google_credentials(current_user.id)

    if not credentials:
        raise HTTPException(
            status_code=401,
            detail="Google Meet is not connected. Please connect your Google account first."
        )

    try:
        meet_service = build(
            "meet",
            "v2",
            credentials=credentials,
            cache_discovery=False
        )

        result = (
            meet_service.conferenceRecords()
            .list(pageSize=100)
            .execute()
        )

        return {
            "connected": True,
            "meetings": result.get("conferenceRecords", []),
            "nextPageToken": result.get("nextPageToken")
        }

    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Could not retrieve Google Meet records: {str(e)}"
        )


@app.get("/meeting/google/transcript")
async def get_google_meeting_transcript(
    conference_record: str,
    current_user=Depends(get_current_user)
):
    credentials = get_google_credentials(current_user.id)

    if not credentials:
        raise HTTPException(
            status_code=401,
            detail="Google Meet is not connected. Please connect your Google account first."
        )

    if not conference_record.startswith("conferenceRecords/"):
        raise HTTPException(
            status_code=400,
            detail="Invalid conference record name."
        )

    try:
        meet_service = build(
            "meet",
            "v2",
            credentials=credentials,
            cache_discovery=False
        )

        transcript_result = (
            meet_service.conferenceRecords()
            .transcripts()
            .list(
                parent=conference_record,
                pageSize=100
            )
            .execute()
        )

        transcripts = transcript_result.get("transcripts", [])

        available_transcripts = [
            item for item in transcripts
            if item.get("state") == "FILE_GENERATED"
        ]

        if not available_transcripts:
            return {
                "connected": True,
                "message": "No completed transcript is available.",
                "transcript_status": [
                    {
                        "name": item.get("name"),
                        "state": item.get("state"),
                        "startTime": item.get("startTime"),
                        "endTime": item.get("endTime")
                    }
                    for item in transcripts
                ]
            }

        transcript = available_transcripts[-1]
        transcript_name = transcript["name"]

        entries = []
        page_token = None

        while True:
            request_args = {
                "parent": transcript_name,
                "pageSize": 100
            }

            if page_token:
                request_args["pageToken"] = page_token

            result = (
                meet_service.conferenceRecords()
                .transcripts()
                .entries()
                .list(**request_args)
                .execute()
            )

            entries.extend(result.get("transcriptEntries", []))

            page_token = result.get("nextPageToken")

            if not page_token:
                break

        transcript_text = "\n".join(
            f"{entry.get('participant', 'Unknown speaker')}: {entry.get('text', '')}"
            for entry in entries
        )

        return {
            "connected": True,
            "transcript": transcript,
            "entry_count": len(entries),
            "entries": entries,
            "transcript_text": transcript_text
        }

    except HTTPException:
        raise

    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"Could not retrieve meeting transcript: {str(e)}"
        )

@app.get("/")
def home():
    return {
        "message": "Demekaa AI Data Analyst is running!",
        "status": "success"
    }


@app.get("/health")
def health():
    return {"status": "healthy"}


@app.get("/db-check")
def database_check():
    try:
        supabase = get_supabase()
        result = supabase.table("datasets").select("id").limit(1).execute()

        return {
            "status": "connected",
            "message": "Supabase database connection successful"
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))



@app.post("/upload")
async def upload_dataset(
    file: UploadFile = File(...),
    current_user=Depends(get_current_user)
):
    filename = file.filename or "uploaded_file"
    extension = filename.lower().split(".")[-1]

    if extension not in ["csv", "xlsx"]:
        raise HTTPException(
            status_code=400,
            detail="Please upload a CSV or XLSX file"
        )

    try:
        file.file.seek(0)

        if extension == "csv":
            df = pd.read_csv(file.file)
        else:
            df = pd.read_excel(
                file.file,
                header=3,
                engine="openpyxl"
            )

        df = df.dropna(how="all")

        if "Month" in df.columns:
            summary_labels = [
                "Summary",
                "Latest total active subscriptions",
                "Earliest total active subscriptions (Jan-23)",
                "Peak in series",
                "Trough in series"
            ]

            df = df[
                ~df["Month"].astype(str).str.strip().isin(summary_labels)
            ]

        records = json.loads(
            df.to_json(orient="records", date_format="iso")
        )

        supabase = get_supabase()

        result = supabase.table("datasets").insert({
            "user_id": current_user.id,
            "name": filename,
            "file_type": extension,
            "columns": list(df.columns),
            "row_count": len(df),
            "data": records
        }).execute()

        return {
            "message": "Dataset uploaded successfully",
            "dataset": result.data[0]
        }

    except HTTPException:
        raise

    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.post("/analyze/{dataset_id}")
def analyze_dataset(
    dataset_id: str,
    current_user=Depends(get_current_user)
):
    try:
        import math

        supabase = get_supabase()

        response = (
            supabase.table("datasets")
            .select("*")
            .eq("id", dataset_id)
            .eq("user_id", current_user.id)
            .limit(1)
            .execute()
        )

        if not response.data:
            raise HTTPException(status_code=404, detail="Dataset not found")

        dataset = response.data[0]

        if not dataset.get("storage_path"):
            df = pd.DataFrame(dataset.get("data", []))
            numeric_df = df.apply(pd.to_numeric, errors="coerce")
            numeric_df = numeric_df.dropna(axis=1, how="all")

            numeric_summary = (
                json.loads(numeric_df.describe().round(2).to_json())
                if len(numeric_df.columns) > 0
                else {}
            )

            analysis = {
                "dataset_name": dataset["name"],
                "row_count": len(df),
                "columns": list(df.columns),
                "missing_values": df.isnull().sum().to_dict(),
                "numeric_summary": numeric_summary
            }

        else:
            missing_values = {
                column: 0
                for column in dataset.get("columns", [])
            }

            numeric_stats = {}
            row_count = 0

            for batch in iter_stored_batches(
                supabase,
                dataset["storage_path"],
                dataset["name"],
                dataset["file_type"]
            ):
                row_count += len(batch)

                for column in batch.columns:
                    missing_values[column] = (
                        missing_values.get(column, 0)
                        + int(batch[column].isna().sum())
                    )

                    numeric = pd.to_numeric(
                        batch[column],
                        errors="coerce"
                    ).dropna()

                    if numeric.empty:
                        continue

                    chunk_count = len(numeric)
                    chunk_mean = float(numeric.mean())
                    chunk_m2 = float(
                        ((numeric - chunk_mean) ** 2).sum()
                    )

                    if column not in numeric_stats:
                        numeric_stats[column] = {
                            "count": 0,
                            "mean": 0.0,
                            "m2": 0.0,
                            "min": float(numeric.min()),
                            "max": float(numeric.max())
                        }

                    stats = numeric_stats[column]
                    old_count = stats["count"]
                    new_count = old_count + chunk_count
                    delta = chunk_mean - stats["mean"]

                    stats["mean"] += delta * chunk_count / new_count

                    stats["m2"] += (
                        chunk_m2
                        + delta ** 2 * old_count * chunk_count / new_count
                    )

                    stats["count"] = new_count
                    stats["min"] = min(
                        stats["min"],
                        float(numeric.min())
                    )
                    stats["max"] = max(
                        stats["max"],
                        float(numeric.max())
                    )

            numeric_summary = {
                "count": {},
                "mean": {},
                "std": {},
                "min": {},
                "max": {}
            }

            for column, stats in numeric_stats.items():
                count = stats["count"]

                numeric_summary["count"][column] = count
                numeric_summary["mean"][column] = round(stats["mean"], 2)
                numeric_summary["std"][column] = (
                    round(math.sqrt(max(stats["m2"] / (count - 1), 0)), 2)
                    if count > 1 else None
                )
                numeric_summary["min"][column] = stats["min"]
                numeric_summary["max"][column] = stats["max"]

            analysis = {
                "dataset_name": dataset["name"],
                "row_count": row_count,
                "columns": dataset.get("columns", []),
                "missing_values": missing_values,
                "numeric_summary": numeric_summary
            }

        supabase.table("analysis_reports").insert({
            "user_id": current_user.id,
            "dataset_id": dataset_id,
            "question": "Basic dataset analysis",
            "result": analysis
        }).execute()

        return {
            "message": "Analysis completed successfully",
            "analysis": analysis
        }

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))
class ChatRequest(BaseModel):
    dataset_id: str
    message: str
    history: list[dict] = []

class ReadAITokenRequest(BaseModel):
    password: str
    code: str
    code_verifier: str

class ChartRequest(BaseModel):
    dataset_id: str
    message: str

class CleaningRequest(BaseModel):
    dataset_id: str
    remove_duplicates: bool = True
    missing_strategy: str = "none"

class CompleteUploadRequest(BaseModel):
    path: str
    filename: str
    extension: str


@app.post("/read-ai/connect")
def connect_read_ai(
    request: ReadAITokenRequest,
    current_user=Depends(get_current_user)
):
    setup_password = os.getenv("READ_AI_SETUP_PASSWORD")

    if not setup_password:
        raise HTTPException(
            status_code=500,
            detail="Read AI setup password is not configured."
        )

    if not secrets.compare_digest(request.password, setup_password):
        raise HTTPException(
            status_code=401,
            detail="Incorrect setup password."
        )

    if not request.code.strip() or not request.code_verifier.strip():
        raise HTTPException(
            status_code=400,
            detail="Authorization code and code verifier are required."
        )

    token_data = exchange_read_ai_code(
        request.code.strip(),
        request.code_verifier.strip()
    )

    if not token_data.get("access_token"):
        raise HTTPException(
            status_code=502,
            detail="Read AI did not return an access token."
        )

    save_read_ai_credentials(token_data, current_user.id)

    return {
        "connected": True,
        "message": "Read AI connected successfully."
    }


@app.post("/complete-upload")
def complete_upload(
    request: CompleteUploadRequest,
    current_user=Depends(get_current_user)
):
    try:
        extension = request.extension.lower()

        if extension not in ["csv", "xlsx"]:
            raise HTTPException(
                status_code=400,
                detail="Unsupported file type"
            )

        # Ensure the uploaded file belongs to the logged-in user.
        if not request.path.startswith(f"{current_user.id}/"):
            raise HTTPException(
                status_code=403,
                detail="You cannot access this uploaded file."
            )

        supabase = get_supabase()

        file_info = inspect_stored_file(
            supabase,
            request.path,
            request.filename,
            extension
        )

        result = supabase.table("datasets").insert({
            "user_id": current_user.id,
            "name": request.filename,
            "file_type": extension,
            "columns": file_info["columns"],
            "row_count": file_info["row_count"],
            "data": [],
            "storage_path": request.path,
            "sheet_names": file_info["sheet_names"]
        }).execute()

        if not result.data:
            raise HTTPException(
                status_code=500,
                detail="Could not register uploaded file"
            )

        return {
            "message": "File uploaded and inspected successfully",
            "dataset": result.data[0]
        }

    except HTTPException:
        raise

    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.post("/chat")
def chat_with_dataset(
    request: ChatRequest,
    current_user=Depends(get_current_user)
):
    try:
        supabase = get_supabase()

        response = (
            supabase.table("datasets")
            .select("*")
            .eq("id", request.dataset_id)
            .eq("user_id", current_user.id)
            .limit(1)
            .execute()
        )

        if not response.data:
            raise HTTPException(status_code=404, detail="Dataset not found")

        dataset = response.data[0]
        columns = dataset.get("columns", [])

        if dataset.get("storage_path"):
            batches = iter_stored_batches(
                supabase,
                dataset["storage_path"],
                dataset["name"],
                dataset["file_type"],
                batch_size=5000
            )
        else:
            old_df = pd.DataFrame(dataset.get("data", []))

            def old_batches():
                for start in range(0, len(old_df), 5000):
                    yield old_df.iloc[start:start + 5000]

            batches = old_batches()

        column_lookup = {
            str(column).strip().lower(): column
            for column in columns
        }

        invoice_col = column_lookup.get("invoice")
        quantity_col = column_lookup.get("quantity")
        price_col = column_lookup.get("price")
        date_col = column_lookup.get("invoicedate")
        description_col = column_lookup.get("description")
        stock_col = column_lookup.get("stockcode")
        country_col = column_lookup.get("country")

        total_rows = 0
        missing_values = {column: 0 for column in columns}

        total_transaction_value = 0.0
        sales_value = 0.0
        cancelled_value = 0.0
        cancelled_rows = 0
        valid_sales_rows = 0
        total_quantity = 0.0

        product_revenue = {}
        product_quantity = {}
        country_revenue = {}
        monthly_revenue = {}

        def add_totals(target, grouped):
            for label, value in grouped.items():
                if pd.isna(label):
                    continue

                label = str(label).strip()

                if label:
                    target[label] = (
                        target.get(label, 0.0) + float(value)
                    )

        for batch in batches:
            if batch.empty:
                continue

            total_rows += len(batch)

            for column in batch.columns:
                missing_values[column] = (
                    missing_values.get(column, 0)
                    + int(batch[column].isna().sum())
                )

            if not quantity_col or not price_col:
                continue

            quantity = pd.to_numeric(
                batch[quantity_col],
                errors="coerce"
            )

            price = pd.to_numeric(
                batch[price_col],
                errors="coerce"
            )

            transaction_value = quantity * price

            total_transaction_value += float(
                transaction_value.sum()
            )

            cancelled = quantity.lt(0).fillna(False)

            if invoice_col:
                cancelled = cancelled | (
                    batch[invoice_col]
                    .astype("string")
                    .str.upper()
                    .str.startswith("C", na=False)
                )

            cancelled_rows += int(cancelled.sum())

            cancelled_value += float(
                transaction_value[cancelled].sum()
            )

            valid_sales = (
                ~cancelled
                & transaction_value.notna()
                & quantity.notna()
                & price.notna()
            )

            valid_sales_rows += int(valid_sales.sum())

            sales_value += float(
                transaction_value[valid_sales].sum()
            )

            total_quantity += float(
                quantity[valid_sales].sum()
            )

            product_col = description_col or stock_col

            if product_col:
                product_data = pd.DataFrame({
                    "product": batch[product_col].astype("string"),
                    "revenue": transaction_value,
                    "quantity": quantity
                })

                product_data = product_data[valid_sales]

                add_totals(
                    product_revenue,
                    product_data.groupby("product")["revenue"].sum()
                )

                add_totals(
                    product_quantity,
                    product_data.groupby("product")["quantity"].sum()
                )

            if country_col:
                country_data = pd.DataFrame({
                    "country": batch[country_col].astype("string"),
                    "revenue": transaction_value
                })

                country_data = country_data[valid_sales]

                add_totals(
                    country_revenue,
                    country_data.groupby("country")["revenue"].sum()
                )

            if date_col:
                dates = pd.to_datetime(
                    batch[date_col],
                    errors="coerce",
                    format="mixed"
                )

                monthly_data = pd.DataFrame({
                    "month": dates.dt.strftime("%Y-%m"),
                    "revenue": transaction_value
                })

                monthly_data = monthly_data[
                    valid_sales & monthly_data["month"].notna()
                ]

                add_totals(
                    monthly_revenue,
                    monthly_data.groupby("month")["revenue"].sum()
                )

        top_products = sorted(
            product_revenue.items(),
            key=lambda item: item[1],
            reverse=True
        )[:10]

        top_quantity_products = sorted(
            product_quantity.items(),
            key=lambda item: item[1],
            reverse=True
        )[:10]

        sorted_countries = sorted(
            country_revenue.items(),
            key=lambda item: item[1],
            reverse=True
        )

        country_results = [
            {
                "country": name,
                "revenue": round(value, 2),
                "percentage_of_sales": round(
                    value / sales_value * 100, 2
                ) if sales_value else 0
            }
            for name, value in sorted_countries[:10]
        ]

        analysis = {
            "dataset_name": dataset["name"],
            "total_rows_processed": total_rows,
            "registered_rows": dataset.get("row_count", "Unknown"),
            "columns": columns,
            "missing_values": missing_values,
            "total_transaction_value": round(
                total_transaction_value, 2
            ),
            "sales_value_excluding_cancellations": round(
                sales_value, 2
            ),
            "cancelled_transaction_value": round(
                cancelled_value, 2
            ),
            "cancelled_rows": cancelled_rows,
            "valid_sales_rows": valid_sales_rows,
            "total_quantity_sold": round(total_quantity, 2),

            "top_10_products_by_revenue": [
                {
                    "product": name,
                    "revenue": round(value, 2)
                }
                for name, value in top_products
            ],

            "top_10_products_by_quantity": [
                {
                    "product": name,
                    "quantity": round(value, 2)
                }
                for name, value in top_quantity_products
            ],

            "top_10_countries_by_revenue": country_results,

            "monthly_revenue": {
                month: round(value, 2)
                for month, value in sorted(monthly_revenue.items())
            }
        }

        client = genai.Client(
            api_key=os.environ["GEMINI_API_KEY"]
        )

        prompt = f"""
You are Demekaa AI Data Analyst.

The following statistics were calculated by Python
from the FULL dataset, not a sample.

DATASET ANALYSIS:
{json.dumps(analysis, default=str)}

PREVIOUS CONVERSATION:
{json.dumps(request.history[-6:], default=str)}

USER QUESTION:
{request.message}

INSTRUCTIONS:
1. Answer using the full-dataset calculations provided.
2. Never claim that only 100 rows were analysed.
3. Never invent figures.
4. Explain findings in simple language.
5. For country revenue, use the calculated percentage_of_sales.
6. Explain that country percentages are based on sales value
   excluding rows flagged as cancellations.
7. Explain that revenue is Quantity multiplied by Price.
8. Distinguish total transaction value from sales value.
9. If a requested calculation is not provided, say so clearly.
10. Use tables where helpful.
11. Do not claim a chart has been generated.
    Chart generation is handled separately.
"""

        result = client.models.generate_content(
            model="gemini-3.5-flash-lite",
            contents=prompt
        )

        return {
            "message": "Full dataset analysis completed successfully",
            "answer": result.text
        }

    except HTTPException:
        raise

    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=str(e)
        )

@app.post("/chart")
def generate_chart(
    request: ChartRequest,
    current_user=Depends(get_current_user)
):
    try:
        supabase = get_supabase()

        response = (
            supabase.table("datasets")
            .select("*")
            .eq("id", request.dataset_id)
            .eq("user_id", current_user.id)
            .limit(1)
            .execute()
        )

        if not response.data:
            raise HTTPException(status_code=404, detail="Dataset not found")

        dataset = response.data[0]
        columns = dataset.get("columns", [])

        client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])

        prompt = f"""
You are an expert data analyst.

User request: {request.message}

Dataset columns: {json.dumps(columns)}

Choose the most suitable chart configuration.

Rules:
- Use only column names supplied above.
- Follow the requested chart type: pie, bar or line.
- Use a date or month column for time trends.
- Use a numeric column for y_column.
- For a yearly distribution from monthly data, use the date/month column
  as x_column. The application will group the records by year.

Return ONLY valid JSON:
{{
    "chart_type": "bar",
    "x_column": "Category",
    "y_column": "Sales",
    "title": "Sales by Category"
}}
"""

        result = client.models.generate_content(
            model="gemini-3.5-flash-lite",
            contents=prompt
        )

        response_text = result.text.strip()
        response_text = response_text.replace("```json", "").replace("```", "").strip()
        chart_config = json.loads(response_text)

        user_message = request.message.lower()

        if "pie" in user_message:
            chart_config["chart_type"] = "pie"
        elif "bar" in user_message:
            chart_config["chart_type"] = "bar"
        elif "line" in user_message:
            chart_config["chart_type"] = "line"

        chart_type = chart_config.get("chart_type", "bar")
        x_column = chart_config.get("x_column")
        y_column = chart_config.get("y_column")
        title = chart_config.get("title", "Dataset Chart")

        if chart_type not in ["pie", "bar", "line"]:
            raise HTTPException(status_code=400, detail="Unsupported chart type")

        if "by year" in user_message:
            date_columns = [
                column for column in columns
                if "month" in column.lower() or "date" in column.lower()
            ]

            if date_columns:
                x_column = date_columns[0]

        if x_column not in columns or y_column not in columns:
            raise HTTPException(
                status_code=400,
                detail="The selected chart columns were not found in the dataset"
            )

        group_by_year = (
            chart_type == "pie"
            and (
                "by year" in user_message
                or "month" in x_column.lower()
                or "date" in x_column.lower()
            )
        )

        totals = {}
        maximum_labels = 500

        if dataset.get("storage_path"):
            batches = iter_stored_batches(
                supabase,
                dataset["storage_path"],
                dataset["name"],
                dataset["file_type"]
            )
        else:
            old_df = pd.DataFrame(dataset.get("data", []))

            def old_batches():
                for start in range(0, len(old_df), 5000):
                    yield old_df.iloc[start:start + 5000]

            batches = old_batches()

        for batch in batches:
            if x_column not in batch.columns or y_column not in batch.columns:
                continue

            numeric_values = pd.to_numeric(
                batch[y_column],
                errors="coerce"
            )

            if group_by_year:
                dates = pd.to_datetime(
                    batch[x_column],
                    errors="coerce",
                    format="mixed"
                )

                labels_for_batch = dates.dt.year.astype("Int64").astype("string")
            else:
                labels_for_batch = batch[x_column].astype("string")

            for label, value in zip(labels_for_batch, numeric_values):
                if pd.isna(label) or pd.isna(value):
                    continue

                label = str(label).strip()

                if not label:
                    continue

                if label not in totals and len(totals) >= maximum_labels:
                    raise HTTPException(
                        status_code=400,
                        detail=(
                            "This chart has more than 500 distinct categories. "
                            "Please choose a date, year, or a column with fewer categories."
                        )
                    )

                totals[label] = totals.get(label, 0) + float(value)

        if not totals:
            raise HTTPException(
                status_code=400,
                detail="No valid numeric data was found for these chart columns"
            )

        labels = list(totals.keys())
        values = [round(value, 2) for value in totals.values()]

        return {
            "chart_type": chart_type,
            "title": title,
            "labels": labels,
            "values": values
        }

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.get("/cleaning-report/{dataset_id}")
def cleaning_report(
    dataset_id: str,
    current_user=Depends(get_current_user)
):
    import sqlite3
    import hashlib

    temporary_db = None
    connection = None

    try:
        supabase = get_supabase()

        response = (
            supabase.table("datasets")
            .select("*")
            .eq("id", dataset_id)
            .eq("user_id", current_user.id)
            .limit(1)
            .execute()
        )

        if not response.data:
            raise HTTPException(status_code=404, detail="Dataset not found")

        dataset = response.data[0]
        columns = dataset.get("columns", [])

        if dataset.get("storage_path"):
            batches = iter_stored_batches(
                supabase,
                dataset["storage_path"],
                dataset["name"],
                dataset["file_type"]
            )
        else:
            old_df = pd.DataFrame(dataset.get("data", []))

            def old_batches():
                for start in range(0, len(old_df), 5000):
                    yield old_df.iloc[start:start + 5000]

            batches = old_batches()

        missing_values = {column: 0 for column in columns}
        blank_cells = {column: 0 for column in columns}
        mixed_types = {column: set() for column in columns}
        date_issues = {}

        row_count = 0
        duplicate_rows = 0

        temporary_db = tempfile.NamedTemporaryFile(
            delete=False,
            suffix=".sqlite"
        )
        temporary_db.close()

        connection = sqlite3.connect(temporary_db.name)
        connection.execute(
            "CREATE TABLE seen_rows (row_hash TEXT PRIMARY KEY)"
        )

        for batch in batches:
            if batch.empty:
                continue

            row_count += len(batch)

            for column in batch.columns:
                if column not in missing_values:
                    missing_values[column] = 0
                    blank_cells[column] = 0
                    mixed_types[column] = set()

                missing_values[column] += int(batch[column].isna().sum())

                blank_cells[column] += int(
                    batch[column]
                    .astype("string")
                    .str.strip()
                    .eq("")
                    .sum()
                )

                types_found = (
                    batch[column]
                    .dropna()
                    .map(lambda value: type(value).__name__)
                    .unique()
                    .tolist()
                )

                mixed_types[column].update(types_found)

                if "date" in column.lower() or "month" in column.lower():
                    values = batch[column].dropna().astype(str).str.strip()
                    values = values[values != ""]

                    if not values.empty:
                        parsed = pd.to_datetime(
                            values,
                            errors="coerce",
                            format="mixed"
                        )

                        invalid_count = int(parsed.isna().sum())

                        if invalid_count:
                            date_issues[column] = (
                                date_issues.get(column, 0) + invalid_count
                            )

            for row in batch.to_dict(orient="records"):
                row_text = json.dumps(
                    row,
                    sort_keys=True,
                    default=str
                )
                row_hash = hashlib.sha256(
                    row_text.encode("utf-8")
                ).hexdigest()

                cursor = connection.execute(
                    "INSERT OR IGNORE INTO seen_rows (row_hash) VALUES (?)",
                    (row_hash,)
                )

                if cursor.rowcount == 0:
                    duplicate_rows += 1

        connection.commit()

        mixed_type_columns = {
            column: sorted(list(types))
            for column, types in mixed_types.items()
            if len(types) > 1
        }

        return {
            "message": "Dataset inspection completed",
            "dataset_name": dataset["name"],
            "row_count": row_count,
            "column_count": len(columns),
            "missing_values": missing_values,
            "blank_cells": blank_cells,
            "duplicate_rows": duplicate_rows,
            "mixed_type_columns": mixed_type_columns,
            "date_issues": date_issues
        }

    except HTTPException:
        raise

    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

    finally:
        if connection is not None:
            connection.close()

        if temporary_db is not None and os.path.exists(temporary_db.name):
            os.remove(temporary_db.name)



@app.post("/clean-dataset")
def clean_dataset(
    request: CleaningRequest,
    current_user=Depends(get_current_user)
):
    temporary_path = None
    duplicate_db = None
    connection = None
    temporary_file = None

    try:
        import csv
        import hashlib
        import sqlite3

        supabase = get_supabase()

        response = (
            supabase.table("datasets")
            .select("*")
            .eq("id", request.dataset_id)
            .eq("user_id", current_user.id)
            .limit(1)
            .execute()
        )

        if not response.data:
            raise HTTPException(status_code=404, detail="Dataset not found")

        dataset = response.data[0]
        strategy = request.missing_strategy.lower()

        if strategy not in ["none", "drop"]:
            raise HTTPException(
                status_code=400,
                detail="Mean, median and mode are not enabled yet."
            )

        if dataset.get("storage_path"):
            batches = iter_stored_batches(
                supabase,
                dataset["storage_path"],
                dataset["name"],
                dataset["file_type"]
            )
        else:
            old_df = pd.DataFrame(dataset.get("data", []))

            def old_batches():
                for start in range(0, len(old_df), 5000):
                    yield old_df.iloc[start:start + 5000]

            batches = old_batches()

        duplicate_db = tempfile.NamedTemporaryFile(
            delete=False,
            suffix=".sqlite"
        )
        duplicate_db.close()

        connection = sqlite3.connect(duplicate_db.name)

        connection.execute(
            "CREATE TABLE seen_rows (row_hash TEXT PRIMARY KEY)"
        )

        temporary_path = tempfile.mktemp(suffix=".csv.gz")

        temporary_file = gzip.open(
            temporary_path,
            mode="wt",
            encoding="utf-8-sig",
            newline="",
            compresslevel=6
        )

        writer = None
        columns = dataset.get("columns", [])

        original_rows = 0
        cleaned_rows = 0
        duplicates_found = 0
        missing_before = 0
        missing_after = 0

        for batch in batches:
            if batch.empty:
                continue

            original_rows += len(batch)

            batch = batch.replace(r"^\s*$", pd.NA, regex=True)

            missing_before += int(batch.isna().sum().sum())

            if writer is None:
                columns = list(batch.columns)

                writer = csv.DictWriter(
                    temporary_file,
                    fieldnames=columns,
                    extrasaction="ignore"
                )

                writer.writeheader()

            for row in batch.to_dict(orient="records"):

                row_text = json.dumps(
                    row,
                    sort_keys=True,
                    default=str
                )

                row_hash = hashlib.sha256(
                    row_text.encode("utf-8")
                ).hexdigest()

                if request.remove_duplicates:
                    cursor = connection.execute(
                        "INSERT OR IGNORE INTO seen_rows (row_hash) VALUES (?)",
                        (row_hash,)
                    )

                    if cursor.rowcount == 0:
                        duplicates_found += 1
                        continue

                if strategy == "drop" and any(
                    pd.isna(value) for value in row.values()
                ):
                    continue

                missing_after += sum(
                    1 for value in row.values() if pd.isna(value)
                )

                writer.writerow({
                    key: "" if pd.isna(value) else value
                    for key, value in row.items()
                })

                cleaned_rows += 1

        temporary_file.close()
        temporary_file = None

        connection.commit()
        connection.close()
        connection = None

        if writer is None:
            raise HTTPException(
                status_code=400,
                detail="The dataset contains no rows to clean"
            )

        compressed_size = os.path.getsize(temporary_path)
        maximum_size = 50 * 1024 * 1024

        if compressed_size > maximum_size:
            raise HTTPException(
                status_code=413,
                detail=(
                    "The cleaned file is still larger than Supabase's "
                    "50 MB limit, even after compression. "
                    "We will need to split it into smaller files."
                )
            )

        cleaned_name = (
            "Cleaned_"
            + dataset["name"].rsplit(".", 1)[0]
            + ".csv.gz"
        )

        storage_path = (
            f"{current_user.id}/cleaned/{uuid.uuid4()}_{cleaned_name}"
        )

        with open(temporary_path, "rb") as file:
            supabase.storage.from_("datasets").upload(
                storage_path,
                file,
                file_options={
                    "content-type": "application/gzip",
                    "upsert": "false"
                }
            )

        saved = supabase.table("datasets").insert({
            "user_id": current_user.id,
            "name": cleaned_name,
            "file_type": "csv.gz",
            "columns": columns,
            "row_count": cleaned_rows,
            "data": [],
            "storage_path": storage_path,
            "sheet_names": []
        }).execute()

        if not saved.data:
            raise HTTPException(
                status_code=500,
                detail="Cleaned file uploaded but dataset registration failed"
            )

        return {
            "message": "Dataset cleaned and compressed successfully",
            "original_dataset_id": request.dataset_id,
            "cleaned_dataset_id": saved.data[0]["id"],
            "original_rows": original_rows,
            "cleaned_rows": cleaned_rows,
            "duplicates_found": duplicates_found,
            "duplicates_removed": duplicates_found,
            "missing_cells_before": missing_before,
            "missing_cells_after": missing_after,
            "compressed_size_mb": round(compressed_size / (1024 * 1024), 2),
            "cleaned_dataset_name": cleaned_name
        }

    except HTTPException:
        raise

    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

    finally:
        if temporary_file is not None:
            temporary_file.close()

        if connection is not None:
            connection.close()

        if duplicate_db is not None and os.path.exists(duplicate_db.name):
            os.remove(duplicate_db.name)

        if temporary_path and os.path.exists(temporary_path):
            os.remove(temporary_path)



@app.get("/download-cleaned/{dataset_id}")
def download_cleaned_dataset(
    dataset_id: str,
    file_format: str = "csv",
    current_user=Depends(get_current_user)
):
    import csv
    import shutil
    from openpyxl import Workbook
    from starlette.background import BackgroundTask
    from fastapi.responses import FileResponse

    source_path = None
    output_path = None

    def cleanup_files():
        for path in [source_path, output_path]:
            if path and os.path.exists(path):
                os.remove(path)

    try:
        if file_format not in ["csv", "xlsx"]:
            raise HTTPException(
                status_code=400,
                detail="Choose csv or xlsx"
            )

        supabase = get_supabase()

        response = (
            supabase.table("datasets")
            .select("*")
            .eq("id", dataset_id)
            .eq("user_id", current_user.id)
            .limit(1)
            .execute()
        )

        if not response.data:
            raise HTTPException(status_code=404, detail="Dataset not found")

        dataset = response.data[0]
        dataset_name = dataset["name"]

        if dataset_name.lower().endswith(".csv.gz"):
            original_name = dataset_name[:-7]
        else:
            original_name = os.path.splitext(dataset_name)[0]

        if dataset.get("storage_path"):
            source_path = download_storage_file(
                supabase,
                dataset["storage_path"],
                dataset["name"]
            )

        if file_format == "csv":
            output_file = tempfile.NamedTemporaryFile(
                delete=False,
                suffix=".csv"
            )
            output_file.close()
            output_path = output_file.name

            if source_path:
                if dataset["name"].lower().endswith(".gz"):
                    with gzip.open(source_path, "rb") as compressed:
                        with open(output_path, "wb") as output:
                            shutil.copyfileobj(compressed, output)
                else:
                    shutil.copyfile(source_path, output_path)
            else:
                with open(
                    output_path,
                    "w",
                    newline="",
                    encoding="utf-8-sig"
                ) as output:
                    rows = dataset.get("data", [])
                    if rows:
                        writer = csv.DictWriter(
                            output,
                            fieldnames=dataset.get("columns", [])
                        )
                        writer.writeheader()
                        writer.writerows(rows)

            return FileResponse(
                output_path,
                media_type="text/csv",
                filename=f"{original_name}.csv",
                background=BackgroundTask(cleanup_files)
            )

        workbook = Workbook(write_only=True)
        data_sheet = workbook.create_sheet("Cleaned Data")
        chart_sheet = workbook.create_sheet("Visualisations")

        columns = dataset.get("columns", [])

        if source_path and dataset["name"].lower().endswith(".gz"):
            input_file = gzip.open(
                source_path,
                "rt",
                encoding="utf-8-sig",
                newline=""
            )
        elif source_path:
            input_file = open(
                source_path,
                "r",
                encoding="utf-8-sig",
                newline=""
            )
        else:
            input_file = None

        category_totals = {}
        numeric_column = None
        maximum_categories = 100

        def excel_value(value):
            if value is None or value == "":
                return None

            try:
                number = float(str(value).replace(",", ""))

                if number.is_integer():
                    return int(number)

                return number
            except (ValueError, TypeError):
                return value

        try:
            if input_file:
                reader = csv.DictReader(input_file)
                columns = reader.fieldnames or columns
                data_sheet.append(columns)

                for row in reader:
                    values = [
                        excel_value(row.get(column))
                        for column in columns
                    ]
                    data_sheet.append(values)

                    if len(columns) >= 2:
                        category = str(row.get(columns[0], "")).strip()
                        if not category:
                            continue

                        if numeric_column is None:
                            for column in columns[1:]:
                                try:
                                    float(
                                        str(row.get(column, "")).replace(",", "")
                                    )
                                    numeric_column = column
                                    break
                                except (ValueError, TypeError):
                                    continue

                        if numeric_column:
                            try:
                                number = float(
                                    str(row.get(numeric_column, "")).replace(",", "")
                                )

                                if category in category_totals:
                                    category_totals[category] += number
                                elif len(category_totals) < maximum_categories:
                                    category_totals[category] = number
                                else:
                                    category_totals["Other"] = (
                                        category_totals.get("Other", 0) + number
                                    )
                            except (ValueError, TypeError):
                                pass

            else:
                data_sheet.append(columns)

                for row in dataset.get("data", []):
                    values = [
                        excel_value(row.get(column))
                        for column in columns
                    ]
                    data_sheet.append(values)

                    if len(columns) >= 2:
                        category = str(row.get(columns[0], "")).strip()
                        if not category:
                            continue

                        if numeric_column is None:
                            for column in columns[1:]:
                                try:
                                    float(
                                        str(row.get(column, "")).replace(",", "")
                                    )
                                    numeric_column = column
                                    break
                                except (ValueError, TypeError):
                                    continue

                        if numeric_column:
                            try:
                                number = float(
                                    str(row.get(numeric_column, "")).replace(",", "")
                                )

                                if category in category_totals:
                                    category_totals[category] += number
                                elif len(category_totals) < maximum_categories:
                                    category_totals[category] = number
                                else:
                                    category_totals["Other"] = (
                                        category_totals.get("Other", 0) + number
                                    )
                            except (ValueError, TypeError):
                                pass

        finally:
            if input_file:
                input_file.close()

        chart_sheet.append(["Category", numeric_column or "Value"])

        for category, total in category_totals.items():
            chart_sheet.append([category, total])

        if category_totals:
            data = Reference(
                chart_sheet,
                min_col=2,
                min_row=1,
                max_row=len(category_totals) + 1
            )

            categories = Reference(
                chart_sheet,
                min_col=1,
                min_row=2,
                max_row=len(category_totals) + 1
            )

            bar_chart = BarChart()
            bar_chart.title = f"{numeric_column} by Category"
            bar_chart.add_data(data, titles_from_data=True)
            bar_chart.set_categories(categories)
            chart_sheet.add_chart(bar_chart, "D2")

            line_chart = LineChart()
            line_chart.title = f"{numeric_column} Trend"
            line_chart.add_data(data, titles_from_data=True)
            line_chart.set_categories(categories)
            chart_sheet.add_chart(line_chart, "D20")

            pie_chart = PieChart()
            pie_chart.title = f"{numeric_column} Distribution"
            pie_chart.add_data(data, titles_from_data=True)
            pie_chart.set_categories(categories)
            chart_sheet.add_chart(pie_chart, "D38")
        else:
            chart_sheet.append(
                ["No suitable numeric data was found for charts."]
            )

        output_file = tempfile.NamedTemporaryFile(
            delete=False,
            suffix=".xlsx"
        )
        output_file.close()
        output_path = output_file.name

        workbook.save(output_path)

        return FileResponse(
            output_path,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=f"{original_name}.xlsx",
            background=BackgroundTask(cleanup_files)
        )

    except HTTPException:
        cleanup_files()
        raise

    except Exception as e:
        cleanup_files()
        raise HTTPException(status_code=500, detail=str(e))


class PromiseCreateRequest(BaseModel):
    commitment: str
    responsible_person: str = ""
    due_date: str = ""
    source_type: str = "manual"
    source_reference: str = ""
    source_excerpt: str = ""
    reminder_at: str = ""


class PromiseUpdateRequest(BaseModel):
    status: str = ""
    commitment: str = ""
    responsible_person: str = ""
    due_date: str = ""
    reminder_at: str = ""


class PromiseExtractRequest(BaseModel):
    source_text: str
    source_type: str = "transcript"
    source_reference: str = ""


def _promise_due_status(row):
    status = row.get("status", "pending")
    if status == "pending" and row.get("due_date"):
        try:
            if datetime.fromisoformat(row["due_date"][:10]).date() < datetime.utcnow().date():
                return "overdue"
        except Exception:
            pass
    return status


@app.get("/promises")
async def list_promises(current_user=Depends(get_current_user)):
    admin = get_supabase_admin()
    rows = admin.table("promise_tracker").select("*").eq("user_id", current_user.id).order("created_at", desc=True).limit(300).execute().data or []
    for row in rows:
        row["display_status"] = _promise_due_status(row)
    return {"promises": rows}


@app.post("/promises")
async def create_promise(data: PromiseCreateRequest, current_user=Depends(get_current_user)):
    commitment = data.commitment.strip()
    if not commitment:
        raise HTTPException(status_code=400, detail="Enter the commitment before saving.")
    if data.due_date:
        try: datetime.fromisoformat(data.due_date[:10])
        except Exception: raise HTTPException(status_code=400, detail="Use YYYY-MM-DD for the due date.")
    row = {
        "user_id": current_user.id,
        "commitment": commitment,
        "responsible_person": data.responsible_person.strip(),
        "due_date": data.due_date[:10] or None,
        "source_type": data.source_type,
        "source_reference": data.source_reference.strip(),
        "source_excerpt": data.source_excerpt.strip(),
        "status": "pending",
        "reminder_at": data.reminder_at or None
    }
    result = get_supabase_admin().table("promise_tracker").insert(row).execute()
    saved = result.data[0] if result.data else row
    saved["display_status"] = _promise_due_status(saved)
    return {"status": "saved", "promise": saved}


@app.patch("/promises/{promise_id}")
async def update_promise(promise_id: str, data: PromiseUpdateRequest, current_user=Depends(get_current_user)):
    allowed = {"pending", "completed"}
    changes = {}
    if data.status:
        if data.status not in allowed:
            raise HTTPException(status_code=400, detail="Status must be pending or completed.")
        changes["status"] = data.status
    for field in ("commitment", "responsible_person", "due_date", "reminder_at"):
        value = getattr(data, field)
        if value:
            changes[field] = value[:10] if field == "due_date" else value
    changes["updated_at"] = datetime.utcnow().isoformat() + "Z"
    admin = get_supabase_admin()
    result = admin.table("promise_tracker").update(changes).eq("id", promise_id).eq("user_id", current_user.id).execute()
    if not result.data:
        raise HTTPException(status_code=404, detail="Promise not found.")
    row = result.data[0]
    row["display_status"] = _promise_due_status(row)
    return {"status": "updated", "promise": row}


@app.delete("/promises/{promise_id}")
async def delete_promise(promise_id: str, current_user=Depends(get_current_user)):
    result = get_supabase_admin().table("promise_tracker").delete().eq("id", promise_id).eq("user_id", current_user.id).execute()
    if not result.data:
        raise HTTPException(status_code=404, detail="Promise not found.")
    return {"status": "deleted"}


@app.post("/promises/{promise_id}/follow-up-draft")
async def promise_follow_up_draft(promise_id: str, current_user=Depends(get_current_user)):
    admin = get_supabase_admin()
    result = admin.table("promise_tracker").select("*").eq("id", promise_id).eq("user_id", current_user.id).limit(1).execute()
    if not result.data:
        raise HTTPException(status_code=404, detail="Promise not found.")
    row = result.data[0]
    if _promise_due_status(row) != "overdue":
        raise HTTPException(status_code=400, detail="A follow-up draft is available when a commitment is overdue.")
    try:
        client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])
        prompt = "Write a brief, polite, professional follow-up email about this overdue commitment. Do not accuse or invent details. Return ONLY JSON with subject and body.\nCommitment: " + row.get("commitment", "") + "\nResponsible person: " + row.get("responsible_person", "") + "\nDue date: " + str(row.get("due_date", "")) + "\nEvidence: " + row.get("source_excerpt", "")
        generated = client.models.generate_content(model="gemini-3.5-flash-lite", contents=prompt)
        raw = (generated.text or "").strip()
        if raw.startswith("```"): raw = raw.replace("```json", "", 1).replace("```", "").strip()
        a, b = raw.find("{"), raw.rfind("}")
        draft = json.loads(raw[a:b+1])
        return {"subject": str(draft.get("subject", "Follow-up on pending commitment")), "body": str(draft.get("body", ""))}
    except Exception as exc:
        print("Promise follow-up draft failed:", str(exc))
        raise HTTPException(status_code=502, detail="Could not prepare the follow-up draft.")


@app.post("/promises/extract")
async def extract_promises(data: PromiseExtractRequest, current_user=Depends(get_current_user)):
    source = data.source_text.strip()
    if len(source) < 20:
        raise HTTPException(status_code=400, detail="Paste a longer email or transcript first.")
    if len(source) > 30000:
        source = source[:30000]
    try:
        client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])
        prompt = """Identify explicit commitments or promises made in the source text. Do not infer vague intentions. Return ONLY JSON: {"commitments":[{"commitment":"","responsible_person":"","due_date":"YYYY-MM-DD or empty","evidence":"short exact supporting excerpt"}]}. If no clear commitment exists, return an empty list. Do not invent names or dates.
SOURCE:
""" + source
        result = client.models.generate_content(model="gemini-3.5-flash-lite", contents=prompt)
        raw = (result.text or "").strip()
        if raw.startswith("```"): raw = raw.replace("```json", "", 1).replace("```", "").strip()
        a, b = raw.find("{"), raw.rfind("}")
        if a < 0 or b < a: raise ValueError("AI did not return valid JSON")
        commitments = json.loads(raw[a:b+1]).get("commitments", [])
        clean = []
        for item in commitments[:30]:
            if not isinstance(item, dict) or not str(item.get("commitment", "")).strip(): continue
            due = str(item.get("due_date") or "").strip()
            if due and not re.fullmatch(r"\d{4}-\d{2}-\d{2}", due): due = ""
            clean.append({"commitment": str(item.get("commitment", "")).strip(), "responsible_person": str(item.get("responsible_person", "")).strip(), "due_date": due, "evidence": str(item.get("evidence", "")).strip()})
        return {"commitments": clean, "source_type": data.source_type, "source_reference": data.source_reference}
    except HTTPException:
        raise
    except Exception as exc:
        print("Promise extraction failed:", str(exc))
        raise HTTPException(status_code=502, detail="Could not extract commitments. You can add one manually.")


def _run_promise_reminders():
    """Mark overdue promises and send due reminders from the existing five-minute cron."""
    try:
        admin = get_supabase_admin()
        now = datetime.utcnow()
        rows = admin.table("promise_tracker").select("*").eq("status", "pending").limit(500).execute().data or []
        sent = 0
        for row in rows:
            due = row.get("due_date")
            reminder = row.get("reminder_at")
            due_dt = None
            try:
                if reminder: due_dt = datetime.fromisoformat(reminder.replace("Z", "+00:00")).replace(tzinfo=None)
                elif due: due_dt = datetime.fromisoformat(due[:10])
            except Exception: pass
            if not due_dt or due_dt > now or row.get("reminder_sent_at"): continue
            body = row.get("commitment", "A promise is due")
            if due and datetime.fromisoformat(due[:10]).date() < now.date(): body = "OVERDUE: " + body
            _send_background_push(admin, row["user_id"], "D-Assist Promise Tracker reminder", body, None)
            admin.table("promise_tracker").update({"reminder_sent_at": now.isoformat() + "Z", "updated_at": now.isoformat() + "Z"}).eq("id", row["id"]).execute()
            sent += 1
        print("PROMISE_REMINDERS_RESULT", json.dumps({"reminders_sent": sent}))
    except Exception as exc:
        print("Promise reminder job failed:", str(exc))


@app.get("/sw.js")
def root_service_worker():
    """Serve the PWA worker at origin root so it can control /app and all app routes."""
    return FileResponse(
        "static/sw.js",
        media_type="application/javascript",
        headers={"Service-Worker-Allowed": "/", "Cache-Control": "no-cache"}
    )


@app.get("/app", response_class=HTMLResponse)
def chat_page():
    return """
    <!DOCTYPE html>
    <html>
   <head>
    <title>D-Assist</title>
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <link rel="manifest" href="/static/manifest.json">
    <meta name="theme-color" content="#172554">
    <link rel="apple-touch-icon" href="/static/icons/icon-192.png">
        <style>
            body {
                font-family: Arial, sans-serif;
                background: #f4f6f8;
                margin: 0;
                padding: 20px;
            }
            .container {
                max-width: 650px;
                margin: 30px auto;
                background: white;
                padding: 20px;
                border-radius: 12px;
            }
            h2 { color: #183b56; }
            input, button {
                width: 100%;
                box-sizing: border-box;
                padding: 13px;
                margin: 8px 0;
                border-radius: 7px;
                font-size: 15px;
            }
            input { border: 1px solid #ccc; }
            button {
                background: #183b56;
                color: white;
                border: none;
                cursor: pointer;
            }
            #chat {
                min-height: 220px;
                padding: 12px;
                background: #f4f6f8;
                border-radius: 8px;
                white-space: pre-wrap;
                overflow-wrap: anywhere;
            }
            .user { color: #183b56; margin: 12px 0; }
            .ai { color: #187044; margin: 12px 0; }
        </style>
    </head>
    <body>
        <div id="startup-screen" style="position:fixed; inset:0; z-index:10000; background:#172554; color:white; display:flex; flex-direction:column; align-items:center; justify-content:center; font-family:Arial,sans-serif;">
            <div style="font-size:34px; font-weight:700; letter-spacing:0.5px;">D-Assist</div>
            <p id="startup-message" style="margin-top:12px; color:#dbeafe;">Preparing your workspace...</p>
            <div id="startup-loader" style="width:150px; height:4px; background:#475569; border-radius:8px; overflow:hidden; margin-top:10px;"><div style="width:45%; height:100%; background:#ffffff; border-radius:8px; animation:dassist-loading 1.2s ease-in-out infinite alternate;"></div></div>
            <button id="startup-retry" type="button" onclick="retryAuthSession()" style="display:none;margin-top:18px;width:auto;background:#fff;color:#172554;padding:10px 18px;">Retry connection</button>
        </div>
        <style>
            @keyframes dassist-loading { from { transform:translateX(-35%); } to { transform:translateX(145%); } }
            .app-tabs { display:flex; gap:8px; flex-wrap:wrap; max-width:1050px; margin:18px auto; padding-bottom:72px; }
            .app-tab { width:auto; flex:1 1 150px; margin:0; padding:12px 14px; background:#e2e8f0; color:#183b56; border:1px solid #cbd5e1; font-weight:600; }
            .app-tab.active { background:#183b56; color:white; border-color:#183b56; }
            .settings-launcher { position:fixed !important; right:18px; bottom:18px; z-index:2147483000; width:54px; height:54px; border-radius:50%; padding:0; margin:0; display:flex; align-items:center; justify-content:center; background:#183b56; color:#fff; box-shadow:0 5px 18px rgba(0,0,0,.22); }
            .settings-launcher svg { width:25px; height:25px; }
            body[data-theme="dark"] { background:#101827; color:#e5e7eb; }
            body[data-theme="dark"] .container { background:#1f2937; color:#e5e7eb; border:1px solid #374151; }
            body[data-theme="dark"] h2, body[data-theme="dark"] h3, body[data-theme="dark"] label { color:#e5e7eb; }
            body[data-theme="dark"] #chat, body[data-theme="dark"] input, body[data-theme="dark"] textarea, body[data-theme="dark"] select { background:#111827; color:#f9fafb; border-color:#4b5563; }
            body[data-theme="dark"] .app-tab { background:#263449; color:#e5e7eb; border-color:#475569; }
            body[data-theme="dark"] .app-tab.active { background:#2563eb; color:white; }
            body[data-theme="dark"] #settings-panel section { background:#111827; border-color:#475569 !important; }
            body[data-theme="light"] { background:#f4f6f8; color:#172033; }
            .gmail-extraction-result { margin-top:12px; padding:12px; background:#f4f6f8; color:#172033; border:1px solid #cbd5e1; border-radius:8px; }
            .gmail-extraction-result p, .gmail-extraction-result div { color:inherit; }
            body[data-theme="dark"] .gmail-extraction-result { background:#111827 !important; color:#f9fafb !important; border-color:#475569 !important; }
            body[data-theme="dark"] .gmail-extraction-result p, body[data-theme="dark"] .gmail-extraction-result div { color:#f9fafb !important; }
            @media (max-width:600px) { body { padding:10px 10px 82px; } .app-tab { flex-basis:100%; } .settings-launcher { right:16px; bottom:16px; } }
        </style>

        <!-- LOGIN / SIGNUP SCREEN -->
        <div id="auth-screen" style="
            position:fixed; inset:0; z-index:9999; background:#f4f6f8;
            display:flex; align-items:center; justify-content:center; padding:20px;
        ">
            <div style="background:white; padding:25px; border-radius:12px; width:100%; max-width:400px; box-sizing:border-box;">
                <h2 style="margin-top:0;">D-Assist</h2>
                <p id="auth-description">Log in to continue to your workspace.</p>
                <form id="auth-form">
                    <label for="auth-email">Email address</label>
                    <input id="auth-email" type="email" autocomplete="email" required>
                    <label for="auth-password">Password</label>
                    <input id="auth-password" type="password" autocomplete="current-password" minlength="6" required>
                    <button id="auth-submit" type="submit">Log In</button>
                </form>
                <div style="display:flex; align-items:center; gap:10px; margin:14px 0;">
                    <span style="flex:1; height:1px; background:#ddd;"></span>
                    <span style="color:#666; font-size:13px;">OR</span>
                    <span style="flex:1; height:1px; background:#ddd;"></span>
                </div>
                <button type="button" onclick="window.location.href='/auth/google/login'" style="background:#fff; color:#183b56; border:1px solid #cbd5e1;">
                    Continue with Google
                </button>
                <p id="auth-message" role="status" aria-live="polite"></p>
                <p><a href="#" id="auth-toggle">Create an account</a></p>
            </div>
        </div>

        <div id="app-content" style="display:none;">
        <div class="app-tabs" role="tablist" aria-label="D-Assist sections">
            <button type="button" class="app-tab active" id="tab-data" role="tab" aria-selected="true" onclick="switchAppTab('data')">Data Analysis</button>
            <button type="button" class="app-tab" id="tab-gmail" role="tab" aria-selected="false" onclick="switchAppTab('gmail')">Gmail Assistant</button>
            <button type="button" class="app-tab" id="tab-meetings" role="tab" aria-selected="false" onclick="switchAppTab('meetings')">Meetings &amp; Transcripts</button>
            <button type="button" class="app-tab" id="tab-promises" role="tab" aria-selected="false" onclick="switchAppTab('promises')">Promise Tracker</button>
        </div>
        <div class="container" id="data-analysis">
            <div style="display:flex; justify-content:space-between; align-items:center; gap:12px; flex-wrap:wrap;">
                <h2>D-Assist</h2>
                <button type="button" onclick="logOut()" style="width:auto; padding:9px 14px;">Log Out</button>
            </div>
            <p>Ask questions about your uploaded dataset.</p>

            <label>Upload your dataset</label>
<input type="file" id="file" accept=".csv,.xlsx">
<input type="hidden" id="dataset">
<button onclick="uploadFile()">Upload Dataset</button>

<div id="upload-status" style="margin: 15px 0;">
    <div id="upload-progress-track" style="
        display: none;
        width: 100%;
        height: 18px;
        background: #e5e7eb;
        border-radius: 20px;
        overflow: hidden;
    ">
        <div id="upload-progress-fill" style="
            width: 0%;
            height: 100%;
            background: #187044;
            border-radius: 20px;
            transition: width 0.2s ease;
        "></div>
    </div>

    <p id="upload-progress-text" style="
        font-weight: bold;
        text-align: center;
        margin-top: 8px;
    "></p>
</div>

<hr>
<h3>Dataset Cleaning</h3>

<button onclick="inspectDataset()">Inspect Dataset</button>

<div id="cleaning-report"></div>

<label>How should missing values be handled?</label>
<select id="missing-strategy">
    <option value="none">Leave missing values unchanged</option>
    <option value="drop">Remove rows with missing values</option>
</select>

<button onclick="cleanDataset()">Clean Dataset</button>

<div id="cleaning-result"></div>
<hr>
            <div id="chat">Your AI assistant is ready. Ask a question.</div>
<div id="chart-container" style="position: relative; width: 100%; max-width: 600px; height: 350px; margin: 20px auto;">
    <canvas id="chart"></canvas>
</div>
            <textarea id="message" placeholder="Ask a question about your data..." rows="3"></textarea>
            <button onclick="sendMessage()">Send Message</button>
        </div>


<!-- GMAIL ASSISTANT -->

<div class="container" id="gmail-assistant" role="tabpanel" aria-labelledby="tab-gmail" style="display:none;">

  <h2>Gmail Assistant</h2>

  <p>Connect your Gmail account to search, read and summarise emails with AI.</p>

  <button type="button" onclick="connectGmail()">
    Connect Gmail
  </button>

  <div id="gmail-status" style="margin: 12px 0;"></div>

  <hr>

  <h3>Search Emails</h3>

  <input
    type="text"
    id="gmail-query"
    placeholder="Search emails (e.g. in:inbox)"
  >

  <button type="button" onclick="searchGmail()">
    Search Emails
  </button>

  <div id="gmail-results" style="margin-top: 15px;"></div>

  <hr>

  <div id="gmail-email-view"></div>

  <div id="gmail-analysis" style="margin-top: 15px;"></div>
  
<hr>

<h3>Meeting Invitations</h3>
<p>Find meeting invitations, check for calendar conflicts, and add approved meetings to Google Calendar.</p>
<div id="calendar-connection-status" style="margin:10px 0;">Checking Google Calendar connection...</div>
<button type="button" id="calendar-connect-button" onclick="window.location.href='/calendar/connect'" style="display:none;">Connect Google Calendar</button>
<button type="button" onclick="loadMeetingInvitations()">Find Meeting Invitations</button>
<div id="gmail-meeting-invitations" style="margin-top: 15px;"></div>


</div>

        
<!-- MEETING ASSISTANT -->
<div class="container" id="meeting-assistant" role="tabpanel" aria-labelledby="tab-meetings" style="display:none;">
    <h2>Meeting Assistant</h2>
    <p>Upload a meeting transcript to generate a structured meeting report.</p>
    
<!-- READ AI MEETINGS -->
<div style="margin: 20px 0; padding: 18px; border: 1px solid #ddd; border-radius: 10px;">
    <h3>Read AI Meetings</h3>
    <p>Load your recorded Google Meet and Zoom meetings from Read AI.</p>

    <button type="button" onclick="loadReadAIMeetings()">
        Load Read AI Meetings
    </button>
    <details id="read-ai-reconnect-panel" style="margin-top:14px;">
        <summary style="cursor:pointer;font-weight:600;">Reconnect Read AI</summary>
        <p style="font-size:13px;">If Read AI authorization has expired, complete the authorization in Read AI and enter the authorization code and verifier here. These details are sent directly to your D-Assist account and are not displayed publicly.</p>
        <label for="read-ai-setup-password">D-Assist setup password</label>
        <input id="read-ai-setup-password" type="password" autocomplete="current-password" placeholder="Enter setup password">
        <label for="read-ai-auth-code">Read AI authorization code</label>
        <textarea id="read-ai-auth-code" rows="3" placeholder="Paste authorization code"></textarea>
        <label for="read-ai-code-verifier">Read AI code verifier</label>
        <textarea id="read-ai-code-verifier" rows="3" placeholder="Paste code verifier"></textarea>
        <button id="read-ai-connect-button" type="button" onclick="connectReadAI()">Connect Read AI</button>
    </details>

    <div id="read-ai-status" style="margin-top: 12px;"></div>
    <div id="read-ai-meetings-list" style="margin-top: 15px;"></div>
</div>


    <label for="meeting-file">Choose meeting transcript:</label>
    <input
        type="file"
        id="meeting-file"
        accept=".pdf,.docx,.txt,.vtt,.srt"
    >

    <button onclick="analyzeMeeting()">Analyse Meeting</button>

    <p id="meeting-status"></p>

    <div id="meeting-result"></div>
  <section style="padding:14px;border:1px solid #d8dee9;border-radius:10px;margin:14px 0;">
    <h3>Outstanding promises before your meetings</h3>
    <div id="promise-premeeting-list">Loading outstanding commitments...</div>
  </section>
</div>
<!-- END MEETING ASSISTANT -->

<div class="container" id="promises-panel" role="tabpanel" style="display:none;max-width:900px;">
  <h2>Promise Tracker</h2>
  <p>Track commitments from emails and meeting transcripts. Review extracted items before saving them.</p>
  <section style="padding:14px;border:1px solid #d8dee9;border-radius:10px;margin:14px 0;">
    <h3>Extract commitments</h3>
    <label for="promise-source-type">Source</label>
    <select id="promise-source-type"><option value="email">Email</option><option value="transcript">Meeting transcript</option></select>
    <input id="promise-source-reference" placeholder="Email subject or meeting name (optional)">
    <textarea id="promise-source-text" rows="6" style="width:100%;box-sizing:border-box;padding:12px;border:1px solid #cbd5e1;border-radius:8px;" placeholder="Paste email text or meeting transcript here..."></textarea>
    <button type="button" id="promise-extract-button" onclick="extractPromises()">Find commitments</button>
    <p id="promise-extract-status" role="status"></p>
    <div id="promise-review-list"></div>
  </section>
  <section style="padding:14px;border:1px solid #d8dee9;border-radius:10px;margin:14px 0;">
    <h3>Add a commitment manually</h3>
    <input id="promise-manual-text" placeholder="What was promised?">
    <input id="promise-manual-owner" placeholder="Responsible person">
    <label for="promise-manual-due">Due date</label><input id="promise-manual-due" type="date">
    <button type="button" onclick="saveManualPromise()">Save commitment</button>
  </section>
  <section style="padding:14px;border:1px solid #d8dee9;border-radius:10px;margin:14px 0;">
    <div style="display:flex;align-items:center;justify-content:space-between;gap:10px;"><h3 style="margin:0;">Your commitments</h3><button type="button" style="width:auto;padding:9px 12px;" onclick="loadPromises()">Refresh</button></div>
    <div id="promise-list" style="margin-top:12px;">Loading commitments...</div>
  </section>
</div>

<div class="container" id="settings-panel" role="tabpanel" style="display:none;">
    <div style="display:flex;align-items:center;gap:12px;">
      <button type="button" onclick="returnToApp()" aria-label="Back to app" style="width:42px;flex:0 0 42px;padding:10px;margin:0;background:#64748b;">←</button>
      <div><h2 style="margin:0;">Settings</h2><p style="margin:5px 0 0;">Manage your app and account preferences.</p></div>
    </div>
    <section style="padding:16px;border:1px solid #d8dee9;border-radius:10px;margin:18px 0;">
        <h3 style="margin-top:0;">Appearance</h3>
        <label for="appearance-mode">Choose how D-Assist looks</label>
        <select id="appearance-mode" onchange="setAppearance(this.value)" style="width:100%;padding:12px;border:1px solid #cbd5e1;border-radius:8px;margin-top:8px;">
          <option value="default">Default (follow device)</option><option value="light">Light mode</option><option value="dark">Dark mode</option>
        </select>
        <p style="font-size:13px;color:#64748b;">Your choice is saved on this device.</p>
    </section>
    <section style="padding:16px;border:1px solid #d8dee9;border-radius:10px;margin:14px 0;">
        <h3 style="margin-top:0;">Phone notifications</h3>
        <p id="settings-push-status" role="status" aria-live="polite">Checking notification status...</p>
        <button type="button" id="settings-enable-push" onclick="enableDAShPushNotifications(this)">Enable phone notifications</button>
        <button type="button" id="settings-refresh-push" onclick="refreshPushSettingsStatus()" style="background:#64748b;">Refresh notification status</button>
    </section>
    <section style="padding:16px;border:1px solid #d8dee9;border-radius:10px;margin:14px 0;">
        <h3 style="margin-top:0;">Google connections</h3>
        <p>Manage Gmail and Google Calendar connections from the Gmail Assistant section.</p>
        <button type="button" onclick="switchAppTab('gmail')">Open Gmail Assistant</button>
    </section>
    <section style="padding:16px;border:1px solid #d8dee9;border-radius:10px;margin:14px 0;">
        <h3 style="margin-top:0;">Account</h3>
        <p>Sign out securely from this device.</p>
        <button type="button" onclick="logOut()" style="background:#b42318;">Log Out</button>
    </section>
</div>
<button type="button" class="settings-launcher" id="settings-launcher" onclick="switchAppTab('settings')" aria-label="Open settings" title="Settings">
  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .34 1.88l.06.06-1.7 2.94-.08-.02a1.7 1.7 0 0 0-1.72.5l-.06.06h-3.4l-.03-.08a1.7 1.7 0 0 0-1.35-1.15 1.7 1.7 0 0 0-1.43.52l-.06.06-2.94-1.7.02-.08a1.7 1.7 0 0 0-.5-1.72l-.06-.06v-3.4l.08-.03a1.7 1.7 0 0 0 1.15-1.35 1.7 1.7 0 0 0-.52-1.43l-.06-.06 1.7-2.94.08.02a1.7 1.7 0 0 0 1.72-.5l.06-.06h3.4l.03.08a1.7 1.7 0 0 0 1.35 1.15 1.7 1.7 0 0 0 1.43-.52l.06-.06 2.94 1.7-.02.08a1.7 1.7 0 0 0 .5 1.72l.06.06v3.4z"/></svg>
</button>

        </div>

<script src="https://cdn.jsdelivr.net/npm/tus-js-client@4/dist/tus.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
        <script>
        let history = [];
        let chartInstance = null;

        // Authentication screen: existing app functions remain unchanged.
        let authMode = "login";

        function setAuthMessage(message, isError = false) {
            const box = document.getElementById("auth-message");
            box.textContent = message;
            box.style.color = isError ? "#b91c1c" : "#187044";
        }

        function showAuthenticatedApp() {
            document.getElementById("startup-screen").style.display = "none";
            document.getElementById("auth-screen").style.display = "none";
            document.getElementById("app-content").style.display = "block";

            const params = new URLSearchParams(window.location.search);
            const requestedTab = params.get("tab");
            const approvalToken = params.get("approval_token");
            if (approvalToken) {
                switchAppTab("meetings");
                loadMeetingApproval(approvalToken);
            } else if (["gmail", "meetings", "promises", "settings"].includes(requestedTab)) {
                switchAppTab(requestedTab);
            }

            // Register this signed-in device for meeting-approval push alerts.
            initializePushNotifications();
            refreshPushSettingsStatus();
        }

        async function loadMeetingApproval(token) {
            const host = document.getElementById("meeting-assistant");
            if (!host) return;
            let panel = document.getElementById("meeting-approval-review");
            if (!panel) {
                panel = document.createElement("section");
                panel.id = "meeting-approval-review";
                panel.style.cssText = "border:2px solid #2563eb;border-radius:12px;padding:16px;margin:12px 0 20px;background:#eff6ff;color:#172033;";
                host.insertBefore(panel, host.firstChild);
            }
            panel.textContent = "Loading the meeting and its source email...";
            try {
                const response = await fetch("/meetings/approval/" + encodeURIComponent(token), {credentials:"same-origin"});
                const data = await response.json();
                if (!response.ok) throw new Error(data.detail || "Could not load this meeting approval.");
                const meeting = data.meeting || {};
                const email = data.email || {};
                panel.innerHTML = "";
                const heading = document.createElement("h3");
                heading.textContent = "Review meeting invitation";
                panel.appendChild(heading);
                const state = document.createElement("p");
                state.textContent = "Approval status: " + (data.status || "unknown");
                panel.appendChild(state);
                if (data.status !== "pending") {
                    const note = document.createElement("p");
                    note.textContent = data.status === "expired" ? "This approval has expired." : "This approval has already been processed.";
                    panel.appendChild(note);
                }
                const sourceTitle = document.createElement("h4");
                sourceTitle.textContent = "Source email";
                panel.appendChild(sourceTitle);
                const source = document.createElement("p");
                source.style.whiteSpace = "pre-wrap";
                source.textContent = "Subject: " + (email.subject || "Unavailable") + "\\nFrom: " + (email.from || "Unavailable") + "\\nDate: " + (email.date || "Unavailable");
                panel.appendChild(source);
                const emailBody = document.createElement("details");
                const emailSummary = document.createElement("summary");
                emailSummary.textContent = "View original email";
                const emailText = document.createElement("pre");
                emailText.style.cssText = "white-space:pre-wrap;overflow-wrap:anywhere;font:13px/1.5 Arial,sans-serif;max-height:260px;overflow:auto;";
                emailText.textContent = email.body || "The original email body is unavailable. You can still review the extracted meeting details below.";
                emailBody.append(emailSummary, emailText);
                panel.appendChild(emailBody);
                const formTitle = document.createElement("h4");
                formTitle.textContent = "Meeting details — check or correct before approval";
                panel.appendChild(formTitle);
                const timeSummary = document.createElement("p");
                timeSummary.style.cssText = "white-space:pre-wrap;padding:10px;background:#fff;border:1px solid #cbd5e1;border-radius:8px;";
                timeSummary.textContent = "Original time: " + (meeting.original_time_display || "Needs review") + "\\nNigeria time: " + (meeting.nigeria_time_display || "Needs review") + (meeting.timezone_assumed ? "\\nTimezone was not stated; Africa/Lagos is assumed." : "") + (meeting.end_time_estimated ? "\\nThe 60-minute end time is estimated, not stated in the email." : "");
                panel.appendChild(timeSummary);
                const fields = [
                    ["title", "Meeting title", "text"],
                    ["date", "Date", "date"],
                    ["start_time", "Start time", "time"],
                    ["end_time", meeting.end_time_estimated ? "End time (estimated — 60 minutes)" : "End time", "time"],
                    ["timezone", "Timezone (IANA name)", "text"],
                    ["meeting_link", "Meeting link", "url"]
                ];
                const controls = {};
                fields.forEach(([key, labelText, type]) => {
                    const label = document.createElement("label");
                    label.textContent = labelText;
                    label.style.cssText = "display:block;font-weight:600;margin-top:9px;";
                    const input = document.createElement("input");
                    input.type = type;
                    input.value = meeting[key] && !["Not specified", "None", "null"].includes(String(meeting[key])) ? String(meeting[key]) : "";
                    input.style.cssText = "width:100%;box-sizing:border-box;padding:10px;border:1px solid #94a3b8;border-radius:6px;margin:4px 0 8px;background:white;color:#172033;";
                    if (key === "timezone") input.placeholder = "Example: Africa/Lagos — confirm from the invitation";
                    label.appendChild(input);
                    panel.appendChild(label);
                    controls[key] = input;
                });
                const result = document.createElement("p");
                result.style.whiteSpace = "pre-wrap";
                panel.appendChild(result);
                if (data.status === "pending") {
                    const approve = document.createElement("button");
                    approve.type = "button";
                    approve.textContent = "Approve and add to Google Calendar";
                    approve.style.cssText = "background:#187044;margin-top:8px;";
                    const decline = document.createElement("button");
                    decline.type = "button";
                    decline.textContent = "Decline invitation";
                    decline.style.cssText = "background:#b42318;margin-top:8px;";
                    approve.addEventListener("click", async () => {
                        const meetingData = {};
                        fields.forEach(([key]) => meetingData[key] = controls[key].value.trim());
                        if (!meetingData.title || !meetingData.date || !meetingData.start_time) {
                            result.textContent = "Please confirm the meeting title, date and start time. If the end time is blank, D-Assist will estimate 60 minutes and label it.";
                            return;
                        }
                        approve.disabled = true; decline.disabled = true;
                        result.textContent = "Checking details and adding the meeting to Google Calendar...";
                        try {
                            const actionResponse = await fetch("/meetings/approval/action", {method:"POST",credentials:"same-origin",headers:{"Content-Type":"application/json"},body:JSON.stringify({token,action:"approve",meeting_data:meetingData})});
                            const actionData = await actionResponse.json();
                            if (!actionResponse.ok) throw new Error(actionData.detail || "Approval failed.");
                            result.textContent = actionData.message || "Approval request processed.";
                            if (["approved", "already_added"].includes(actionData.status)) {
                                state.textContent = "Approval status: approved";
                                approve.remove(); decline.remove();
                            } else { approve.disabled = false; decline.disabled = false; }
                        } catch (error) { result.textContent = error.message; approve.disabled = false; decline.disabled = false; }
                    });
                    decline.addEventListener("click", async () => {
                        if (!window.confirm("Decline this meeting invitation? It will not be added to Google Calendar.")) return;
                        approve.disabled = true; decline.disabled = true;
                        try {
                            const actionResponse = await fetch("/meetings/approval/action", {method:"POST",credentials:"same-origin",headers:{"Content-Type":"application/json"},body:JSON.stringify({token,action:"decline"})});
                            const actionData = await actionResponse.json();
                            if (!actionResponse.ok) throw new Error(actionData.detail || "Decline failed.");
                            result.textContent = actionData.message || "Meeting declined.";
                            state.textContent = "Approval status: declined";
                            approve.remove(); decline.remove();
                        } catch (error) { result.textContent = error.message; approve.disabled = false; decline.disabled = false; }
                    });
                    panel.append(approve, decline);
                }
            } catch (error) {
                panel.textContent = "Meeting approval could not be loaded: " + error.message;
            }
        }

        function switchAppTab(section) {
            const sections = {
                data: document.getElementById("data-analysis"),
                gmail: document.getElementById("gmail-assistant"),
                meetings: document.getElementById("meeting-assistant"),
                settings: document.getElementById("settings-panel"),
                promises: document.getElementById("promises-panel")
            };
            const tabs = {
                data: document.getElementById("tab-data"),
                gmail: document.getElementById("tab-gmail"),
                meetings: document.getElementById("tab-meetings"),
                promises: document.getElementById("tab-promises")
            };
            Object.keys(sections).forEach(function(key) {
                sections[key].style.display = key === section ? "block" : "none";
                if (tabs[key]) {
                    tabs[key].classList.toggle("active", key === section);
                    tabs[key].setAttribute("aria-selected", key === section ? "true" : "false");
                }
            });
            const launcher = document.getElementById("settings-launcher");
            if (launcher) { launcher.style.display = section === "settings" ? "none" : "flex"; launcher.style.visibility = "visible"; launcher.style.opacity = "1"; }
            if (section === "gmail") {
                loadMeetingInvitations();
            }
            if (section === "promises") {
                loadPromises();
            }
            if (section === "meetings") {
                loadPreMeetingPromises();
            }
            if (section === "settings") {
                refreshPushSettingsStatus();
            }
        }

        function returnToApp() {
            switchAppTab("data");
        }

        function setAppearance(mode) {
            const selected = ["light", "dark", "default"].includes(mode) ? mode : "default";
            if (selected === "default") localStorage.removeItem("dassist-appearance");
            else localStorage.setItem("dassist-appearance", selected);
            applyAppearance();
        }

        function applyAppearance() {
            const saved = localStorage.getItem("dassist-appearance") || "default";
            document.body.setAttribute("data-theme", saved === "default" ? (window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light") : saved);
            const selector = document.getElementById("appearance-mode");
            if (selector) selector.value = saved;
        }
        applyAppearance();
        if (window.matchMedia) {
            const appearanceQuery = window.matchMedia("(prefers-color-scheme: dark)");
            if (appearanceQuery.addEventListener) appearanceQuery.addEventListener("change", () => {
                if ((localStorage.getItem("dassist-appearance") || "default") === "default") applyAppearance();
            });
        }

        function showLoginScreen(message = "") {
            document.getElementById("startup-screen").style.display = "none";
            document.getElementById("app-content").style.display = "none";
            document.getElementById("auth-screen").style.display = "flex";
            if (message) setAuthMessage(message, true);
        }

        function setAuthMode(mode) {
            authMode = mode;
            const isLogin = mode === "login";
            document.getElementById("auth-description").textContent = isLogin
                ? "Log in to continue to your workspace."
                : "Create an account to use D-Assist.";
            document.getElementById("auth-submit").textContent = isLogin ? "Log In" : "Create Account";
            document.getElementById("auth-toggle").textContent = isLogin
                ? "Create an account"
                : "Already have an account? Log in";
            document.getElementById("auth-password").autocomplete = isLogin ? "current-password" : "new-password";
            setAuthMessage("");
        }

        document.getElementById("auth-toggle").addEventListener("click", function(event) {
            event.preventDefault();
            setAuthMode(authMode === "login" ? "signup" : "login");
        });

        document.getElementById("auth-form").addEventListener("submit", async function(event) {
            event.preventDefault();
            const email = document.getElementById("auth-email").value.trim();
            const password = document.getElementById("auth-password").value;
            const submitButton = document.getElementById("auth-submit");
            submitButton.disabled = true;
            setAuthMessage(authMode === "login" ? "Logging in..." : "Creating your account...");

            try {
                const endpoint = authMode === "login" ? "/auth/login" : "/auth/signup";
                const response = await fetch(endpoint, {
                    method: "POST",
                    credentials: "same-origin",
                    headers: { "Content-Type": "application/json" },
                    body: JSON.stringify({ email, password })
                });
                const result = await response.json();

                if (!response.ok) {
                    throw new Error(result.detail || "Authentication failed. Please try again.");
                }

                if (authMode === "signup") {
                    const sessionCheck = await fetch("/auth/me", { credentials: "same-origin" });
                    if (!sessionCheck.ok) {
                        setAuthMessage(result.message || "Account created. Check your email to confirm it, then log in.");
                        return;
                    }
                }

                const check = await fetch("/auth/me", { credentials: "same-origin" });
                if (!check.ok) {
                    throw new Error("Your account was accepted, but the login session was not established. Please try logging in again.");
                }

                setAuthMessage("");
                showAuthenticatedApp();
            } catch (error) {
                setAuthMessage(error.message, true);
            } finally {
                submitButton.disabled = false;
            }
        });

        // Mobile networks can be slower or temporarily drop requests. Retry transient
        // failures without clearing the user's existing login cookie.
        async function fetchAuthWithTimeout(url, options = {}, timeoutMs = 25000) {
            const controller = new AbortController();
            const timeoutId = setTimeout(() => controller.abort(), timeoutMs);
            try {
                return await fetch(url, {
                    ...options,
                    signal: controller.signal,
                    credentials: "same-origin",
                    cache: "no-store"
                });
            } finally {
                clearTimeout(timeoutId);
            }
        }

        let authCheckStarted = false;
        async function requestAuthWithRetry(url, options = {}) {
            let lastError;
            for (let attempt = 0; attempt < 3; attempt++) {
                try {
                    return await fetchAuthWithTimeout(url, options, 25000);
                } catch (error) {
                    lastError = error;
                    if (attempt < 2) await new Promise(resolve => setTimeout(resolve, 1200 * (attempt + 1)));
                }
            }
            throw lastError || new Error("Connection failed.");
        }

        async function checkAuthSession() {
            if (authCheckStarted) return;
            authCheckStarted = true;
            const retryButton = document.getElementById("startup-retry");
            const startupMessage = document.getElementById("startup-message");
            if (retryButton) retryButton.style.display = "none";
            if (startupMessage) startupMessage.textContent = "Preparing your workspace...";
            try {
                let response = await requestAuthWithRetry("/auth/me");
                if (response.status === 401) {
                    const refresh = await requestAuthWithRetry("/auth/refresh", {method: "POST"});
                    if (refresh.ok) response = await requestAuthWithRetry("/auth/me");
                }
                if (response.ok) {
                    showAuthenticatedApp();
                } else if (response.status === 401 || response.status === 403) {
                    showLoginScreen("Your session has expired. Please log in again.");
                } else {
                    throw new Error("D-Assist could not verify your session (HTTP " + response.status + ").");
                }
            } catch (error) {
                authCheckStarted = false;
                if (startupMessage) startupMessage.textContent = "Connection is taking longer than expected. Your session has been kept; please retry.";
                const loader = document.getElementById("startup-loader");
                if (loader) loader.style.display = "none";
                if (retryButton) retryButton.style.display = "inline-block";
            }
        }

        function retryAuthSession() {
            const loader = document.getElementById("startup-loader");
            if (loader) loader.style.display = "block";
            checkAuthSession();
        }
        window.addEventListener("online", () => {
            if (!document.getElementById("app-content") || document.getElementById("app-content").style.display === "none") {
                retryAuthSession();
            }
        });

        async function logOut() {
            try {
                await fetch("/auth/logout", {
                    method: "POST",
                    credentials: "same-origin"
                });
            } finally {
                history = [];
                showLoginScreen("You have been logged out.");
                setAuthMode("login");
            }
        }

        if (document.readyState === "loading") {
            document.addEventListener("DOMContentLoaded", checkAuthSession, { once: true });
        } else {
            checkAuthSession();
        }
        
async function uploadFile() {
    const fileInput = document.getElementById("file");
    const datasetInput = document.getElementById("dataset");
    const progressTrack = document.getElementById("upload-progress-track");
    const progressFill = document.getElementById("upload-progress-fill");
    const progressText = document.getElementById("upload-progress-text");
    const uploadButton = document.querySelector('button[onclick="uploadFile()"]');

    if (!fileInput.files.length) {
        alert("Please select an Excel or CSV file.");
        return;
    }

    const file = fileInput.files[0];
    const extension = file.name.split(".").pop().toLowerCase();

    if (!["csv", "xlsx"].includes(extension)) {
        alert("Please select a CSV or XLSX file.");
        return;
    }

    uploadButton.disabled = true;
    uploadButton.textContent = "Uploading...";

    progressTrack.style.display = "block";
    progressFill.style.width = "0%";
    progressText.textContent = "Preparing upload... 0%";

    try {
        const prepareResponse = await fetch(
            `/prepare-upload?filename=${encodeURIComponent(file.name)}&extension=${extension}`,
            { method: "POST" }
        );

        const uploadDetails = await prepareResponse.json();

        if (!prepareResponse.ok) {
            throw new Error(uploadDetails.detail || "Could not prepare upload");
        }

        const upload = new tus.Upload(file, {
            endpoint: uploadDetails.upload_endpoint,
            chunkSize: 6 * 1024 * 1024,
            retryDelays: [0, 3000, 5000, 10000, 20000],

            headers: {
                "apikey": uploadDetails.publishable_key,
                "x-signature": uploadDetails.token
            },

            metadata: {
                bucketName: "datasets",
                objectName: uploadDetails.path,
                contentType: file.type || "application/octet-stream"
            },

            onProgress: function(bytesUploaded, bytesTotal) {
                const percentage = bytesTotal > 0
                    ? Math.min(99, Math.round((bytesUploaded / bytesTotal) * 100))
                    : 0;

                progressFill.style.width = percentage + "%";
                progressText.textContent =
                    `Uploading ${file.name}: ${percentage}%`;
            },

            onError: function(error) {
                progressText.textContent = "Upload failed.";

                uploadButton.disabled = false;
                uploadButton.textContent = "Upload Dataset";

                alert("Upload error: " + error.message);
            },

            onSuccess: async function() {
                progressText.textContent = "Upload complete. Registering dataset...";

                try {
                    const completeResponse = await fetch("/complete-upload", {
                        method: "POST",
                        headers: {
                            "Content-Type": "application/json"
                        },
                        body: JSON.stringify({
                            path: uploadDetails.path,
                            filename: file.name,
                            extension: extension
                        })
                    });

                    const result = await completeResponse.json();

                    if (!completeResponse.ok) {
                        throw new Error(
                            result.detail || "Dataset registration failed"
                        );
                    }

                    datasetInput.value = result.dataset.id;
                    history = [];

                    document.getElementById("chat").textContent =
                        "File uploaded and registered. Ask your first question.";

                    progressFill.style.width = "100%";
                    progressText.textContent = "Upload successful: 100%";

                    uploadButton.textContent = "Upload Dataset";
                    uploadButton.disabled = false;

                    alert("File uploaded successfully.");

                } catch (error) {
                    progressText.textContent = "Registration failed.";

                    uploadButton.disabled = false;
                    uploadButton.textContent = "Upload Dataset";

                    alert("Registration error: " + error.message);
                }
            }
        });

        upload.start();

    } catch (error) {
        progressText.textContent = "Upload failed: " + error.message;

        uploadButton.disabled = false;
        uploadButton.textContent = "Upload Dataset";

        alert("Upload error: " + error.message);
    }
}

      
async function sendMessage() {
    const dataset_id = document.getElementById("dataset").value.trim();
    const message = document.getElementById("message").value.trim();
    const chat = document.getElementById("chat");

    if (!dataset_id || !message) {
        alert("Please upload a dataset and enter your question.");
        return;
    }

    chat.textContent += "\\n\\nYou: " + message;
    document.getElementById("message").value = "";
    chat.textContent += "\\n\\nAI: Thinking...";
    try {
        const response = await fetch("/chat", {
            method: "POST",
            headers: {"Content-Type": "application/json"},
            body: JSON.stringify({
                dataset_id: dataset_id,
                message: message,
                history: history
            })
        });

        const result = await response.json();

        if (!response.ok) {
            throw new Error(result.detail || "Request failed");
        }

        history.push({role: "user", content: message});
        history.push({role: "assistant", content: result.answer});

        chat.textContent = chat.textContent.replace(
            "AI: Thinking...",
            "AI: " + result.answer
        );

        if (/\\b(chart|plot|graph|visuali[sz]e)\\b/i.test(message)) {
            try {
                const chartResponse = await fetch("/chart", {
                    method: "POST",
                    headers: {"Content-Type": "application/json"},
                    body: JSON.stringify({
                        dataset_id: dataset_id,
                        message: message
                    })
                });

                const chartData = await chartResponse.json();

                if (!chartResponse.ok) {
                    throw new Error(
                        chartData.detail || "Chart generation failed"
                    );
                }

                document.getElementById("chart-container").style.display = "block";

                const ctx = document.getElementById("chart").getContext("2d");

                if (chartInstance) {
                    chartInstance.destroy();
                }

                chartInstance = new Chart(ctx, {
                    type: chartData.chart_type,
                    data: {
                        labels: chartData.labels,
                        datasets: [{
                            label: chartData.title,
                            data: chartData.values
                        }]
                    },
                    options: {
                        responsive: true,
                        maintainAspectRatio: false,
                        plugins: {
                            title: {
                                display: true,
                                text: chartData.title
                            },
                            legend: {
                                display: true,
                                position: "bottom"
                            }
                        }
                    }
                });

            } catch (chartError) {
                chat.textContent += "\\n\\nChart error: " + chartError.message;
            }
        }

    } catch (error) {
        chat.textContent = chat.textContent.replace(
            "AI: Thinking...",
            "AI error: " + error.message
        );
    }
}

async function inspectDataset() {
    const datasetId = document.getElementById("dataset").value;
    const reportDiv = document.getElementById("cleaning-report");

    if (!datasetId) {
        alert("Please upload a dataset first.");
        return;
    }

    reportDiv.innerHTML = "Inspecting dataset...";

    try {
        const response = await fetch(`/cleaning-report/${datasetId}`);
        const report = await response.json();

        if (!response.ok) {
            throw new Error(report.detail || "Inspection failed");
        }

        reportDiv.innerHTML = `
            <h4>Dataset Inspection Report</h4>
            <p>Rows: ${report.row_count}</p>
            <p>Columns: ${report.column_count}</p>
            <p>Missing values: ${JSON.stringify(report.missing_values)}</p>
            <p>Blank cells: ${JSON.stringify(report.blank_cells)}</p>
            <p>Duplicate rows: ${report.duplicate_rows}</p>
            <p>Mixed-type columns: ${JSON.stringify(report.mixed_type_columns)}</p>
            <p>Date issues: ${JSON.stringify(report.date_issues)}</p>
        `;

    } catch (error) {
        reportDiv.innerHTML = "Inspection error: " + error.message;
    }
}

async function cleanDataset() {
    const datasetId = document.getElementById("dataset").value;
    const strategy = document.getElementById("missing-strategy").value;
    const resultDiv = document.getElementById("cleaning-result");

    if (!datasetId) {
        alert("Please upload a dataset first.");
        return;
    }

    resultDiv.innerHTML = "Cleaning dataset...";

    try {
        const response = await fetch("/clean-dataset", {
            method: "POST",
            headers: {
                "Content-Type": "application/json"
            },
            body: JSON.stringify({
                dataset_id: datasetId,
                remove_duplicates: true,
                missing_strategy: strategy
            })
        });

        const result = await response.json();

        if (!response.ok) {
            throw new Error(result.detail || "Cleaning failed");
        }
// Switch to the cleaned dataset for future questions and charts
document.getElementById("dataset").value = result.cleaned_dataset_id;
history = [];
        resultDiv.innerHTML = `
            <h4>Cleaning Completed</h4>
            <p>Original rows: ${result.original_rows}</p>
            <p>Cleaned rows: ${result.cleaned_rows}</p>
            <p>Duplicates found: ${result.duplicates_found}</p>
            <p>Duplicates removed: ${result.duplicates_removed}</p>
            <p>Missing cells before: ${result.missing_cells_before}</p>
            <p>Missing cells after: ${result.missing_cells_after}</p>
            <button onclick="window.location.href='/download-cleaned/${result.cleaned_dataset_id}?file_format=csv'">Download CSV</button>
<button onclick="window.location.href='/download-cleaned/${result.cleaned_dataset_id}?file_format=xlsx'">Download Excel</button>
        `;

    } catch (error) {
        resultDiv.innerHTML = "Cleaning error: " + error.message;
    }
}

async function analyzeMeeting() {
    const fileInput = document.getElementById("meeting-file");
    const status = document.getElementById("meeting-status");
    const resultDiv = document.getElementById("meeting-result");
    const button = document.querySelector(
        '#meeting-assistant button[onclick="analyzeMeeting()"]'
    );

    if (!fileInput.files.length) {
        alert("Please select a meeting transcript.");
        return;
    }

    const file = fileInput.files[0];
    const formData = new FormData();
    formData.append("file", file);

    button.disabled = true;
    button.textContent = "Analysing Meeting...";
    status.textContent = "Please wait. Analysing your transcript...";
    resultDiv.innerHTML = "";

    try {
        const response = await fetch("/meeting/analyze", {
            method: "POST",
            body: formData
        });

        const result = await response.json();

        if (!response.ok) {
            throw new Error(result.detail || "Meeting analysis failed.");
        }

        const report = result.report;

        const escapeHTML = (value) => String(value ?? "Not specified")
            .replace(/[&<>"']/g, character => ({
                "&": "&amp;",
                "<": "&lt;",
                ">": "&gt;",
                '"': "&quot;",
                "'": "&#039;"
            })[character]);

        const makeList = (items) => {
            if (!Array.isArray(items) || !items.length) {
                return "<li>None specified</li>";
            }

            return items.map(item =>
                `<li>${escapeHTML(item)}</li>`
            ).join("");
        };

        const actionRows = (report.action_points || []).map(item => `
            <tr>
                <td>${escapeHTML(item.task)}</td>
                <td>${escapeHTML(item.owner)}</td>
                <td>${escapeHTML(item.deadline)}</td>
            </tr>
        `).join("");

        resultDiv.innerHTML = `
            <hr>
            <h3>${escapeHTML(report.meeting_title)}</h3>

            <h4>Summary</h4>
            <p>${escapeHTML(report.summary)}</p>

            <h4>Participants</h4>
            <ul>${makeList(report.participants)}</ul>

            <h4>Key Discussions</h4>
            <ul>${makeList(report.key_discussions)}</ul>

            <h4>Decisions</h4>
            <ul>${makeList(report.decisions)}</ul>

            <h4>Action Points</h4>
            <div style="overflow-x:auto;">
                <table border="1" cellpadding="8" cellspacing="0"
                    style="width:100%; border-collapse:collapse;">
                    <tr>
                        <th>Task</th>
                        <th>Owner</th>
                        <th>Deadline</th>
                    </tr>
                    ${actionRows || "<tr><td colspan='3'>No action points specified</td></tr>"}
                </table>
            </div>

            <h4>Unresolved Issues</h4>
            <ul>${makeList(report.unresolved_issues)}</ul>

            <h4>Follow-up Recommendations</h4>
            <ul>${makeList(report.follow_up_recommendations)}</ul>
        `;

        status.textContent = "Meeting analysis completed successfully.";

    } catch (error) {
        status.textContent = "Meeting analysis failed: " + error.message;

    } finally {
        button.disabled = false;
        button.textContent = "Analyse Meeting";
    }
}


async function readAIResponseError(response, fallback) {
    let data = {};
    try { data = await response.json(); } catch (_) {}
    const message = data.detail || data.message || fallback + " (HTTP " + response.status + ").";
    const error = new Error(message);
    error.readAIQuota = typeof message === "string" && message.startsWith("READ_AI_QUOTA:");
    error.displayMessage = error.readAIQuota
        ? message.replace(/^READ_AI_QUOTA:\s*/, "")
        : message;
    return error;
}

// Keep quota-blocked meeting IDs in this browser session so the app does not
// repeatedly call Read AI for reports that cannot be opened before the reset.
const READ_AI_QUOTA_RESET_AT = Date.parse("2026-12-25T16:35:00+01:00");
const READ_AI_QUOTA_STORAGE_KEY = "dassist_read_ai_quota_blocked_meetings";

function getReadAIQuotaBlockedMeetings() {
    if (Date.now() >= READ_AI_QUOTA_RESET_AT) {
        sessionStorage.removeItem(READ_AI_QUOTA_STORAGE_KEY);
        return [];
    }
    try {
        const saved = JSON.parse(sessionStorage.getItem(READ_AI_QUOTA_STORAGE_KEY) || "[]");
        return Array.isArray(saved) ? saved : [];
    } catch (_) {
        return [];
    }
}

function markReadAIQuotaBlocked(meetingId) {
    const blocked = getReadAIQuotaBlockedMeetings();
    if (!blocked.includes(meetingId)) blocked.push(meetingId);
    sessionStorage.setItem(READ_AI_QUOTA_STORAGE_KEY, JSON.stringify(blocked));
}

async function connectReadAI() {
    const button = document.getElementById("read-ai-connect-button");
    const status = document.getElementById("read-ai-status");
    const password = document.getElementById("read-ai-setup-password").value;
    const code = document.getElementById("read-ai-auth-code").value.trim();
    const codeVerifier = document.getElementById("read-ai-code-verifier").value.trim();
    if (!password || !code || !codeVerifier) {
        status.textContent = "Enter the setup password, authorization code and code verifier.";
        return;
    }
    button.disabled = true;
    button.textContent = "Connecting...";
    status.textContent = "Connecting your Read AI account securely...";
    try {
        const response = await fetch("/read-ai/connect", {
            method: "POST", credentials: "same-origin",
            headers: {"Content-Type": "application/json"},
            body: JSON.stringify({password, code, code_verifier: codeVerifier})
        });
        let data = {};
        try { data = await response.json(); } catch (_) {}
        if (!response.ok) throw new Error(data.detail || "Read AI connection failed (HTTP " + response.status + ").");
        document.getElementById("read-ai-setup-password").value = "";
        document.getElementById("read-ai-auth-code").value = "";
        document.getElementById("read-ai-code-verifier").value = "";
        document.getElementById("read-ai-reconnect-panel").open = false;
        status.textContent = data.message || "Read AI connected successfully. Loading meetings...";
        await loadReadAIMeetings();
    } catch (error) {
        status.textContent = "Read AI connection error: " + error.message;
    } finally {
        button.disabled = false;
        button.textContent = "Connect Read AI";
    }
}

async function loadReadAIMeetings() {
    const status = document.getElementById("read-ai-status");
    const list = document.getElementById("read-ai-meetings-list");

    status.textContent = "Loading your Read AI meetings...";
    list.innerHTML = "";

    try {
        const response = await fetch("/read-ai/meetings?limit=10", {credentials:"same-origin", cache:"no-store"});

        if (!response.ok) {
            if (response.status === 401) document.getElementById("read-ai-reconnect-panel").open = true;
            throw await readAIResponseError(response, "Could not load Read AI meetings");
        }

        const result = await response.json();
        const meetings = result.data || [];

        if (meetings.length === 0) {
            status.textContent = "No meetings found in your Read AI account.";
            return;
        }

        status.textContent = meetings.length + " meeting(s) loaded.";

        meetings.forEach(meeting => {
            const card = document.createElement("div");
            card.style.cssText = "padding:15px; margin-bottom:12px; border:1px solid #ddd; border-radius:8px;";

            const date = meeting.start_time_ms
                ? new Date(meeting.start_time_ms).toLocaleString()
                : "Date unavailable";

            const participants = (meeting.participants || [])
                .filter(person => person.name)
                .map(person => person.name);

            const title = document.createElement("h4");
            title.textContent = meeting.title || "Untitled meeting";

            const details = document.createElement("p");
            details.textContent =
                "Date: " + date +
                " | Platform: " + (meeting.platform || "Unknown") +
                " | Participants: " + participants.length;

            const button = document.createElement("button");
            button.type = "button";
            button.textContent = "Import & Analyse";
            const quotaBlocked = getReadAIQuotaBlockedMeetings().includes(meeting.id);
            if (quotaBlocked) {
                button.disabled = true;
                button.textContent = "Unavailable until quota resets";
                button.title = "Read AI free report quota resets on 25 December 2026 at 4:35 PM (Nigeria time).";
            }
            button.onclick = () => importReadAIMeeting(meeting.id, button);

            card.appendChild(title);
            card.appendChild(details);
            card.appendChild(button);

            list.appendChild(card);
        });

    } catch (error) {
        status.textContent = "Error: " + error.message;
    }
}


async function importReadAIMeeting(meetingId, button) {
    const status = document.getElementById("read-ai-status");

    if (getReadAIQuotaBlockedMeetings().includes(meetingId)) {
        if (button) {
            button.disabled = true;
            button.textContent = "Unavailable until quota resets";
        }
        status.textContent = "This report is unavailable until your Read AI free quota resets on 25 December 2026 at 4:35 PM (Nigeria time).";
        return;
    }

    if (button) {
        button.disabled = true;
        button.textContent = "Importing...";
    }
    status.textContent = "Importing meeting transcript...";

    try {
        const response = await fetch(
            "/read-ai/meetings/" + encodeURIComponent(meetingId)
        );

        if (!response.ok) {
            if (response.status === 401) document.getElementById("read-ai-reconnect-panel").open = true;
            throw await readAIResponseError(response, "Could not retrieve meeting details");
        }

        const meeting = await response.json();
        const transcriptText = meeting.transcript?.text;

        if (!transcriptText || !transcriptText.trim()) {
            throw new Error("No transcript is available for this meeting.");
        }

        const transcriptFile = new File(
            [transcriptText],
            "read-ai-meeting-transcript.txt",
            { type: "text/plain" }
        );

        const fileInput = document.getElementById("meeting-file");
        const transfer = new DataTransfer();

        transfer.items.add(transcriptFile);
        fileInput.files = transfer.files;

        status.textContent = "Transcript imported. Starting analysis...";

        await analyzeMeeting();

        status.textContent = "Read AI meeting analysis completed.";

    } catch (error) {
        if (error.readAIQuota) {
            markReadAIQuotaBlocked(meetingId);
            if (button) {
                button.disabled = true;
                button.textContent = "Unavailable until quota resets";
                button.title = "Read AI free report quota resets on 25 December 2026 at 4:35 PM (Nigeria time).";
            }
            status.textContent = error.displayMessage;
        } else {
            status.textContent = "Import error: " + error.message;
            if (button) {
                button.disabled = false;
                button.textContent = "Import & Analyse";
            }
        }
    }
}


                        document.getElementById("message").addEventListener("keydown", function(event) {
                if (event.key === "Enter" && !event.shiftKey) {
                    event.preventDefault();
                    sendMessage();
                }
            });
function connectGmail() {
    window.location.href = "/gmail/connect";
}

function escapeGmailHtml(value) {
    return String(value || "").replace(/[&<>"']/g, function(char) {
        return {
            "&": "&amp;",
            "<": "&lt;",
            ">": "&gt;",
            '"': "&quot;",
            "'": "&#39;"
        }[char];
    });
}

async function searchGmail() {
    const query = document.getElementById("gmail-query").value.trim() || "in:inbox";
    const resultsBox = document.getElementById("gmail-results");

    resultsBox.innerHTML = "Searching your Gmail...";

    try {
        const response = await fetch(
            "/gmail/messages?q=" + encodeURIComponent(query) + "&max_results=10"
        );

        const data = await response.json();

        if (!response.ok) {
            throw new Error(data.detail || "Could not search Gmail.");
        }

        if (!data.messages || data.messages.length === 0) {
            resultsBox.innerHTML = "No emails found.";
            return;
        }

        resultsBox.innerHTML = data.messages.map(function(email) {
            return `
                <div style="border:1px solid #ccc; padding:12px; margin:10px 0; border-radius:8px;">
                    <strong>${escapeGmailHtml(email.subject)}</strong>
                    <p>From: ${escapeGmailHtml(email.from)}</p>
                    <p>Date: ${escapeGmailHtml(email.date)}</p>
                    <p>${escapeGmailHtml(email.snippet)}</p>
                    <button type="button" onclick="openGmailEmail('${escapeGmailHtml(email.id)}')">
                        Open Email
                    </button>
                </div>
            `;
        }).join("");

    } catch (error) {
        resultsBox.innerHTML = escapeGmailHtml(error.message);
    }
}

async function openGmailEmail(messageId) {
    const view = document.getElementById("gmail-email-view");
    const analysis = document.getElementById("gmail-analysis");

    view.innerHTML = "Loading email...";
    analysis.innerHTML = "";

    try {
        const response = await fetch(
            "/gmail/message/" + encodeURIComponent(messageId)
        );

        const email = await response.json();

        if (!response.ok) {
            throw new Error(email.detail || "Could not open email.");
        }

        view.innerHTML = `
            <h3>${escapeGmailHtml(email.subject)}</h3>
            <p><strong>From:</strong> ${escapeGmailHtml(email.from)}</p>
            <p><strong>Date:</strong> ${escapeGmailHtml(email.date)}</p>
            <div style="white-space:pre-wrap; border:1px solid #ccc; padding:12px; border-radius:8px;">${escapeGmailHtml(email.body || email.snippet)}</div>
            <button type="button" onclick="summariseGmailEmail('${escapeGmailHtml(messageId)}')">
                Summarise with AI
            </button>
        `;

    } catch (error) {
        view.innerHTML = escapeGmailHtml(error.message);
    }
}

async function summariseGmailEmail(messageId) {
    const analysis = document.getElementById("gmail-analysis");

    analysis.innerHTML = "AI is analysing this email...";

    try {
        const response = await fetch(
            "/gmail/summarise/" + encodeURIComponent(messageId)
        );

        const data = await response.json();

        if (!response.ok) {
            throw new Error(data.detail || "Email analysis failed.");
        }

        analysis.innerHTML = `
            <h3>AI Email Analysis</h3>
            <div style="white-space:pre-wrap; border:1px solid #ccc; padding:12px; border-radius:8px;">${escapeGmailHtml(data.analysis)}</div>
        `;

    } catch (error) {
        analysis.innerHTML = escapeGmailHtml(error.message);
    }
}


async function refreshCalendarConnectionStatus() {
    const status = document.getElementById("calendar-connection-status");
    const connectButton = document.getElementById("calendar-connect-button");
    if (!status || !connectButton) return;
    try {
        const response = await fetch("/calendar/status");
        const data = await response.json();
        if (!response.ok) throw new Error(data.detail || "Could not check Calendar connection.");
        status.textContent = data.connected ? "Google Calendar is connected." : "Google Calendar is not connected. Connect it to add approved invitations.";
        connectButton.style.display = data.connected ? "none" : "inline-block";
    } catch (error) {
        status.textContent = "Calendar connection status: " + error.message;
        connectButton.style.display = "inline-block";
    }
}

async function loadMeetingInvitations() {
    const container = document.getElementById("gmail-meeting-invitations");
    refreshCalendarConnectionStatus();

    container.textContent = "Searching Gmail for meeting invitations...";

    try {
        const response = await fetch("/gmail/meeting-invitations?max_results=50");
        const data = await response.json();

        if (!response.ok) {
            throw new Error(data.detail || "Could not load meeting invitations.");
        }

        if (!data.invitations || data.invitations.length === 0) {
            container.textContent = "No meeting invitations found.";
            return;
        }

        container.innerHTML = "";

        data.invitations.forEach(email => {
            const card = document.createElement("div");
            card.style.cssText = "border:1px solid #ccc; padding:14px; margin:12px 0; border-radius:8px;";

            const title = document.createElement("h4");
            title.textContent = email.subject || "Untitled email";

            const sender = document.createElement("p");
            sender.textContent = "From: " + (email.from || "Unknown");

            const date = document.createElement("p");
            date.textContent = "Email date: " + (email.date || "Unknown");

            const snippet = document.createElement("p");
            snippet.textContent = email.snippet || "";

            const button = document.createElement("button");
            button.type = "button";
            button.textContent = "Extract Meeting Details";
            button.onclick = () => extractGmailMeeting(email.id, card);

            card.appendChild(title);
            card.appendChild(sender);
            card.appendChild(date);
            card.appendChild(snippet);
            card.appendChild(button);

            container.appendChild(card);
        });

    } catch (error) {
        container.textContent = "Error: " + error.message;
    }
}


async function extractGmailMeeting(messageId, card) {
    const resultBox = document.createElement("div");
    resultBox.className = "gmail-extraction-result";
    resultBox.style.cssText = "margin-top:12px; padding:12px; background:#f4f6f8; color:#172033; border:1px solid #cbd5e1; border-radius:8px;";

    resultBox.textContent = "Extracting meeting details with AI...";
    card.appendChild(resultBox);

    try {
        const response = await fetch(
            "/gmail/extract-meetings/" + encodeURIComponent(messageId)
        );

        const data = await response.json();

        if (!response.ok) {
            throw new Error(data.detail || "Meeting extraction failed.");
        }

        if (!data.meetings || data.meetings.length === 0) {
            resultBox.textContent = "No scheduled meetings were found in this email.";
            return;
        }

        resultBox.innerHTML = "";

        data.meetings.forEach((meeting, meetingIndex) => {
            const meetingCard = document.createElement("div");
            meetingCard.style.cssText = "border-top:1px solid #94a3b8; padding:10px 0; color:inherit;";

            const details = document.createElement("p");
            details.textContent =
                "Title: " + (meeting.title || "Not specified") +
                "\\nOriginal time: " + (meeting.original_time_display || ((meeting.start_time || "Not specified") + " – " + (meeting.end_time || "Not specified") + " " + (meeting.timezone || "Not specified"))) +
                "\\nNigeria time: " + (meeting.nigeria_time_display || "Needs date/time review") +
                (meeting.timezone_assumed ? "\\nNote: Timezone not stated; assumed Africa/Lagos." : "") +
                (meeting.end_time_estimated ? "\\nEnd time: Estimated using a 60-minute duration." : "") +
                "\\nPlatform: " + (meeting.platform || "Not specified") +
                "\\nMeeting link: " + (meeting.meeting_link || "Not provided");
            details.style.whiteSpace = "pre-wrap";
            details.style.color = "inherit";

            const addButton = document.createElement("button");
            addButton.type = "button";
            addButton.textContent = "Check and Add to Google Calendar";
            addButton.style.marginTop = "8px";
            addButton.onclick = () => addInvitationToCalendar(meeting, messageId, addButton, meetingIndex);

            const calendarResult = document.createElement("p");
            calendarResult.style.whiteSpace = "pre-wrap";
            calendarResult.style.marginTop = "8px";

            meetingCard.appendChild(details);
            meetingCard.appendChild(addButton);
            meetingCard.appendChild(calendarResult);
            resultBox.appendChild(meetingCard);
        });

    } catch (error) {
        resultBox.textContent = "Extraction error: " + error.message;
    }
}

async function addInvitationToCalendar(meeting, messageId, button, meetingIndex = 0) {
    const resultBox = button.parentElement.querySelector("p:last-child");
    const payload = {
        title: meeting.title || "Meeting",
        date: meeting.date || "",
        start_time: meeting.start_time || "",
        end_time: meeting.end_time || "",
        end_time_estimated: !!meeting.end_time_estimated,
        timezone_assumed: !!meeting.timezone_assumed,
        end_date: meeting.end_date || "",
        timezone: meeting.timezone || "Africa/Lagos",
        meeting_link: meeting.meeting_link || "",
        source_message_id: messageId,
        meeting_index: Number.isInteger(meeting.meeting_index) ? meeting.meeting_index : meetingIndex,
        confirm_conflicts: false
    };
    if (!payload.date || !payload.start_time || payload.date === "Not specified" || payload.start_time === "Not specified") {
        resultBox.textContent = "The meeting date or start time is missing from the email. D-Assist has extracted the available details, but these two details must be confirmed before Calendar can schedule it.";
        return;
    }
    button.disabled = true;
    resultBox.textContent = "Checking your Google Calendar for conflicts...";
    try {
        let response = await fetch("/calendar/create-from-invitation", {
            method: "POST", headers: {"Content-Type": "application/json"}, body: JSON.stringify(payload)
        });
        let data = await response.json();
        if (!response.ok) throw new Error(data.detail || "Calendar check failed.");
        if (data.status === "already_added") {
            resultBox.textContent = data.message;
            if (data.event_link) {
                const link = document.createElement("a"); link.href = data.event_link; link.target = "_blank";
                link.rel = "noopener noreferrer"; link.textContent = " Open calendar event"; resultBox.appendChild(link);
            }
            return;
        }
                let promptText = "No overlapping calendar events were found. Add '" + payload.title + "' to Google Calendar?";
        if (data.status === "possible_conflict") {
            const conflicts = (data.conflicts || []).map(item => "- " + (item.title || "Existing event") + " (" + (item.start || "time unavailable") + ")").join("\\n");
            promptText = "Potential calendar conflicts:\\n" + conflicts + "\\n\\nDo you still want to add '" + payload.title + "'?";
        }
        if (!window.confirm(promptText)) {
            resultBox.textContent = "Not added. Your calendar was left unchanged.";
            return;
        }
        payload.confirm_conflicts = true;
        response = await fetch("/calendar/create-from-invitation", {
            method: "POST", headers: {"Content-Type": "application/json"}, body: JSON.stringify(payload)
        });
        data = await response.json();
        if (!response.ok) throw new Error(data.detail || "Could not add the meeting.");
        resultBox.textContent = data.message || "Meeting added to Google Calendar.";
        if (data.calendar_start && data.calendar_end) {
            resultBox.textContent += "\\nNigeria time: " + data.calendar_start.slice(11, 16) + " – " + data.calendar_end.slice(11, 16) + " (WAT).";
        }
        if (data.end_time_estimated) resultBox.textContent += "\\nEnd time estimated using a 60-minute duration.";
        if (data.timezone_assumed) resultBox.textContent += "\\nTimezone not stated in email; Africa/Lagos was assumed.";
        if (data.event_link) {
            const link = document.createElement("a"); link.href = data.event_link; link.target = "_blank";
            link.rel = "noopener noreferrer"; link.textContent = " View calendar event"; resultBox.appendChild(link);
        }
    } catch (error) {
        resultBox.textContent = "Calendar error: " + error.message;
        if (error.message.toLowerCase().includes("not connected")) refreshCalendarConnectionStatus();
    } finally {
        button.disabled = false;
    }
}

// Push notifications: the user enables permission with a clear button tap.
let daPushSetupStarted = false;

async function fetchDAShEndpoint(path, options, stage) {
    try {
        return await fetch(new URL(path, window.location.origin), options || {});
    } catch (error) {
        throw new Error(stage + " could not reach the D-Assist server. Check your connection and retry. (" + (error.message || error) + ")");
    }
}

function base64UrlToUint8Array(value) {
    const padding = "=".repeat((4 - value.length % 4) % 4);
    const base64 = (value + padding).replace(/-/g, "+").replace(/_/g, "/");
    const raw = window.atob(base64);
    const output = new Uint8Array(raw.length);
    for (let i = 0; i < raw.length; i++) output[i] = raw.charCodeAt(i);
    return output;
}

function getPushNotice() {
    let notice = document.getElementById("da-push-notice");
    if (notice) return notice;

    notice = document.createElement("div");
    notice.id = "da-push-notice";
    notice.style.cssText = "position:fixed;z-index:99999;right:16px;bottom:16px;max-width:340px;width:calc(100% - 32px);padding:14px;background:#ffffff;color:#172033;border:1px solid #d8dee9;border-radius:12px;box-shadow:0 8px 28px rgba(0,0,0,.18);font:14px/1.45 Arial,sans-serif;display:none;";

    const message = document.createElement("div");
    message.id = "da-push-message";
    message.textContent = "Get phone notifications when D-Assist finds a meeting that needs your approval.";
    message.style.marginBottom = "10px";

    const button = document.createElement("button");
    button.id = "da-enable-push";
    button.type = "button";
    button.textContent = "Enable phone notifications";
    button.style.cssText = "background:#155eef;color:#fff;border:0;border-radius:8px;padding:10px 13px;font-weight:600;cursor:pointer;width:100%;";
    button.addEventListener("click", () => enableDAShPushNotifications(button));

    notice.appendChild(message);
    notice.appendChild(button);
    document.body.appendChild(notice);
    return notice;
}

function setPushNotice(message, showButton) {
    const notice = getPushNotice();
    document.getElementById("da-push-message").textContent = message;
    document.getElementById("da-enable-push").style.display = showButton ? "block" : "none";
    notice.style.display = "block";
    if (!showButton) {
        window.setTimeout(() => { notice.style.display = "none"; }, 5000);
    }
}

async function getDAShPushRegistration() {
    if (!("serviceWorker" in navigator) || !("PushManager" in window)) {
        throw new Error("This browser does not support web push notifications.");
    }
    let workerCheck;
    try {
        workerCheck = await fetchDAShEndpoint("/sw.js", { cache: "no-store", credentials: "same-origin" }, "Service worker loading");
    } catch (error) {
        throw new Error("Could not reach the notification worker. Check that the app is online, then retry. Details: " + (error.message || error));
    }
    if (!workerCheck.ok) throw new Error("The notification worker could not be loaded (HTTP " + workerCheck.status + ").");
    const workerText = await workerCheck.text();
    if (!workerText || workerText.toLowerCase().includes("<html")) throw new Error("The /sw.js address did not return JavaScript.");

    let registration;
    try {
        registration = await navigator.serviceWorker.register("/sw.js", { scope: "/", updateViaCache: "none" });
    } catch (error) {
        throw new Error("Chrome could not register the notification worker: " + (error.message || error));
    }
    try {
        return await Promise.race([
            navigator.serviceWorker.ready,
            new Promise((_, reject) => window.setTimeout(() => reject(new Error("The notification worker did not become active. Close and reopen D-Assist, then try once more.")), 20000))
        ]);
    } catch (error) {
        throw error;
    }
}

async function saveDAShPushSubscription(registration) {
    const keyResponse = await fetchDAShEndpoint("/push/public-key", { credentials: "same-origin", cache: "no-store" }, "Loading the notification security key");
    const keyData = await keyResponse.json();
    if (!keyResponse.ok || !keyData.public_key) {
        throw new Error(keyData.detail || "Could not load the notification security key.");
    }

    let subscription = await registration.pushManager.getSubscription();
    if (!subscription) {
        subscription = await registration.pushManager.subscribe({
            userVisibleOnly: true,
            applicationServerKey: base64UrlToUint8Array(keyData.public_key)
        });
    }

    const saveResponse = await fetchDAShEndpoint("/push/subscribe", {
        method: "POST",
        credentials: "same-origin",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ subscription: subscription.toJSON() })
    }, "Saving the notification subscription");
    const saveData = await saveResponse.json();
    if (!saveResponse.ok) {
        throw new Error(saveData.detail || "D-Assist could not save this phone's notification subscription.");
    }
    return saveData;
}

async function refreshPushSettingsStatus(message) {
    const status = document.getElementById("settings-push-status");
    const enableButton = document.getElementById("settings-enable-push");
    if (!status) return;

    if (message) {
        status.textContent = message;
        if (enableButton) enableButton.textContent = "Enable phone notifications";
        return;
    }

    if (!("Notification" in window) || !("serviceWorker" in navigator) || !("PushManager" in window)) {
        status.textContent = "This browser does not support web push notifications.";
        if (enableButton) enableButton.textContent = "Notifications not supported";
        return;
    }

    if (Notification.permission === "denied") {
        status.textContent = "Notifications are blocked for this site. Change the permission in Chrome site settings.";
        if (enableButton) enableButton.textContent = "Allow notifications in Chrome settings";
        return;
    }

    if (Notification.permission !== "granted") {
        status.textContent = "Notifications have not been enabled on this device.";
        if (enableButton) enableButton.textContent = "Enable phone notifications";
        return;
    }

    status.textContent = "Checking this device's notification registration...";
    if (enableButton) enableButton.disabled = true;
    try {
        const registration = await navigator.serviceWorker.getRegistration("/");
        const browserSubscription = registration ? await registration.pushManager.getSubscription() : null;
        const response = await fetchDAShEndpoint("/push/status", {
            credentials: "same-origin", cache: "no-store"
        }, "Checking notification registration");
        let data = {};
        try { data = await response.json(); } catch (_) {}
        if (!response.ok) throw new Error(data.detail || "Could not verify notification registration.");

        const registered = Boolean(browserSubscription) && data.status === "subscribed";
        status.textContent = registered
            ? "Phone notifications are enabled and this device is registered."
            : "Notification permission is allowed, but this device is not fully registered. Select Enable phone notifications to finish setup.";
        if (enableButton) enableButton.textContent = registered
            ? "Refresh device registration"
            : "Finish enabling phone notifications";
    } catch (error) {
        status.textContent = "Could not verify notification registration: " + error.message;
        if (enableButton) enableButton.textContent = "Check / enable phone notifications";
    } finally {
        if (enableButton) enableButton.disabled = false;
    }
}

async function enableDAShPushNotifications(buttonOverride) {
    const button = buttonOverride || document.getElementById("da-enable-push") || document.getElementById("settings-enable-push");
    const originalText = button ? button.textContent : "Enable phone notifications";
    const updateStage = (message) => {
        if (button) button.textContent = message;
        refreshPushSettingsStatus(message);
        const notice = document.getElementById("da-push-notice");
        if (notice) {
            notice.style.display = "block";
            document.getElementById("da-push-message").textContent = message;
        }
    };
    if (button) { button.disabled = true; button.textContent = "Starting..."; }
    try {
        if (!("Notification" in window)) throw new Error("This browser does not support notifications.");
        let permission = Notification.permission;
        if (permission !== "granted") {
            updateStage("Requesting permission...");
            permission = await Notification.requestPermission();
        }
        if (permission !== "granted") throw new Error("Notification permission was not granted. Allow notifications for this site in Chrome settings.");

        updateStage("Registering service worker...");
        const registration = await getDAShPushRegistration();

        updateStage("Loading notification security key...");
        const keyResponse = await fetchDAShEndpoint("/push/public-key", { credentials: "same-origin", cache: "no-store" }, "Loading the notification security key");
        const keyData = await keyResponse.json();
        if (!keyResponse.ok || !keyData.public_key) throw new Error(keyData.detail || "Could not load the notification security key.");

        updateStage("Creating this phone's subscription...");
        let subscription = await registration.pushManager.getSubscription();
        if (!subscription) {
            subscription = await registration.pushManager.subscribe({
                userVisibleOnly: true,
                applicationServerKey: base64UrlToUint8Array(keyData.public_key)
            });
        }

        updateStage("Saving subscription to D-Assist...");
        const saveResponse = await fetchDAShEndpoint("/push/subscribe", {
            method: "POST", credentials: "same-origin",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ subscription: subscription.toJSON() })
        }, "Saving the notification subscription");
        const saveData = await saveResponse.json();
        if (!saveResponse.ok) throw new Error(saveData.detail || "D-Assist could not save this phone's notification subscription.");

        const success = "Phone notifications are enabled on this device.";
        setPushNotice(success + " D-Assist will alert you when a meeting needs your approval.", false);
        await refreshPushSettingsStatus(success);
    } catch (error) {
        console.error("D-Assist push setup failed:", error);
        const message = "Notification setup stopped: " + error.message;
        setPushNotice(message, true);
        refreshPushSettingsStatus(message);
    } finally {
        if (button) { button.disabled = false; button.textContent = originalText; }
    }
}

async function initializePushNotifications() {
    if (daPushSetupStarted) return;
    daPushSetupStarted = true;
    if (!("Notification" in window) || !("serviceWorker" in navigator) || !("PushManager" in window)) {
        console.warn("This browser does not support D-Assist web push notifications.");
        return;
    }

    if (Notification.permission === "granted") {
        try {
            const registration = await getDAShPushRegistration();
            await saveDAShPushSubscription(registration);
            console.log("This device is registered for D-Assist push notifications.");
        } catch (error) {
            console.error("Could not register this device for push notifications:", error);
            setPushNotice("D-Assist could not finish setting up phone notifications: " + error.message, true);
        }
    } else if (Notification.permission === "default") {
        getPushNotice().style.display = "block";
    } else {
        console.warn("Notifications are blocked for this site in browser settings.");
    }
}

// Promise Tracker: extracted commitments are displayed for review and only saved on confirmation.
function escapePromiseHtml(value) {
    return String(value || "").replace(/[&<>"']/g, ch => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[ch]));
}
let promiseReviewItems = [];
let promiseReviewSource = {source_type:"transcript", source_reference:""};
async function extractPromises() {
    const button = document.getElementById("promise-extract-button");
    const status = document.getElementById("promise-extract-status");
    const sourceText = document.getElementById("promise-source-text").value.trim();
    if (!sourceText) { status.textContent = "Paste an email or transcript first."; return; }
    button.disabled = true; button.textContent = "Extracting..."; status.textContent = "Checking for clear commitments...";
    try {
        const data = await promiseFetchJson("/promises/extract", {method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({source_text:sourceText,source_type:document.getElementById("promise-source-type").value,source_reference:document.getElementById("promise-source-reference").value})}, "Commitment extraction failed.");
        promiseReviewItems = data.commitments || []; promiseReviewSource = {source_type:data.source_type,source_reference:data.source_reference};
        renderPromiseReview(); status.textContent = promiseReviewItems.length ? "Review each item below. Nothing has been saved yet." : "No clear commitments were found.";
    } catch (error) { status.textContent = error.message; }
    finally { button.disabled = false; button.textContent = "Find commitments"; }
}
function renderPromiseReview() {
    const host = document.getElementById("promise-review-list");
    if (!promiseReviewItems.length) { host.innerHTML = ""; return; }
    host.innerHTML = promiseReviewItems.map((p,i)=>`<div style="border:1px solid #cbd5e1;border-radius:8px;padding:12px;margin:10px 0;"><strong>Commitment ${i+1}</strong><input id="promise-review-text-${i}" value="${escapePromiseHtml(p.commitment)}" aria-label="Commitment"><input id="promise-review-owner-${i}" value="${escapePromiseHtml(p.responsible_person)}" placeholder="Responsible person"><input id="promise-review-date-${i}" type="date" value="${/^\\d{4}-\\d{2}-\\d{2}$/.test(p.due_date||"")?p.due_date:""}"><p style="font-size:13px;color:#64748b;">Evidence: ${escapePromiseHtml(p.evidence)}</p><button type="button" onclick="saveExtractedPromise(${i})">Confirm and save</button></div>`).join("");
}
async function promiseFetchJson(url, options = {}, fallback = "The Promise Tracker request failed.") {
    let response;
    try {
        response = await fetch(url, {...options, credentials:"same-origin", cache:"no-store"});
    } catch (error) {
        throw new Error("Network connection failed. Check your connection and try again.");
    }
    let data = {};
    try { data = await response.json(); } catch (_) {
        if (!response.ok) throw new Error(fallback + " (HTTP " + response.status + "). The server returned an unreadable response.");
    }
    if (!response.ok) throw new Error(data.detail || fallback + " (HTTP " + response.status + ").");
    return data;
}
async function savePromiseRecord(record) {
    return await promiseFetchJson("/promises", {method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(record)}, "Could not save commitment.");
}
async function saveExtractedPromise(i) {
    const p = promiseReviewItems[i];
    if (!p) return;
    const button = document.querySelector(`#promise-review-list button[onclick="saveExtractedPromise(${i})"]`);
    if (button) { button.disabled = true; button.textContent = "Saving..."; }
    const record = {commitment:document.getElementById(`promise-review-text-${i}`).value,responsible_person:document.getElementById(`promise-review-owner-${i}`).value,due_date:document.getElementById(`promise-review-date-${i}`).value,source_type:promiseReviewSource.source_type,source_reference:promiseReviewSource.source_reference,source_excerpt:p.evidence||""};
    try { await savePromiseRecord(record); promiseReviewItems.splice(i,1); renderPromiseReview(); document.getElementById("promise-extract-status").textContent="Saved. Review and save any remaining commitments."; await loadPromises(); }
    catch(error) { document.getElementById("promise-extract-status").textContent=error.message; if (button) { button.disabled = false; button.textContent = "Confirm and save"; } }
}
async function saveManualPromise() {
    const textField = document.getElementById("promise-manual-text");
    if (!textField.value.trim()) { alert("Enter the commitment before saving."); return; }
    try {
      await savePromiseRecord({commitment:textField.value,responsible_person:document.getElementById("promise-manual-owner").value,due_date:document.getElementById("promise-manual-due").value,source_type:"manual"});
      textField.value=""; document.getElementById("promise-manual-owner").value=""; document.getElementById("promise-manual-due").value="";
      await loadPromises();
    } catch(error) { alert(error.message); }
}
async function updatePromiseStatus(id,status) {
    try { await promiseFetchJson(`/promises/${encodeURIComponent(id)}`,{method:"PATCH",headers:{"Content-Type":"application/json"},body:JSON.stringify({status})},"Could not update commitment."); await loadPromises(); }
    catch(error) { alert(error.message); }
}
async function deletePromise(id) {
    if(!confirm("Delete this commitment?")) return;
    try { await promiseFetchJson(`/promises/${encodeURIComponent(id)}`,{method:"DELETE"},"Could not delete commitment."); await loadPromises(); }
    catch(error) { alert(error.message); }
}
async function preparePromiseFollowUp(id) {
    try {
        const d=await promiseFetchJson(`/promises/${encodeURIComponent(id)}/follow-up-draft`,{method:"POST"},"Could not prepare follow-up email.");
        const text=`Subject: ${d.subject}\n\n${d.body}`;
        const w=window.open("","_blank");
        if(w){w.document.write("<title>Follow-up draft</title><pre style='white-space:pre-wrap;font:16px Arial;padding:20px'>"+escapePromiseHtml(text)+"</pre>");}
        else { alert(text); }
    } catch(error) { alert(error.message); }
}
async function loadPreMeetingPromises() {
    const host=document.getElementById("promise-premeeting-list"); if(!host) return;
    try {
        const d=await promiseFetchJson("/promises",{},"Could not load promises.");
        const rows=(d.promises||[]).filter(p=>(p.display_status||p.status)!=="completed");
        host.innerHTML=rows.length?rows.slice(0,8).map(p=>`<p style="padding:8px;border-bottom:1px solid #e2e8f0;margin:0;"><strong>${escapePromiseHtml(p.commitment)}</strong><br><small>${escapePromiseHtml(p.responsible_person||"Unassigned")} · ${escapePromiseHtml(p.due_date||"No due date")} · ${escapePromiseHtml(p.display_status||p.status)}</small></p>`).join(""):"No outstanding promises.";
    } catch(error) { host.textContent=error.message; }
}
async function loadPromises() {
    const host=document.getElementById("promise-list"); if(!host) return;
    host.textContent="Loading commitments...";
    try {
        const d=await promiseFetchJson("/promises",{},"Could not load Promise Tracker.");
        const rows=d.promises||[]; if(!rows.length){host.textContent="No commitments saved yet.";return;}
        host.innerHTML=rows.map(p=>{const status=p.display_status||p.status;const due=p.due_date?new Date(p.due_date+"T00:00:00").toLocaleDateString():"No due date";return `<article style="border:1px solid #cbd5e1;border-radius:8px;padding:12px;margin:10px 0;"><div style="display:flex;justify-content:space-between;gap:8px;flex-wrap:wrap;"><strong>${escapePromiseHtml(p.commitment)}</strong><strong>${escapePromiseHtml(status.toUpperCase())}</strong></div><p style="margin:8px 0;color:#64748b;">Responsible: ${escapePromiseHtml(p.responsible_person||"Not assigned")} · Due: ${escapePromiseHtml(due)}</p><p style="font-size:13px;color:#64748b;">Source: ${escapePromiseHtml(p.source_type||"manual")} ${escapePromiseHtml(p.source_reference||"")}</p><button type="button" style="width:auto;padding:8px 10px;" onclick="updatePromiseStatus('${p.id}','${status==='completed'?'pending':'completed'}')">Mark ${status==='completed'?'pending':'completed'}</button> ${status==='overdue'?`<button type="button" style="width:auto;padding:8px 10px;background:#475569;" onclick="preparePromiseFollowUp('${p.id}')">Prepare follow-up email</button>`:""} <button type="button" style="width:auto;padding:8px 10px;background:#b42318;" onclick="deletePromise('${p.id}')">Delete</button></article>`;}).join("");
    } catch(error) { host.textContent=error.message; }
}

// Service worker registration now starts only when the user enables notifications.
        </script>
    </body>
    </html>
    """

def extract_meeting_text(file_bytes, extension):
    """Extract readable text from supported meeting transcript files."""

    if extension == "pdf":
        from pypdf import PdfReader

        reader = PdfReader(io.BytesIO(file_bytes))
        return "\n".join(
            page.extract_text() or ""
            for page in reader.pages
        )

    elif extension == "docx":
        from docx import Document

        document = Document(io.BytesIO(file_bytes))

        paragraphs = [
            paragraph.text
            for paragraph in document.paragraphs
            if paragraph.text.strip()
        ]

        for table in document.tables:
            for row in table.rows:
                paragraphs.append(
                    " | ".join(cell.text for cell in row.cells)
                )

        return "\n".join(paragraphs)

    elif extension in ["txt", "vtt", "srt"]:
        text = file_bytes.decode("utf-8-sig", errors="replace")

        if extension in ["vtt", "srt"]:
            cleaned_lines = []

            for line in text.splitlines():
                stripped = line.strip()

                if not stripped:
                    continue

                if stripped.upper() == "WEBVTT":
                    continue

                if stripped.isdigit():
                    continue

                if "-->" in stripped:
                    continue

                cleaned_lines.append(stripped)

            return "\n".join(cleaned_lines)

        return text

    return ""


@app.post("/meeting/analyze")
async def analyze_meeting(
    file: UploadFile = File(...),
    current_user=Depends(get_current_user)
):
    """Analyse an uploaded meeting transcript using Gemini."""

    allowed_extensions = ["pdf", "docx", "txt", "vtt", "srt"]

    filename = file.filename or "meeting_transcript"
    extension = filename.rsplit(".", 1)[-1].lower() if "." in filename else ""

    if extension not in allowed_extensions:
        raise HTTPException(
            status_code=400,
            detail="Unsupported file. Upload PDF, DOCX, TXT, VTT or SRT."
        )

    try:
        file_bytes = await file.read()

        if not file_bytes:
            raise HTTPException(
                status_code=400,
                detail="The uploaded file is empty."
            )

        if len(file_bytes) > 10 * 1024 * 1024:
            raise HTTPException(
                status_code=413,
                detail="File is too large. Maximum upload size is 10 MB."
            )

        transcript = extract_meeting_text(file_bytes, extension)

        if not transcript.strip():
            raise HTTPException(
                status_code=400,
                detail="No readable meeting transcript text was found."
            )

        if len(transcript) > 100000:
            raise HTTPException(
                status_code=413,
                detail="Transcript is too long. Please upload a shorter transcript."
            )

        client = genai.Client(
            api_key=os.environ["GEMINI_API_KEY"]
        )

        prompt = f"""
You are Demekaa AI Meeting Assistant.

Analyse the meeting transcript below carefully.

Do not invent information. If an owner, date, deadline or decision
is not stated, write "Not specified".

Return ONLY valid JSON using this exact structure:

{{
    "meeting_title": "",
    "summary": "",
    "participants": [],
    "key_discussions": [],
    "decisions": [],
    "action_points": [
        {{
            "task": "",
            "owner": "Not specified",
            "deadline": "Not specified"
        }}
    ],
    "unresolved_issues": [],
    "follow_up_recommendations": []
}}

Requirements:
- Summarise the purpose and important outcomes of the meeting.
- Identify the main topics discussed.
- Separate confirmed decisions from suggestions.
- Extract tasks that participants agreed to carry out.
- Include owners and deadlines only when supported by the transcript.
- Identify questions or issues that remain unresolved.
- Recommend practical follow-up actions.
- Do not invent participants or meeting dates.
- Use clear, professional language.

MEETING TRANSCRIPT:

{transcript}
"""

        result = client.models.generate_content(
            model="gemini-3.5-flash-lite",
            contents=prompt
        )
        response_text = (result.text or "").strip()
        if not response_text:
            raise HTTPException(
                status_code=502,
                detail="The AI returned an empty meeting report."
            )

        # Remove optional Markdown code fences.
        if response_text.startswith("```"):
            response_text = response_text.replace("```json", "", 1)
            response_text = response_text.replace("```", "").strip()

        # Extract the JSON object.
        start = response_text.find("{")
        end = response_text.rfind("}")

        if start == -1 or end == -1:
            raise HTTPException(
                status_code=502,
                detail="The AI did not return a valid meeting report."
            )

        report = json.loads(response_text[start:end + 1])

        return {
            "message": "Meeting transcript analysed successfully",
            "filename": filename,
            "report": report
        }

    except HTTPException:
        raise

    except json.JSONDecodeError:
        raise HTTPException(
            status_code=502,
            detail="The AI returned a report that could not be read. Please try again."
        )

    except Exception as error:
        print("Meeting analysis error:", str(error))

        raise HTTPException(
            status_code=500,
            detail="Meeting analysis failed. Please try again."
        )

    finally:
        await file.close()
