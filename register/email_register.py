from __future__ import annotations

import email
import html
import imaplib
import json
import ssl
import os
import random
import re
import string
import time
from datetime import datetime, timezone
from email.header import decode_header
from email.utils import parseaddr, parsedate_to_datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

try:
    from curl_cffi import requests as curl_requests
except ImportError:
    curl_requests = None

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

# ============================================================
# 自建邮件服务配置（兼容 dreamhunter2333/cloudflare_temp_email / vmail）
# ============================================================

_config_path = Path(__file__).parent / "config.json"
_conf: Dict[str, Any] = {}
if _config_path.exists():
    with _config_path.open("r", encoding="utf-8") as _f:
        _conf = json.load(_f)

MAIL_PROVIDER = str(_conf.get("mail_provider", "cloudflare") or "cloudflare").strip().lower()
MAIL_API_BASE = str(_conf.get("mail_api_base", "")).rstrip("/")
MAIL_ADMIN_AUTH = str(_conf.get("mail_admin_auth", ""))
MAIL_DOMAIN = str(_conf.get("mail_domain", ""))
PROXY = str(_conf.get("proxy", ""))

# ============================================================
# Outlook 邮箱池配置
# ============================================================

OUTLOOK_TOKEN_PREFIX = "outlook-pool:"
GRAPH_ORIGIN = "https://graph.microsoft.com"
OUTLOOK_ORIGIN = "https://outlook.office.com"
GRAPH_SCOPES = "offline_access https://graph.microsoft.com/Mail.Read https://graph.microsoft.com/User.Read"
GRAPH_DEFAULT_SCOPE = "https://graph.microsoft.com/.default"
IMAP_HOST = "outlook.office365.com"
IMAP_PORT = 993
REQUEST_TIMEOUT_SECONDS = 45
LOCK_STALE_SECONDS = 60
OUTLOOK_RESERVATION_TTL_MS = 30 * 60 * 1000

TOKEN_ENDPOINTS = [
    {
        "name": "live",
        "url": "https://login.live.com/oauth20_token.srf",
        "extra_data": {},
    },
    {
        "name": "entra-consumers-delegated",
        "url": "https://login.microsoftonline.com/consumers/oauth2/v2.0/token",
        "extra_data": {"scope": GRAPH_SCOPES},
    },
    {
        "name": "entra-common-delegated",
        "url": "https://login.microsoftonline.com/common/oauth2/v2.0/token",
        "extra_data": {"scope": GRAPH_SCOPES},
    },
    {
        "name": "entra-common-default",
        "url": "https://login.microsoftonline.com/common/oauth2/v2.0/token",
        "extra_data": {"scope": GRAPH_DEFAULT_SCOPE},
    },
    {
        "name": "entra-common-outlook",
        "url": "https://login.microsoftonline.com/common/oauth2/v2.0/token",
        "extra_data": {},
    },
]


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="milliseconds").replace("+00:00", "Z")


def _compact_text(value: Any, limit: int = 600) -> str:
    text = str(value or "").replace("\r", " ").replace("\n", " ").strip()
    return text[:limit]


def _redact(value: Any, secrets: Optional[List[str]] = None) -> str:
    text = _compact_text(value, 1000)
    key_pattern = r"access[_-]?token|refresh[_-]?token|accessToken|refreshToken|password|clientSecret"
    text = re.sub(rf"((?:{key_pattern})\s*[=:]\s*)[^&\s\"'}}]+", r"\1[REDACTED]", text, flags=re.IGNORECASE)
    text = re.sub(rf"(\"(?:{key_pattern})\"\s*:\s*\")[^\"]+", r"\1[REDACTED]", text, flags=re.IGNORECASE)
    text = re.sub(rf"('(?:{key_pattern})'\s*:\s*')[^']+", r"\1[REDACTED]", text, flags=re.IGNORECASE)
    text = re.sub(r"(Authorization\s*:\s*Bearer\s+)[^\s\"'}]+", r"\1[REDACTED]", text, flags=re.IGNORECASE)
    for secret in secrets or []:
        raw = str(secret or "")
        if len(raw) > 3:
            text = text.replace(raw, "[REDACTED]")
    return text


def _resolve_outlook_pool_path() -> Path:
    data_dir = Path(os.environ.get("DATA_DIR") or "/data").resolve()
    raw = str(_conf.get("outlook_pool_path") or os.environ.get("OUTLOOK_POOL_PATH") or "").strip()
    path = Path(raw) if raw else data_dir / "outlook_mail_pool.json"
    resolved = path.resolve() if path.is_absolute() else (data_dir / path).resolve()
    try:
        resolved.relative_to(data_dir)
    except ValueError as exc:
        raise RuntimeError("Outlook 账号池路径必须位于 DATA_DIR 目录内") from exc
    return resolved


def _outlook_poll_timeout(default: int = 120) -> int:
    try:
        value = int(_conf.get("outlook_poll_timeout") or _conf.get("outlook_poll_timeout_sec") or default)
    except (TypeError, ValueError):
        value = default
    return max(30, min(value, 300))


def _outlook_poll_interval(default: float = 3.0) -> float:
    try:
        value = float(_conf.get("outlook_poll_interval") or _conf.get("outlook_poll_interval_sec") or default)
    except (TypeError, ValueError):
        value = default
    return max(1.0, min(value, 15.0))


def _outlook_mark_used_on_allocate() -> bool:
    raw = _conf.get("outlook_mark_used_on_allocate", True)
    if isinstance(raw, bool):
        return raw
    return str(raw).strip().lower() not in {"0", "false", "no", "off"}


def _timestamp_ms(value: str) -> int:
    raw = str(value or "").strip()
    if not raw:
        return 0
    try:
        return int(datetime.fromisoformat(raw.replace("Z", "+00:00")).timestamp() * 1000)
    except ValueError:
        return 0


class OutlookPoolLock:
    def __init__(self, lock_path: Path, timeout: float = 8.0) -> None:
        self.lock_path = lock_path
        self.timeout = timeout
        self.fd: Optional[int] = None

    def __enter__(self) -> "OutlookPoolLock":
        self.lock_path.parent.mkdir(parents=True, exist_ok=True)
        started = time.time()
        while time.time() - started < self.timeout:
            try:
                self.fd = os.open(str(self.lock_path), os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o600)
                os.write(self.fd, f"{os.getpid()}\n{_utc_now()}\n".encode("utf-8"))
                return self
            except FileExistsError:
                self._remove_if_stale()
                time.sleep(0.08)
        raise RuntimeError("Outlook 账号池正被其他任务写入，请稍后重试")

    def _remove_if_stale(self) -> None:
        try:
            lines = self.lock_path.read_text(encoding="utf-8").splitlines()
            timestamp = lines[1] if len(lines) > 1 else ""
            lock_time = _timestamp_ms(timestamp)
            if not lock_time:
                lock_time = int(self.lock_path.stat().st_mtime * 1000)
            if int(time.time() * 1000) - lock_time > LOCK_STALE_SECONDS * 1000:
                self.lock_path.unlink(missing_ok=True)
        except OSError:
            pass

    def __exit__(self, exc_type, exc, tb) -> None:
        if self.fd is not None:
            os.close(self.fd)
            self.fd = None
        try:
            self.lock_path.unlink()
        except FileNotFoundError:
            pass


def _empty_outlook_pool() -> Dict[str, Any]:
    return {"version": 1, "updatedAt": _utc_now(), "accounts": []}


def _read_outlook_pool(pool_path: Path) -> Dict[str, Any]:
    if not pool_path.exists():
        return _empty_outlook_pool()
    with pool_path.open("r", encoding="utf-8") as handle:
        payload = json.load(handle)
    accounts = payload.get("accounts") if isinstance(payload, dict) else []
    return {
        "version": 1,
        "updatedAt": str(payload.get("updatedAt") or _utc_now()) if isinstance(payload, dict) else _utc_now(),
        "accounts": accounts if isinstance(accounts, list) else [],
    }


def _write_outlook_pool(pool_path: Path, pool: Dict[str, Any]) -> None:
    pool_path.parent.mkdir(parents=True, exist_ok=True)
    next_pool = {
        "version": 1,
        "updatedAt": _utc_now(),
        "accounts": [
            {
                **{key: value for key, value in account.items() if key not in {"password", "hasPassword"}},
                "hasRefreshToken": bool(account.get("refreshToken")),
            }
            for account in pool.get("accounts", [])
            if isinstance(account, dict)
        ],
    }
    tmp_path = pool_path.with_name(pool_path.name + ".tmp")
    fd = os.open(str(tmp_path), os.O_CREAT | os.O_WRONLY | os.O_TRUNC, 0o600)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            json.dump(next_pool, handle, ensure_ascii=False, indent=2)
            handle.write("\n")
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(tmp_path, pool_path)
        try:
            os.chmod(pool_path, 0o600)
        except OSError:
            pass
    except Exception:
        try:
            tmp_path.unlink()
        except FileNotFoundError:
            pass
        raise


def _mutate_outlook_pool(mutator):
    pool_path = _resolve_outlook_pool_path()
    with OutlookPoolLock(Path(str(pool_path) + ".lock")):
        pool = _read_outlook_pool(pool_path)
        result = mutator(pool)
        _write_outlook_pool(pool_path, pool)
        return result


def _find_account(accounts: List[Dict[str, Any]], account_id: str) -> Optional[Dict[str, Any]]:
    return next((account for account in accounts if str(account.get("id") or "") == account_id), None)


def _is_available_outlook_account(account: Dict[str, Any]) -> bool:
    return (
        bool(account.get("enabled", True))
        and not bool(account.get("used", False))
        and str(account.get("status") or "pending") != "error"
        and (
            not account.get("reservedAt")
            or int(time.time() * 1000) - _timestamp_ms(str(account.get("reservedAt") or "")) > OUTLOOK_RESERVATION_TTL_MS
        )
        and bool(str(account.get("email") or "").strip())
        and bool(str(account.get("clientId") or "").strip())
        and bool(str(account.get("refreshToken") or "").strip())
    )


def _allocate_outlook_account() -> Tuple[str, str]:
    def allocate(pool: Dict[str, Any]) -> Dict[str, Any]:
        accounts = [item for item in pool.get("accounts", []) if isinstance(item, dict)]
        selected = next((item for item in accounts if _is_available_outlook_account(item)), None)
        if not selected:
            raise RuntimeError("Outlook 邮箱池没有可用账号，请先在 WebUI 导入并启用账号")
        timestamp = _utc_now()
        selected["reservedAt"] = timestamp
        selected["lastError"] = ""
        selected["status"] = "pending"
        selected["updatedAt"] = timestamp
        if _outlook_mark_used_on_allocate():
            selected["used"] = True
            selected["lastUsedAt"] = timestamp
        return dict(selected)

    account = _mutate_outlook_pool(allocate)
    email_addr = str(account.get("email") or "").strip()
    token = OUTLOOK_TOKEN_PREFIX + json.dumps(
        {"accountId": account.get("id"), "email": email_addr, "allocatedAt": _utc_now()},
        ensure_ascii=False,
        separators=(",", ":"),
    )
    print(f"[*] Outlook 邮箱池分配成功: {email_addr}")
    return email_addr, token


def _update_outlook_account_runtime(account_id: str, updates: Dict[str, Any]) -> None:
    def update(pool: Dict[str, Any]) -> None:
        account = _find_account(pool.get("accounts", []), account_id)
        if not account:
            return None
        timestamp = _utc_now()
        account.pop("password", None)
        account.pop("hasPassword", None)
        account.update({**updates, "updatedAt": timestamp})
        account["hasRefreshToken"] = bool(account.get("refreshToken"))
        return None

    _mutate_outlook_pool(update)


def _parse_outlook_token(dev_token: str, email_addr: str) -> Optional[Dict[str, str]]:
    raw = str(dev_token or "")
    if not raw.startswith(OUTLOOK_TOKEN_PREFIX):
        return None
    try:
        payload = json.loads(raw[len(OUTLOOK_TOKEN_PREFIX):])
    except json.JSONDecodeError:
        return None
    account_id = str(payload.get("accountId") or "").strip()
    token_email = str(payload.get("email") or email_addr or "").strip()
    if not account_id:
        return None
    allocated_at = str(payload.get("allocatedAt") or "").strip()
    return {"accountId": account_id, "email": token_email, "allocatedAt": allocated_at}


def _load_outlook_account_secret(account_id: str) -> Dict[str, Any]:
    pool_path = _resolve_outlook_pool_path()
    pool = _read_outlook_pool(pool_path)
    account = _find_account(pool.get("accounts", []), account_id)
    if not account:
        raise RuntimeError("Outlook 账号不存在或已被删除")
    return dict(account)


def _refresh_access_token(client_id: str, refresh_token: str, endpoint_names: Optional[List[str]] = None) -> Dict[str, str]:
    selected = [
        endpoint
        for endpoint in TOKEN_ENDPOINTS
        if endpoint_names is None or endpoint["name"] in endpoint_names
    ]
    errors: List[str] = []
    session, use_cffi = _create_session()

    for endpoint in selected:
        form = {
            "client_id": client_id,
            "refresh_token": refresh_token,
            "grant_type": "refresh_token",
            **endpoint["extra_data"],
        }
        try:
            response = _do_request(
                session,
                use_cffi,
                "post",
                endpoint["url"],
                data=form,
                headers={"Content-Type": "application/x-www-form-urlencoded", "Accept": "application/json"},
                timeout=REQUEST_TIMEOUT_SECONDS,
            )
            try:
                payload = response.json()
            except Exception:
                payload = {}
            access_token = str(payload.get("access_token") or "").strip()
            if 200 <= response.status_code < 300 and access_token:
                return {
                    "access_token": access_token,
                    "next_refresh_token": str(payload.get("refresh_token") or "").strip(),
                    "token_endpoint": endpoint["name"],
                }
            detail = payload.get("error_description") or payload.get("error") or getattr(response, "text", "")
            errors.append(f"{endpoint['name']} HTTP {response.status_code}: {_redact(detail, [refresh_token])}")
        except Exception as exc:
            errors.append(f"{endpoint['name']}: {_redact(exc, [refresh_token])}")

    raise RuntimeError(f"Token refresh failed on all endpoints: {' | '.join(errors)}")


def _build_xoauth2(email_addr: str, access_token: str) -> bytes:
    return f"user={email_addr}\x01auth=Bearer {access_token}\x01\x01".encode("utf-8")


def _open_mailbox(email_addr: str, access_token: str):
    client = imaplib.IMAP4_SSL(
        IMAP_HOST,
        IMAP_PORT,
        timeout=REQUEST_TIMEOUT_SECONDS,
        ssl_context=ssl.create_default_context(),
    )
    client.authenticate("XOAUTH2", lambda _: _build_xoauth2(email_addr, access_token))
    return client


def _decode_mime_header(value: str) -> str:
    if not value:
        return ""
    parts: List[str] = []
    for chunk, charset in decode_header(value):
        if isinstance(chunk, bytes):
            parts.append(chunk.decode(charset or "utf-8", errors="ignore"))
        else:
            parts.append(str(chunk))
    return "".join(parts).strip()


def _extract_text_part(message) -> str:
    if message.is_multipart():
        for part in message.walk():
            if part.get_content_maintype() == "multipart":
                continue
            if "attachment" in str(part.get("Content-Disposition") or "").lower():
                continue
            payload = part.get_payload(decode=True) or b""
            charset = part.get_content_charset() or "utf-8"
            text = payload.decode(charset, errors="ignore").strip()
            if part.get_content_type() == "text/plain" and text:
                return text
            if part.get_content_type() == "text/html" and text:
                return re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", html.unescape(text))).strip()
        return ""

    payload = message.get_payload(decode=True) or b""
    charset = message.get_content_charset() or "utf-8"
    text = payload.decode(charset, errors="ignore").strip()
    if message.get_content_type() == "text/html":
        return re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", html.unescape(text))).strip()
    return text


def _mailbox_candidates(mailbox: str) -> List[str]:
    normalized = str(mailbox or "INBOX").strip().lower()
    if normalized in {"junk", "junk email", "junk e-mail", "junkemail"}:
        return ["Junk", "Junk Email", "Junk E-Mail"]
    return ["INBOX"]


def _normalize_mailbox_label(mailbox: str) -> str:
    normalized = str(mailbox or "INBOX").strip().lower()
    return "Junk" if normalized in {"junk", "junk email", "junk e-mail", "junkemail"} else "INBOX"


def _normalize_mailbox_id(mailbox: str) -> str:
    return "junkemail" if _normalize_mailbox_label(mailbox) == "Junk" else "inbox"


def _select_mailbox(client, mailbox: str) -> None:
    for candidate in _mailbox_candidates(mailbox):
        status, _ = client.select(candidate, readonly=True)
        if status == "OK":
            return
    raise RuntimeError(f"Mailbox not found: {mailbox}")


def _to_timestamp(raw_date: str) -> int:
    if not raw_date:
        return 0
    try:
        parsed = parsedate_to_datetime(raw_date)
        if parsed.tzinfo is None:
            parsed = parsed.replace(tzinfo=timezone.utc)
        return int(parsed.timestamp() * 1000)
    except Exception:
        return 0


def _iso_from_ms(timestamp_ms: int) -> str:
    if not timestamp_ms:
        return ""
    return datetime.fromtimestamp(timestamp_ms / 1000, tz=timezone.utc).isoformat().replace("+00:00", "Z")


def _normalize_imap_message(message_id: bytes, raw_bytes: bytes, mailbox: str) -> Dict[str, Any]:
    parsed = email.message_from_bytes(raw_bytes)
    sender_name, sender_addr = parseaddr(parsed.get("From", ""))
    subject = _decode_mime_header(parsed.get("Subject", ""))
    body = _extract_text_part(parsed)
    timestamp_ms = _to_timestamp(parsed.get("Date", ""))
    return {
        "id": message_id.decode("utf-8", errors="ignore"),
        "mailbox": mailbox,
        "subject": subject,
        "fromAddress": sender_addr.strip(),
        "bodyPreview": body[:500],
        "bodyContent": body,
        "receivedAt": _iso_from_ms(timestamp_ms),
        "receivedTimestamp": timestamp_ms,
    }


def _fetch_imap_messages(email_addr: str, access_token: str, mailbox: str = "INBOX", top: int = 10) -> List[Dict[str, Any]]:
    client = None
    logical_mailbox = _normalize_mailbox_label(mailbox)
    try:
        client = _open_mailbox(email_addr, access_token)
        _select_mailbox(client, mailbox)
        status, data = client.search(None, "ALL")
        if status != "OK" or not data or not data[0]:
            return []
        message_ids = data[0].split()
        selected_ids = list(reversed(message_ids[-max(1, min(int(top or 10), 30)):]))
        messages: List[Dict[str, Any]] = []
        for message_id in selected_ids:
            fetch_status, fetch_data = client.fetch(message_id, "(BODY.PEEK[])")
            if fetch_status != "OK" or not fetch_data:
                continue
            raw_bytes = b""
            for item in fetch_data:
                if isinstance(item, tuple) and len(item) >= 2:
                    raw_bytes = item[1]
                    break
            if raw_bytes:
                messages.append(_normalize_imap_message(message_id, raw_bytes, logical_mailbox))
        return messages
    finally:
        if client is not None:
            try:
                client.logout()
            except Exception:
                pass


def _normalize_api_message(message: Dict[str, Any], mailbox: str) -> Dict[str, Any]:
    sender = message.get("from") or message.get("From") or {}
    email_address = sender.get("emailAddress") or sender.get("EmailAddress") or {} if isinstance(sender, dict) else {}
    body = message.get("body") or message.get("Body") or {}
    received = str(message.get("receivedDateTime") or message.get("ReceivedDateTime") or "").strip()
    timestamp_ms = 0
    if received:
        try:
            timestamp_ms = int(datetime.fromisoformat(received.replace("Z", "+00:00")).timestamp() * 1000)
        except ValueError:
            timestamp_ms = 0
    return {
        "id": str(message.get("id") or message.get("Id") or message.get("internetMessageId") or "").strip(),
        "mailbox": _normalize_mailbox_label(mailbox),
        "subject": str(message.get("subject") or message.get("Subject") or "").strip(),
        "fromAddress": str(email_address.get("address") or email_address.get("Address") or "").strip(),
        "bodyPreview": str(message.get("bodyPreview") or message.get("BodyPreview") or "").strip(),
        "bodyContent": str(body.get("content") or body.get("Content") or "").strip() if isinstance(body, dict) else "",
        "receivedAt": received,
        "receivedTimestamp": timestamp_ms,
    }


def _response_json_or_text(response) -> Dict[str, Any]:
    try:
        payload = response.json()
        return payload if isinstance(payload, dict) else {"value": payload}
    except Exception:
        return {"error": _compact_text(getattr(response, "text", ""), 500)}


def _fetch_graph_messages(access_token: str, mailbox: str, top: int = 10) -> List[Dict[str, Any]]:
    query = {
        "$top": str(max(1, min(int(top or 10), 30))),
        "$select": "id,internetMessageId,subject,from,bodyPreview,body,receivedDateTime",
        "$orderby": "receivedDateTime desc",
    }
    url = f"{GRAPH_ORIGIN}/v1.0/me/mailFolders/{_normalize_mailbox_id(mailbox)}/messages"
    session, use_cffi = _create_session()
    response = _do_request(
        session,
        use_cffi,
        "get",
        url,
        params=query,
        headers={"Accept": "application/json", "Authorization": f"Bearer {access_token}"},
        timeout=REQUEST_TIMEOUT_SECONDS,
    )
    data = _response_json_or_text(response)
    if response.status_code < 200 or response.status_code >= 300:
        raise RuntimeError(f"Graph HTTP {response.status_code}: {_redact(data)}")
    return [_normalize_api_message(item, mailbox) for item in data.get("value", []) if isinstance(item, dict)]


def _fetch_outlook_api_messages(access_token: str, mailbox: str, top: int = 10) -> List[Dict[str, Any]]:
    query = {
        "$top": str(max(1, min(int(top or 10), 30))),
        "$select": "Id,Subject,From,BodyPreview,Body,ReceivedDateTime",
        "$orderby": "ReceivedDateTime desc",
    }
    url = f"{OUTLOOK_ORIGIN}/api/v2.0/me/mailfolders/{_normalize_mailbox_id(mailbox)}/messages"
    session, use_cffi = _create_session()
    response = _do_request(
        session,
        use_cffi,
        "get",
        url,
        params=query,
        headers={"Accept": "application/json", "Authorization": f"Bearer {access_token}"},
        timeout=REQUEST_TIMEOUT_SECONDS,
    )
    data = _response_json_or_text(response)
    if response.status_code < 200 or response.status_code >= 300:
        raise RuntimeError(f"Outlook API HTTP {response.status_code}: {_redact(data)}")
    return [_normalize_api_message(item, mailbox) for item in data.get("value", []) if isinstance(item, dict)]


def _collect_outlook_messages(account: Dict[str, Any], top: int = 10) -> Dict[str, Any]:
    email_addr = str(account.get("email") or "").strip()
    client_id = str(account.get("clientId") or "").strip()
    refresh_token = str(account.get("refreshToken") or "").strip()
    current_refresh_token = refresh_token
    if not email_addr or not client_id or not refresh_token:
        raise RuntimeError("Outlook 账号缺少 email/clientId/refreshToken")

    def fetch_mailboxes(fetch_one) -> List[Dict[str, Any]]:
        messages: List[Dict[str, Any]] = []
        mailbox_errors: List[str] = []
        for mailbox in ["INBOX", "Junk"]:
            try:
                messages.extend(fetch_one(mailbox))
            except Exception as exc:
                mailbox_errors.append(f"{mailbox}: {_redact(exc, [current_refresh_token])}")
        if messages:
            return messages
        if mailbox_errors:
            raise RuntimeError(" | ".join(mailbox_errors))
        return []

    collectors = [
        (
            "imap",
            ["live", "entra-consumers-delegated", "entra-common-delegated"],
            lambda access_token: fetch_mailboxes(
                lambda mailbox: _fetch_imap_messages(email_addr, access_token, mailbox, top)
            ),
        ),
        (
            "graph",
            ["entra-common-delegated", "entra-consumers-delegated", "entra-common-default"],
            lambda access_token: fetch_mailboxes(
                lambda mailbox: _fetch_graph_messages(access_token, mailbox, top)
            ),
        ),
        (
            "outlook",
            ["entra-common-outlook", "entra-common-delegated"],
            lambda access_token: fetch_mailboxes(
                lambda mailbox: _fetch_outlook_api_messages(access_token, mailbox, top)
            ),
        ),
    ]
    errors: List[str] = []

    for transport, endpoint_names, fetcher in collectors:
        try:
            token = _refresh_access_token(client_id, current_refresh_token, endpoint_names)
            if token.get("next_refresh_token"):
                current_refresh_token = token["next_refresh_token"]
            messages = fetcher(token["access_token"])
            messages.sort(key=lambda item: int(item.get("receivedTimestamp") or 0), reverse=True)
            return {
                "messages": messages,
                "nextRefreshToken": current_refresh_token if current_refresh_token != refresh_token else "",
                "tokenEndpoint": token.get("token_endpoint") or "",
                "transport": transport,
            }
        except Exception as exc:
            errors.append(f"{transport}: {_redact(exc, [current_refresh_token])}")

    raise RuntimeError(f"Outlook 邮件读取失败：{' | '.join(errors)}")


def _message_text(message: Dict[str, Any]) -> str:
    return "\n".join(
        str(part or "")
        for part in [
            f"Subject: {message.get('subject') or ''}",
            message.get("fromAddress"),
            message.get("bodyPreview"),
            message.get("bodyContent"),
        ]
        if str(part or "").strip()
    )


def _wait_for_outlook_code(dev_token: str, email_addr: str, timeout: int) -> Optional[str]:
    parsed = _parse_outlook_token(dev_token, email_addr)
    if not parsed:
        return None

    account_id = parsed["accountId"]
    allocated_ms = _timestamp_ms(parsed.get("allocatedAt", ""))
    deadline = time.time() + max(timeout, _outlook_poll_timeout())
    last_error = ""

    while time.time() < deadline:
        account = _load_outlook_account_secret(account_id)
        try:
            result = _collect_outlook_messages(account)
            updates: Dict[str, Any] = {
                "status": "authorized",
                "lastAuthAt": _utc_now(),
                "lastError": "",
            }
            if result.get("nextRefreshToken"):
                updates["refreshToken"] = result["nextRefreshToken"]
            _update_outlook_account_runtime(account_id, updates)

            for message in result["messages"]:
                received_ms = int(message.get("receivedTimestamp") or 0)
                if allocated_ms and received_ms and received_ms < allocated_ms - 60_000:
                    continue
                code = extract_verification_code(_message_text(message))
                if code:
                    print("[*] Outlook 已提取到验证码")
                    return code
            last_error = "未找到本次分配后的验证码"
        except Exception as exc:
            last_error = _redact(exc, [str(account.get("refreshToken") or "")])
            _update_outlook_account_runtime(account_id, {"status": "error", "lastError": last_error})
        time.sleep(_outlook_poll_interval())

    if last_error:
        _update_outlook_account_runtime(account_id, {"lastError": last_error})
    return None


# ============================================================
# 适配层：为 DrissionPage_example.py 提供简单接口
# ============================================================


def get_email_and_token() -> Tuple[Optional[str], Optional[str]]:
    """
    按配置获取一个邮箱与后续读信 token。
    Cloudflare 模式：创建临时邮箱，返回 (email, jwt)。
    Outlook 模式：从自有 Outlook 邮箱池分配账号，返回 (email, outlook-token)。
    """
    if MAIL_PROVIDER == "outlook":
        try:
            return _allocate_outlook_account()
        except Exception as exc:
            print(f"[Error] Outlook 邮箱分配失败: {_redact(exc)}")
            return None, None

    email_addr, _password, jwt = create_temp_email()
    if email_addr and jwt:
        return email_addr, jwt
    return None, None


def get_oai_code(dev_token: str, email: str, timeout: int = 30) -> Optional[str]:
    """
    轮询邮箱获取 Grok/x.ai 发来的 OTP 验证码。
    返回去掉连字符后的字符串（如 "MM0SF3"），失败返回 None。
    """
    if str(dev_token or "").startswith(OUTLOOK_TOKEN_PREFIX):
        code = _wait_for_outlook_code(dev_token, email, timeout=timeout)
    else:
        code = wait_for_verification_code(jwt=dev_token, timeout=timeout)
    if code:
        code = code.replace("-", "")
    return code


# ============================================================
# 核心：与 vmail (https://github.com/...) 后端交互
# ============================================================


def _create_session():
    """优先 curl_cffi 走 chrome131 指纹，避免 Cloudflare 拦截"""
    if curl_requests:
        session = curl_requests.Session()
        session.headers.update({
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
            "Accept": "application/json",
            "Content-Type": "application/json",
        })
        if PROXY:
            session.proxies = {"http": PROXY, "https": PROXY}
        return session, True

    import urllib3
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
    s = requests.Session()
    retry = Retry(total=3, backoff_factor=1, status_forcelist=[429, 500, 502, 503, 504])
    adapter = HTTPAdapter(max_retries=retry)
    s.mount("https://", adapter)
    s.mount("http://", adapter)
    s.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Accept": "application/json",
        "Content-Type": "application/json",
    })
    if PROXY:
        s.proxies = {"http": PROXY, "https": PROXY}
    return s, False


def _do_request(session, use_cffi, method, url, **kwargs):
    if use_cffi:
        kwargs.setdefault("impersonate", "chrome131")
    return getattr(session, method)(url, **kwargs)


def _generate_local_part(min_len=8, max_len=13) -> str:
    chars = string.ascii_lowercase + string.digits
    length = random.randint(min_len, max_len)
    # 首字符必须是字母，避免某些校验拒绝纯数字开头
    return random.choice(string.ascii_lowercase) + "".join(
        random.choice(chars) for _ in range(length - 1)
    )


def create_temp_email() -> Tuple[str, str, str]:
    """
    通过 admin 接口创建一个新地址。
    后端返回 {jwt, address, password}，jwt 即用于读邮件的 Bearer。
    """
    if not MAIL_ADMIN_AUTH:
        raise Exception("mail_admin_auth 未设置，无法创建邮箱地址")

    headers = {"x-admin-auth": MAIL_ADMIN_AUTH}
    session, use_cffi = _create_session()

    last_err = ""
    for _ in range(5):
        local = _generate_local_part()
        try:
            res = _do_request(
                session, use_cffi, "post",
                f"{MAIL_API_BASE}/admin/new_address",
                json={"name": local, "domain": MAIL_DOMAIN, "enablePrefix": False},
                headers=headers,
                timeout=15,
            )
            if res.status_code in (200, 201):
                data = res.json()
                jwt = data.get("jwt")
                address = data.get("address") or f"{local}@{MAIL_DOMAIN}"
                password = data.get("password", "")
                if jwt and address:
                    print(f"[*] 邮箱创建成功: {address}")
                    return address, password, jwt
                last_err = f"响应缺少 jwt/address: {data}"
            else:
                last_err = f"HTTP {res.status_code}: {res.text[:200]}"
                # 地址冲突就换个 local 再试
                if res.status_code in (400, 409):
                    continue
                break
        except Exception as e:
            last_err = str(e)

    raise Exception(f"创建邮箱失败: {last_err}")


def fetch_emails(jwt: str, limit: int = 20) -> List[Dict[str, Any]]:
    """获取邮件列表"""
    try:
        headers = {"Authorization": f"Bearer {jwt}"}
        session, use_cffi = _create_session()
        res = _do_request(
            session, use_cffi, "get",
            f"{MAIL_API_BASE}/api/mails",
            params={"limit": limit, "offset": 0},
            headers=headers,
            timeout=15,
        )
        if res.status_code == 200:
            data = res.json()
            return data.get("results") or []
    except Exception:
        pass
    return []


def fetch_email_detail(jwt: str, msg_id: Any) -> Optional[Dict]:
    """获取单封邮件详情（含正文）"""
    try:
        headers = {"Authorization": f"Bearer {jwt}"}
        session, use_cffi = _create_session()
        res = _do_request(
            session, use_cffi, "get",
            f"{MAIL_API_BASE}/api/mail/{msg_id}",
            headers=headers,
            timeout=15,
        )
        if res.status_code == 200:
            return res.json()
    except Exception:
        pass
    return None


def wait_for_verification_code(jwt: str, timeout: int = 120) -> Optional[str]:
    """轮询等待验证码邮件"""
    start = time.time()
    seen_ids = set()

    try:
        poll_interval = max(0.5, float(_conf.get("mail_poll_interval", 1)))
    except (TypeError, ValueError):
        poll_interval = 1

    while time.time() - start < timeout:
        messages = fetch_emails(jwt)
        for msg in messages:
            if not isinstance(msg, dict):
                continue
            msg_id = msg.get("id")
            if msg_id is None or msg_id in seen_ids:
                continue
            seen_ids.add(msg_id)

            # 列表接口通常已带正文；不够时再请求详情。
            content = (
                msg.get("raw")
                or msg.get("text")
                or msg.get("html")
                or msg.get("body")
                or ""
            )
            if not content:
                detail = fetch_email_detail(jwt, msg_id)
                if detail:
                    content = (
                        detail.get("raw")
                        or detail.get("text")
                        or detail.get("html")
                        or detail.get("body")
                        or ""
                    )

            # 把 subject 也并进来，方便 6 位数字模式匹配
            subject = msg.get("subject") or ""
            if subject:
                content = f"Subject: {subject}\n{content}"

            code = extract_verification_code(content)
            if code:
                print("[*] 已提取到验证码")
                return code
        time.sleep(poll_interval)
    return None


def extract_verification_code(content: str) -> Optional[str]:
    """
    从邮件内容提取验证码。
    Grok/x.ai 格式：MM0-SF3（3位-3位字母数字混合）或 6 位纯数字。
    """
    if not content:
        return None

    # 模式 1: Grok 格式 XXX-XXX
    m = re.search(r"(?<![A-Z0-9-])([A-Z0-9]{3}-[A-Z0-9]{3})(?![A-Z0-9-])", content)
    if m:
        return m.group(1)

    # 模式 2: 带标签的验证码
    m = re.search(r"(?:verification code|验证码|your code)[:\s]*[<>\s]*([A-Z0-9]{3}-[A-Z0-9]{3})\b", content, re.IGNORECASE)
    if m:
        return m.group(1)

    # 模式 3: HTML 样式包裹
    m = re.search(r"background-color:\s*#F3F3F3[^>]*>[\s\S]*?([A-Z0-9]{3}-[A-Z0-9]{3})[\s\S]*?</p>", content)
    if m:
        return m.group(1)

    # 模式 4: Subject 行 6 位数字
    m = re.search(r"Subject:.*?(\d{6})", content)
    if m and m.group(1) != "177010":
        return m.group(1)

    # 模式 5: HTML 标签内 6 位数字
    for code in re.findall(r">\s*(\d{6})\s*<", content):
        if code != "177010":
            return code

    # 模式 6: 独立 6 位数字
    for code in re.findall(r"(?<![&#\d])(\d{6})(?![&#\d])", content):
        if code != "177010":
            return code

    return None
