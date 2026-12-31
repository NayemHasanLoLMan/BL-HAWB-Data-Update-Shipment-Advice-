import json
import mimetypes
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Any

from backend.extractor import load_config, load_env

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
TOKEN_URL_TEMPLATE = "https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
SIMPLE_UPLOAD_LIMIT = 4 * 1024 * 1024  # Microsoft Graph simple PUT limit (4 MB)
CHUNK_SIZE = 320 * 1024 * 10  # 3.2 MiB (Graph requires multiples of 320 KiB)
RETRYABLE_STATUSES = {423, 429, 500, 502, 503, 504}


class SharePointError(RuntimeError):
    retryable = True

    def __init__(self, message: str, status_code: int | None = None) -> None:
        super().__init__(message)
        self.status_code = status_code


class SharePointLockedError(SharePointError):
    """HTTP 423 locked — file is temporarily open/locked in SharePoint or Excel."""


class SharePointAuthError(SharePointError):
    retryable = False


class SharePointPermissionError(SharePointError):
    retryable = False


class SharePointNotFoundError(SharePointError):
    retryable = False


def normalize_rel_path(path: str) -> str:
    cleaned = path.replace("\\", "/").strip().strip("/")
    parts = [p for p in cleaned.split("/") if p and p != "."]
    if any(p == ".." for p in parts):
        raise ValueError(f"Path traversal is not allowed in SharePoint path: {path!r}")
    return "/".join(parts)


def join_rel_path(*segments: str) -> str:
    return "/".join(norm for seg in segments if (norm := normalize_rel_path(seg)))


def _encode_graph_path(full_path: str) -> str:
    return urllib.parse.quote(normalize_rel_path(full_path), safe="/")


def _parse_site_url(site_url: str) -> tuple[str, str]:
    parsed = urllib.parse.urlparse(site_url.strip())
    if parsed.scheme not in {"http", "https"} or not parsed.netloc:
        raise ValueError(f"Invalid SHAREPOINT_SITE_URL: {site_url!r}")
    return parsed.netloc, parsed.path.rstrip("/")


def _extract_error_detail(raw_bytes: bytes, status_code: int) -> str:
    try:
        err = json.loads(raw_bytes.decode("utf-8", errors="replace")).get("error", {})
        code, msg = err.get("code", ""), err.get("message", "")
        if code or msg:
            return f"{code}: {msg}".strip(": ")
    except Exception:
        pass
    return raw_bytes.decode("utf-8", errors="replace")[:300] or f"HTTP {status_code}"


class SharePointClient:
    """Thread-safe Microsoft Graph API client for SharePoint document libraries (stdlib urllib)."""

    def __init__(
        self,
        tenant_id: str,
        client_id: str,
        client_secret: str,
        site_url: str,
        base_folder: str = "",
        drive_name: str = "",
        timeout_seconds: float = 30.0,
        max_retries: int = 3,
    ) -> None:
        if not tenant_id or not client_id or not client_secret:
            raise SharePointAuthError(
                "Missing SharePoint credentials. Set SHAREPOINT_TENANT_ID, "
                "SHAREPOINT_CLIENT_ID, and SHAREPOINT_CLIENT_SECRET in .env."
            )
        if not site_url:
            raise ValueError("SHAREPOINT_SITE_URL must be configured in .env or Config/config.json.")

        self.tenant_id = tenant_id.strip()
        self.client_id = client_id.strip()
        self.client_secret = client_secret.strip()
        self.site_url = site_url.strip().rstrip("/")
        self.hostname, self.site_path = _parse_site_url(self.site_url)
        self.base_folder = normalize_rel_path(base_folder)
        self.drive_name = drive_name.strip()
        self.timeout = max(5.0, float(timeout_seconds))
        self.max_retries = max(1, int(max_retries))

        self._token_lock = threading.Lock()
        self._meta_lock = threading.Lock()
        self._access_token: str | None = None
        self._token_expires_at: float = 0.0
        self._site_id: str | None = None
        self._drive_id: str | None = None
        self._folder_id_cache: dict[str, str] = {}

    def full_path(self, rel_path: str = "") -> str:
        return join_rel_path(self.base_folder, rel_path)

    def display_path(self, rel_path: str = "") -> str:
        full = self.full_path(rel_path)
        site_slug = self.site_path.lstrip("/") or self.hostname
        return f"sharepoint://{site_slug}/{full}" if full else f"sharepoint://{site_slug}"

    # ---------- Auth & HTTP ----------

    def _get_token(self, force_refresh: bool = False) -> str:
        with self._token_lock:
            now = time.monotonic()
            if not force_refresh and self._access_token and now < self._token_expires_at:
                return self._access_token

            url = TOKEN_URL_TEMPLATE.format(tenant_id=self.tenant_id)
            form = urllib.parse.urlencode({
                "client_id": self.client_id,
                "client_secret": self.client_secret,
                "scope": "https://graph.microsoft.com/.default",
                "grant_type": "client_credentials",
            }).encode("utf-8")
            req = urllib.request.Request(
                url,
                data=form,
                headers={"Content-Type": "application/x-www-form-urlencoded"},
                method="POST",
            )
            try:
                with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                    payload = json.loads(resp.read().decode("utf-8"))
            except urllib.error.HTTPError as exc:
                detail = _extract_error_detail(exc.read(), exc.code)
                raise SharePointAuthError(f"Entra token failed (HTTP {exc.code}): {detail}", status_code=exc.code) from exc
            except (urllib.error.URLError, TimeoutError) as exc:
                raise SharePointError(f"Failed to reach Microsoft Entra token endpoint: {exc}") from exc

            token = payload.get("access_token")
            if not token:
                raise SharePointAuthError("Entra token response missing access_token.")
            expires_in = int(payload.get("expires_in", 3600))
            self._access_token = token
            self._token_expires_at = now + max(60, expires_in - 120)
            return token

    def _request_bytes(
        self,
        method: str,
        url: str,
        *,
        params: dict[str, Any] | None = None,
        json_body: dict[str, Any] | None = None,
        data: bytes | None = None,
        headers: dict[str, str] | None = None,
        auth: bool = True,
    ) -> tuple[int, bytes]:
        if params:
            sep = "&" if "?" in url else "?"
            url = f"{url}{sep}{urllib.parse.urlencode(params)}"

        body = data
        req_headers = dict(headers or {})
        if json_body is not None:
            body = json.dumps(json_body).encode("utf-8")
            req_headers.setdefault("Content-Type", "application/json")

        token_refreshed = False
        last_exc: Exception | None = None

        for attempt in range(1, self.max_retries + 1):
            attempt_headers = dict(req_headers)
            if auth:
                attempt_headers["Authorization"] = f"Bearer {self._get_token(force_refresh=token_refreshed)}"

            req = urllib.request.Request(url, data=body, headers=attempt_headers, method=method)
            try:
                with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                    return resp.status, resp.read()
            except urllib.error.HTTPError as exc:
                err_bytes = exc.read()
                if exc.code == 401 and auth and not token_refreshed:
                    token_refreshed = True
                    continue
                if exc.code in RETRYABLE_STATUSES and attempt < self.max_retries:
                    retry_after = exc.headers.get("Retry-After") if exc.headers else None
                    default_wait = float(3 * attempt) if exc.code == 423 else float(2 ** (attempt - 1))
                    try:
                        wait_s = float(retry_after) if retry_after else default_wait
                    except ValueError:
                        wait_s = default_wait
                    time.sleep(min(max(wait_s, 0.5), 30.0))
                    continue

                detail = _extract_error_detail(err_bytes, exc.code)
                if exc.code == 401:
                    raise SharePointAuthError(f"SharePoint auth rejected (HTTP 401): {detail}", status_code=401) from exc
                if exc.code == 403:
                    raise SharePointPermissionError(
                        f"SharePoint access denied (HTTP 403): {detail}. Check Sites.Selected read+write grant.",
                        status_code=403,
                    ) from exc
                if exc.code == 404:
                    raise SharePointNotFoundError(f"SharePoint item not found (HTTP 404): {detail}", status_code=404) from exc
                if exc.code == 423:
                    raise SharePointLockedError(f"SharePoint item is locked (HTTP 423): {detail}", status_code=423) from exc
                raise SharePointError(f"SharePoint Graph error (HTTP {exc.code}): {detail}", status_code=exc.code) from exc
            except (urllib.error.URLError, TimeoutError) as exc:
                last_exc = exc
                if attempt >= self.max_retries:
                    raise SharePointError(f"SharePoint network error ({method} {url}): {exc}") from exc
                time.sleep(min(2.0 ** (attempt - 1), 10.0))

        raise SharePointError(f"SharePoint request failed after {self.max_retries} attempts: {last_exc}")

    def _request_json(self, method: str, url: str, **kwargs) -> dict[str, Any]:
        _, raw = self._request_bytes(method, url, **kwargs)
        return json.loads(raw.decode("utf-8")) if raw else {}

    # ---------- Site & Drive ----------

    def _get_site_and_drive(self) -> tuple[str, str]:
        with self._meta_lock:
            if self._site_id and self._drive_id:
                return self._site_id, self._drive_id

            site_ep = (
                f"{GRAPH_BASE}/sites/{self.hostname}:{urllib.parse.quote(self.site_path, safe='/')}"
                if self.site_path
                else f"{GRAPH_BASE}/sites/{self.hostname}"
            )
            site_id = self._request_json("GET", site_ep)["id"]

            if self.drive_name:
                drives = self._request_json("GET", f"{GRAPH_BASE}/sites/{site_id}/drives").get("value", [])
                match = next((d for d in drives if d.get("name", "").lower() == self.drive_name.lower()), None)
                if not match:
                    avail = ", ".join(d.get("name", "") for d in drives)
                    raise SharePointNotFoundError(f"Drive '{self.drive_name}' not found (available: {avail})")
                drive_id = match["id"]
            else:
                drive_id = self._request_json("GET", f"{GRAPH_BASE}/sites/{site_id}/drive")["id"]

            self._site_id = site_id
            self._drive_id = drive_id
            return site_id, drive_id

    def _item_url(self, rel_path: str, suffix: str = "") -> str:
        _, drive_id = self._get_site_and_drive()
        full = self.full_path(rel_path)
        if not full:
            return f"{GRAPH_BASE}/drives/{drive_id}/root{suffix}"
        encoded = _encode_graph_path(full)
        return f"{GRAPH_BASE}/drives/{drive_id}/root:/{encoded}:{suffix}" if suffix else f"{GRAPH_BASE}/drives/{drive_id}/root:/{encoded}"

    # ---------- Inspection & Folders ----------

    def health_check(self, folder: str = "") -> dict[str, Any]:
        site_id, drive_id = self._get_site_and_drive()
        item = self._request_json("GET", self._item_url(folder))
        return {
            "connected": True,
            "site_url": self.site_url,
            "site_id": site_id,
            "drive_id": drive_id,
            "folder": self.full_path(folder),
            "folder_id": item.get("id"),
        }

    def folder_exists(self, rel_path: str) -> bool:
        try:
            return "folder" in self._request_json("GET", self._item_url(rel_path))
        except SharePointNotFoundError:
            return False

    @staticmethod
    def _format_item(raw: dict[str, Any], rel_path: str) -> dict[str, Any]:
        return {
            "id": raw.get("id", ""),
            "name": raw.get("name", ""),
            "path": rel_path,
            "size": int(raw.get("size", 0)),
            "eTag": raw.get("eTag") or "",
            "cTag": raw.get("cTag") or "",
            "lastModifiedDateTime": raw.get("lastModifiedDateTime") or "",
            "webUrl": raw.get("webUrl") or "",
            "is_folder": "folder" in raw,
        }

    def list_items(self, folder: str = "") -> list[dict[str, Any]]:
        url: str | None = self._item_url(folder, "/children")
        params: dict[str, Any] | None = {
            "$top": 200,
            "$select": "id,name,size,eTag,cTag,lastModifiedDateTime,webUrl,file,folder",
        }
        items: list[dict[str, Any]] = []
        norm_folder = normalize_rel_path(folder)
        while url:
            payload = self._request_json("GET", url, params=params)
            params = None
            for raw in payload.get("value", []):
                name = raw.get("name", "")
                items.append(self._format_item(raw, rel_path=join_rel_path(norm_folder, name)))
            url = payload.get("@odata.nextLink")
        return items

    def list_files(self, folder: str = "", exts: set[str] | frozenset[str] | None = None, recursive: bool = True) -> list[dict[str, Any]]:
        allowed = {e.lower() for e in exts} if exts else None
        files: list[dict[str, Any]] = []
        for it in self.list_items(folder):
            if it["is_folder"]:
                if recursive and not it["name"].startswith("."):
                    files.extend(self.list_files(it["path"], exts=allowed, recursive=True))
            else:
                if it["name"].startswith((".", "~$")):
                    continue
                if allowed is None or Path(it["name"]).suffix.lower() in allowed:
                    files.append(it)
        files.sort(key=lambda x: x["path"].lower())
        return files

    def ensure_folder(self, folder: str) -> str:
        norm = normalize_rel_path(folder)
        cache_key = self.full_path(norm)
        with self._meta_lock:
            if cached := self._folder_id_cache.get(cache_key):
                return cached

        try:
            folder_id = self._request_json("GET", self._item_url(norm))["id"]
            with self._meta_lock:
                self._folder_id_cache[cache_key] = folder_id
            return folder_id
        except SharePointNotFoundError:
            pass

        _, drive_id = self._get_site_and_drive()
        built = ""
        parent_id: str | None = None
        for seg in [p for p in cache_key.split("/") if p]:
            built = f"{built}/{seg}" if built else seg
            try:
                parent_id = self._request_json("GET", f"{GRAPH_BASE}/drives/{drive_id}/root:/{_encode_graph_path(built)}")["id"]
                continue
            except SharePointNotFoundError:
                pass
            create_url = (
                f"{GRAPH_BASE}/drives/{drive_id}/items/{parent_id}/children"
                if parent_id
                else f"{GRAPH_BASE}/drives/{drive_id}/root/children"
            )
            try:
                parent_id = self._request_json(
                    "POST",
                    create_url,
                    json_body={"name": seg, "folder": {}, "@microsoft.graph.conflictBehavior": "fail"},
                )["id"]
            except SharePointError as exc:
                if exc.status_code == 409:
                    parent_id = self._request_json("GET", f"{GRAPH_BASE}/drives/{drive_id}/root:/{_encode_graph_path(built)}")["id"]
                else:
                    raise

        if not parent_id:
            parent_id = self._request_json("GET", f"{GRAPH_BASE}/drives/{drive_id}/root")["id"]
        with self._meta_lock:
            self._folder_id_cache[cache_key] = parent_id
        return parent_id

    def unique_remote_path(self, folder: str, filename: str) -> str:
        norm_folder = normalize_rel_path(folder)
        try:
            existing = {it["name"].lower() for it in self.list_items(norm_folder)}
        except SharePointNotFoundError:
            existing = set()
        candidate = filename
        if candidate.lower() in existing:
            stem, suffix = Path(filename).stem, Path(filename).suffix
            counter = 2
            while f"{stem} ({counter}){suffix}".lower() in existing:
                counter += 1
            candidate = f"{stem} ({counter}){suffix}"
        return join_rel_path(norm_folder, candidate)

    # ---------- Transfer & Move ----------

    def download_bytes(self, rel_path: str) -> bytes:
        _, raw = self._request_bytes("GET", self._item_url(rel_path, "/content"))
        return raw

    def download_to_file(self, rel_path: str, local_path: Path) -> Path:
        local_path.parent.mkdir(parents=True, exist_ok=True)
        local_path.write_bytes(self.download_bytes(rel_path))
        return local_path

    def upload_bytes(self, rel_path: str, data: bytes, content_type: str | None = None) -> dict[str, Any]:
        norm_path = normalize_rel_path(rel_path)
        parent = "/".join(norm_path.split("/")[:-1])
        if parent:
            self.ensure_folder(parent)

        ctype = content_type or mimetypes.guess_type(norm_path)[0] or "application/octet-stream"
        if len(data) <= SIMPLE_UPLOAD_LIMIT:
            raw = self._request_json(
                "PUT",
                self._item_url(norm_path, "/content"),
                data=data,
                headers={"Content-Type": ctype},
            )
            return self._format_item(raw, rel_path=norm_path)

        session = self._request_json(
            "POST",
            self._item_url(norm_path, "/createUploadSession"),
            json_body={"item": {"@microsoft.graph.conflictBehavior": "replace"}},
        )
        upload_url = session["uploadUrl"]
        total = len(data)
        offset = 0
        final_raw: dict[str, Any] = {}
        while offset < total:
            end = min(offset + CHUNK_SIZE, total)
            chunk = data[offset:end]
            status, resp_bytes = self._request_bytes(
                "PUT",
                upload_url,
                data=chunk,
                headers={
                    "Content-Length": str(len(chunk)),
                    "Content-Range": f"bytes {offset}-{end - 1}/{total}",
                },
                auth=False,
            )
            if status in (200, 201) and resp_bytes:
                final_raw = json.loads(resp_bytes.decode("utf-8"))
            offset = end
        return self._format_item(final_raw, rel_path=norm_path)

    def upload_file(self, local_path: Path, rel_path: str, content_type: str | None = None) -> dict[str, Any]:
        return self.upload_bytes(rel_path, local_path.read_bytes(), content_type=content_type)

    def move_item(self, src_rel_path: str, dest_folder: str, new_name: str | None = None) -> dict[str, Any]:
        src_norm = normalize_rel_path(src_rel_path)
        dest_norm = normalize_rel_path(dest_folder)
        target_name = new_name or src_norm.split("/")[-1]
        dest_folder_id = self.ensure_folder(dest_norm)
        src_item = self._request_json("GET", self._item_url(src_norm))
        _, drive_id = self._get_site_and_drive()
        updated = self._request_json(
            "PATCH",
            f"{GRAPH_BASE}/drives/{drive_id}/items/{src_item['id']}",
            json_body={"parentReference": {"id": dest_folder_id}, "name": target_name},
        )
        return self._format_item(updated, rel_path=join_rel_path(dest_norm, updated.get("name", target_name)))


def create_sharepoint_client(config: dict[str, Any] | None = None) -> SharePointClient:
    cfg = config or load_config()
    sp_cfg = cfg.get("sharepoint", {})
    env = load_env(required=())
    return SharePointClient(
        tenant_id=env.get("SHAREPOINT_TENANT_ID", ""),
        client_id=env.get("SHAREPOINT_CLIENT_ID", ""),
        client_secret=env.get("SHAREPOINT_CLIENT_SECRET", ""),
        site_url=env.get("SHAREPOINT_SITE_URL") or str(sp_cfg.get("site_url", "")),
        base_folder=env.get("SHAREPOINT_BASE_FOLDER") or str(sp_cfg.get("base_folder", "")),
        drive_name=env.get("SHAREPOINT_DRIVE_NAME") or str(sp_cfg.get("drive_name", "")),
        timeout_seconds=float(sp_cfg.get("timeout_seconds", 30.0)),
        max_retries=int(sp_cfg.get("max_retries", 3)),
    )
