import base64
import hashlib
import hmac
import io
import json
import re
import os
import secrets
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional

from fastapi import Depends, FastAPI, File, Form, Header, HTTPException, Query, Request, UploadFile
from fastapi.responses import HTMLResponse, JSONResponse, Response
from app.excel_parser import parse_mold_workbook
from app.exporter import NO_LOC, build_outbound_workbook, build_query_workbook, sort_items, weight_of
from PIL import Image, ImageOps
from pydantic import BaseModel
from supabase import Client, create_client

SUPABASE_URL = os.getenv("SUPABASE_URL", "").strip()
SUPABASE_KEY = os.getenv("SUPABASE_SERVICE_KEY", os.getenv("SUPABASE_KEY", "")).strip()
STORAGE_BUCKET = os.getenv("SUPABASE_STORAGE_BUCKET", "mold-photos").strip()
APP_SECRET = os.getenv("APP_SECRET", "change-this-secret-key")

if not SUPABASE_URL or not SUPABASE_KEY:
    raise RuntimeError("환경변수 SUPABASE_URL 및 SUPABASE_SERVICE_KEY(또는 SUPABASE_KEY)를 설정해 주세요.")

supabase: Client = create_client(SUPABASE_URL, SUPABASE_KEY)

app = FastAPI(title="금형 QR · 위치 · 사진 관리 시스템")
BASE_DIR = Path(__file__).resolve().parent.parent
INDEX_CANDIDATES = [
    BASE_DIR / "templates" / "index.html",
    BASE_DIR / "index.html",
    Path(__file__).resolve().parent / "index.html",
]


class RestorePathMiddleware:
    """Vercel이 요청 경로를 /api/index(.py) 로 바꿔 전달해도, ?__path=원래경로 값으로 복원한다.
    (프론트의 모든 API 호출이 /api/index?__path=/api/... 형태로 오므로 Vercel 설정과 무관하게 동작)"""

    def __init__(self, app):
        self.app = app

    async def __call__(self, scope, receive, send):
        qs_raw = scope.get("query_string", b"") or b""
        if scope.get("type") in ("http", "websocket") and (
            b"__path=" in qs_raw or scope.get("path") in ("/api/index", "/api/index.py")
        ):
            from urllib.parse import parse_qsl, urlencode

            pairs = parse_qsl(scope.get("query_string", b"").decode("utf-8"), keep_blank_values=True)
            orig = None
            rest = []
            for k, v in pairs:
                if k == "__path" and orig is None:
                    orig = v
                else:
                    rest.append((k, v))
            new_path = "/" + (orig or "").lstrip("/")
            scope = dict(scope)
            scope["path"] = new_path
            scope["raw_path"] = new_path.encode("utf-8")
            scope["query_string"] = urlencode(rest).encode("utf-8")
        await self.app(scope, receive, send)


app.add_middleware(RestorePathMiddleware)


# 메모리 기반 간단 세션 토큰 저장소 (단일 인스턴스 기준, 필요시 DB/Redis로 확장 가능)
SESSIONS: Dict[str, Dict[str, Any]] = {}


def hash_password_exact(raw_pw: str) -> str:
    return hashlib.sha256(raw_pw.encode("utf-8")).hexdigest()


def hash_password(raw_pw: str) -> str:
    """비밀번호는 대/소문자 구분 없이 저장·비교 (소문자로 통일해서 해시)"""
    return hash_password_exact(raw_pw.casefold())


def now_iso() -> str:
    return datetime.now(timezone.utc).isoformat()


# 서버리스(Vercel)는 요청마다 다른 인스턴스에서 실행될 수 있으므로,
# 메모리 세션 대신 서명된 토큰(HMAC)을 사용한다.
TOKEN_TTL_SEC = 12 * 3600
_SIGN_KEY = hashlib.sha256((APP_SECRET + "|" + SUPABASE_KEY).encode("utf-8")).digest()


def make_token(user_info: Dict[str, Any]) -> str:
    payload = dict(user_info)
    payload["exp"] = int(time.time()) + TOKEN_TTL_SEC
    body = base64.urlsafe_b64encode(
        json.dumps(payload, separators=(",", ":"), ensure_ascii=False).encode("utf-8")
    ).decode("ascii").rstrip("=")
    sig = hmac.new(_SIGN_KEY, body.encode("ascii"), hashlib.sha256).hexdigest()
    return f"{body}.{sig}"


def read_token(token: str) -> Optional[Dict[str, Any]]:
    try:
        body, sig = token.rsplit(".", 1)
        expect = hmac.new(_SIGN_KEY, body.encode("ascii"), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(sig, expect):
            return None
        payload = json.loads(base64.urlsafe_b64decode(body + "=" * (-len(body) % 4)).decode("utf-8"))
        if int(payload.get("exp", 0)) < time.time():
            return None
        payload.pop("exp", None)
        return payload
    except Exception:
        return None


_USER_CACHE: Dict[Any, Any] = {}
_MODELS_CACHE: Dict[Any, Any] = {}
_POOL = ThreadPoolExecutor(max_workers=4)


def get_current_user(
    authorization: Optional[str] = Header(default=None),
    x_auth_token: Optional[str] = Header(default=None),
) -> Dict[str, Any]:
    token = (x_auth_token or "").strip()
    if not token and authorization and authorization.startswith("Bearer "):
        token = authorization.split(" ", 1)[1].strip()
    if not token:
        raise HTTPException(status_code=401, detail="로그인이 필요합니다.")
    session = read_token(token)
    if not session:
        raise HTTPException(status_code=401, detail="세션이 만료되었습니다. 다시 로그인해 주세요.")
    hit = _USER_CACHE.get(session.get("id"))
    if hit and time.time() - hit[0] < 5:      # 5초 이내 재조회 생략 (속도)
        return dict(hit[1])
    rows = (
        supabase.table("users")
        .select("id, username, full_name, initial, role, assigned_location, is_active")
        .eq("id", session.get("id"))
        .execute()
        .data
        or []
    )
    if not rows or not rows[0].get("is_active"):
        raise HTTPException(status_code=401, detail="비활성화되었거나 삭제된 계정입니다.")
    u = rows[0]
    info = {k: u.get(k) for k in ("id", "username", "full_name", "initial", "role", "assigned_location")}
    _USER_CACHE[session.get("id")] = (time.time(), info)
    return dict(info)


def require_master(user: Dict[str, Any] = Depends(get_current_user)) -> Dict[str, Any]:
    if user.get("role") != "master":
        raise HTTPException(status_code=403, detail="마스터 권한만 실행할 수 있습니다.")
    return user


# ------------------ Pydantic 스키마 ------------------

class LoginRequest(BaseModel):
    username: str
    password: str


class LocationCreate(BaseModel):
    name: str
    loc_type: str = "vendor"  # 'vendor' | 'internal'


class UserCreate(BaseModel):
    username: str
    password: str
    full_name: str
    initial: str
    role: str = "staff"  # 'master' | 'staff' | 'vendor'
    assigned_location: Optional[str] = None


class UserUpdate(BaseModel):
    full_name: Optional[str] = None
    initial: Optional[str] = None
    role: Optional[str] = None
    assigned_location: Optional[str] = None
    is_active: Optional[bool] = None
    new_password: Optional[str] = None


class LocationUpdate(BaseModel):
    name: Optional[str] = None
    loc_type: Optional[str] = None
    is_active: Optional[bool] = None


class BulkMoveRequest(BaseModel):
    mold_ids: List[int]
    to_warehouse: str
    core_status: Optional[str] = None
    memo: str = ""


class ExportRequest(BaseModel):
    ids: List[int]
    hide_weight: bool = False
    dests: Dict[str, str] = {}          # {"금형id": "이동처"} — 임시보관 목록에서 수정한 보관위치


class ExportItemIn(BaseModel):
    id: int
    dest: str = ""


class ExportFileIn(BaseModel):
    id: Optional[int] = None
    name: str
    items: List[ExportItemIn]
    move: bool = True        # 최종저장 시 금형 이동까지 실행할지 (False = 일반저장, 나중에 [금형이동] 가능)


class MemoUpdateRequest(BaseModel):
    memo: str
    core_status: Optional[str] = None


# ------------------ 페이지 & 인증 ------------------

PATH_WRAPPER_SCRIPT = r"""<script>
(function () {
  if (window.__pathWrapped) return;
  window.__pathWrapped = true;
  var _f = window.fetch.bind(window);
  window.fetch = function (url, opts) {
    try {
      if (typeof url === "string" && url.indexOf("/api/") === 0 && url.indexOf("/api/index") !== 0) {
        var hh = Object.assign({}, (opts && opts.headers) || {});
        var au = hh["Authorization"] || hh["authorization"];
        if (au) hh["X-Auth-Token"] = String(au).replace(/^Bearer\s+/i, "");
        opts = Object.assign({}, opts || {}, { headers: hh });
        var u = new URL(url, location.origin);
        var p = new URLSearchParams(u.search);
        p.set("__path", u.pathname);
        url = "/api/index?" + p.toString();
      }
    } catch (e) {}
    return _f(url, opts);
  };
})();
</script>"""


@app.get("/", response_class=HTMLResponse)
def index():
    for p in INDEX_CANDIDATES:
        if p.exists():
            html = p.read_text(encoding="utf-8")
            # 화면 파일이 예전 버전이어도 항상 경로 보정 스크립트를 먼저 실행시킨다
            if "<head>" in html:
                html = html.replace("<head>", "<head>\n" + PATH_WRAPPER_SCRIPT, 1)
            else:
                html = PATH_WRAPPER_SCRIPT + html
            return HTMLResponse(html, headers={"Cache-Control": "no-store, max-age=0", "Permissions-Policy": "camera=(self)"})
    raise HTTPException(status_code=500, detail="index.html 파일을 찾을 수 없습니다. templates/index.html 위치를 확인하세요.")


@app.post("/api/auth/login")
def login(payload: LoginRequest):
    pw_hash = hash_password(payload.password)
    legacy_hash = hash_password_exact(payload.password)       # 예전 방식(대소문자 구분)으로 저장된 비밀번호
    uname = payload.username.strip()
    res = (
        supabase.table("users")
        .select("id, username, full_name, initial, role, assigned_location, is_active, password_hash")
        .ilike("username", uname.replace("\\", "\\\\").replace("%", "\\%").replace("*", "\\*"))   # 대/소문자 구분 없이
        .execute()
    )
    rows = [r for r in (res.data or []) if str(r.get("username") or "").casefold() == uname.casefold()
            and r.get("password_hash") in (pw_hash, legacy_hash)]
    rows.sort(key=lambda r: r.get("username") != uname)        # 정확히 같은 철자를 우선
    if not rows:
        raise HTTPException(status_code=401, detail="아이디 또는 비밀번호가 올바르지 않습니다.")
    u = rows[0]
    if not u.get("is_active"):
        raise HTTPException(status_code=403, detail="비활성화된 계정입니다. 마스터에게 문의하세요.")
    if u.get("password_hash") != pw_hash:          # 예전 비밀번호는 로그인 성공 시 대소문자 무시 방식으로 자동 전환
        try:
            supabase.table("users").update({"password_hash": pw_hash}).eq("id", u["id"]).execute()
        except Exception:
            pass

    user_info = {
        "id": u["id"],
        "username": u["username"],
        "full_name": u["full_name"],
        "initial": u["initial"],
        "role": u["role"],
        "assigned_location": u.get("assigned_location"),
    }
    token = make_token(user_info)
    return {"token": token, "user": user_info}


MIN_PW_LEN = 4


@app.get("/api/auth/me")
def me(user: Dict[str, Any] = Depends(get_current_user)):
    return {"user": user}


# ------------------ 마스터: 사용자 및 외부업체 설정 ------------------

@app.get("/api/locations")
def list_locations(user: Dict[str, Any] = Depends(get_current_user)):
    q = supabase.table("locations").select("id, name, loc_type, is_active").eq("is_active", True).order("name")
    rows = q.execute().data or []
    if user.get("role") == "vendor" and user.get("assigned_location"):
        # 외부 업체는 자사 보관위치 또는 이동 가능 위치 조회
        return {"locations": rows}
    return {"locations": rows}


@app.get("/api/admin/locations")
def admin_list_locations(_: Dict[str, Any] = Depends(require_master)):
    rows = supabase.table("locations").select("id, name, loc_type, is_active, created_at").order("id").execute().data or []
    return {"locations": rows}


@app.post("/api/admin/locations")
def admin_create_location(payload: LocationCreate, _: Dict[str, Any] = Depends(require_master)):
    name = payload.name.strip()
    if not name:
        raise HTTPException(status_code=400, detail="업체/보관위치 이름을 입력해 주세요.")
    loc_type = payload.loc_type if payload.loc_type in ("vendor", "internal") else "vendor"
    existing = supabase.table("locations").select("id, is_active").eq("name", name).execute().data or []
    if existing:
        loc_id = existing[0]["id"]
        updated = supabase.table("locations").update({"loc_type": loc_type, "is_active": True}).eq("id", loc_id).execute().data
        return {"location": updated[0]}
    created = supabase.table("locations").insert({"name": name, "loc_type": loc_type, "is_active": True}).execute().data
    return {"location": created[0]}


@app.get("/api/admin/users")
def admin_list_users(_: Dict[str, Any] = Depends(require_master)):
    rows = (
        supabase.table("users")
        .select("id, username, full_name, initial, role, assigned_location, is_active, created_at")
        .order("id")
        .execute()
        .data
        or []
    )
    return {"users": rows}


@app.post("/api/admin/users")
def admin_create_user(payload: UserCreate, _: Dict[str, Any] = Depends(require_master)):
    username = payload.username.strip()
    initial = payload.initial.strip().upper()
    if not username or not payload.password or not initial:
        raise HTTPException(status_code=400, detail="아이디, 비밀번호, 이니셜은 필수입니다.")
    role = payload.role if payload.role in ("master", "staff", "vendor") else "staff"
    assigned_loc = payload.assigned_location.strip() if payload.assigned_location else None
    if role == "vendor" and not assigned_loc:
        raise HTTPException(status_code=400, detail="외부업체 계정은 담당 보관위치(업체명)를 선택해야 합니다.")

    # 외부업체명이 locations에 없으면 자동 등록
    if assigned_loc:
        loc_exists = supabase.table("locations").select("id").eq("name", assigned_loc).execute().data or []
        if not loc_exists:
            supabase.table("locations").insert({"name": assigned_loc, "loc_type": "vendor", "is_active": True}).execute()

    dup = [r for r in (supabase.table("users").select("id, username").ilike("username", username.replace("%", "\\%").replace("*", "\\*")).execute().data or [])
           if str(r.get("username") or "").casefold() == username.casefold()]
    if dup:
        raise HTTPException(status_code=409, detail="이미 존재하는 아이디입니다.")

    inserted = (
        supabase.table("users")
        .insert(
            {
                "username": username,
                "password_hash": hash_password(payload.password),
                "full_name": payload.full_name.strip() or username,
                "initial": initial,
                "role": role,
                "assigned_location": assigned_loc if role == "vendor" else assigned_loc,
                "is_active": True,
            }
        )
        .execute()
        .data
    )
    u = inserted[0]
    u.pop("password_hash", None)
    return {"user": u}


def _active_master_count(exclude_id: Optional[int] = None) -> int:
    rows = supabase.table("users").select("id").eq("role", "master").eq("is_active", True).execute().data or []
    return len([r for r in rows if r["id"] != exclude_id])


def _count_rows(table: str, column: str, value: str) -> int:
    res = supabase.table(table).select("id", count="exact").eq(column, value).limit(1).execute()
    if getattr(res, "count", None) is not None:
        return int(res.count)
    return len(res.data or [])


@app.patch("/api/admin/users/{user_id}")
def admin_update_user(user_id: int, payload: UserUpdate, me: Dict[str, Any] = Depends(require_master)):
    cur_rows = (
        supabase.table("users").select("id, role, assigned_location, is_active").eq("id", user_id).execute().data or []
    )
    if not cur_rows:
        raise HTTPException(status_code=404, detail="사용자를 찾을 수 없습니다.")
    cur = cur_rows[0]

    patch: Dict[str, Any] = {}
    if payload.full_name is not None:
        if not payload.full_name.strip():
            raise HTTPException(status_code=400, detail="이름은 비워둘 수 없습니다.")
        patch["full_name"] = payload.full_name.strip()
    if payload.initial is not None and payload.initial.strip():
        patch["initial"] = payload.initial.strip().upper()

    new_role = cur["role"]
    if payload.role in ("master", "staff", "vendor"):
        patch["role"] = payload.role
        new_role = payload.role

    new_loc = cur.get("assigned_location")
    if payload.assigned_location is not None:
        new_loc = payload.assigned_location.strip() or None
        patch["assigned_location"] = new_loc
    if new_role == "vendor" and not new_loc:
        raise HTTPException(status_code=400, detail="외부업체 계정은 담당 보관위치(업체명)를 선택해야 합니다.")

    new_active = bool(cur["is_active"])
    if payload.is_active is not None:
        patch["is_active"] = payload.is_active
        new_active = payload.is_active

    if payload.new_password:
        if len(payload.new_password) < MIN_PW_LEN:
            raise HTTPException(status_code=400, detail=f"비밀번호는 {MIN_PW_LEN}자 이상이어야 합니다.")
        patch["password_hash"] = hash_password(payload.new_password)

    if not patch:
        raise HTTPException(status_code=400, detail="변경할 항목이 없습니다.")

    if user_id == me["id"] and not new_active:
        raise HTTPException(status_code=400, detail="본인 계정은 정지할 수 없습니다.")
    losing_master = cur["role"] == "master" and cur["is_active"] and (new_role != "master" or not new_active)
    if losing_master and _active_master_count(exclude_id=user_id) == 0:
        raise HTTPException(status_code=400, detail="마지막 활성 마스터 계정은 권한 변경/정지할 수 없습니다.")

    updated = supabase.table("users").update(patch).eq("id", user_id).execute().data or []
    if not updated:
        raise HTTPException(status_code=404, detail="사용자를 찾을 수 없습니다.")
    u = updated[0]
    u.pop("password_hash", None)
    return {"user": u}


@app.delete("/api/admin/users/{user_id}")
def admin_delete_user(user_id: int, me: Dict[str, Any] = Depends(require_master)):
    if user_id == me["id"]:
        raise HTTPException(status_code=400, detail="본인 계정은 삭제할 수 없습니다.")
    rows = supabase.table("users").select("id, username, role, is_active").eq("id", user_id).execute().data or []
    if not rows:
        raise HTTPException(status_code=404, detail="사용자를 찾을 수 없습니다.")
    target = rows[0]
    if target["role"] == "master" and target["is_active"] and _active_master_count(exclude_id=user_id) == 0:
        raise HTTPException(status_code=400, detail="마지막 활성 마스터 계정은 삭제할 수 없습니다.")
    supabase.table("users").delete().eq("id", user_id).execute()
    return {"message": f"계정 '{target['username']}' 삭제 완료"}


@app.patch("/api/admin/locations/{loc_id}")
def admin_update_location(loc_id: int, payload: LocationUpdate, _: Dict[str, Any] = Depends(require_master)):
    rows = supabase.table("locations").select("id, name, loc_type, is_active").eq("id", loc_id).execute().data or []
    if not rows:
        raise HTTPException(status_code=404, detail="위치/업체를 찾을 수 없습니다.")
    old = rows[0]

    patch: Dict[str, Any] = {}
    new_name = old["name"]
    if payload.name is not None:
        new_name = payload.name.strip()
        if not new_name:
            raise HTTPException(status_code=400, detail="이름을 입력해 주세요.")
        if new_name != old["name"]:
            dup = supabase.table("locations").select("id").eq("name", new_name).execute().data or []
            if dup:
                raise HTTPException(status_code=409, detail="이미 같은 이름의 위치/업체가 있습니다.")
            patch["name"] = new_name
    if payload.loc_type in ("vendor", "internal"):
        patch["loc_type"] = payload.loc_type
    if payload.is_active is not None:
        patch["is_active"] = payload.is_active
    if not patch:
        raise HTTPException(status_code=400, detail="변경할 항목이 없습니다.")

    updated = supabase.table("locations").update(patch).eq("id", loc_id).execute().data or []
    if "name" in patch:
        # 이름 변경 시 해당 위치를 쓰는 금형/계정도 같이 변경
        supabase.table("molds").update({"current_warehouse": new_name}).eq("current_warehouse", old["name"]).execute()
        supabase.table("users").update({"assigned_location": new_name}).eq("assigned_location", old["name"]).execute()
    return {"location": updated[0] if updated else None}


@app.delete("/api/admin/locations/{loc_id}")
def admin_delete_location(loc_id: int, _: Dict[str, Any] = Depends(require_master)):
    rows = supabase.table("locations").select("id, name").eq("id", loc_id).execute().data or []
    if not rows:
        raise HTTPException(status_code=404, detail="위치/업체를 찾을 수 없습니다.")
    name = rows[0]["name"]
    mold_cnt = _count_rows("molds", "current_warehouse", name)
    if mold_cnt:
        raise HTTPException(
            status_code=409,
            detail=f"'{name}'에 금형 {mold_cnt}건이 있어 삭제할 수 없습니다. 금형을 먼저 다른 곳으로 이동하거나, 삭제 대신 '비활성'으로 바꿔 주세요.",
        )
    user_cnt = _count_rows("users", "assigned_location", name)
    if user_cnt:
        raise HTTPException(
            status_code=409,
            detail=f"'{name}'에 연결된 계정 {user_cnt}개가 있어 삭제할 수 없습니다. 계정의 담당 위치를 먼저 바꾸거나 계정을 삭제해 주세요.",
        )
    supabase.table("locations").delete().eq("id", loc_id).execute()
    return {"message": f"'{name}' 삭제 완료"}


# ------------------ 금형 공통 ------------------

MOLD_LIST_COLS = (
    "id, model_name, model_name2, ajin_no, mold_no, dw_no, part_description, part_count, "
    "current_warehouse, core_status, status_memo, updated_by, updated_at"
)


# 구분별 최종 변경자 (이동/사진/메모). DB에 v3 컬럼이 아직 없으면 기존 방식으로 동작
V3_COLS = "moved_by, moved_at, photo_by, photo_at, memo_by, memo_at"
_V3: Dict[str, Any] = {"ok": False, "t": 0.0}


def _v3() -> bool:
    if _V3["ok"]:
        return True
    if time.time() - _V3["t"] < 30:
        return False
    _V3["t"] = time.time()
    try:
        supabase.table("molds").select(V3_COLS).limit(1).execute()
        _V3["ok"] = True
    except Exception:
        _V3["ok"] = False
    return _V3["ok"]


_V5: Dict[str, Dict[str, Any]] = {k: {"ok": False, "t": 0.0} for k in ("memo", "files", "edits", "moved")}


def _v5(kind: str) -> bool:
    """v5 컬럼(메모 수정 이력 / 파일 휴지통)이 DB에 있는지 (30초 캐시)"""
    st = _V5[kind]
    if st["ok"]:
        return True
    if time.time() - st["t"] < 30:
        return False
    st["t"] = time.time()
    try:
        if kind == "memo":
            supabase.table("mold_memos").select("prev_memo, prev_status, edited_by, edited_at").limit(1).execute()
        elif kind == "edits":
            supabase.table("mold_edits").select("mold_id, batch_at, field, old_value, new_value, edited_by").limit(1).execute()
        elif kind == "moved":
            supabase.table("export_files").select("moved_at, moved_by").limit(1).execute()
        else:
            supabase.table("export_files").select("deleted_at, deleted_by").limit(1).execute()
        st["ok"] = True
    except Exception:
        st["ok"] = False
    return st["ok"]


def _list_cols() -> str:
    return MOLD_LIST_COLS + (", " + V3_COLS if _v3() else "")


def _touch_molds(mold_ids: List[int], kind: str, actor: str, ts: str, extra: Optional[Dict[str, Any]] = None) -> None:
    """kind: moved / photo / memo — 구분별 최종 변경자 + 전체 최종 변경자 기록"""
    upd: Dict[str, Any] = dict(extra or {})
    upd["updated_by"], upd["updated_at"] = actor, ts
    if _v3():
        upd[f"{kind}_by"], upd[f"{kind}_at"] = actor, ts
    supabase.table("molds").update(upd).in_("id", list(mold_ids)).execute()


def _get_mold_or_404(mold_id: int, user: Dict[str, Any], cols: str = "*") -> Dict[str, Any]:
    rows = supabase.table("molds").select(cols).eq("id", mold_id).execute().data or []
    if not rows:
        raise HTTPException(status_code=404, detail="금형을 찾을 수 없습니다.")
    mold = rows[0]
    if user.get("role") == "vendor" and (mold.get("current_warehouse") or "") != (user.get("assigned_location") or ""):
        raise HTTPException(status_code=403, detail="타 보관위치 금형은 열람할 수 없습니다.")
    return mold


def _chunks(seq: List[Any], n: int):
    for i in range(0, len(seq), n):
        yield seq[i : i + n]


# ------------------ 엑셀 업로드 (정보업로드) ------------------

@app.post("/api/molds/upload-excel")
async def upload_excel(
    file: UploadFile = File(...),
    user: Dict[str, Any] = Depends(get_current_user),
):
    if user.get("role") == "vendor":
        raise HTTPException(status_code=403, detail="외부업체 계정은 엑셀 업로드를 할 수 없습니다.")

    fname = (file.filename or "").lower()
    if fname.endswith(".xls"):
        raise HTTPException(
            status_code=400,
            detail="구형 .xls 형식은 지원하지 않습니다. 엑셀에서 '다른 이름으로 저장'으로 .xlsx 로 저장한 뒤 올려주세요.",
        )

    content = await file.read()
    try:
        sheets = parse_mold_workbook(content)
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"엑셀 파일을 읽지 못했습니다: {e}")
    if not sheets:
        raise HTTPException(
            status_code=400,
            detail="금형 데이터를 찾지 못했습니다. (AJIN / D.W / TOMYTEC 제목 줄이 있는 LIST OF MOLDS 양식인지 확인하세요)",
        )

    actor = user["initial"]
    ts = now_iso()
    summary: List[Dict[str, Any]] = []

    try:
        # 보관위치 일괄 등록
        wanted = {m["location"] for s in sheets for m in s["molds"] if m["location"]}
        if wanted:
            have = {r["name"] for r in (supabase.table("locations").select("name").execute().data or [])}
            missing = sorted(wanted - have)
            if missing:
                supabase.table("locations").insert(
                    [{"name": n, "loc_type": "vendor", "is_active": True} for n in missing]
                ).execute()

        for s in sheets:
            model = s["model_name"]
            existing = {
                r["mold_key"]: r
                for r in (
                    supabase.table("molds")
                    .select("id, mold_key, current_warehouse")
                    .eq("model_name", model)
                    .limit(5000)
                    .execute()
                    .data
                    or []
                )
            }

            rows = [
                {
                    "model_name": model,
                    "model_name2": s["model_name2"],
                    "ajin_no": m["ajin_no"],
                    "mold_key": m["mold_key"],
                    "mold_no": m["mold_no"],
                    "dw_no": m["dw_no"],
                    "part_description": m["part_description"],
                    "part_count": m["part_count"],
                    "s_dw": m["s_dw"],
                    "s_mold": m["s_mold"],
                    "s_part": m["s_part"],
                    "details": m["details"],
                    "sort_order": m["sort_order"],
                }
                for m in s["molds"]
            ]
            # 현재 보관위치/상태/메모는 payload에 넣지 않아 기존 값이 보존된다
            saved: List[Dict[str, Any]] = []
            for chunk in _chunks(rows, 200):
                saved.extend(
                    supabase.table("molds").upsert(chunk, on_conflict="model_name,mold_key").execute().data or []
                )
            id_by_key = {r["mold_key"]: r["id"] for r in saved}

            new_ids: List[int] = []
            loc_groups: Dict[str, List[int]] = {}
            for m in s["molds"]:
                mid = id_by_key.get(m["mold_key"])
                if not mid:
                    continue
                old = existing.get(m["mold_key"])
                if old is None:
                    new_ids.append(mid)
                if m["location"] and (old is None or not (old.get("current_warehouse") or "")):
                    loc_groups.setdefault(m["location"], []).append(mid)

            for chunk in _chunks(new_ids, 200):
                supabase.table("molds").update({"updated_by": actor, "updated_at": ts}).in_("id", chunk).execute()
            for loc, ids in loc_groups.items():
                for chunk in _chunks(ids, 200):
                    supabase.table("molds").update({"current_warehouse": loc}).in_("id", chunk).execute()

            # 하위품목 전체 교체 (마지막 번호의 하위품목까지 모두 저장)
            all_ids = list(id_by_key.values())
            for chunk in _chunks(all_ids, 100):
                supabase.table("mold_parts").delete().in_("mold_id", chunk).execute()
            part_rows: List[Dict[str, Any]] = []
            for m in s["molds"]:
                mid = id_by_key.get(m["mold_key"])
                if not mid:
                    continue
                for p in m["parts"]:
                    part_rows.append(
                        {
                            "mold_id": mid,
                            "line_no": p["line_no"],
                            "dw_no": p["dw_no"],
                            "mold_no": p["mold_no"],
                            "part_description": p["part_description"],
                            "qty": p["qty"],
                        }
                    )
            for chunk in _chunks(part_rows, 500):
                supabase.table("mold_parts").insert(chunk).execute()

            summary.append(
                {
                    "model_name": model,
                    "model_name2": s["model_name2"],
                    "molds": len(s["molds"]),
                    "new": len(new_ids),
                    "updated": len(s["molds"]) - len(new_ids),
                    "parts": len(part_rows),
                }
            )
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"DB 저장 중 오류: {e}")

    lines = [
        f"{x['model_name']} ({x['model_name2']}): 금형 {x['molds']}개 (신규 {x['new']}, 갱신 {x['updated']}), 하위품목 {x['parts']}건"
        for x in summary
    ]
    _MODELS_CACHE.clear()
    return {"message": "엑셀 반영 완료\n" + "\n".join(lines), "summary": summary}


@app.delete("/api/admin/models")
def admin_delete_model(name: str = Query(...), _: Dict[str, Any] = Depends(require_master)):
    name = name.strip()
    ids = [r["id"] for r in (supabase.table("molds").select("id").eq("model_name", name).limit(5000).execute().data or [])]
    if not ids:
        raise HTTPException(status_code=404, detail="해당 모델이 없습니다.")
    # 사진 파일도 함께 정리 (실패해도 DB 삭제는 진행)
    try:
        paths: List[str] = []
        for chunk in _chunks(ids, 100):
            for r in supabase.table("mold_photos").select("storage_path, thumb_path").in_("mold_id", chunk).execute().data or []:
                paths += [p for p in (r.get("storage_path"), r.get("thumb_path")) if p]
        for chunk in _chunks(paths, 100):
            supabase.storage.from_(STORAGE_BUCKET).remove(chunk)
    except Exception:
        pass
    supabase.table("molds").delete().eq("model_name", name).execute()
    _MODELS_CACHE.clear()
    return {"message": f"모델 '{name}' 및 금형 {len(ids)}개 삭제 완료"}


# ------------------ 모델 목록 · 검색 · 상세 ------------------

@app.get("/api/models")
def list_models(user: Dict[str, Any] = Depends(get_current_user)):
    ckey = (user.get("role") == "vendor", (user.get("assigned_location") or "") if user.get("role") == "vendor" else "")
    hit = _MODELS_CACHE.get(ckey)
    if hit and time.time() - hit[0] < 30:
        return hit[1]
    agg: Dict[str, Dict[str, Any]] = {}
    start = 0
    while True:
        q = supabase.table("molds").select("model_name, model_name2").order("id")
        if user.get("role") == "vendor":
            q = q.eq("current_warehouse", (user.get("assigned_location") or "").strip())
        page = q.range(start, start + 999).execute().data or []
        for r in page:
            a = agg.setdefault(r["model_name"], {"model_name": r["model_name"], "model_name2": r.get("model_name2") or "", "count": 0})
            a["count"] += 1
        if len(page) < 1000:
            break
        start += 1000
    result = {"models": sorted(agg.values(), key=lambda x: x["model_name"])}
    _MODELS_CACHE[ckey] = (time.time(), result)
    return result


def _mold_query(cols: str, user: Dict[str, Any], models: List[str], ajin: str = "", mold: str = "",
                dw: str = "", part: str = "", warehouse: str = "", q: str = "", count: bool = False):
    """금형 조회 공통 필터 (목록 / 조회결과 내보내기에서 함께 사용). 외부업체인데 보관위치가 없으면 None"""
    query = supabase.table("molds").select(cols, count="exact") if count else supabase.table("molds").select(cols)

    # 외부업체 계정은 자사 보관위치 금형만 열람
    if user.get("role") == "vendor":
        assigned = (user.get("assigned_location") or "").strip()
        if not assigned:
            return None
        query = query.eq("current_warehouse", assigned)
    elif warehouse.strip():
        query = query.eq("current_warehouse", warehouse.strip())

    models = [m.strip() for m in models if m and m.strip()]
    if models:
        query = query.in_("model_name", models)

    def like(col: str, text: str):
        nonlocal query
        text = text.strip()
        if text:
            query = query.ilike(col, f"*{text}*")

    like("ajin_no", ajin.strip().lstrip("#"))
    like("s_mold", mold)      # 토미텍 번호 (하위품목 포함)
    like("s_dw", dw)          # 도번 (하위품목 포함)
    like("s_part", part)      # 제품(부품명) (하위품목 포함)

    term = re.sub(r"[,()]", " ", q).strip()
    if term:
        pat = f"*{term}*"
        query = query.or_(
            ",".join(f"{c}.ilike.{pat}" for c in ("ajin_no", "mold_no", "dw_no", "part_description", "s_mold", "s_dw", "s_part"))
        )
    return query


@app.get("/api/molds")
def search_molds(
    model: List[str] = Query(default=[]),
    ajin: str = Query(default=""),
    mold: str = Query(default=""),
    dw: str = Query(default=""),
    part: str = Query(default=""),
    warehouse: str = Query(default=""),
    q: str = Query(default=""),
    limit: int = Query(default=100, ge=1, le=300),
    offset: int = Query(default=0, ge=0),
    user: Dict[str, Any] = Depends(get_current_user),
):
    query = _mold_query(_list_cols(), user, model, ajin, mold, dw, part, warehouse, q, count=True)
    if query is None:
        return {"items": [], "total": 0, "offset": offset}

    res = query.order("id").range(offset, offset + limit - 1).execute()
    rows = res.data or []
    total = res.count if getattr(res, "count", None) is not None else len(rows)
    _attach_memo_edits(rows)
    _attach_mold_edits(rows)
    return {"items": rows, "total": total, "offset": offset}


def _attach_memo_edits(rows: List[Dict[str, Any]]) -> None:
    """목록의 각 금형에 '가장 최근에 수정된 메모'의 이전/수정 내용, 수정자, 일시를 붙임 (호버 표시용)"""
    ids = [r["id"] for r in rows if r.get("status_memo")]
    if not ids or not _v5("memo"):
        return
    try:
        found = (
            supabase.table("mold_memos").select("mold_id, memo, core_status, prev_memo, prev_status, edited_by, edited_at")
            .in_("mold_id", ids).neq("edited_by", "").limit(2000).execute().data or []
        )
        found.sort(key=lambda x: str(x.get("edited_at") or ""), reverse=True)
    except Exception:
        return
    best: Dict[Any, Dict[str, Any]] = {}
    for m in found:
        if m.get("edited_by") and m["mold_id"] not in best:
            best[m["mold_id"]] = m
    for r in rows:
        m = best.get(r["id"])
        if m:
            r["memo_edit"] = {k: m.get(k) for k in ("memo", "core_status", "prev_memo", "prev_status", "edited_by", "edited_at")}


EDIT_FIELDS = {
    "model_name": "모델명1", "model_name2": "모델명2", "ajin_no": "AJIN No", "dw_no": "D.W No",
    "mold_no": "MOLD No", "part_description": "부품 설명", "core_status": "금형/코어 상태",
}


def _edit_group(rows: List[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    """한 금형의 편집 이력 행들 중 가장 최근 묶음(같은 batch_at)"""
    rows = [r for r in rows if r.get("edited_by")]
    if not rows:
        return None
    last = max(str(r["batch_at"]) for r in rows)
    grp = [r for r in rows if str(r["batch_at"]) == last]
    return {"at": last, "by": grp[0]["edited_by"],
            "changes": [{"f": EDIT_FIELDS.get(r["field"], r["field"]), "o": r.get("old_value") or "", "n": r.get("new_value") or ""} for r in grp]}


def _attach_mold_edits(rows: List[Dict[str, Any]]) -> None:
    """목록의 각 금형에 가장 최근 정보 편집(이전 → 수정, 수정자, 일시)을 붙임 (호버 표시용)"""
    ids = [r["id"] for r in rows]
    if not ids or not _v5("edits"):
        return
    try:
        found = (supabase.table("mold_edits").select("mold_id, batch_at, field, old_value, new_value, edited_by")
                 .in_("mold_id", ids).limit(3000).execute().data or [])
    except Exception:
        return
    by: Dict[Any, List[Dict[str, Any]]] = {}
    for f in found:
        by.setdefault(f["mold_id"], []).append(f)
    for r in rows:
        g = _edit_group(by.get(r["id"], []))
        if g:
            r["info_edit"] = g


class MoldEditRequest(BaseModel):
    model_name: Optional[str] = None
    model_name2: Optional[str] = None
    ajin_no: Optional[str] = None
    dw_no: Optional[str] = None
    mold_no: Optional[str] = None
    part_description: Optional[str] = None
    core_status: Optional[str] = None


@app.put("/api/molds/{mold_id}")
def edit_mold(mold_id: int, payload: MoldEditRequest, user: Dict[str, Any] = Depends(get_current_user)):
    """금형정보 편집 (마스터/일반 사용자). 바뀐 항목만 이력(이전→수정, 이니셜, 일시)으로 남김"""
    if user.get("role") == "vendor":
        raise HTTPException(status_code=403, detail="외부업체 계정은 금형정보를 편집할 수 없습니다.")
    mold = _get_mold_or_404(mold_id, user)
    new: Dict[str, str] = {}
    for k in EDIT_FIELDS:
        v = getattr(payload, k)
        if v is None:
            continue
        v = v.strip()
        if k == "ajin_no":
            v = v.lstrip("#").strip()
        new[k] = v
    if "model_name" in new and not new["model_name"]:
        raise HTTPException(status_code=400, detail="모델명1은 비울 수 없습니다.")
    if "ajin_no" in new and not new["ajin_no"]:
        raise HTTPException(status_code=400, detail="AJIN No는 비울 수 없습니다.")
    changes = {k: v for k, v in new.items() if v != (mold.get(k) or "")}
    if not changes:
        return {"message": "변경된 내용이 없습니다.", "changed": 0}
    if "model_name" in changes or "ajin_no" in changes:       # 같은 모델 안에서 AJIN No 중복 방지
        mdl = changes.get("model_name", mold.get("model_name"))
        aj = changes.get("ajin_no", mold.get("ajin_no"))
        same = supabase.table("molds").select("id, ajin_no").eq("model_name", mdl).execute().data or []
        if any(r["id"] != mold_id and str(r.get("ajin_no") or "") == aj for r in same):
            raise HTTPException(status_code=409, detail=f"[{mdl}] 에 AJIN No {aj} 금형이 이미 있습니다.")
    ts = now_iso()
    actor = user.get("initial") or ""
    upd = dict(changes)
    upd["updated_by"], upd["updated_at"] = actor, ts
    supabase.table("molds").update(upd).eq("id", mold_id).execute()
    if _v5("edits"):
        try:
            supabase.table("mold_edits").insert([
                {"mold_id": mold_id, "batch_at": ts, "field": k, "old_value": mold.get(k) or "", "new_value": v, "edited_by": actor}
                for k, v in changes.items()
            ]).execute()
        except Exception:
            pass
    _MODELS_CACHE.clear()
    return {"message": "금형정보를 수정했습니다. (" + ", ".join(EDIT_FIELDS[k] for k in changes) + ")", "changed": len(changes), "mold_id": mold_id}


REPORT_COLS = "id, model_name, model_name2, ajin_no, mold_no, dw_no, part_description, current_warehouse, core_status, sort_order"


class QueryReportRequest(BaseModel):
    model: List[str] = []
    ajin: str = ""
    mold: str = ""
    dw: str = ""
    part: str = ""
    warehouse: str = ""
    scope_loc: str = ""      # 업체(보관위치)별 보기: 이 보관위치만
    scope_model: str = ""    # 모델1별 보기: 이 모델만


def _report_rows(p: QueryReportRequest, user: Dict[str, Any]) -> List[Dict[str, Any]]:
    """조회 조건에 맞는 금형 전체 (페이지 제한 없이) + 범위(업체/모델) 적용"""
    query = _mold_query(REPORT_COLS, user, p.model, p.ajin, p.mold, p.dw, p.part, p.warehouse)
    if query is None:
        return []
    rows: List[Dict[str, Any]] = []
    step = 1000
    for start in range(0, 20000, step):
        chunk = query.order("id").range(start, start + step - 1).execute().data or []
        rows.extend(chunk)
        if len(chunk) < step:
            break
    if p.scope_loc:
        loc = p.scope_loc.strip()
        rows = [r for r in rows if ((r.get("current_warehouse") or "").strip() or NO_LOC) == loc]
    if p.scope_model:
        rows = [r for r in rows if (r.get("model_name") or "") == p.scope_model.strip()]
    return sort_items(rows)


@app.get("/api/molds/report")
def molds_report(
    model: List[str] = Query(default=[]),
    ajin: str = Query(default=""),
    mold: str = Query(default=""),
    dw: str = Query(default=""),
    part: str = Query(default=""),
    warehouse: str = Query(default=""),
    user: Dict[str, Any] = Depends(get_current_user),
):
    """조회 결과 전체 (요약 / PDF 인쇄용) - 페이지 제한 없음"""
    rows = _report_rows(QueryReportRequest(model=model, ajin=ajin, mold=mold, dw=dw, part=part, warehouse=warehouse), user)
    return {"items": [{k: r.get(k) for k in REPORT_COLS.split(", ")} for r in rows], "total": len(rows)}


def _parts_for(ids: List[int]) -> Dict[int, List[Dict[str, Any]]]:
    """금형별 하위 품목 줄 (엑셀용, 150개씩 나눠 조회)"""
    out: Dict[int, List[Dict[str, Any]]] = {}
    for i in range(0, len(ids), 150):
        chunk = ids[i:i + 150]
        rows = (
            supabase.table("mold_parts").select("mold_id, line_no, dw_no, mold_no, part_description, qty")
            .in_("mold_id", chunk).order("line_no").limit(5000).execute().data or []
        )
        for r in rows:
            out.setdefault(r["mold_id"], []).append(r)
    return out


@app.post("/api/molds/report-xlsx")
def molds_report_xlsx(payload: QueryReportRequest, user: Dict[str, Any] = Depends(get_current_user)):
    """조회 결과 엑셀 (요약 시트 + 목록 시트)"""
    rows = _report_rows(payload, user)
    if not rows:
        raise HTTPException(status_code=404, detail="내보낼 금형이 없습니다.")
    scope = "전체"
    if payload.scope_loc:
        scope = "업체: " + payload.scope_loc
    elif payload.scope_model:
        scope = "모델: " + payload.scope_model
    return Response(
        content=build_query_workbook(rows, scope, _parts_for([r["id"] for r in rows])),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Cache-Control": "no-store"},
    )


def _export_items(ids: List[int], user: Dict[str, Any]) -> List[Dict[str, Any]]:
    ids = sorted({int(i) for i in ids})[:300]
    if not ids:
        raise HTTPException(status_code=400, detail="내보낼 금형이 없습니다.")
    q = supabase.table("molds").select(
        "id, model_name, model_name2, ajin_no, mold_no, dw_no, part_description, current_warehouse, details, sort_order"
    ).in_("id", ids)
    if user.get("role") == "vendor":
        q = q.eq("current_warehouse", (user.get("assigned_location") or "").strip())
    molds = q.execute().data or []
    if not molds:
        raise HTTPException(status_code=404, detail="내보낼 금형을 찾을 수 없습니다.")
    qty: Dict[int, str] = {}
    for r in (supabase.table("mold_parts").select("mold_id, line_no, qty").in_("mold_id", [m["id"] for m in molds]).eq("line_no", 1).execute().data or []):
        qty[r["mold_id"]] = r.get("qty") or ""
    for m in molds:
        m["qty"] = qty.get(m["id"], "")
        m["weight"] = weight_of(m.get("details"))
    return sort_items(molds)


def _apply_dests(items: List[Dict[str, Any]], dests: Dict[str, str]) -> List[Dict[str, Any]]:
    for m in items:
        d = (dests.get(str(m["id"])) or "").strip()
        m["dest"] = d
    return items


@app.post("/api/export/data")
def export_data(payload: ExportRequest, user: Dict[str, Any] = Depends(get_current_user)):
    """금형 라벨/출고 문서용 데이터 (무게, 부품 수량 포함)"""
    items = _export_items(payload.ids, user)
    return {"items": [{k: m.get(k) for k in ("id", "model_name", "model_name2", "ajin_no", "mold_no", "part_description", "current_warehouse", "qty", "weight", "sort_order")} for m in items]}


@app.post("/api/export/outbound-xlsx")
def export_outbound_xlsx(payload: ExportRequest, user: Dict[str, Any] = Depends(get_current_user)):
    """금형 출고: 요청서 / 승인서 / 보고서 (시트별 별도 페이지) 엑셀"""
    items = _apply_dests(_export_items(payload.ids, user), payload.dests)
    data = build_outbound_workbook(items, hide_weight=payload.hide_weight)
    return Response(
        content=data,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Cache-Control": "no-store"},
    )


# ------------------ 내보내기 파일 (임시 / 최종) ------------------

def _files_table():
    return supabase.table("export_files")


def _files_guard(user: Dict[str, Any]) -> None:
    if user.get("role") == "vendor":
        raise HTTPException(status_code=403, detail="업체 계정은 내보내기 기능을 사용할 수 없습니다.")


TRASH_DAYS = 7


def _purge_expired_trash() -> None:
    """휴지통에 7일이 지난 파일을 영구 삭제 (목록을 열 때마다 확인)"""
    if not _v5("files"):
        return
    try:
        rows = _files_table().select("id, deleted_at").limit(1000).execute().data or []
        limit = datetime.now(timezone.utc) - timedelta(days=TRASH_DAYS)
        old = []
        for r in rows:
            if r.get("deleted_at"):
                d = datetime.fromisoformat(str(r["deleted_at"]).replace("Z", "+00:00"))
                if d.tzinfo is None:
                    d = d.replace(tzinfo=timezone.utc)
                if d < limit:
                    old.append(r["id"])
        if old:
            _files_table().delete().in_("id", old).execute()
    except Exception:
        pass


def _file_or_404(file_id: int, include_deleted: bool = False) -> Dict[str, Any]:
    try:
        rows = _files_table().select("*").eq("id", file_id).execute().data or []
        if rows and rows[0].get("deleted_at") and not include_deleted:
            rows = []
    except Exception as e:
        raise HTTPException(status_code=500, detail="저장 파일 테이블이 없습니다. supabase_migration_v4.sql을 Supabase SQL Editor에서 1회 실행해 주세요. (" + str(e)[:80] + ")")
    if not rows:
        raise HTTPException(status_code=404, detail="파일을 찾을 수 없습니다.")
    return rows[0]


def _clean_items(items: List[ExportItemIn]) -> List[Dict[str, Any]]:
    seen, out = set(), []
    for it in items:
        if it.id in seen:
            continue
        seen.add(it.id)
        out.append({"id": it.id, "dest": (it.dest or "").strip()})
    if not out:
        raise HTTPException(status_code=400, detail="저장할 금형이 없습니다.")
    if len(out) > 300:
        raise HTTPException(status_code=400, detail="파일 하나에는 최대 300개까지 저장할 수 있습니다.")
    return out


@app.get("/api/export/files")
def list_export_files(user: Dict[str, Any] = Depends(get_current_user)):
    _files_guard(user)
    try:
        rows = (
            _files_table().select("*").order("updated_at", desc=True).limit(300).execute().data or []
        )
        rows = [{k: r.get(k) for k in ("id", "name", "status", "item_count", "created_by", "updated_by", "updated_at", "finalized_by", "finalized_at", "moved_at", "moved_by")}
                for r in rows if not r.get("deleted_at")][:200]
    except Exception as e:
        raise HTTPException(status_code=500, detail="저장 파일 테이블이 없습니다. supabase_migration_v4.sql을 Supabase SQL Editor에서 1회 실행해 주세요. (" + str(e)[:80] + ")")
    return {"files": rows, "moved_supported": _v5("moved")}


@app.get("/api/export/files/{file_id}")
def get_export_file(file_id: int, user: Dict[str, Any] = Depends(get_current_user)):
    _files_guard(user)
    f = _file_or_404(file_id)
    stored = f.get("items") or []
    dests = {str(i["id"]): i.get("dest") or "" for i in stored}
    try:
        items = _apply_dests(_export_items([i["id"] for i in stored], user), dests) if stored else []
    except HTTPException:
        items = []                                   # 모든 금형이 삭제된 경우
    keep = {k: f.get(k) for k in ("id", "name", "status", "item_count", "created_by", "updated_at", "finalized_by", "finalized_at", "moved_at", "moved_by")}
    return {"file": keep, "moved_supported": _v5("moved"), "items": [{k: m.get(k) for k in ("id", "model_name", "model_name2", "ajin_no", "mold_no", "part_description", "current_warehouse", "qty", "weight", "sort_order", "dest")} for m in items]}


@app.post("/api/export/files/save")
def save_export_file(payload: ExportFileIn, user: Dict[str, Any] = Depends(get_current_user)):
    """임시저장: 새 파일을 만들거나, 불러온 임시 파일을 같은 이름/다른 이름으로 덮어씀"""
    _files_guard(user)
    name = payload.name.strip()
    if not name or len(name) > 80:
        raise HTTPException(status_code=400, detail="파일 이름을 1~80자로 입력해 주세요.")
    items = _clean_items(payload.items)
    actor, ts = user["initial"], now_iso()
    body = {"name": name, "items": items, "item_count": len(items), "updated_by": actor, "updated_at": ts}
    try:
        same = [r for r in (_files_table().select("*").eq("name", name).execute().data or []) if not r.get("deleted_at")]
    except Exception as e:
        raise HTTPException(status_code=500, detail="저장 파일 테이블이 없습니다. supabase_migration_v4.sql을 Supabase SQL Editor에서 1회 실행해 주세요. (" + str(e)[:80] + ")")
    if payload.id:
        cur = _file_or_404(payload.id)
        if cur["status"] == "최종":
            raise HTTPException(status_code=400, detail="최종 저장된 파일은 수정할 수 없습니다.")
        if any(r["id"] != payload.id for r in same):
            raise HTTPException(status_code=409, detail="같은 이름의 파일이 이미 있습니다. 다른 이름을 입력해 주세요.")
        _files_table().update(body).eq("id", payload.id).execute()
        fid = payload.id
    else:
        if same:
            raise HTTPException(status_code=409, detail="같은 이름의 파일이 이미 있습니다. 다른 이름을 입력하거나 [불러오기]로 열어 저장해 주세요.")
        body.update({"status": "임시", "created_by": actor, "created_at": ts})
        rows = _files_table().insert(body).execute().data or []
        fid = rows[0]["id"]
    return {"message": f"[{name}] (임시) 저장 완료 · {len(items)}건", "id": fid, "name": name, "status": "임시"}


def _apply_file_moves(items: List[Dict[str, Any]], name: str, user: Dict[str, Any], why: str) -> int:
    """파일의 이동처(dest)대로 금형 이동 실행. 이동처 검사를 먼저 모두 마친 뒤 이동 (일부만 이동되는 것 방지)"""
    mold_rows = supabase.table("molds").select("id, current_warehouse").in_("id", [i["id"] for i in items]).execute().data or []
    cur_wh = {m["id"]: (m.get("current_warehouse") or "") for m in mold_rows}
    groups: Dict[str, List[int]] = {}
    for it in items:
        if it["id"] in cur_wh and it.get("dest") and it["dest"] != cur_wh[it["id"]]:
            groups.setdefault(it["dest"], []).append(it["id"])
    active = {r["name"] for r in (supabase.table("locations").select("name").eq("is_active", True).execute().data or [])}
    bad = [d for d in groups if d not in active]
    if bad:
        raise HTTPException(status_code=400, detail="등록되지 않았거나 비활성인 이동처가 있습니다: " + ", ".join(bad))
    moved = 0
    for dest, ids in groups.items():
        bulk_move_molds(BulkMoveRequest(mold_ids=ids, to_warehouse=dest, core_status=None, memo=f"출고파일 [{name}] {why}"), user)
        moved += len(ids)
    return moved


@app.post("/api/export/files/{file_id}/finalize")
def finalize_export_file(file_id: int, payload: ExportFileIn, user: Dict[str, Any] = Depends(get_current_user)):
    """최종저장: 같은 파일 이름으로 (최종) 저장. move=True 면 이동처로 금형 이동까지 / False 면 일반저장(나중에 금형이동 가능)"""
    _files_guard(user)
    cur = _file_or_404(file_id)
    if cur["status"] == "최종":
        raise HTTPException(status_code=400, detail="이미 최종 저장된 파일입니다.")
    items = _clean_items(payload.items)
    name = cur["name"]                                   # 파일 이름은 그대로 유지
    has_moved = _v5("moved")
    if not payload.move and not has_moved:
        raise HTTPException(status_code=400, detail="일반저장을 쓰려면 Supabase SQL Editor에서 supabase_migration_v6.sql을 1회 실행해 주세요.")
    moved = _apply_file_moves(items, name, user, "최종저장") if payload.move else 0
    ts = now_iso()
    upd: Dict[str, Any] = {
        "status": "최종", "items": items, "item_count": len(items),
        "updated_by": user["initial"], "updated_at": ts, "finalized_by": user["initial"], "finalized_at": ts,
    }
    if has_moved:
        upd["moved_at"], upd["moved_by"] = (ts, user["initial"]) if payload.move else (None, None)
    _files_table().update(upd).eq("id", file_id).execute()
    msg = f"[{name}] (최종) 저장 완료 · 금형 {moved}건 이동" if payload.move else f"[{name}] (최종) 일반저장 완료 · 금형 이동은 하지 않았습니다. (나중에 불러와서 [금형이동] 가능)"
    return {"message": msg, "id": file_id, "name": name, "status": "최종", "moved": moved, "moved_done": bool(payload.move)}


@app.post("/api/export/files/{file_id}/move")
def move_export_file(file_id: int, user: Dict[str, Any] = Depends(get_current_user)):
    """일반저장된 최종 파일을 나중에 불러와 금형 이동 실행 (이미 이동했으면 차단)"""
    _files_guard(user)
    f = _file_or_404(file_id)
    if f["status"] != "최종":
        raise HTTPException(status_code=400, detail="최종 저장된 파일만 금형 이동을 실행할 수 있습니다.")
    if not _v5("moved"):
        raise HTTPException(status_code=400, detail="supabase_migration_v6.sql을 1회 실행해야 사용할 수 있습니다.")
    if f.get("moved_at"):
        raise HTTPException(status_code=409, detail="이미 금형 이동이 완료된 파일입니다.")
    items = _clean_items([ExportItemIn(**i) for i in (f.get("items") or [])])
    moved = _apply_file_moves(items, f["name"], user, "금형이동")
    ts = now_iso()
    _files_table().update({"moved_at": ts, "moved_by": user["initial"], "updated_by": user["initial"], "updated_at": ts}).eq("id", file_id).execute()
    return {"message": f"[{f['name']}] 금형 {moved}건을 이동했습니다.", "moved": moved, "moved_at": ts, "moved_by": user["initial"]}


@app.delete("/api/export/files/{file_id}")
def delete_export_file(file_id: int, user: Dict[str, Any] = Depends(get_current_user)):
    """삭제 = 휴지통으로 이동 (7일 뒤 영구 삭제). v5 SQL 실행 전이면 바로 삭제"""
    _files_guard(user)
    f = _file_or_404(file_id)
    if _v5("files"):
        _files_table().update({"deleted_at": now_iso(), "deleted_by": user["initial"]}).eq("id", file_id).execute()
        return {"message": f"[{f['name']}] 파일을 휴지통으로 옮겼습니다. {TRASH_DAYS}일 안에 복구할 수 있습니다."}
    _files_table().delete().eq("id", file_id).execute()
    return {"message": f"[{f['name']}] 파일을 삭제했습니다. (이미 이동된 금형은 그대로 유지됩니다)"}


def _trash_rows() -> List[Dict[str, Any]]:
    _purge_expired_trash()
    if not _v5("files"):
        return []
    rows = [r for r in (_files_table().select("*").limit(1000).execute().data or []) if r.get("deleted_at")]
    out = []
    now = datetime.now(timezone.utc)
    for r in sorted(rows, key=lambda x: str(x["deleted_at"]), reverse=True):
        d = datetime.fromisoformat(str(r["deleted_at"]).replace("Z", "+00:00"))
        if d.tzinfo is None:
            d = d.replace(tzinfo=timezone.utc)
        left = max(0, TRASH_DAYS - (now - d).days)
        out.append({"id": r["id"], "name": r["name"], "status": r["status"], "item_count": r["item_count"],
                    "deleted_by": r.get("deleted_by"), "deleted_at": r["deleted_at"], "days_left": left})
    return out


@app.get("/api/export/trash")
def list_trash(user: Dict[str, Any] = Depends(get_current_user)):
    _files_guard(user)
    return {"files": _trash_rows(), "days": TRASH_DAYS, "enabled": _v5("files")}


@app.post("/api/export/trash/{file_id}/restore")
def restore_trash(file_id: int, user: Dict[str, Any] = Depends(get_current_user)):
    _files_guard(user)
    f = _file_or_404(file_id, include_deleted=True)
    if not f.get("deleted_at"):
        raise HTTPException(status_code=400, detail="휴지통에 있는 파일이 아닙니다.")
    same = [r for r in (_files_table().select("*").eq("name", f["name"]).execute().data or []) if not r.get("deleted_at")]
    if same:
        raise HTTPException(status_code=409, detail=f"같은 이름 [{f['name']}] 의 파일이 이미 있어 복구할 수 없습니다. 기존 파일 이름을 바꾸거나 삭제한 뒤 복구해 주세요.")
    _files_table().update({"deleted_at": None, "deleted_by": None}).eq("id", file_id).execute()
    return {"message": f"[{f['name']}] 파일을 복구했습니다."}


@app.delete("/api/export/trash/{file_id}")
def purge_trash_file(file_id: int, user: Dict[str, Any] = Depends(get_current_user)):
    _files_guard(user)
    f = _file_or_404(file_id, include_deleted=True)
    if not f.get("deleted_at"):
        raise HTTPException(status_code=400, detail="휴지통에 있는 파일이 아닙니다.")
    _files_table().delete().eq("id", file_id).execute()
    return {"message": f"[{f['name']}] 파일을 영구 삭제했습니다."}


@app.delete("/api/export/trash")
def empty_trash(user: Dict[str, Any] = Depends(get_current_user)):
    _files_guard(user)
    ids = [r["id"] for r in _trash_rows()]
    if ids:
        _files_table().delete().in_("id", ids).execute()
    return {"message": f"휴지통을 비웠습니다. ({len(ids)}개 영구 삭제)"}


@app.get("/api/molds/parts")
def list_parts_bulk(ids: str = Query(default=""), user: Dict[str, Any] = Depends(get_current_user)):
    """여러 금형의 하위 품목을 한 번에 (하위 품목 전체보기용, 최대 100개 금형)"""
    id_list = [int(x) for x in re.findall(r"\d+", ids)][:100]
    if not id_list:
        return {"parts": {}}
    q = supabase.table("molds").select("id").in_("id", id_list)
    if user.get("role") == "vendor":
        q = q.eq("current_warehouse", (user.get("assigned_location") or "").strip())
    allowed = [r["id"] for r in (q.execute().data or [])]
    out: Dict[str, List[Dict[str, Any]]] = {str(i): [] for i in allowed}
    if allowed:
        rows = (
            supabase.table("mold_parts").select("mold_id, line_no, dw_no, mold_no, part_description, qty")
            .in_("mold_id", allowed).order("line_no").limit(5000).execute().data or []
        )
        for r in rows:
            out[str(r["mold_id"])].append({k: r.get(k) for k in ("line_no", "dw_no", "mold_no", "part_description", "qty")})
    return {"parts": out}


@app.get("/api/molds/{mold_id}")
def get_mold_detail(mold_id: int, user: Dict[str, Any] = Depends(get_current_user)):
    mold = _get_mold_or_404(mold_id, user)

    def q_parts():
        return (supabase.table("mold_parts").select("line_no, dw_no, mold_no, part_description, qty")
                .eq("mold_id", mold_id).order("line_no").execute().data or [])

    def q_photos():
        return (supabase.table("mold_photos")
                .select("id, public_url, thumb_url, file_size_kb, uploaded_by, taken_at, uploaded_at")
                .eq("mold_id", mold_id).order("taken_at", desc=True).limit(300).execute().data or [])

    def q_memos():
        cols = "id, memo, core_status, actor_initial, created_at"
        if _v5("memo"):
            cols += ", prev_memo, prev_status, edited_by, edited_at"
        return (supabase.table("mold_memos").select(cols)
                .eq("mold_id", mold_id).order("created_at", desc=True).limit(100).execute().data or [])

    def q_hist():
        return (supabase.table("transfer_history").select("from_warehouse, to_warehouse, core_status, memo, actor_initial, created_at")
                .eq("mold_id", mold_id).order("created_at", desc=True).limit(30).execute().data or [])

    def q_edits():
        if not _v5("edits"):
            return []
        try:
            return (supabase.table("mold_edits").select("batch_at, field, old_value, new_value, edited_by")
                    .eq("mold_id", mold_id).order("batch_at", desc=True).limit(100).execute().data or [])
        except Exception:
            return []

    fs = [_POOL.submit(f) for f in (q_parts, q_photos, q_memos, q_hist, q_edits)]   # 5개 조회를 동시에
    parts, photos, memos, history, edits = [f.result() for f in fs]
    mold["info_edit"] = _edit_group(edits)
    return {"mold": mold, "parts": parts, "photos": photos, "memos": memos, "history": history, "edits": edits}


@app.delete("/api/photos/{photo_id}")
def delete_photo(photo_id: int, user: Dict[str, Any] = Depends(get_current_user)):
    rows = supabase.table("mold_photos").select("id, mold_id, storage_path, thumb_path, uploaded_by").eq("id", photo_id).execute().data or []
    if not rows:
        raise HTTPException(status_code=404, detail="사진을 찾을 수 없습니다.")
    ph = rows[0]
    _get_mold_or_404(ph["mold_id"], user, "id, current_warehouse")
    if user.get("role") == "vendor" and (ph.get("uploaded_by") or "") != (user.get("initial") or ""):
        raise HTTPException(status_code=403, detail="업체 계정은 본인이 올린 사진만 삭제할 수 있습니다.")
    try:
        paths = [p for p in (ph.get("storage_path"), ph.get("thumb_path")) if p]
        if paths:
            supabase.storage.from_(STORAGE_BUCKET).remove(paths)
    except Exception:
        pass
    supabase.table("mold_photos").delete().eq("id", photo_id).execute()
    try:
        _touch_molds([ph["mold_id"]], "photo", user.get("initial") or "", now_iso())
    except Exception:
        pass
    return {"message": "사진을 삭제했습니다."}


# ------------------ 선택한 금형 일괄 이동 & 메모 ------------------

@app.post("/api/molds/bulk-move")
def bulk_move_molds(payload: BulkMoveRequest, user: Dict[str, Any] = Depends(get_current_user)):
    ids = sorted({int(i) for i in payload.mold_ids})
    if not ids:
        raise HTTPException(status_code=400, detail="이동할 금형을 1개 이상 선택해 주세요.")
    if len(ids) > 300:
        raise HTTPException(status_code=400, detail="한 번에 최대 300개까지 이동할 수 있습니다.")
    to_wh = payload.to_warehouse.strip()
    if not to_wh:
        raise HTTPException(status_code=400, detail="이동할 위치(업체/창고)를 선택해 주세요.")
    if not (supabase.table("locations").select("id").eq("name", to_wh).eq("is_active", True).execute().data or []):
        raise HTTPException(status_code=400, detail="등록되지 않았거나 비활성인 위치입니다.")

    molds = supabase.table("molds").select("id, current_warehouse, core_status").in_("id", ids).execute().data or []
    if not molds:
        raise HTTPException(status_code=404, detail="선택한 금형을 찾을 수 없습니다.")
    if user.get("role") == "vendor":
        assigned = user.get("assigned_location") or ""
        bad = [m["id"] for m in molds if (m.get("current_warehouse") or "") != assigned]
        if bad:
            raise HTTPException(status_code=403, detail="자사 보관 금형이 아닌 항목이 포함되어 있습니다.")

    actor = user["initial"]
    ts = now_iso()
    status = (payload.core_status or "").strip()
    memo = payload.memo.strip()

    upd: Dict[str, Any] = {"current_warehouse": to_wh}
    if status:
        upd["core_status"] = status
    found_ids = [m["id"] for m in molds]
    _touch_molds(found_ids, "moved", actor, ts, upd)

    # 같은 이동 요청이 짧은 시간에 두 번 들어오면(더블클릭/느린 네트워크 재시도) 이력은 한 번만 남김
    cutoff = (datetime.now(timezone.utc) - timedelta(seconds=60)).isoformat()
    recent = (
        supabase.table("transfer_history").select("mold_id")
        .in_("mold_id", found_ids).eq("to_warehouse", to_wh).eq("actor_initial", actor).eq("memo", memo)
        .gte("created_at", cutoff).execute().data or []
    )
    dup = {r["mold_id"] for r in recent}
    rows = [
        {
            "mold_id": m["id"],
            "from_warehouse": m.get("current_warehouse") or "",
            "to_warehouse": to_wh,
            "core_status": status or m.get("core_status") or "",
            "memo": memo,
            "actor_initial": actor,
            "created_at": ts,
        }
        for m in molds if m["id"] not in dup
    ]
    if rows:
        supabase.table("transfer_history").insert(rows).execute()

    _MODELS_CACHE.clear()
    return {"message": f"{len(found_ids)}건 위치 이동 완료 (기록자: {actor})", "moved_ids": found_ids, "actor_initial": actor}


@app.post("/api/molds/{mold_id}/memo")
def save_mold_memo(mold_id: int, payload: MemoUpdateRequest, user: Dict[str, Any] = Depends(get_current_user)):
    mold = _get_mold_or_404(mold_id, user, "id, current_warehouse, core_status")
    memo = payload.memo.strip()
    status = (payload.core_status or "").strip()
    if not memo:
        raise HTTPException(status_code=400, detail="메모 내용을 입력해 주세요.")

    actor = user["initial"]
    ts = now_iso()
    new_status = status or mold.get("core_status") or "정상"

    supabase.table("mold_memos").insert(
        {"mold_id": mold_id, "memo": memo, "core_status": new_status, "actor_initial": actor, "created_at": ts}
    ).execute()
    _touch_molds([mold_id], "memo", actor, ts, {"core_status": new_status, "status_memo": memo})
    return {"message": f"메모 저장 완료 ({actor})", "updated_by": actor, "updated_at": ts}


def _memo_for_edit(memo_id: int, user: Dict[str, Any]) -> Dict[str, Any]:
    rows = supabase.table("mold_memos").select("id, mold_id, actor_initial, memo, core_status").eq("id", memo_id).execute().data or []
    if not rows:
        raise HTTPException(status_code=404, detail="메모를 찾을 수 없습니다.")
    row = rows[0]
    _get_mold_or_404(row["mold_id"], user, "id, current_warehouse")
    if user.get("role") != "master" and (row.get("actor_initial") or "") != (user.get("initial") or ""):
        raise HTTPException(status_code=403, detail="작성자 본인 또는 마스터만 수정/삭제할 수 있습니다.")
    return row


def _sync_status_memo(mold_id: int, actor: str = "") -> None:
    """금형 목록에 표시되는 최신 메모(status_memo)를 남아 있는 메모 기준으로 맞춤"""
    last = (
        supabase.table("mold_memos").select("memo").eq("mold_id", mold_id).neq("memo", "")
        .order("created_at", desc=True).limit(1).execute().data or []
    )
    _touch_molds([mold_id], "memo", actor or "", now_iso(), {"status_memo": last[0]["memo"] if last else ""})


@app.put("/api/memos/{memo_id}")
def edit_memo(memo_id: int, payload: MemoUpdateRequest, user: Dict[str, Any] = Depends(get_current_user)):
    row = _memo_for_edit(memo_id, user)
    memo = payload.memo.strip()
    if not memo:
        raise HTTPException(status_code=400, detail="메모 내용을 입력해 주세요.")
    upd: Dict[str, Any] = {"memo": memo}
    if payload.core_status is not None and payload.core_status.strip():
        upd["core_status"] = payload.core_status.strip()
    old_memo, old_status = row.get("memo") or "", row.get("core_status") or ""
    changed = memo != old_memo or ("core_status" in upd and upd["core_status"] != old_status)
    if changed and _v5("memo"):       # 이전 내용 / 수정자 / 일시 기록
        upd.update({"prev_memo": old_memo, "prev_status": old_status, "edited_by": user.get("initial") or "", "edited_at": now_iso()})
    supabase.table("mold_memos").update(upd).eq("id", memo_id).execute()
    _sync_status_memo(row["mold_id"], user.get("initial") or "")
    return {"message": "메모를 수정했습니다." if changed else "변경된 내용이 없습니다."}


@app.delete("/api/memos/{memo_id}")
def delete_memo(memo_id: int, user: Dict[str, Any] = Depends(get_current_user)):
    row = _memo_for_edit(memo_id, user)
    supabase.table("mold_memos").delete().eq("id", memo_id).execute()
    _sync_status_memo(row["mold_id"], user.get("initial") or "")
    return {"message": "메모를 삭제했습니다."}


# ------------------ 사진 업로드(리사이징+썸네일) ------------------

def compress_photo(raw_bytes: bytes, max_side: int = 1280, quality: int = 72) -> bytes:
    img = Image.open(io.BytesIO(raw_bytes))
    img = ImageOps.exif_transpose(img)
    if img.mode not in ("RGB", "L"):
        img = img.convert("RGB")
    w, h = img.size
    if max(w, h) > max_side:
        if w >= h:
            new_w = max_side
            new_h = max(1, int(h * (max_side / w)))
        else:
            new_h = max_side
            new_w = max(1, int(w * (max_side / h)))
        img = img.resize((new_w, new_h), Image.Resampling.LANCZOS)

    out = io.BytesIO()
    img.save(out, format="JPEG", quality=quality, optimize=True)
    return out.getvalue()


def _parse_taken_at(text: Optional[str]) -> Optional[datetime]:
    if not text:
        return None
    try:
        dt = datetime.fromisoformat(text.strip().replace("Z", "+00:00"))
    except ValueError:
        return None
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    now = datetime.now(timezone.utc)
    if dt.year < 2000 or dt > now + timedelta(days=1):
        return None
    return dt


@app.post("/api/molds/{mold_id}/photos")
async def upload_mold_photo(
    mold_id: int,
    file: UploadFile = File(...),
    taken_at: Optional[str] = Form(default=None),
    user: Dict[str, Any] = Depends(get_current_user),
):
    _get_mold_or_404(mold_id, user, "id, current_warehouse")

    raw = await file.read()
    if not raw:
        raise HTTPException(status_code=400, detail="빈 이미지 파일입니다.")
    try:
        full = compress_photo(raw, max_side=1280, quality=72)
        thumb = compress_photo(full, max_side=360, quality=62)
    except Exception:
        raise HTTPException(status_code=400, detail="지원되지 않는 이미지 형식입니다.")

    actor = user["initial"]
    now = datetime.now(timezone.utc)
    taken = _parse_taken_at(taken_at) or now
    base = f"mold_{mold_id}/{now.strftime('%Y%m%d_%H%M%S')}_{secrets.token_hex(3)}"
    storage_path, thumb_path = f"{base}.jpg", f"{base}_t.jpg"

    try:
        bucket = supabase.storage.from_(STORAGE_BUCKET)
        bucket.upload(path=storage_path, file=full, file_options={"content-type": "image/jpeg", "upsert": "false"})
        bucket.upload(path=thumb_path, file=thumb, file_options={"content-type": "image/jpeg", "upsert": "false"})
        public_url = bucket.get_public_url(storage_path)
        thumb_url = bucket.get_public_url(thumb_path)
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"사진 저장 실패: {e} (Supabase Storage에 '{STORAGE_BUCKET}' 버킷이 Public으로 만들어져 있는지 확인하세요)",
        )

    size_kb = max(1, len(full) // 1024)
    inserted = (
        supabase.table("mold_photos")
        .insert(
            {
                "mold_id": mold_id,
                "storage_path": storage_path,
                "public_url": public_url,
                "thumb_path": thumb_path,
                "thumb_url": thumb_url,
                "file_size_kb": size_kb,
                "uploaded_by": actor,
                "taken_at": taken.isoformat(),
                "uploaded_at": now.isoformat(),
            }
        )
        .execute()
        .data
    )
    try:
        _touch_molds([mold_id], "photo", actor, now.isoformat())
    except Exception:
        pass
    return {"message": f"사진 업로드 완료 ({size_kb}KB, {actor})", "photo": inserted[0]}


# ------------------ 무료 플랜 유지용 경량 헬스체크 ------------------

@app.get("/api/health")
def health_ping():
    """Supabase 무료 플랜 7일 미사용 일시정지 방지: 3일마다 호출되어 DB에 실제 읽기/쓰기를 남김"""
    ts = now_iso()
    try:
        supabase.table("health_ping").upsert({"id": 1, "last_ping": ts}).execute()
        return {"status": "ok", "last_ping": ts}
    except Exception:
        supabase.table("molds").select("id").limit(1).execute()     # health_ping 테이블이 없어도 DB 조회는 수행
        return {"status": "ok(read)", "last_ping": ts}