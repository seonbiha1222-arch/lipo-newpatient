"""로그인 · 회원가입 · 관리자 승인.

- 아이디는 회원가입 때 '이름-지점명' (예: 홍길동-교대점) 으로 자동으로 만들어진다.
- 가입하면 '승인 대기' 상태가 되고, 관리자가 '회원 관리' 탭에서 승인해야 볼 수 있다.
- 관리자 계정은 Streamlit secrets 의 [admin] 에 적는다 (DB에 저장하지 않음).
- 회원 정보는 Supabase 의 app_users 표에 저장한다. secrets 에 [supabase] 가 없으면
  내 컴퓨터에서 시험해 볼 수 있게 users.json 파일에 저장한다
  (Streamlit Cloud 에서는 앱이 다시 시작될 때 파일이 지워지므로 반드시 Supabase 를 쓸 것).
"""
from __future__ import annotations

import hashlib
import config as _CFG
import hmac
import json
import os
import re
import secrets as pysecrets
import time
from datetime import datetime, timezone
from pathlib import Path

import requests
import streamlit as st

ALL_SCOPE = "all"
HQ = "본사"


# ── 비밀번호 ─────────────────────────────────────────────────────────
def hash_pw(pw: str, iters: int = 200_000) -> str:
    salt = pysecrets.token_bytes(16)
    h = hashlib.pbkdf2_hmac("sha256", pw.encode(), salt, iters)
    return f"pbkdf2${iters}${salt.hex()}${h.hex()}"


def check_pw(pw: str, stored: str) -> bool:
    try:
        _, iters, salt, h = stored.split("$")
        calc = hashlib.pbkdf2_hmac("sha256", pw.encode(), bytes.fromhex(salt), int(iters))
        return hmac.compare_digest(calc.hex(), h)
    except Exception:
        return False


def now_iso() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


# ── 저장소 ───────────────────────────────────────────────────────────
class SupabaseStore:
    """Supabase REST(PostgREST)로 app_users 표를 읽고 쓴다. service_role 키는 서버에만 있다."""

    def __init__(self, url: str, key: str, table: str = "app_users"):
        self.base = url.rstrip("/") + f"/rest/v1/{table}"
        self.h = {"apikey": key, "Content-Type": "application/json"}
        if key.startswith("eyJ"):  # 예전 service_role 키(JWT)일 때만. 새 sb_secret_ 키는 apikey 헤더만 씀
            self.h["Authorization"] = f"Bearer {key}"

    def _req(self, method, params=None, body=None, prefer=None):
        h = dict(self.h)
        if prefer:
            h["Prefer"] = prefer
        r = requests.request(method, self.base, headers=h, params=params, json=body, timeout=10)
        if r.status_code >= 400:
            raise RuntimeError(f"회원 DB 오류 {r.status_code}: {r.text[:200]}")
        return r.json() if r.text else None

    def list(self):
        return self._req("GET", {"select": "*", "order": "created_at.desc"}) or []

    def get(self, uid):
        rows = self._req("GET", {"select": "*", "id": f"eq.{uid}"}) or []
        return rows[0] if rows else None

    def add(self, user):
        self._req("POST", body=user, prefer="return=minimal")

    def update(self, uid, fields):
        self._req("PATCH", {"id": f"eq.{uid}"}, fields, prefer="return=minimal")

    def delete(self, uid):
        self._req("DELETE", {"id": f"eq.{uid}"})


class LocalStore:
    """시험용: users.json 파일."""

    def __init__(self, path: Path):
        self.path = path

    def _load(self):
        return json.loads(self.path.read_text("utf-8")) if self.path.exists() else {}

    def _save(self, d):
        tmp = self.path.with_suffix(".tmp")
        tmp.write_text(json.dumps(d, ensure_ascii=False, indent=1), "utf-8")
        os.replace(tmp, self.path)

    def list(self):
        return sorted(self._load().values(), key=lambda u: u.get("created_at", ""), reverse=True)

    def get(self, uid):
        return self._load().get(uid)

    def add(self, user):
        d = self._load()
        if user["id"] in d:
            raise RuntimeError("이미 있는 아이디입니다.")
        d[user["id"]] = user
        self._save(d)

    def update(self, uid, fields):
        d = self._load()
        d[uid].update(fields)
        self._save(d)

    def delete(self, uid):
        d = self._load()
        d.pop(uid, None)
        self._save(d)


def _secrets(section):
    try:
        return dict(st.secrets[section])
    except Exception:
        return {}


@st.cache_resource
def _supabase(url: str, key: str):
    return SupabaseStore(url, key)


def get_store():
    """Secrets를 매번 다시 읽는다 (Secrets를 바꾸면 앱을 다시 시작하지 않아도 바로 반영)."""
    sb = _secrets("supabase")
    url, key = str(sb.get("url", "")).strip(), str(sb.get("key", "")).strip()
    if url and key:
        url = url.rstrip("/")
        if url.endswith("/rest/v1"):  # 주소 끝에 /rest/v1 을 붙여 넣어도 되게
            url = url[: -len("/rest/v1")]
        return _supabase(url, key), True
    return LocalStore(Path(__file__).parent / "users.json"), False


# ── 화면 ─────────────────────────────────────────────────────────────
def _make_id(name: str, branch: str) -> str:
    clean = re.sub(r"\s+", "", name)
    return f"{clean}-{branch}"


def _login_form(store):
    with st.form("login"):
        uid = st.text_input("아이디", placeholder="홍길동-교대점")
        pw = st.text_input("비밀번호", type="password")
        ok = st.form_submit_button("로그인", type="primary", use_container_width=True)
    if not ok:
        return
    uid = uid.strip()
    admin = _secrets("admin")
    if admin.get("id") and uid == admin["id"] and hmac.compare_digest(pw.encode(), str(admin.get("password", "")).encode()):
        st.session_state.user = {"id": uid, "name": "관리자", "branch": HQ, "role": "admin", "scope": ALL_SCOPE}
        st.rerun()
    try:
        u = store.get(uid)
    except Exception as e:
        st.error(str(e))
        return
    if not u or not check_pw(pw, u["pw_hash"]):
        time.sleep(1)  # 비밀번호 마구 넣어 보기 늦추기
        st.error("아이디나 비밀번호가 맞지 않습니다.")
        return
    if u["status"] == "pending":
        st.warning("가입 승인 대기 중입니다. 관리자가 승인하면 들어올 수 있어요.")
        return
    if u["status"] != "approved":
        st.error("사용이 중지된 계정입니다. 관리자에게 문의해 주세요.")
        return
    st.session_state.user = {k: u.get(k) for k in ("id", "name", "branch", "role", "scope")}
    st.rerun()


def _signup_form(store, branches):
    with st.form("signup", clear_on_submit=False):
        name = st.text_input("이름")
        branch = st.selectbox("소속 지점", [HQ] + branches, index=None, placeholder="지점을 고르세요")
        pw = st.text_input("비밀번호 (8자 이상)", type="password")
        pw2 = st.text_input("비밀번호 확인", type="password")
        ok = st.form_submit_button("가입 신청", use_container_width=True)
    if not ok:
        return
    name = name.strip()
    if not name or not branch:
        st.error("이름과 소속 지점을 입력해 주세요.")
        return
    if len(pw) < 8:
        st.error("비밀번호는 8자 이상이어야 합니다.")
        return
    if pw != pw2:
        st.error("비밀번호 확인이 다릅니다.")
        return
    uid = _make_id(name, branch)
    try:
        if store.get(uid):
            st.error(f"'{uid}' 아이디가 이미 있습니다. 같은 지점에 동명이인이면 이름 뒤에 숫자를 붙여 주세요 (예: 홍길동2).")
            return
        store.add({
            "id": uid, "name": name, "branch": branch, "pw_hash": hash_pw(pw),
            "status": "pending", "role": "user", "scope": ALL_SCOPE, "created_at": now_iso(),
        })
    except Exception as e:
        st.error(str(e))
        return
    st.success(f"가입 신청이 접수됐어요. 아이디는 **{uid}** 입니다. 관리자가 승인하면 로그인할 수 있어요.")


def gate(branches: list[str]) -> dict:
    """로그인한 사용자 정보를 돌려준다. 로그인 전이면 로그인 화면을 그리고 멈춘다."""
    if st.session_state.get("user"):
        return st.session_state.user
    store, persistent = get_store()
    _, mid, _ = st.columns([1, 1.2, 1])
    with mid:
        st.markdown(
            f'<p style="margin:40px 0 0;font-size:12px;font-weight:700;color:#2563A8;letter-spacing:1px">{_CFG.BRAND}</p>'
            f'<p style="margin:2px 0 20px;font-size:24px;font-weight:800">{_CFG.TITLE}</p>',
            unsafe_allow_html=True,
        )
        t1, t2 = st.tabs(["로그인", "회원가입"])
        with t1:
            _login_form(store)
        with t2:
            st.caption("아이디는 '이름-지점명'으로 자동으로 만들어집니다. 관리자 승인 후 로그인할 수 있어요.")
            _signup_form(store, branches)
        if not persistent:
            st.caption("시험 모드: 회원 정보가 이 서버의 파일에 저장됩니다. 실제 운영 전에는 Supabase를 연결하세요.")
    st.stop()


def logout_button():
    u = st.session_state.get("user") or {}
    scope = "전체 지점" if u.get("scope") == ALL_SCOPE else f"{u.get('scope')}만"
    st.caption(f"**{u.get('id')}** 님 · 보기 권한: {scope}")
    if st.button("로그아웃", use_container_width=True):
        st.session_state.pop("user", None)
        st.rerun()


def admin_panel(branches: list[str]):
    store, persistent = get_store()
    try:
        users = store.list()
    except Exception as e:
        st.error(str(e))
        return
    if not persistent:
        st.warning("지금은 시험 모드라 회원 정보가 서버 파일에 저장됩니다. 앱이 다시 시작되면 지워질 수 있어요.")

    scopes = [ALL_SCOPE] + branches
    scope_label = lambda s: "전체 지점" if s == ALL_SCOPE else f"{s}만"

    pending = [u for u in users if u["status"] == "pending"]
    st.markdown(f"#### 승인 대기 {len(pending)}명")
    if not pending:
        st.caption("기다리는 가입 신청이 없습니다.")
    for u in pending:
        with st.container(border=True):
            c1, c2, c3, c4 = st.columns([2.2, 2, 1, 1], vertical_alignment="center")
            c1.markdown(f"**{u['id']}**  \n<span style='font-size:12px;color:#475467'>신청 {str(u.get('created_at', ''))[:10]}</span>",
                        unsafe_allow_html=True)
            default = u["branch"] if u["branch"] in branches else ALL_SCOPE
            sc = c2.selectbox("보기 권한", scopes, index=scopes.index(default), format_func=scope_label,
                              key=f"sc_{u['id']}", label_visibility="collapsed")
            if c3.button("승인", key=f"ok_{u['id']}", type="primary", use_container_width=True):
                store.update(u["id"], {"status": "approved", "scope": sc, "approved_at": now_iso()})
                st.rerun()
            if c4.button("거절", key=f"no_{u['id']}", use_container_width=True):
                store.delete(u["id"])
                st.rerun()

    others = [u for u in users if u["status"] != "pending"]
    st.markdown(f"#### 회원 {len(others)}명")
    for u in others:
        with st.container(border=True):
            c1, c2, c3, c4 = st.columns([2.2, 2, 1, 1], vertical_alignment="center")
            state = "사용 중" if u["status"] == "approved" else "중지됨"
            c1.markdown(f"**{u['id']}**  \n<span style='font-size:12px;color:#475467'>{state}</span>",
                        unsafe_allow_html=True)
            cur = u.get("scope") if u.get("scope") in scopes else ALL_SCOPE
            sc = c2.selectbox("보기 권한", scopes, index=scopes.index(cur), format_func=scope_label,
                              key=f"sc2_{u['id']}", label_visibility="collapsed")
            if sc != cur:
                store.update(u["id"], {"scope": sc})
                st.rerun()
            if u["status"] == "approved":
                if c3.button("중지", key=f"off_{u['id']}", use_container_width=True):
                    store.update(u["id"], {"status": "disabled"})
                    st.rerun()
            elif c3.button("다시 사용", key=f"on_{u['id']}", use_container_width=True):
                store.update(u["id"], {"status": "approved"})
                st.rerun()
            if c4.button("삭제", key=f"del_{u['id']}", use_container_width=True):
                st.session_state[f"confirm_{u['id']}"] = True
            if st.session_state.get(f"confirm_{u['id']}"):
                st.warning(f"{u['id']} 계정을 지울까요? 되돌릴 수 없습니다.")
                y, n = st.columns(2)
                if y.button("지우기", key=f"y_{u['id']}", type="primary"):
                    store.delete(u["id"])
                    st.session_state.pop(f"confirm_{u['id']}", None)
                    st.rerun()
                if n.button("취소", key=f"n_{u['id']}"):
                    st.session_state.pop(f"confirm_{u['id']}", None)
                    st.rerun()
