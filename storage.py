"""관리자가 앱에서 올린 월별 엑셀을 Supabase Storage에 영구 저장한다.

- 저장 위치: Supabase Storage 의 'lams-data' 저장소(비공개). 없으면 처음 올릴 때 자동으로 만든다.
- 파일 이름: '2026/2026-12.xlsx' 처럼 연-월로 통일 (같은 달을 다시 올리면 덮어씀).
- 앱은 GitHub data 폴더 파일 + 여기 저장된 파일을 함께 읽고, 같은 달이면 여기 저장된 파일을 쓴다.
- secrets 에 [supabase] 가 없으면 동작하지 않는다 (enabled() 가 False).
"""
from __future__ import annotations

from urllib.parse import quote

import requests
import streamlit as st

import parser as P

import config as _CFG

BUCKET = _CFG.BUCKET
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _conf():
    try:
        sb = dict(st.secrets["supabase"])
    except Exception:
        return None
    url, key = str(sb.get("url", "")).strip().rstrip("/"), str(sb.get("key", "")).strip()
    if url.endswith("/rest/v1"):
        url = url[: -len("/rest/v1")]
    return (url, key) if url and key else None


def enabled() -> bool:
    return _conf() is not None


def _headers(extra=None):
    url, key = _conf()
    h = {"apikey": key}
    if key.startswith("eyJ"):  # 예전 service_role(JWT) 키일 때만
        h["Authorization"] = f"Bearer {key}"
    if extra:
        h.update(extra)
    return url, h


def _ensure_bucket():
    url, h = _headers({"Content-Type": "application/json"})
    r = requests.get(f"{url}/storage/v1/bucket/{BUCKET}", headers=h, timeout=10)
    if r.status_code == 200:
        return
    r = requests.post(f"{url}/storage/v1/bucket", headers=h, timeout=10,
                      json={"id": BUCKET, "name": BUCKET, "public": False})
    if r.status_code >= 400 and "already exists" not in r.text.lower():
        raise RuntimeError(f"저장소를 만들지 못했어요 ({r.status_code}): {r.text[:200]}")


def path_for(ym: int) -> str:
    return f"{ym // 100}/{ym // 100}-{ym % 100:02d}.xlsx"


def list_files() -> list[dict]:
    """[{path, ym, updated}] 연월순."""
    if not enabled():
        return []
    url, h = _headers({"Content-Type": "application/json"})
    out = []
    try:
        top = requests.post(f"{url}/storage/v1/object/list/{BUCKET}", headers=h, timeout=10,
                            json={"prefix": "", "limit": 1000}).json()
    except Exception:
        return []
    if not isinstance(top, list):
        return []  # 저장소가 아직 없음
    for folder in top:
        name = folder.get("name", "")
        if not name.isdigit():
            continue
        items = requests.post(f"{url}/storage/v1/object/list/{BUCKET}", headers=h, timeout=10,
                              json={"prefix": f"{name}/", "limit": 1000}).json()
        for it in items if isinstance(items, list) else []:
            fn = it.get("name", "")
            if not fn.endswith(".xlsx"):
                continue
            try:
                y, m = fn[:-5].split("-")
                ym = int(y) * 100 + int(m)
            except ValueError:
                continue
            out.append({"path": f"{name}/{fn}", "ym": ym,
                        "updated": (it.get("updated_at") or it.get("created_at") or "")[:16].replace("T", " ")})
    return sorted(out, key=lambda d: d["ym"])


def download(path: str) -> bytes:
    url, h = _headers()
    r = requests.get(f"{url}/storage/v1/object/{BUCKET}/{quote(path)}", headers=h, timeout=30)
    if r.status_code >= 400:
        raise RuntimeError(f"내려받기 실패 {path} ({r.status_code})")
    return r.content


def upload(name: str, data: bytes) -> int:
    """파일 이름에서 연·월을 찾아 저장하고, 그 연월(202612)을 돌려준다."""
    ym_t = P.year_month_from_name(name)
    if not ym_t:
        raise ValueError(f"'{name}' 파일 이름에서 연·월을 찾지 못했어요. 이름에 '2026년 12월'처럼 넣어 주세요.")
    y, m = ym_t
    ym = y * 100 + m
    # 엑셀이 제대로 읽히는지 먼저 확인
    import io
    rows, heads, _, _ = P.parse_workbook(io.BytesIO(data), y, m)
    if not heads:
        raise ValueError(f"'{name}'에서 지점 시트를 찾지 못했어요. 신환조사 양식이 맞는지 확인해 주세요.")
    _ensure_bucket()
    url, h = _headers({"Content-Type": XLSX, "x-upsert": "true"})
    r = requests.post(f"{url}/storage/v1/object/{BUCKET}/{quote(path_for(ym))}", headers=h, data=data, timeout=60)
    if r.status_code >= 400:
        raise RuntimeError(f"저장 실패 ({r.status_code}): {r.text[:200]}")
    return ym


def delete(path: str):
    url, h = _headers({"Content-Type": "application/json"})
    r = requests.delete(f"{url}/storage/v1/object/{BUCKET}", headers=h, json={"prefixes": [path]}, timeout=15)
    if r.status_code >= 400:
        raise RuntimeError(f"삭제 실패 ({r.status_code}): {r.text[:200]}")


# ── 검색키워드 정리 파일 (한 개만 보관, 새로 올리면 바뀜) ──────────────
KW_PATH = "keywords/keywords.xlsx"


def keyword_info() -> dict | None:
    """저장된 검색키워드 파일이 있으면 {path, updated}."""
    if not enabled():
        return None
    url, h = _headers({"Content-Type": "application/json"})
    try:
        items = requests.post(f"{url}/storage/v1/object/list/{BUCKET}", headers=h, timeout=10,
                              json={"prefix": "keywords/", "limit": 100}).json()
    except Exception:
        return None
    for it in items if isinstance(items, list) else []:
        if it.get("name") == KW_PATH.split("/")[-1]:
            return {"path": KW_PATH,
                    "updated": (it.get("updated_at") or it.get("created_at") or "")[:16].replace("T", " ")}
    return None


def upload_keywords(data: bytes):
    """검색키워드 정리 파일을 확인한 뒤 저장 (기존 파일은 덮어씀)."""
    import keywords as KW
    KW.load(data)  # 제대로 읽히는지 먼저 확인
    _ensure_bucket()
    url, h = _headers({"Content-Type": XLSX, "x-upsert": "true"})
    r = requests.post(f"{url}/storage/v1/object/{BUCKET}/{quote(KW_PATH)}", headers=h, data=data, timeout=60)
    if r.status_code >= 400:
        raise RuntimeError(f"저장 실패 ({r.status_code}): {r.text[:200]}")


# ── 검색키워드 월별 원본 ('설문 제출 통계') → 개인정보 없이 숫자·검색어만 저장 ──
KW_MONTH_DIR = "keywords/monthly"


def keyword_months() -> list[dict]:
    """[{path, ym, updated}] — 월마다 JSON 한 개 (그 달에 올린 지점들이 들어 있음)."""
    if not enabled():
        return []
    url, h = _headers({"Content-Type": "application/json"})
    try:
        items = requests.post(f"{url}/storage/v1/object/list/{BUCKET}", headers=h, timeout=10,
                              json={"prefix": KW_MONTH_DIR + "/", "limit": 1000}).json()
    except Exception:
        return []
    out = []
    for it in items if isinstance(items, list) else []:
        fn = it.get("name", "")
        if fn.endswith(".json") and fn[:-5].isdigit():
            out.append({"path": f"{KW_MONTH_DIR}/{fn}", "ym": int(fn[:-5]),
                        "updated": (it.get("updated_at") or it.get("created_at") or "")[:16].replace("T", " ")})
    return sorted(out, key=lambda d: d["ym"])


def load_keyword_month(path: str) -> list[dict]:
    import json
    return json.loads(download(path).decode("utf-8"))


def upload_keyword_raw(data: bytes) -> list[str]:
    """설문 제출 통계 엑셀을 읽어 지점·월별 숫자와 검색어만 저장. 같은 지점·월은 새 값으로 바뀜.
    돌려주는 값: ['2026.12 부천점', ...]"""
    import json
    import keywords as KW
    recs = KW.parse_raw(data)
    _ensure_bucket()
    done = []
    for ym in sorted({r["ym"] for r in recs}):
        path = f"{KW_MONTH_DIR}/{ym}.json"
        try:
            old = load_keyword_month(path)
        except Exception:
            old = []
        new = [r for r in recs if r["ym"] == ym]
        names = {r["branch"] for r in new}
        merged = [r for r in old if r["branch"] not in names] + new
        url, h = _headers({"Content-Type": "application/json", "x-upsert": "true"})
        r = requests.post(f"{url}/storage/v1/object/{BUCKET}/{path}", headers=h, timeout=30,
                          data=json.dumps(merged, ensure_ascii=False).encode("utf-8"))
        if r.status_code >= 400:
            raise RuntimeError(f"저장 실패 ({r.status_code}): {r.text[:200]}")
        done += [f"{ym // 100}.{ym % 100:02d} {b}" for b in sorted(names)]
    return done
