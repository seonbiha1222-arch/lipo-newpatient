"""신환 유입 대시보드 (Streamlit) — 람스·지방흡입 두 앱이 같은 파일을 씀. 앱마다 다른 것은 config.py에만

실행:  streamlit run app.py
데이터: data/<연도>/*.xlsx  (월별 신환조사 파일)
"""
from __future__ import annotations

from html import escape
from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

import auth
import config as CFG
import keywords as KW
import parser as P
import storage

DATA_DIR = Path(__file__).parent / "data"
KW_DIR = Path(__file__).parent / "keywords"
# keywords.py(분류 규칙)를 고치면 저장해 둔 결과를 버리고 다시 읽도록, 규칙 파일 내용으로 표시를 만듦
import hashlib as _hl
KW_RULES_SIG = _hl.md5((Path(__file__).parent / "keywords.py").read_bytes()).hexdigest()
# parser.py(카페 이름·지역 규칙)를 고치면 2024년부터 전부 다시 읽도록
PARSER_RULES_SIG = _hl.md5((Path(__file__).parent / "parser.py").read_bytes()).hexdigest()  # 검색키워드 정리 파일 (data 폴더와 따로)

APP_VERSION = "2026-12-23 · v64 (회색 상자 시안대로)"
BLUE, ORANGE, INK, MUTED, LINE = "#2563A8", "#C2561C", "#101828", "#475467", "#E4E7EC"
FONT = "'Noto Sans KR', 'Apple SD Gothic Neo', 'Malgun Gothic', system-ui, sans-serif"
ALL = "전체 지점"

st.set_page_config(page_title=CFG.PAGE_TITLE, layout="wide", initial_sidebar_state="expanded")

st.markdown(
    f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Noto+Sans+KR:wght@400;500;700;800&display=swap');
/* 글씨체: 아이콘 글꼴만 빼고 전부 Noto Sans KR */
html, body, .stApp, .stApp p, .stApp li, .stApp label, .stApp input, .stApp textarea, .stApp button,
.stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp div,
.stApp span:not([data-testid="stIconMaterial"]):not([class*="material"]) {{
  font-family: {FONT} !important;
}}
.stApp {{ color: {INK}; }}
/* 위쪽이 잘리지 않게 */
.block-container {{ padding-top: 4.2rem; padding-bottom: 4rem; max-width: 1280px; }}
[data-testid="stSidebar"] {{ background: #fff; border-right: 1px solid {LINE}; }}
[data-testid="stSidebar"] .block-container, [data-testid="stSidebarUserContent"] {{ padding-top: 1.5rem; }}
/* 카드 */
[data-testid="stVerticalBlockBorderWrapper"] {{ background: #fff; border-radius: 12px; border-color: {LINE} !important; }}
[data-testid="stVerticalBlock"] {{ gap: 1.1rem; }}
/* 강조색(설정 파일이 없어도 파랑으로) */
.stTabs [data-baseweb="tab-highlight"] {{ background-color: {INK} !important; }}
.stTabs [aria-selected="true"] p {{ color: {INK} !important; font-weight: 700; }}
.stTabs [data-baseweb="tab"] p {{ font-size: 15px; }}
button[kind="primary"], button[data-testid="stBaseButton-primary"] {{ background: {BLUE} !important; border-color: {BLUE} !important; color: #fff !important; }}
[data-testid="stPills"] button[aria-checked="true"], [data-testid="stPills"] button[kind*="Active"] {{
  background: {INK} !important; color: #fff !important; border-color: {INK} !important; }}
/* 숫자 카드 */
.kpi {{ display: flex; flex-direction: column; gap: 6px; padding: 2px 2px 4px; }}
.kpi-label {{ font-size: 14px; color: {MUTED}; line-height: 1.4; }}
.kpi-val {{ font-size: 32px; font-weight: 800; letter-spacing: -0.6px; line-height: 1.25;
           font-variant-numeric: tabular-nums; margin-top: 2px; }}
.kpi-val small {{ font-size: 17px; font-weight: 700; margin-left: 3px; letter-spacing: 0; }}
.kpi-sub {{ font-size: 13px; color: {MUTED}; line-height: 1.55; }}
.up {{ color: #067647; font-weight: 700; }} .down {{ color: #B42318; font-weight: 700; }}
.muted-val {{ color: #98A2B3; }}
/* 카드 제목 */
.card-h {{ font-size: 16px; font-weight: 700; line-height: 1.4; }}
.card-s {{ font-size: 13px; color: {MUTED}; line-height: 1.5; margin: 2px 0 14px; }}
/* 막대 목록 */
.bar-row {{ display: grid; grid-template-columns: 100px minmax(0,1fr) 104px; align-items: center;
           gap: 12px; padding: 6px 0; font-size: 14px; line-height: 1.4; }}
.bar-row .lab {{ white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}
.bar-track {{ height: 12px; background: #F2F4F7; border-radius: 6px; }}
.bar-fill {{ height: 12px; border-radius: 6px; }}
.bar-num {{ text-align: right; font-variant-numeric: tabular-nums; }}
.bar-num span {{ color: {MUTED}; font-size: 12px; margin-left: 2px; }}
.legend {{ display: flex; gap: 18px; font-size: 13px; color: {MUTED}; margin-bottom: 10px; }}
.legend i {{ display: inline-block; width: 10px; height: 10px; border-radius: 2px; margin-right: 6px; }}
.tag {{ display: inline-block; padding: 4px 11px; border-radius: 12px; font-size: 12px; font-weight: 700; }}
.stats {{ display: flex; flex-wrap: wrap; gap: 36px; align-items: flex-end; margin: 10px 0 6px; }}
.stat-l {{ font-size: 13px; color: {MUTED}; line-height: 1.4; }}
.stat-v {{ font-size: 26px; font-weight: 800; line-height: 1.3; margin-top: 4px; font-variant-numeric: tabular-nums; }}
.cmp {{ display: flex; justify-content: space-between; font-size: 14px; padding: 12px 0;
       border-bottom: 1px solid {LINE}; }}
.cmp span {{ color: {MUTED}; }}
.sb-brand {{ font-size: 12px; font-weight: 700; color: {BLUE}; letter-spacing: 1px; }}
.sb-title {{ font-size: 20px; font-weight: 800; margin: 2px 0 10px; }}
.cmp-k {{ display: flex; flex-direction: column; gap: 6px; }}
.cmp-row {{ display: flex; align-items: baseline; gap: 10px; flex-wrap: wrap; }}
.cmp-a {{ font-size: 18px; font-weight: 700; color: #667085; font-variant-numeric: tabular-nums; }}
.cmp-b {{ font-size: 30px; font-weight: 800; letter-spacing: -0.5px; font-variant-numeric: tabular-nums; }}
.badge {{ display: inline-block; padding: 3px 10px; border-radius: 10px; font-size: 12px; font-weight: 700; }}
.pick-l {{ font-size: 13px; color: {MUTED}; margin: 4px 0 -8px; }}
[data-testid="stPopoverBody"] {{ min-width: 260px; }}
/* 한 줄에 나란히 놓인 카드는 높이를 같게 */
[data-testid="stHorizontalBlock"]:has([class*="st-key-eq"]) {{ align-items: stretch !important; }}
[data-testid="stColumn"]:has(> div [class*="st-key-eq"]) [class*="st-key-eq"],
[data-testid="stColumn"]:has([class*="st-key-eq"]) > div {{ height: 100%; }}
/* 회색 상자 안 표: Streamlit 기본 표 칸선·흰 바탕 없애기 */
.dbox table {{ border: none !important; background: transparent !important; margin: 0 !important; }}
.dbox tr, .dbox td, .dbox th {{ border: none !important; background: transparent !important; }}
.dbox td {{ padding: 6px 4px !important; }}
.dbox td:first-child {{ padding-left: 0 !important; }}
/* 카드 안 탭 (부위 이름 · 지점 이름) */
[class*="st-key-kwtabs_"] div[role="radiogroup"] {{ gap: 2px 14px; border-bottom: 1px solid {LINE}; flex-wrap: wrap; margin-top: 8px; }}
[class*="st-key-kwtabs_"] label[data-baseweb="radio"] {{ margin: 0; padding: 7px 2px 6px; border-bottom: 2px solid transparent; cursor: pointer; }}
[class*="st-key-kwtabs_"] label[data-baseweb="radio"] > div:first-child {{ display: none; }}
[class*="st-key-kwtabs_"] label[data-baseweb="radio"] p {{ font-size: 13px; color: {MUTED}; }}
[class*="st-key-kwtabs_"] label[data-baseweb="radio"]:has(input:checked) {{ border-bottom-color: {INK}; }}
[class*="st-key-kwtabs_"] label[data-baseweb="radio"]:has(input:checked) p {{ color: {INK}; font-weight: 700; }}
[class*="st-key-kwtabs_"] {{ margin-bottom: -1rem; }}
/* 월별/연도별 버튼을 카드 오른쪽 끝에 붙이기 */
[class*="st-key-kwunit"] {{ align-items: flex-end !important; width: 100%; }}
[class*="st-key-kwunit"] [data-testid="stElementContainer"], [class*="st-key-kwunit"] .stElementContainer {{ display: flex; justify-content: flex-end; width: 100%; }}
[class*="st-key-kwunit"] [data-testid="stButtonGroup"] {{ display: flex; justify-content: flex-end; width: auto; margin-left: auto; }}
/* 위쪽 메뉴(현황·연도별 추이·기간 비교·검색키워드): 탭처럼 보이게 */
[class*="st-key-navbar"] div[role="radiogroup"] {{ gap: 28px; border-bottom: 1px solid {LINE}; width: 100%; flex-wrap: nowrap; }}
[class*="st-key-navbar"] label[data-baseweb="radio"] {{ margin: 0; padding: 10px 2px 9px; border-bottom: 2px solid transparent; cursor: pointer; }}
[class*="st-key-navbar"] label[data-baseweb="radio"] > div:first-child {{ display: none; }}
[class*="st-key-navbar"] label[data-baseweb="radio"] p {{ font-size: 15px; color: {MUTED}; }}
[class*="st-key-navbar"] label[data-baseweb="radio"]:has(input:checked) {{ border-bottom-color: {INK}; }}
[class*="st-key-navbar"] label[data-baseweb="radio"]:has(input:checked) p {{ color: {INK}; font-weight: 700; }}
/* 기간 버튼 글자가 칸이 좁아도 한 줄로 */
[data-testid="stPopover"] button {{ padding-left: 8px; padding-right: 8px; }}
[data-testid="stPopover"] button p {{ white-space: nowrap; font-size: 13px; font-weight: 600; }}
[data-testid="stPopover"] button div {{ overflow: hidden; text-overflow: ellipsis; }}
.sb-sec {{ font-size: 13px; font-weight: 700; color: {MUTED}; margin: 6px 0 -4px; }}
</style>
""",
    unsafe_allow_html=True,
)


# ── 데이터 ───────────────────────────────────────────────────────────
@st.cache_data(show_spinner="엑셀 파일을 읽는 중…")
def load_data(folder_sig: tuple, store_sig: tuple, uploads: tuple, rules_sig: str = ""):
    files = P.files_in_folder(DATA_DIR)                      # 1) GitHub data 폴더
    for path, _updated in store_sig:                        # 2) 앱에서 올려 저장한 파일 (같은 달이면 이게 우선)
        try:
            files.append((path.split("/")[-1], storage.download(path), None))
        except Exception as e:
            st.warning(f"저장된 파일을 읽지 못했어요: {path} ({e})")
    files += [(name, data, None) for name, data in uploads]  # 3) 저장 전 미리보기
    rec, heads, cafes, log = P.load(files)
    for df in (rec, heads, cafes):
        df["ym"] = df.year * 100 + df.month  # 202403 같은 연월 번호
    return rec, heads, cafes, log


@st.cache_data(ttl=60, show_spinner=False)
def stored_signature(nonce: int) -> tuple:
    """저장된 파일 목록 (1분마다, 또는 올리기·지우기 직후 새로 확인)."""
    try:
        return tuple((f["path"], f["updated"]) for f in storage.list_files())
    except Exception:
        return ()


def folder_signature() -> tuple:
    return tuple(sorted((str(p), p.stat().st_mtime) for p in DATA_DIR.rglob("*.xlsx")))


@st.cache_data(show_spinner="검색키워드 파일을 읽는 중…")
def load_keywords(kw_folder_sig: tuple, kw_store_sig: tuple, upload: bytes | None,
                  month_sig: tuple = (), raw_uploads: tuple = (), rules_sig: str = ""):
    """검색키워드 데이터.
    1) 정리 파일 하나 (우선순위: 지금 올린 파일 > 앱에 저장한 파일 > GitHub keywords 폴더)
    2) 그 위에 월별 원본(설문 제출 통계)에서 나온 지점·월을 덮어씀 (앱에 저장한 것 + 지금 올린 것)"""
    # 후보: 앱에 저장한 정리 파일 + GitHub keywords 폴더의 모든 엑셀 → 지점·달이 가장 많은 파일을 씀
    cands = []
    if upload:
        cands.append(("방금 올린 파일", upload))
    else:
        if kw_store_sig:
            try:
                cands.append((f"앱에 저장한 정리 파일 ({kw_store_sig[1]} UTC)", storage.download(kw_store_sig[0])))
            except Exception:
                pass
        for path, _mt in kw_folder_sig:
            cands.append((Path(path).name, Path(path).read_bytes()))
    best = None
    for name, raw_ in cands:
        try:
            M_, K_, al_ = KW.load(raw_)
        except Exception:
            continue
        if best is None or len(M_) > len(best[1]):
            best = (name, M_, K_, al_)
    if best is None:
        # 정리 파일이 없어도, 설문 제출 통계(월별 원본)만으로 시작할 수 있게
        if not (month_sig or raw_uploads):
            return None, None, ""
        best = ("설문 제출 통계로 올린 파일",
                pd.DataFrame(columns=["ym", "branch", "survey", "inflow", "written"]),
                pd.DataFrame(columns=["ym", "branch", "kw", "cat"]), {})
    src, M, K, alias = best
    recs = []
    for path, _u in month_sig:
        try:
            recs += storage.load_keyword_month(path)
        except Exception:
            pass
    for raw in raw_uploads:
        recs += KW.parse_raw(raw)
    M, K = KW.apply_raw(M, K, alias, recs, split=getattr(CFG, "KW_BY_PERSON", False))
    if M.empty:
        return None, None, ""
    M = M.astype({"ym": int, "survey": int, "inflow": int, "written": int})
    K = K.astype({"ym": int})
    return M, K, src


@st.cache_data(ttl=60, show_spinner=False)
def kw_month_signature(nonce: int) -> tuple:
    try:
        return tuple((f["path"], f["updated"]) for f in storage.keyword_months())
    except Exception:
        return ()


@st.cache_data(ttl=60, show_spinner=False)
def kw_stored_signature(nonce: int) -> tuple:
    try:
        info = storage.keyword_info()
    except Exception:
        info = None
    return (info["path"], info["updated"]) if info else ()


def kw_folder_signature() -> tuple:
    if not KW_DIR.exists():
        return ()
    return tuple(sorted((str(p), p.stat().st_mtime) for p in KW_DIR.glob("*.xlsx") if not p.name.startswith("~$")))


@st.cache_data(show_spinner=False)
def file_kind(name: str, data: bytes) -> str:
    """'kw' 검색키워드 정리 파일 / 'kw_raw' 설문 제출 통계(월별 원본) / 'survey' 월별 신환조사"""
    if KW.is_keyword_file(data):
        return "kw"
    if KW.is_raw_file(data):
        return "kw_raw"
    return "survey"


def cap(text: str):
    """st.caption은 '~'가 두 번 나오면 그 사이를 취소선으로 바꿔서, '~'를 글자 그대로 보이게 한다."""
    st.caption(str(text).replace("~", "\\~"))


def ym_label(ym: int) -> str:
    return f"{ym // 100}.{ym % 100:02d}"


# ── 화면 조각 ────────────────────────────────────────────────────────
def fmt(n) -> str:
    return f"{int(round(n)):,}"


def pct(a, b) -> float:
    return a / b * 100 if b else 0.0


def delta_line(cur, prev) -> str:
    if not prev:
        return ""
    d = pct(cur - prev, prev)
    cls, arrow = ("up", "▲") if d >= 0 else ("down", "▼")
    return f'전년 동기 대비 <span class="{cls}">{arrow} {abs(d):.1f}%</span>'


def kpi(label, value, unit="", subs=(), accent=INK):
    lines = "".join(f'<div class="kpi-sub" style="white-space:nowrap;overflow:hidden;text-overflow:ellipsis">{s}</div>'
                    for s in subs if s)
    st.markdown(
        f'<div class="kpi"><div class="kpi-label">{label}</div>'
        f'<div class="kpi-val" style="color:{accent}">{value}<small>{unit}</small></div>{lines}</div>',
        unsafe_allow_html=True,
    )


def card_head(title, sub=""):
    """sub=None이면 설명 줄 없이 제목만"""
    st.markdown(
        f'<div class="card-h">{title}</div>' + ("" if sub is None else f'<div class="card-s">{sub or "&nbsp;"}</div>'),
        unsafe_allow_html=True,
    )


def bars(series: pd.Series, total=None, color=BLUE, top=10, color_fn=None):
    s = series[series > 0].sort_values(ascending=False).head(top)
    if s.empty:
        cap("데이터 없음")
        return
    tot = total or series.sum()
    mx = s.max()
    rows = []
    for lab, v in s.items():
        c = color_fn(lab) if color_fn else color
        rows.append(
            f'<div class="bar-row"><span class="lab" title="{escape(str(lab))}">{escape(str(lab))}</span>'
            f'<div class="bar-track"><div class="bar-fill" style="width:{v / mx * 100:.1f}%;background:{c}"></div></div>'
            f'<span class="bar-num">{fmt(v)}<span>{pct(v, tot):.1f}%</span></span></div>'
        )
    st.markdown("".join(rows), unsafe_allow_html=True)


def legend():
    st.markdown(
        f'<div class="legend"><span><i style="background:{ORANGE}"></i>바이럴</span>'
        f'<span><i style="background:{BLUE}"></i>비바이럴(지인·광고 등)</span></div>',
        unsafe_allow_html=True,
    )


def channel_color(label):
    return ORANGE if label in P.VIRAL else BLUE


def _rgba(hex_color: str, alpha: float) -> str:
    h = hex_color.lstrip("#")
    return f"rgba({int(h[0:2], 16)},{int(h[2:4], 16)},{int(h[4:6], 16)},{alpha})"


def month_chart(values: pd.Series, yms: list[int], color=BLUE, height=240):
    """월별 꺾은선. values: 연월(ym) → 숫자. 한 해 안이면 '3월', 해를 넘기면 '24.03'.
    15개월 이하면 점마다 숫자를 쓰고, 더 길면 마우스를 올렸을 때만 보여 준다."""
    v = values.reindex(yms, fill_value=0)
    one_year = len({y // 100 for y in yms}) == 1
    labels = [f"{y % 100}월" if one_year else f"{y // 100 % 100}.{y % 100:02d}" for y in yms]
    show_text = len(yms) <= 15
    fig = go.Figure(
        go.Scatter(
            x=labels, y=v.values, mode="lines+markers+text" if show_text else "lines+markers",
            line=dict(color=color, width=3, shape="linear"),
            marker=dict(size=8 if show_text else 5, color=color, line=dict(color="#fff", width=1.5)),
            fill="tozeroy", fillcolor=_rgba(color, 0.08),
            text=[fmt(x) for x in v.values] if show_text else None, textposition="top center",
            textfont=dict(size=12, color=INK), cliponaxis=False,
            hovertemplate="%{x}  %{y:,}<extra></extra>",
        )
    )
    fig.update_layout(
        height=height, margin=dict(l=0, r=0, t=24, b=0), plot_bgcolor="#fff", paper_bgcolor="#fff",
        font=dict(family="Noto Sans KR, sans-serif", size=12, color=INK), showlegend=False,
        yaxis=dict(visible=not show_text, range=[0, max(v.max(), 1) * 1.22], gridcolor="#F2F4F7", fixedrange=True),
        xaxis=dict(showgrid=False, fixedrange=True, type="category", range=[-0.5, len(yms) - 0.5]),
        hovermode="x",
    )
    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})


def lines_chart(yms: list[int], series: list, height=250, percent=False, label_all=None):
    """여러 선을 한 그래프에. series: [(이름, ym→값 Series, 색, 점선여부)]"""
    one_year = len({y // 100 for y in yms}) == 1
    labels = [f"{y % 100}월" if one_year else f"{y // 100 % 100}.{y % 100:02d}" for y in yms]
    show_text = len(yms) <= 15
    fig = go.Figure()
    top = 1
    for i, (name, ser, color, dashed) in enumerate(series):
        v = [float(ser.get(y, 0)) for y in yms]
        top = max(top, max(v) if v else 1)
        main = i == 0 if label_all is None else label_all
        fig.add_scatter(
            x=labels, y=v, name=name, mode="lines+markers+text" if (show_text and main) else "lines+markers",
            line=dict(color=color, width=3 if main else 2, dash="dot" if dashed else "solid"),
            marker=dict(size=7 if main else 5, color=color),
            text=[(f"{x:.1f}%" if percent else fmt(x)) for x in v] if (show_text and main) else None,
            textposition="top center", cliponaxis=False, textfont=dict(size=12, color=INK),
            hovertemplate=f"{name} %{{x}}  " + ("%{y:.1f}%" if percent else "%{y:,}") + "<extra></extra>",
        )
    fig.update_layout(
        height=height, margin=dict(l=0, r=0, t=30, b=0), plot_bgcolor="#fff", paper_bgcolor="#fff",
        font=dict(family="Noto Sans KR, sans-serif", size=12, color=INK),
        legend=dict(orientation="h", y=1.15, x=0), hovermode="x unified",
        yaxis=dict(gridcolor="#F2F4F7", range=[0, top * 1.25], fixedrange=True, ticksuffix="%" if percent else ""),
        xaxis=dict(showgrid=False, fixedrange=True, type="category", range=[-0.5, len(yms) - 0.5]),
    )
    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})


# ── 로그인 ───────────────────────────────────────────────────────────
STORE_NONCE = st.session_state.get("store_nonce", 0)
UP_KEY = f"uploads_{STORE_NONCE}"
uploaded = [] if storage.enabled() else (st.session_state.get(UP_KEY) or [])
kw_up = [u for u in uploaded if file_kind(u.name, u.getvalue()) == "kw"]
kw_raw_up = [u for u in uploaded if file_kind(u.name, u.getvalue()) == "kw_raw"]
uploaded = [u for u in uploaded if file_kind(u.name, u.getvalue()) == "survey"]
rec, heads, cafes, log = load_data(folder_signature(), stored_signature(STORE_NONCE),
                                   tuple((u.name, u.getvalue()) for u in uploaded), PARSER_RULES_SIG)
try:
    KM, KK, KW_SRC = load_keywords(kw_folder_signature(), kw_stored_signature(STORE_NONCE),
                                   kw_up[-1].getvalue() if kw_up else None,
                                   kw_month_signature(STORE_NONCE), tuple(u.getvalue() for u in kw_raw_up),
                                   KW_RULES_SIG)
    KW_ERR = ""
except Exception as e:
    KM, KK, KW_SRC, KW_ERR = None, None, "", str(e)
# 지점별 시트 형식(수술 검색키워드)은 설문 수가 없어서 → 그 달 신환 수를 분모로 씀
KW_BY_PERSON = KM is not None and (getattr(CFG, "KW_BY_PERSON", False) or int(KM.survey.sum()) == 0)
KW_DENOM, KW_DENOM_UNIT = ("신환", "명") if KW_BY_PERSON else ("설문", "건")
if KW_BY_PERSON:
    _pat = (heads.assign(ym=heads.year * 100 + heads.month).groupby(["ym", "branch"]).patients.sum()
            .rename("_p").reset_index())
    KM = KM.merge(_pat, on=["ym", "branch"], how="left")
    KM["survey"] = KM["_p"].fillna(0).astype(int)
    KM = KM.drop(columns="_p")
if heads.empty:
    st.error("data 폴더에 엑셀 파일이 없습니다.")
    st.stop()

user = auth.gate(sorted(heads.branch.unique().tolist()))
is_admin = user.get("role") == "admin"
my_scope = user.get("scope") or auth.ALL_SCOPE
full_access = my_scope == auth.ALL_SCOPE

# ── 기간 ─────────────────────────────────────────────────────────────
YMS = sorted(heads.ym.unique().tolist())
LATEST = YMS[-1]


def year_start(ym: int) -> int:
    yr = [y for y in YMS if y // 100 == ym // 100]
    return yr[0]


YEARS = sorted({y // 100 for y in YMS})
# 고를 수 있는 연월: 첫 해 1월 ~ 최근 달 (데이터가 없는 달도 고를 수는 있게, 최근 달이 맨 위)
ALL_YM = [y * 100 + m for y in YEARS for m in range(1, 13) if y * 100 + m <= LATEST][::-1]
ALL_CH = "전체 경로"


def _keep_order(key: str, changed: str):
    """시작·끝 중 하나를 바꾸면, 순서가 뒤집힐 때 반대쪽 칸을 같은 달로 맞춘다."""
    ss = st.session_state
    if ss[key + "_e"] >= ss[key + "_s"]:
        return
    if changed == "s":
        ss[key + "_e"] = ss[key + "_s"]
    else:
        ss[key + "_s"] = ss[key + "_e"]


def range_picker(key: str, d_start: int, d_end: int):
    """한 줄로 [2026.01 ▾] ~ [2026.11 ▾].
    (데이터가 있는 연월 목록, 고른 기간 이름, 안내 문구)를 돌려준다."""
    for side, d in (("_s", d_start), ("_e", d_end)):
        if st.session_state.get(key + side) not in ALL_YM:
            st.session_state[key + side] = d
    c1, c2, c3 = st.columns([1, 0.16, 1], vertical_alignment="center")
    s_raw = c1.selectbox("시작", ALL_YM, key=key + "_s", format_func=ym_label, label_visibility="collapsed",
                         on_change=_keep_order, args=(key, "s"))
    c2.markdown('<div style="text-align:center;color:#475467;font-weight:700">~</div>', unsafe_allow_html=True)
    e_raw = c3.selectbox("끝", ALL_YM, key=key + "_e", format_func=ym_label, label_visibility="collapsed",
                         on_change=_keep_order, args=(key, "e"))
    if e_raw < s_raw:
        s_raw, e_raw = e_raw, s_raw
    label = ym_label(s_raw) if s_raw == e_raw else f"{ym_label(s_raw)} ~ {ym_label(e_raw)}"
    sel = [y for y in YMS if s_raw <= y <= e_raw]
    if not sel:  # 고른 기간에 데이터가 하나도 없으면 가장 가까운 달
        near = min(YMS, key=lambda y: abs((y // 100 * 12 + y % 100) - (s_raw // 100 * 12 + s_raw % 100)))
        return [near], label, f"고른 기간에는 데이터가 없어서 가장 가까운 {ym_label(near)}을 보여 줘요."
    n_pick = (e_raw // 100 - s_raw // 100) * 12 + (e_raw % 100 - s_raw % 100) + 1
    note = ""
    if len(sel) < n_pick:
        real = ym_label(sel[0]) if len(sel) == 1 else f"{ym_label(sel[0])} ~ {ym_label(sel[-1])}"
        note = f"이 중 데이터가 있는 달은 {real} ({len(sel)}개월)이에요."
    return sel, label, note


# ── 사이드바 ─────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown(f'<div class="sb-brand">{CFG.BRAND}</div><div class="sb-title">{CFG.TITLE}</div>',
                unsafe_allow_html=True)

    st.markdown('<div class="sb-sec">기간</div>', unsafe_allow_html=True)
    SEL, PICK_LABEL, PICK_NOTE = range_picker("main", year_start(LATEST) // 100 * 100 + 1, LATEST)  # 처음엔 올해 1월 ~ 최근 달
    if PICK_NOTE:
        cap(PICK_NOTE)
    start, end = SEL[0], SEL[-1]
    PREV = [y - 100 for y in SEL]
    has_prev = all(p in YMS for p in PREV)  # 전년 같은 달이 다 있을 때만 비교

    H, R, C = heads[heads.ym.isin(SEL)], rec[rec.ym.isin(SEL)], cafes[cafes.ym.isin(SEL)]
    if has_prev:
        Hp, Rp, Cp = heads[heads.ym.isin(PREV)], rec[rec.ym.isin(PREV)], cafes[cafes.ym.isin(PREV)]
    else:
        Hp = Rp = Cp = None

    branch_order = H.groupby("branch").patients.sum().sort_values(ascending=False).index.tolist()
    st.markdown('<div class="sb-sec" style="margin-top:14px">지점</div>', unsafe_allow_html=True)
    if full_access:
        branch = st.selectbox("지점", [ALL] + branch_order, key="branch",
                              label_visibility="collapsed")
    else:
        branch = my_scope
        st.markdown(f"**{branch}**")

    ch_rank = rec[rec.kind == P.KIND_CHANNEL].groupby("label").n.sum().sort_values(ascending=False)
    st.markdown('<div class="sb-sec" style="margin-top:14px">유입경로</div>', unsafe_allow_html=True)
    CH = st.selectbox("유입경로", [ALL_CH] + ch_rank[ch_rank > 0].index.tolist(), key="channel",
                      label_visibility="collapsed",
                      format_func=lambda c: f"{c} (바이럴)" if c in P.VIRAL else c)

    st.divider()
    auth.logout_button()

    if is_admin:
        try:
            n_pending = sum(1 for u in auth.get_store()[0].list() if u["status"] == "pending")
        except Exception:
            n_pending = 0
        if st.session_state.get("view") == "admin":
            if st.button("← 대시보드로 돌아가기", use_container_width=True):
                st.session_state.view = "dash"
                st.rerun()
        elif st.button(f"관리 (회원·데이터) · 승인 대기 {n_pending}명" if n_pending else "관리 (회원·데이터)",
                       use_container_width=True, type="primary" if n_pending else "secondary"):
            st.session_state.view = "admin"
            st.rerun()
        st.divider()
        files_up = st.file_uploader(
            "월별 신환조사 · 검색키워드 .xlsx 올리기" if CFG.SHOW_KEYWORDS else "월별 신환조사 .xlsx 올리기", type="xlsx", accept_multiple_files=True, key=UP_KEY,
            help="신환조사: 파일 이름에 '2026년 12월'처럼 연·월이 있어야 합니다. 같은 달 파일이 이미 있으면 새 파일로 바뀝니다.\n\n"
                 "검색키워드: 지점별 '설문 제출 통계' 엑셀을 그대로 올리면 그 지점·월이 추가(또는 새 값으로 교체)됩니다. "
                 "이름·주소 같은 개인정보는 저장하지 않고 숫자와 검색어만 저장합니다.",
        )
        if storage.enabled():
            if files_up and st.button(f"앱에 저장하기 ({len(files_up)}개)", type="primary", use_container_width=True):
                ok, bad = [], []
                with st.spinner("저장하는 중…"):
                    for f in files_up:
                        try:
                            kind = file_kind(f.name, f.getvalue())
                            if kind == "kw":
                                storage.upload_keywords(f.getvalue())
                                ok.append("검색키워드 정리 파일")
                                continue
                            if kind == "kw_raw":
                                ok += [f"검색키워드 {x}" for x in storage.upload_keyword_raw(f.getvalue())]
                                continue
                            ok.append(ym_label(storage.upload(f.name, f.getvalue())))
                        except Exception as e:
                            bad.append(f"{f.name}: {e}")
                st.session_state.store_nonce = STORE_NONCE + 1  # 목록 새로 읽기 + 업로드 칸 비우기
                st.session_state.store_msg = (ok, bad)
                st.rerun()
            msg = st.session_state.pop("store_msg", None)
            if msg:
                if msg[0]:
                    st.success("저장했어요: " + ", ".join(msg[0]) + " · 모든 사람 화면에 반영돼요.")
                for b in msg[1]:
                    st.error(b)
        else:
            cap("올린 파일은 지금 화면에서만 쓰입니다. 계속 남기려면 Supabase를 연결하거나 GitHub의 data/연도 폴더에 넣어 주세요.")
    loaded = heads.groupby("year").month.nunique()
    cap("데이터: " + " · ".join(f"{y}년 {n}개월" for y, n in loaded.items()))
    st.caption(f"버전: {APP_VERSION}")


# ── 공통 집계 ────────────────────────────────────────────────────────
def summarize(R_, H_, C_):
    ch = R_[R_.kind == P.KIND_CHANNEL]
    channel = ch.groupby("label").n.sum()
    return dict(
        patients=int(H_.patients.sum()),
        channel=channel,
        ch_total=int(channel.sum()),
        viral=int(ch[ch.viral].n.sum()),
        viral_detail=ch[ch.viral].groupby("label").n.sum(),
        region=R_[R_.kind == P.KIND_REGION].groupby("label").n.sum(),
        sido=R_[R_.kind == P.KIND_REGION].groupby("sido").n.sum(),
        monthly=H_.groupby("ym").patients.sum(),
        ch_month=ch.groupby(["label", "ym"]).n.sum(),
        cafe=C_.groupby("cafe").n.sum().sort_values(ascending=False),
        cafe_cnt=int(channel.get("카페", 0)),
    )


def channel_options(S):
    return S["channel"][S["channel"] > 0].sort_values(ascending=False).index.tolist()


def channel_kpi(S, Sp):
    """왼쪽 '유입경로'에서 고른 채널의 건수 + 전년 동기 대비."""
    if CH == ALL_CH:
        top_ = S["channel"][S["channel"] > 0].sort_values(ascending=False)
        if top_.empty:
            kpi("가장 많은 유입경로", "-", "", [])
        else:
            c0, n0 = top_.index[0], int(top_.iloc[0])
            pv0 = int(Sp["channel"].get(c0, 0)) if Sp is not None else 0
            kpi("가장 많은 유입경로", escape(c0), "", [f"{fmt(n0)}건 · 전체 응답의 {pct(n0, S['ch_total']):.1f}%",
                                                 delta_line(n0, pv0) if pv0 else ""], BLUE)
        return
    n = int(S["channel"].get(CH, 0))
    subs = [f"전체 응답의 {pct(n, S['ch_total']):.1f}%"]
    if Sp is not None:
        subs.append(delta_line(n, int(Sp["channel"].get(CH, 0))) or "전년 동기 0건")
    else:
        subs.append("전년 같은 달 데이터 없음")
    kpi(f"{escape(CH)} 유입", fmt(n), "건", subs, ORANGE if CH in P.VIRAL else INK)


LINE_PALETTE = ["#2563A8", "#C2561C", "#067647", "#7A5AF8", "#D92D20", "#0E9384", "#DD2590", "#667085"]


def _span(yms: list[int]) -> str:
    """[202601..202611] → '2026.01~11', 해를 넘기면 '2025.03~2026.02'."""
    if not yms:
        return "-"
    a_, b_ = yms[0], yms[-1]
    if a_ == b_:
        return ym_label(a_)
    if a_ // 100 == b_ // 100:
        return f"{ym_label(a_)}~{b_ % 100:02d}"
    return f"{ym_label(a_)}~{ym_label(b_)}"


def channel_yoy_table(S, Sp):
    """경로별 이번 기간 / 전년 동기 건수와 증감, 비중. 머리글에 실제 기간을 적는다."""
    cur_lab, prev_lab = _span(SEL), (_span(PREV) if Sp is not None else None)
    cur = S["channel"][S["channel"] > 0].sort_values(ascending=False)
    mx = max(pct(cur.max(), S["ch_total"]), 1) if not cur.empty else 1
    head = (f'<th style="text-align:left">유입경로</th><th>{cur_lab}<div class="kpi-sub">건수</div></th>'
            + (f'<th>{prev_lab}<div class="kpi-sub">전년 동기 건수</div></th><th>증감</th>' if prev_lab else "")
            + f'<th style="text-align:left;width:26%">비중 ({cur_lab})</th>'
            + (f'<th>비중 ({prev_lab})</th>' if prev_lab else ""))
    body = ""
    for c, n in cur.items():
        viral = c in P.VIRAL
        col = ORANGE if viral else BLUE
        sh = pct(n, S["ch_total"])
        tag = '<span class="kpi-sub" style="margin-left:6px">바이럴</span>' if viral else ""
        row = f'<th style="text-align:left">{escape(c)}{tag}</th><td><b>{fmt(n)}</b></td>'
        if prev_lab:
            pv = int(Sp["channel"].get(c, 0))
            row += f'<td>{fmt(pv)}</td><td>{_chip(pct(n - pv, pv) if pv else None)}</td>'
        row += (f'<td style="text-align:left"><div style="display:flex;align-items:center;gap:8px">'
                f'<div style="flex:1;height:10px;background:#F2F4F7;border-radius:5px">'
                f'<div style="width:{sh / mx * 100:.1f}%;height:10px;background:{col};border-radius:5px"></div></div>'
                f'<span style="width:48px;text-align:right">{sh:.1f}%</span></div></td>')
        if prev_lab:
            psh = pct(int(Sp["channel"].get(c, 0)), Sp["ch_total"])
            row += f'<td style="color:{MUTED}">{psh:.1f}%</td>'
        body += f"<tr>{row}</tr>"
    st.markdown(
        f"""<style>
.ct {{ width:100%; border-collapse:separate; border-spacing:0; font-size:14px; }}
.ct th, .ct td {{ padding:9px 12px; border-bottom:1px solid {LINE}; text-align:right; font-variant-numeric:tabular-nums; }}
.ct thead th {{ background:#F9FAFB; color:{INK}; font-weight:700; font-size:13px; vertical-align:bottom; }}
.ct tbody th {{ font-weight:600; }}
.ct tbody tr:hover td, .ct tbody tr:hover th {{ background:#F9FAFB; }}
</style><div style="overflow-x:auto;max-height:520px;overflow-y:auto"><table class="ct"><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table></div>""",
        unsafe_allow_html=True)


def channel_lines(S, Sp=None):
    """경로 여러 개를 골라 월별 꺾은선으로 비교 (건수 / 비중 %). 전년 같은 달은 같은 색 점선."""
    opts = S["channel"][S["channel"] > 0].sort_values(ascending=False).index.tolist()
    if not opts:
        return
    key = "cmp_channels"
    cur = [c for c in (st.session_state.get(key) or []) if c in opts]
    if not cur and not st.session_state.get(key + "_touched"):
        cur = opts[:3]  # 처음엔 상위 3개
    st.session_state[key] = cur
    c1, c2 = st.columns([3, 1], vertical_alignment="bottom")
    with c1:
        chosen = st.pills("비교할 유입경로 (여러 개 선택)", opts, selection_mode="multi", key=key,
                          on_change=lambda: st.session_state.update({key + "_touched": True}),
                          format_func=lambda c: f"{c} (바이럴)" if c in P.VIRAL else c)
    with c2:
        mode = st.segmented_control("보기", ["건수", "비중 %"], default="건수", key="cmp_channels_mode") or "건수"
        show_prev = Sp is not None and st.toggle(f"전년 같은 달 같이 보기 ({_span(PREV)})", value=True,
                                                 key="cmp_channels_prev")
    chosen = chosen or []
    if not chosen:
        cap("선택한 경로가 없어요.")
        return
    def month_series(SS, c):
        tot_ = SS["ch_month"].groupby(level="ym").sum()
        ser = SS["ch_month"].loc[c] if c in SS["ch_month"].index.get_level_values(0) else pd.Series(dtype=float)
        if mode != "건수":
            ser = (ser.reindex(tot_.index, fill_value=0) / tot_ * 100).fillna(0)
        return ser

    shift = lambda ser: pd.Series(ser.values, index=[y + 100 for y in ser.index])  # 전년 → 올해 자리로
    cur_y, prev_y = SEL[-1] // 100, SEL[-1] // 100 - 1
    series, prev_series = [], []
    for i, c in enumerate(chosen[:len(LINE_PALETTE)]):
        col = LINE_PALETTE[i]
        series.append((f"{c} ({cur_y})" if show_prev else c, month_series(S, c), col, False))
        if show_prev:
            prev_series.append((f"{c} ({prev_y}, 전년)", shift(month_series(Sp, c)), col, True))
    lines_chart(SEL, series + prev_series, height=320, percent=(mode != "건수"),
                label_all=None if len(chosen) == 1 else False)
    if show_prev:
        cap(f"실선 = {_span(SEL)}, 점선 = 전년 같은 달 {_span(PREV)}. 같은 색이 같은 경로예요.")
    if len(chosen) > len(LINE_PALETTE):
        cap(f"그래프에는 앞의 {len(LINE_PALETTE)}개까지만 그려요.")

def channel_focus(S, Sp, who: str, compare=None):
    """유입경로를 고르면 맨 위에: 건수·비중·전년 대비 → 월별 건수 / 월별 비중 → 다른 경로와 비교."""
    sel = CH
    viral = sel in P.VIRAL
    col = ORANGE if viral else BLUE
    options = S["channel"][S["channel"] > 0].sort_values(ascending=False).index.tolist()
    n = int(S["channel"].get(sel, 0))
    share = pct(n, S["ch_total"])
    with st.container(border=True):
        st.markdown(
            f'<div class="card-h" style="font-size:20px">{escape(sel)} '
            f'<span class="tag" style="background:{"#FCEBDD;color:#9A4214" if viral else "#E3ECF7;color:#1B4A80"}">'
            f'{"바이럴" if viral else "비바이럴"}</span></div>'
            f'<div class="card-s">{escape(who)} · {period}</div>', unsafe_allow_html=True)
        yoy_html = ""
        if Sp is not None:
            pv = int(Sp["channel"].get(sel, 0))
            pshare = pct(pv, Sp["ch_total"])
            yoy_html = (f'<div><div class="stat-l">전년 동기 건수</div><div class="stat-v">{fmt(pv)}건 '
                        f'<span style="font-size:15px">{change_html(pv, n)}</span></div></div>'
                        f'<div><div class="stat-l">전년 동기 비중</div><div class="stat-v">{pshare:.1f}% '
                        f'<span style="font-size:15px">{change_html(pshare, share, "pp")}</span></div></div>')
        rank = f"{options.index(sel) + 1}위 / {len(options)}개" if sel in options else "-"
        st.markdown(
            f'<div class="stats">'
            f'<div><div class="stat-l">유입 건수</div><div class="stat-v" style="color:{col}">{fmt(n)}건</div></div>'
            f'<div><div class="stat-l">전체 응답 중 비중</div><div class="stat-v" style="color:{col}">{share:.1f}%</div></div>'
            f'{yoy_html}'
            f'<div><div class="stat-l">경로 순위</div><div class="stat-v">{rank}</div></div></div>',
            unsafe_allow_html=True)

        # 월별 건수 (+전년 같은 달 점선) / 월별 비중
        cm = S["ch_month"]
        cur = cm.loc[sel] if sel in cm.index.get_level_values(0) else pd.Series(dtype=float)
        tot = S["ch_month"].groupby(level="ym").sum()
        rate = (cur.reindex(tot.index, fill_value=0) / tot * 100).fillna(0)
        cnt_series = [(f"{sel}", cur, col, False)]
        rate_series = [(f"{sel} 비중", rate, col, False)]
        if Sp is not None:
            pcm = Sp["ch_month"]
            pcur = pcm.loc[sel] if sel in pcm.index.get_level_values(0) else pd.Series(dtype=float)
            ptot = pcm.groupby(level="ym").sum()
            prate = (pcur.reindex(ptot.index, fill_value=0) / ptot * 100).fillna(0)
            shift = lambda ser: pd.Series(ser.values, index=[y + 100 for y in ser.index])  # 전년 → 올해 자리로
            cnt_series.append(("전년 같은 달", shift(pcur), "#98A2B3", True))
            rate_series.append(("전년 같은 달", shift(prate), "#98A2B3", True))
        a, b = st.columns(2, gap="large")
        with a:
            st.markdown('<div class="card-h" style="font-size:14px">월별 유입 건수</div>', unsafe_allow_html=True)
            lines_chart(SEL, cnt_series)
        with b:
            st.markdown('<div class="card-h" style="font-size:14px">월별 비중 (전체 응답 중 %)</div>',
                        unsafe_allow_html=True)
            lines_chart(SEL, rate_series, percent=True)

        a, b = st.columns([1.2, 1], gap="large")
        with a:
            st.markdown('<div class="card-h" style="font-size:14px;margin-bottom:6px">다른 경로와 비교 (비중)</div>',
                        unsafe_allow_html=True)
            bars(S["channel"], total=S["ch_total"], top=12,
                 color_fn=lambda l: col if l == sel else "#D0D5DD")
        with b:
            if sel == "카페":
                memo = int(S["cafe"].sum())
                st.markdown('<div class="card-h" style="font-size:14px">카페별 유입</div>', unsafe_allow_html=True)
                cap(f"카페 유입 {fmt(S['cafe_cnt'])}건 중 카페명 기재 {fmt(memo)}건")
                if memo:
                    t = S["cafe"].rename("인원").to_frame()
                    t["비중"] = t["인원"] / memo * 100
                    st.dataframe(t.reset_index().rename(columns={"cafe": "카페명"}), hide_index=True,
                                 use_container_width=True, height=min(38 + 35 * len(t), 360),
                                 column_config={"비중": st.column_config.NumberColumn(format="%.1f%%")})
            elif compare is None:
                st.markdown('<div class="card-h" style="font-size:14px;margin-bottom:6px">지점별 순위 (건수)</div>',
                            unsafe_allow_html=True)
                chb = R[(R.kind == P.KIND_CHANNEL) & (R.label == sel)].groupby("branch").n.sum()
                bars(chb, color=col, top=8)
            else:
                mine, avg, brank = compare(sel)
                st.markdown('<div class="card-h" style="font-size:14px">전 지점 대비</div>', unsafe_allow_html=True)
                st.markdown(
                    f'<div class="cmp"><span>이 지점 비중</span><b>{mine:.1f}%</b></div>'
                    f'<div class="cmp"><span>전 지점 평균 비중</span><b>{avg:.1f}%</b></div>'
                    f'<div class="cmp" style="border:none"><span>비중 순위</span><b>{brank}</b></div>',
                    unsafe_allow_html=True)


def channel_detail(S, Sp, compare=None, scope_R=None):
    """왼쪽 '유입경로'를 따라: 전체면 경로별 전년 대비 표, 하나를 고르면 그 채널 상세."""
    if CH == ALL_CH:
        card_head("유입경로별 추이", f"{period} · 월별 건수")
        channel_lines(S, Sp)
        st.markdown('<div style="height:8px"></div>', unsafe_allow_html=True)
        sub = (f"이번 기간 {_span(SEL)} vs 전년 동기 {_span(PREV)}" if Sp is not None
               else f"{_span(SEL)} · 1년 전 같은 달 데이터가 없어서 전년 비교는 빠져요")
        card_head("유입경로별 건수 · 비중", sub)
        channel_yoy_table(S, Sp)
        return
    sel = CH
    options = S["channel"][S["channel"] > 0].sort_values(ascending=False).index.tolist()
    n = int(S["channel"].get(sel, 0))
    rank = f"{options.index(sel) + 1}위 / {len(options)}개" if sel in options else "-"
    viral = sel in P.VIRAL
    card_head(f"{escape(sel)} 상세", "바이럴 경로" if viral else "비바이럴 경로")

    left, right = st.columns([2, 1.2], gap="large")
    with left:
        yoy = ""
        if Sp is not None:
            pv = int(Sp["channel"].get(sel, 0))
            yoy = (f'<div><div class="stat-l">전년 동기</div><div class="stat-v">{fmt(pv)}건 '
                   f'<span style="font-size:15px">{change_html(pv, n)}</span></div></div>')
        st.markdown(
            f'<div class="stats">'
            f'<div><div class="stat-l">유입 건수</div><div class="stat-v">{fmt(n)}건</div></div>'
            f'{yoy}'
            f'<div><div class="stat-l">전체 응답 중 비중</div><div class="stat-v">{pct(n, S["ch_total"]):.1f}%</div></div>'
            f'<div><div class="stat-l">경로 순위</div><div class="stat-v">{rank}</div></div>'
            f'</div>',
            unsafe_allow_html=True,
        )
        cm = S["ch_month"]
        series = cm.loc[sel] if sel in cm.index.get_level_values(0) else pd.Series(dtype=int)
        st.markdown('<div class="card-h" style="font-size:14px;margin-top:8px">월별 추이</div>',
                    unsafe_allow_html=True)
        month_chart(series, SEL, ORANGE if viral else BLUE, height=210)

    with right:
        if sel == "카페":
            memo = int(S["cafe"].sum())
            st.markdown('<div class="card-h" style="font-size:14px">카페별 유입</div>', unsafe_allow_html=True)
            cap(f"카페 유입 {fmt(S['cafe_cnt'])}건 중 카페명 기재 {fmt(memo)}건 · "
                       f"미기재 {fmt(max(S['cafe_cnt'] - memo, 0))}건")
            if memo:
                t = S["cafe"].rename("인원").to_frame()
                t["비중"] = t["인원"] / memo * 100
                st.dataframe(
                    t.reset_index().rename(columns={"cafe": "카페명"}),
                    hide_index=True, use_container_width=True, height=min(38 + 35 * len(t), 360),
                    column_config={"비중": st.column_config.NumberColumn(format="%.1f%%")},
                )
        elif compare is None:
            st.markdown('<div class="card-h" style="font-size:14px;margin-bottom:6px">지점별 순위</div>',
                        unsafe_allow_html=True)
            ch = R[(R.kind == P.KIND_CHANNEL) & (R.label == sel)].groupby("branch").n.sum()
            bars(ch, color=ORANGE if viral else BLUE, top=8)
        else:
            mine, avg, brank = compare(sel)
            st.markdown('<div class="card-h" style="font-size:14px">전 지점 대비</div>', unsafe_allow_html=True)
            st.markdown(
                f'<div class="cmp"><span>이 지점 비중</span><b>{mine:.1f}%</b></div>'
                f'<div class="cmp"><span>전 지점 평균 비중</span><b>{avg:.1f}%</b></div>'
                f'<div class="cmp" style="border:none"><span>비중 순위</span><b>{brank}</b></div>',
                unsafe_allow_html=True,
            )


# ── 머리말 ───────────────────────────────────────────────────────────
period = PICK_LABEL  # 고른 그대로 (데이터가 빈 달이 있으면 아래 안내)
n_months = len(SEL)
S_all = summarize(R, H, C)
S_prev = summarize(Rp, Hp, Cp) if has_prev else None

# 관리자 '회원 관리' 화면 (사이드바 버튼으로 전환)
if is_admin and st.session_state.get("view") == "admin":
    st.markdown('<h1 style="margin:0 0 4px;font-size:30px;font-weight:800;padding:0">회원 관리</h1>',
                unsafe_allow_html=True)
    cap("관리자만 볼 수 있어요. 대시보드로 돌아가려면 왼쪽 '← 대시보드로 돌아가기'를 누르세요.")
    with st.container(key="navbar_admin"):
        adm = st.radio("관리 화면", ["회원", "데이터 파일"], key="admin_nav", horizontal=True,
                       label_visibility="collapsed")
    if adm == "회원":
        auth.admin_panel(sorted(heads.branch.unique().tolist()))
    if adm == "데이터 파일":
        st.markdown("#### 지금 앱이 쓰는 데이터")
        st.caption("신환조사: " + " · ".join(f"{y}년 {n}개월" for y, n in heads.groupby("year").month.nunique().items()))
        if not CFG.SHOW_KEYWORDS:
            pass
        elif KM is not None:
            st.caption(f"검색키워드: {KW_SRC} · {ym_label(KM.ym.min())} ~ {ym_label(KM.ym.max())} · 지점 {KM.branch.nunique()}곳")
        elif KW_ERR:
            st.error(f"검색키워드 파일을 읽지 못했어요: {KW_ERR}")
        else:
            st.caption("검색키워드: 아직 없어요. GitHub keywords 폴더에 정리 파일을 넣어 주세요.")
        if not storage.enabled():
            st.info("Supabase가 연결돼 있지 않아서 앱에 파일을 저장할 수 없어요.")
            st.stop()
        saved = storage.list_files()
        kinfo = storage.keyword_info()
        kmonths = storage.keyword_months()
        n_all = len(saved) + len(kmonths) + (1 if kinfo else 0)
        with st.expander(f"앱에서 올려 저장한 파일 {n_all}개", expanded=False):
            if not n_all:
                st.caption("아직 저장한 파일이 없어요.")
            if saved:
                st.markdown("**신환조사**")
            for f in saved:
                with st.container(border=True):
                    c1, c2, c3 = st.columns([2, 2, 1], vertical_alignment="center")
                    c1.markdown(f"**{ym_label(f['ym'])}**")
                    c2.caption(f"저장 {f['updated']} (UTC)")
                    ck = f"del_file_{f['path']}"
                    if c3.button("삭제", key="b_" + ck, use_container_width=True):
                        st.session_state[ck] = True
                    if st.session_state.get(ck):
                        st.warning(f"{ym_label(f['ym'])} 파일을 지울까요? GitHub data 폴더에 같은 달 파일이 있으면 그 파일로 돌아가요.")
                        y_, n_ = st.columns(2)
                        if y_.button("지우기", key="y_" + ck, type="primary"):
                            storage.delete(f["path"])
                            st.session_state.pop(ck, None)
                            st.session_state.store_nonce = STORE_NONCE + 1
                            st.rerun()
                        if n_.button("취소", key="n_" + ck):
                            st.session_state.pop(ck, None)
                            st.rerun()
            if kinfo or kmonths:
                st.markdown("**검색키워드** (설문 제출 통계로 올린 달은 정리 파일의 같은 지점·월 값을 대신해요)")
            if kinfo:
                with st.container(border=True):
                    c1, c2, c3 = st.columns([1, 3, 1], vertical_alignment="center")
                    c1.markdown("**정리 파일**")
                    c2.caption(f"저장 {kinfo['updated']} (UTC)")
                    if c3.button("삭제", key="del_kw_file", use_container_width=True):
                        storage.delete(kinfo["path"])
                        st.session_state.store_nonce = STORE_NONCE + 1
                        st.rerun()
            for f in kmonths:
                try:
                    names = ", ".join(sorted(r["branch"] for r in storage.load_keyword_month(f["path"])))
                except Exception:
                    names = "?"
                with st.container(border=True):
                    c1, c2, c3 = st.columns([1, 3, 1], vertical_alignment="center")
                    c1.markdown(f"**{ym_label(f['ym'])}**")
                    c2.caption(f"{names} · 저장 {f['updated']} (UTC)")
                    if c3.button("삭제", key=f"del_kwm_{f['ym']}", use_container_width=True):
                        storage.delete(f["path"])
                        st.session_state.store_nonce = STORE_NONCE + 1
                        st.rerun()
    st.stop()


def filter_chips():
    """지금 걸린 조건을 한 줄로: 기간 · 지점 · 유입경로 · 비교 기간."""
    def chip(k, v, strong=False):
        bg, fg = ("#101828", "#fff") if strong else ("#F2F4F7", "#101828")
        return (f'<span style="display:inline-flex;gap:6px;align-items:center;padding:5px 12px;border-radius:16px;'
                f'background:{bg};color:{fg};font-size:13px;margin:0 6px 6px 0">'
                f'<span style="opacity:.7">{k}</span><b>{escape(v)}</b></span>')
    prev_txt = (f"{ym_label(PREV[0])} ~ {ym_label(PREV[-1])}" if len(PREV) > 1 else ym_label(PREV[0])) \
        if has_prev else "전년 같은 달 데이터 없음"
    return (chip("기간", period, True) + chip("지점", "전 지점" if branch == ALL else branch)
            + chip("유입경로", CH) + chip("전년 동기", prev_txt))


def to_xlsx(sheets: dict) -> bytes:
    """{시트 이름: 표} → 엑셀(.xlsx). 첫 줄 고정, 칸 너비 맞춤."""
    import io
    from openpyxl.styles import Font, PatternFill
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name[:31], index=False)
            ws = xw.sheets[name[:31]]
            ws.freeze_panes = "B2" if df.shape[1] > 3 else "A2"
            for c in ws[1]:
                c.font = Font(bold=True)
                c.fill = PatternFill("solid", fgColor="F2F4F7")
            for col in ws.columns:
                w = max(len(str(c.value or "")) for c in col)
                ws.column_dimensions[col[0].column_letter].width = min(max(8, w * 1.6 + 2), 40)
    return buf.getvalue()


XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

hl, hr = st.columns([4, 1], vertical_alignment="bottom")
with hl:
    st.markdown(
        f'<div class="kpi-sub">데이터 {n_months}개월 · {(str(H.branch.nunique()) + "개 지점") if branch == ALL else escape(branch)}'
        f'{" · " + PICK_NOTE if PICK_NOTE else ""}</div>'
        f'<h1 style="margin:4px 0 8px;font-size:30px;font-weight:800;line-height:1.3;padding:0">'
        f'{period} 신환 유입 현황</h1>'
        f'<div>{filter_chips()}</div>',
        unsafe_allow_html=True,
    )
with hr:
    Rx = R if branch == ALL else R[R.branch == branch]  # 지점을 고르면(또는 지점 권한이면) 그 지점만
    Hx = H if branch == ALL else H[H.branch == branch]
    Cx = C if branch == ALL else C[C.branch == branch]

    def _wide(df, index, val, names):
        """지점 × 항목 줄, 달마다 칸 + 합계 칸"""
        if df.empty:
            return pd.DataFrame(columns=list(names.values()))
        t = df.assign(연월=df.ym.map(ym_label)).pivot_table(index=index, columns="연월", values=val,
                                                          aggfunc="sum", fill_value=0)
        t["합계"] = t.sum(axis=1)
        return t.reset_index().rename(columns=names)

    _xl = {
        "신환": _wide(Hx, ["branch"], "patients", {"branch": "지점"}),
        "지역": _wide(Rx[Rx.kind == P.KIND_REGION], ["branch", "sido", "label"], "n",
                    {"branch": "지점", "sido": "시·도", "label": "지역"}),
        "유입경로": _wide(Rx[Rx.kind == P.KIND_CHANNEL], ["branch", "label"], "n", {"branch": "지점", "label": "유입경로"}),
        "바이럴": _wide(Rx[Rx.kind == P.KIND_VIRAL], ["branch", "label"], "n", {"branch": "지점", "label": "바이럴 경로"}),
        "카페": _wide(Cx, ["branch", "cafe"], "n", {"branch": "지점", "cafe": "카페"}),
    }
    DL_SLOT = st.empty()  # 검색키워드 탭에서는 그 탭 엑셀로 바뀜
    DL_SLOT.download_button("엑셀 내려받기", to_xlsx(_xl),
                            file_name=f"{CFG.FILE_PREFIX}_신환_{period.replace(' ', '').replace('~', '-')}.xlsx",
                            mime=XLSX_MIME, use_container_width=True, key="dl_main")


# ── 전체 현황 ────────────────────────────────────────────────────────
def render_overview():
    S = S_all
    if CH != ALL_CH:
        channel_focus(S, S_prev, "전 지점")
    k1, k2, k3, k4 = st.columns(4)
    with k1, st.container(border=True, key="eqov1"):
        kpi("총 신환", fmt(S["patients"]), "명",
            [f"월평균 {fmt(S['patients'] / max(n_months, 1))}명",
             delta_line(S["patients"], S_prev["patients"]) if S_prev else ""])
    with k2, st.container(border=True, key="eqov2"):
        kpi("유입경로 응답", fmt(S["ch_total"]), "건",
            ["중복응답 포함", f"1인 평균 {S['ch_total'] / max(S['patients'], 1):.2f}건"])
    with k3, st.container(border=True, key="eqov3"):
        kpi("바이럴 유입", fmt(S["viral"]), "건",
            [f"전체 응답의 {pct(S['viral'], S['ch_total']):.1f}%",
             f"전년 동기 {pct(S_prev['viral'], S_prev['ch_total']):.1f}%" if S_prev else ""], ORANGE)
    with k4, st.container(border=True, key="eqov4"):
        channel_kpi(S, S_prev)

    a, b = st.columns([2, 1])
    with a, st.container(border=True):
        card_head("월별 신환 추이", "전 지점 합계")
        month_chart(S["monthly"], SEL)
    with b, st.container(border=True):
        card_head("지역(시·도)별 유입", "주소 응답 기준")
        bars(S["sido"], top=8)

    a, b = st.columns([1.2, 1])
    with a, st.container(border=True):
        card_head("유입 경로", "중복응답 · 상위 12개")
        legend()
        bars(S["channel"], total=S["ch_total"], top=12, color_fn=channel_color)
    with b, st.container(border=True):
        card_head("바이럴 경로 세부", f"바이럴 응답 {fmt(S['viral'])}건 기준")
        bars(S["viral_detail"], color=ORANGE, top=10)

    with st.container(border=True):
        card_head("지점별 요약", (f"신환 많은 순 · 전년 대비 = {_span(SEL)} vs {_span(PREV)} (1년 전 같은 달)" if has_prev
                              else "신환 많은 순 · 1년 전 같은 달 데이터가 없어서 전년 대비는 빠져요"))
        rows = []
        for br in branch_order:
            r_ = R[R.branch == br]
            ch = r_[r_.kind == P.KIND_CHANNEL]
            reg = r_[r_.kind == P.KIND_REGION].groupby("label").n.sum()
            chs = ch.groupby("label").n.sum()
            cf = C[C.branch == br].groupby("cafe").n.sum()
            pat = int(H[H.branch == br].patients.sum())
            prev = int(Hp[Hp.branch == br].patients.sum()) if has_prev else 0
            rows.append({
                "지점": br,
                "cur": pat,
                "prev": prev if has_prev else None,
                "yoy": pct(pat - prev, prev) if prev else None,
                "바이럴 비율": pct(ch[ch.viral].n.sum(), ch.n.sum()),
                "최다 유입 지역": f"{reg.idxmax()} ({fmt(reg.max())})" if not reg.empty else "-",
                "최다 경로": f"{chs.idxmax()} ({fmt(chs.max())})" if not chs.empty else "-",
                "카페": int(chs.get("카페", 0)),
                "최다 카페": cf.idxmax() if not cf.empty else "-",
            })
        table = pd.DataFrame(rows)
        c_cur = f"신환 {_span(SEL)}"
        c_prev = f"전년 동기 {_span(PREV)}" if has_prev else "전년 동기"
        table = table.rename(columns={"cur": c_cur, "prev": c_prev, "yoy": "전년 대비"})
        if not has_prev:
            table = table.drop(columns=[c_prev, "전년 대비"], errors="ignore")
        st.dataframe(
            table, hide_index=True, use_container_width=True, height=38 + 35 * max(len(table), 1),
            column_config={
                c_cur: st.column_config.NumberColumn(format="%d"),
                c_prev: st.column_config.NumberColumn(format="%d"),
                "전년 대비": st.column_config.NumberColumn(format="%+.1f%%"),
                "바이럴 비율": st.column_config.ProgressColumn(format="%.1f%%", min_value=0, max_value=100),
            },
        )

    if CH == ALL_CH:
        with st.container(border=True):
            channel_detail(S, S_prev)

    with st.expander("데이터 메모"):
        memo = int(S["cafe"].sum())
        st.markdown(
            f"""
- 유입경로는 중복응답이라 합계가 신환 수보다 큽니다. 바이럴 비율 = 바이럴 경로 응답 ÷ 전체 경로 응답.
- 바이럴 경로: {", ".join(P.VIRAL)}
- 전년 대비는 고른 기간의 1년 전 같은 달 데이터가 모두 있을 때만 나옵니다.
- 카페 유입 {fmt(S['cafe_cnt'])}건 중 카페명이 메모에 적힌 건 {fmt(memo)}건입니다. 카페별 숫자는 메모 기준입니다.
- 표기 통일: 다이렉트·다이렉트웨딩카페 → 다이렉트웨딩, 멕마워·맥마웨·메이크마이웨딩 → 멕마웨, 파룸 → 파우더룸, 포탈검색어 → 포털검색어 등 (`parser.py` 위쪽에서 고칠 수 있어요)
- 화면에서 뺀 지점: {", ".join(sorted(P.EXCLUDE_BRANCHES)) or "없음"}
"""
        )
        fixed = [l[len("보정: "):] for l in log if l.startswith("보정: ")]
        if fixed:
            st.markdown(f"**자동으로 바로잡은 신환 수 {len(fixed)}건** — 엑셀 원본도 고쳐 두시면 좋아요")
            st.markdown("\n".join(f"- {l}" for l in fixed))
        for line in log:
            if not line.startswith("보정: "):
                st.warning(line)


# ── 지점 상세 ────────────────────────────────────────────────────────
def render_branch():
    if not branch_order:
        st.info("이 기간에 데이터가 없습니다.")
        return
    br = branch
    if br not in branch_order:
        st.info(f"{br}은(는) 이 기간에 데이터가 없습니다.")
        return

    Rb, Hb, Cb = R[R.branch == br], H[H.branch == br], C[C.branch == br]
    S = summarize(Rb, Hb, Cb)
    prev_pat = int(Hp[Hp.branch == br].patients.sum()) if has_prev else 0
    Sbp = summarize(Rp[Rp.branch == br], Hp[Hp.branch == br], Cp[Cp.branch == br]) if has_prev else None
    rank = branch_order.index(br) + 1

    st.markdown(
        f'<div class="kpi-sub" style="margin-top:6px">{period} · 신환 규모 {rank}위 / {len(branch_order)}개 지점</div>'
        f'<h2 style="margin:4px 0 4px;font-size:26px;font-weight:800;line-height:1.3;padding:0">{escape(br)}</h2>',
        unsafe_allow_html=True,
    )

    ch_all = R[R.kind == P.KIND_CHANNEL]
    by_branch = ch_all.groupby(["branch", "label"]).n.sum().unstack(fill_value=0)
    share = by_branch.div(by_branch.sum(axis=1), axis=0) * 100

    def compare(sel):
        mine = share.at[br, sel] if sel in share.columns and br in share.index else 0.0
        avg = pct(S_all["channel"].get(sel, 0), S_all["ch_total"])
        order = share[sel].sort_values(ascending=False).index.tolist() if sel in share.columns else []
        brank = f"{order.index(br) + 1}위 / {len(order)}개 지점" if br in order else "-"
        return mine, avg, brank

    if CH != ALL_CH:
        channel_focus(S, Sbp, br, compare)

    with st.container(border=True):
        card_head("월별 신환", f"{escape(br)} · {period}")
        month_chart(S["monthly"], SEL, height=240)

    reg_tot = int(S["region"].sum())
    k1, k2, k3, k4 = st.columns(4)
    with k1, st.container(border=True, key="eqbr1"):
        kpi("신환", fmt(S["patients"]), "명",
            [f"월평균 {fmt(S['patients'] / max(n_months, 1))}명", delta_line(S["patients"], prev_pat)])
    with k2, st.container(border=True, key="eqbr2"):
        kpi("바이럴 비율", f"{pct(S['viral'], S['ch_total']):.1f}", "%",
            [f"바이럴 {fmt(S['viral'])}건", f"전체 응답 {fmt(S['ch_total'])}건"], ORANGE)
    with k3, st.container(border=True, key="eqbr3"):
        if reg_tot:
            top_reg = S["region"].idxmax()
            kpi("최다 유입 지역", escape(top_reg), "",
                [f"{fmt(S['region'].max())}명", f"지역 응답의 {pct(S['region'].max(), reg_tot):.1f}%"])
        else:
            kpi("최다 유입 지역", "–")
    with k4, st.container(border=True, key="eqbr4"):
        channel_kpi(S, Sbp)

    a, b = st.columns([1.3, 1])
    with a, st.container(border=True):
        card_head("세부 지역별 유입", "시·군·구 상위 8곳")
        bars(S["region"], total=reg_tot, top=8)
    with b, st.container(border=True):
        card_head("시·도별 유입")
        bars(S["sido"], top=6)

    a, b = st.columns([1.2, 1])
    with a, st.container(border=True):
        card_head("유입 경로", "중복응답 · 상위 12개")
        legend()
        bars(S["channel"], total=S["ch_total"], top=12, color_fn=channel_color)
    with b, st.container(border=True):
        card_head("바이럴 경로 세부", f"바이럴 {fmt(S['viral'])}건 기준")
        bars(S["viral_detail"], color=ORANGE, top=10)

    if CH == ALL_CH:
        with st.container(border=True):
            channel_detail(S, Sbp, compare=compare)



# ── 기간 비교 ────────────────────────────────────────────────────────
A_COLOR, B_COLOR = "#9DB2CF", BLUE


def change_html(a, b, mode="pct"):
    """mode=pct: 증감률(%), mode=pp: %p 차이"""
    if mode == "pp":
        d = b - a
        txt = f"{'+' if d >= 0 else ''}{d:.1f}%p"
    else:
        if not a:
            return '<span class="badge" style="background:#F2F4F7;color:#475467">비교 불가</span>'
        d = pct(b - a, a)
        txt = f"{'▲' if d >= 0 else '▼'} {abs(d):.1f}%"
    up = d >= 0
    bg, fg = ("#ECFDF3", "#067647") if up else ("#FEF3F2", "#B42318")
    return f'<span class="badge" style="background:{bg};color:{fg}">{txt}</span>'


def cmp_kpi(label, a, b, a_txt, b_txt, unit="", mode="pct", note="", top=True):
    """기간 비교 카드: [이름 줄] / A → B / [증감 · 짧은 설명 한 줄].
    top=False면 이름 줄을 빼고(위에 선택 칸이 있을 때) 같은 높이가 되게 그린다."""
    chip = change_html(a, b, mode) if a_txt != "–" else ""
    st.markdown(
        f'<div class="cmp-k">'
        + (f'<div class="kpi-label" style="height:40px;display:flex;align-items:center;margin-bottom:16px">{label}</div>' if top else "")
        + f'<div class="cmp-row"><span class="cmp-a">{a_txt}</span><span style="color:#98A2B3">→</span>'
        f'<span class="cmp-b">{b_txt}<small style="font-size:16px;font-weight:700;margin-left:2px">{unit}</small></span></div>'
        f'<div style="display:flex;align-items:center;gap:8px;white-space:nowrap;min-height:26px;margin:4px 0 14px">{chip}'
        f'<span class="kpi-sub" style="margin:0">{note}</span></div></div>',
        unsafe_allow_html=True,
    )


def pair_chart(a: pd.Series, b: pd.Series, la: str, lb: str, top=10, as_share=False, height=None):
    """두 기간을 나란히 놓은 가로 막대."""
    idx = (a.add(b, fill_value=0)).sort_values(ascending=False).head(top).index[::-1]
    av, bv = a.reindex(idx, fill_value=0), b.reindex(idx, fill_value=0)
    if as_share:
        av, bv = av / max(a.sum(), 1) * 100, bv / max(b.sum(), 1) * 100
    tf = (lambda x: f"{x:.1f}%") if as_share else fmt
    fig = go.Figure()
    for vals, name, col in ((av, la, A_COLOR), (bv, lb, B_COLOR)):
        fig.add_bar(y=list(idx), x=vals.values, name=name, orientation="h", marker_color=col,
                    text=[tf(x) for x in vals.values], textposition="outside",
                    hovertemplate="%{y}  %{text}<extra>" + name + "</extra>")
    fig.update_layout(
        barmode="group", height=height or (90 + 46 * len(idx)), margin=dict(l=0, r=40, t=10, b=0),
        plot_bgcolor="#fff", paper_bgcolor="#fff", bargap=0.3, bargroupgap=0.08,
        font=dict(family="Noto Sans KR, sans-serif", size=13, color=INK),
        legend=dict(orientation="h", y=1.08, x=0, traceorder="normal"),
        xaxis=dict(visible=False, range=[0, max(av.max(), bv.max(), 1) * 1.2]), yaxis=dict(fixedrange=True),
    )
    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})


def diff_table(a: pd.Series, b: pd.Series, la: str, lb: str, name: str, top=None, share=True):
    t = pd.DataFrame({la: a, lb: b}).fillna(0).astype(int)
    t = t[(t[la] > 0) | (t[lb] > 0)]
    t["증감"] = t[lb] - t[la]
    t["증감률"] = [f"{pct(r[lb] - r[la], r[la]):+.1f}%" if r[la] else ("신규" if r[lb] else "–") for _, r in t.iterrows()]
    if share:
        t[f"{la} 비중"] = t[la] / max(t[la].sum(), 1) * 100
        t[f"{lb} 비중"] = t[lb] / max(t[lb].sum(), 1) * 100
    t = t.sort_values(lb, ascending=False)
    if top:
        t = t.head(top)
    cfg = {"증감": st.column_config.NumberColumn(format="%+d"),
           "증감률": st.column_config.TextColumn()}
    if share:
        cfg[f"{la} 비중"] = st.column_config.NumberColumn(format="%.1f%%")
        cfg[f"{lb} 비중"] = st.column_config.NumberColumn(format="%.1f%%")
    st.dataframe(t.reset_index().rename(columns={"index": name, "label": name, "cafe": name, "branch": name, "sido": name}),
                 hide_index=True, use_container_width=True, height=38 + 35 * max(len(t), 1), column_config=cfg)


def period_picker(tag, key, default_s, default_e, color):
    st.markdown(f'<span class="badge" style="background:{color};color:#fff;font-size:13px">기간 {tag}</span>',
                unsafe_allow_html=True)
    sel, label, note = range_picker(key, default_s, default_e)
    if note:
        cap(note)
    return sel, label


def render_compare():
    b_def = LATEST
    a_def = LATEST - 100 if LATEST - 100 in YMS else YMS[0]
    top = st.columns(2)
    with top[0], st.container(border=True):
        sel_a, la = period_picker("A", "cmpA", a_def, a_def, "#667085")
    with top[1], st.container(border=True):
        sel_b, lb = period_picker("B", "cmpB", b_def, b_def, BLUE)
    cbr = branch  # 왼쪽 '지점'을 따름

    la, lb = la.replace(" ", ""), lb.replace(" ", "")  # 표 열 이름은 짧게: 2024.01~2024.12
    if la == lb:
        lb = lb + " "  # 같은 기간을 골라도 열 이름이 겹치지 않게

    def part(df, sel):
        d = df[df.ym.isin(sel)]
        return d if cbr == ALL else d[d.branch == cbr]
    SA = summarize(part(rec, sel_a), part(heads, sel_a), part(cafes, sel_a))
    SB = summarize(part(rec, sel_b), part(heads, sel_b), part(cafes, sel_b))
    na, nb = len(sel_a), len(sel_b)

    who = "전 지점" if cbr == ALL else cbr
    st.markdown(
        f'<div class="kpi-sub" style="margin-top:4px">{who} · 기간 A {la} (데이터 {na}개월) vs 기간 B {lb.strip()} (데이터 {nb}개월)</div>',
        unsafe_allow_html=True)
    if na != nb:
        cap(f"데이터 개월 수: A {na}개월 · B {nb}개월")

    va, vb = pct(SA["viral"], SA["ch_total"]), pct(SB["viral"], SB["ch_total"])
    k = st.columns(4)
    with k[0], st.container(border=True, key="eqcmp1"):
        cmp_kpi("신환", SA["patients"], SB["patients"], fmt(SA["patients"]), fmt(SB["patients"]), "명")
    with k[1], st.container(border=True, key="eqcmp2"):
        ma, mb = SA["patients"] / max(na, 1), SB["patients"] / max(nb, 1)
        cmp_kpi("월평균 신환", ma, mb, fmt(ma), fmt(mb), "명")
    with k[2], st.container(border=True, key="eqcmp3"):
        cmp_kpi("바이럴 비율", va, vb, f"{va:.1f}%", f"{vb:.1f}", "%", mode="pp",
                note=f"{fmt(SA['viral'])} → {fmt(SB['viral'])}건")
    with k[3], st.container(border=True, key="eqcmp4"):
        both = SA["channel"].add(SB["channel"], fill_value=0)
        ch_opts = both[both > 0].sort_values(ascending=False).index.tolist() or ["카페"]
        base = CH if CH != ALL_CH and CH in ch_opts else None
        if st.session_state.get("_cmp_ch_base", "-") != base or (
                st.session_state.get("cmp_ch") is not None and st.session_state.get("cmp_ch") not in ch_opts):
            st.session_state["_cmp_ch_base"] = base  # 왼쪽 유입경로를 바꾸면 처음 값도 따라감
            st.session_state["cmp_ch"] = base
        cch = st.selectbox("유입경로", ch_opts, key="cmp_ch", label_visibility="collapsed",
                           placeholder="유입경로 선택",
                           format_func=lambda c: f"{c} (바이럴)" if c in P.VIRAL else c)
        if cch:
            ca_, cb_ = int(SA["channel"].get(cch, 0)), int(SB["channel"].get(cch, 0))
            cmp_kpi("", ca_, cb_, fmt(ca_), fmt(cb_), "건", top=False,
                    note=f"비중 {pct(ca_, SA['ch_total']):.1f} → {pct(cb_, SB['ch_total']):.1f}%")
        else:
            cmp_kpi("", 0, 0, "–", "–", "건", top=False)

    with st.container(border=True):
        card_head("유입 경로 비교", "건수 · 상위 12개 (연한 막대 = 기간 A, 진한 막대 = 기간 B)")
        pair_chart(SA["channel"], SB["channel"], f"A {la}", f"B {lb.strip()}", top=12)
        with st.expander("표로 보기 (전체 경로)"):
            diff_table(SA["channel"], SB["channel"], la, lb, "경로")

    a, b = st.columns(2)
    with a, st.container(border=True):
        card_head("바이럴 경로 비교", "건수")
        pair_chart(SA["viral_detail"], SB["viral_detail"], f"A {la}", f"B {lb.strip()}", top=10)
    with b, st.container(border=True):
        card_head("지역(시·도) 비교", "지역 응답 중 비중")
        pair_chart(SA["sido"], SB["sido"], f"A {la}", f"B {lb.strip()}", top=8, as_share=True)

    if cbr == ALL:
        with st.container(border=True):
            card_head("지점별 비교", "기간 B 신환 많은 순")
            pa = part(heads, sel_a).groupby("branch").patients.sum()
            pb = part(heads, sel_b).groupby("branch").patients.sum()
            diff_table(pa, pb, la, lb, "지점", share=False)
    else:
        with st.container(border=True):
            card_head("시·군·구 비교", "상위 10곳")
            diff_table(SA["region"], SB["region"], la, lb, "지역", top=10)

    with st.container(border=True):
        card_head("카페별 비교", "카페 메모에 적힌 카페명 기준")
        if SA["cafe"].empty and SB["cafe"].empty:
            cap("두 기간 모두 카페명 기록이 없습니다.")
        else:
            diff_table(SA["cafe"], SB["cafe"], la, lb, "카페명", top=12)


# ── 연도별 추이 ──────────────────────────────────────────────────────
def year_colors(years: list[int]) -> list[str]:
    """가장 최근 해 = 파랑, 그 전 해 = 주황, 더 오래된 해 = 회색 계열."""
    newest_first = ["#2563A8", "#C2561C", "#A5B4C8", "#C9D1DC", "#E0E5EC"]
    n = len(years)
    return [newest_first[min(n - 1 - i, len(newest_first) - 1)] for i in range(n)]


def viral_chips():
    chips = "".join(
        f'<span class="tag" style="background:#FCEBDD;color:#9A4214;font-weight:500;margin:0 6px 6px 0">{escape(c)}</span>'
        for c in P.VIRAL)
    st.markdown(f'<div style="margin:-4px 0 6px"><span class="kpi-sub" style="margin-right:8px">바이럴 채널</span>{chips}</div>',
                unsafe_allow_html=True)


def year_lines(series: pd.Series, title_unit: str):
    """series: ym → 값. 1~12월을 가로축으로, 연도마다 선 하나."""
    fig = go.Figure()
    years = sorted({y // 100 for y in YMS})
    colors = year_colors(years)
    for i, yr in enumerate(years):
        months = [y % 100 for y in YMS if y // 100 == yr]
        vals = [int(series.get(yr * 100 + m, 0)) for m in months]
        latest = yr == years[-1]
        fig.add_scatter(
            x=[f"{m}월" for m in months], y=vals, name=f"{yr}년", mode="lines+markers+text" if latest else "lines+markers",
            line=dict(width=3.5 if latest else 2.2, color=colors[i] if colors else None),
            marker=dict(size=8 if latest else 6),
            text=[fmt(v) for v in vals] if latest else None, textposition="top center", cliponaxis=False,
            hovertemplate=f"{yr}년 %{{x}}  %{{y:,}}{title_unit}<extra></extra>",
        )
    fig.update_layout(
        height=380, margin=dict(l=0, r=0, t=30, b=0), plot_bgcolor="#fff", paper_bgcolor="#fff",
        font=dict(family="Noto Sans KR, sans-serif", size=13, color=INK),
        legend=dict(orientation="h", y=1.12, x=0),
        xaxis=dict(categoryorder="array", categoryarray=[f"{m}월" for m in range(1, 13)], showgrid=False, fixedrange=True,
                   range=[-0.5, 11.5]),
        yaxis=dict(gridcolor="#F2F4F7", rangemode="tozero", fixedrange=True),
        hovermode="x unified",
    )
    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})


def yoy_cards(series: pd.Series, unit: str):
    """연도마다 합계와 '전년 같은 달끼리' 비교한 증감률."""
    years = sorted({y // 100 for y in YMS})
    cols = st.columns(len(years))
    for col, yr in zip(cols, years):
        months = [y % 100 for y in YMS if y // 100 == yr]
        tot = sum(int(series.get(yr * 100 + m, 0)) for m in months)
        span = f"{months[0]}~{months[-1]}월" if len(months) > 1 else f"{months[0]}월"
        common = [m for m in months if (yr - 1) * 100 + m in YMS]
        if common:
            cur = sum(int(series.get(yr * 100 + m, 0)) for m in common)
            prev = sum(int(series.get((yr - 1) * 100 + m, 0)) for m in common)
            cspan = f"{common[0]}~{common[-1]}월" if len(common) > 1 else f"{common[0]}월"
            note = f"전년 같은 달({cspan}) 대비 {change_html(prev, cur)}"
        else:
            note = "전년 데이터 없음"
        with col:
            st.markdown(
                f'<div style="border:1px solid {LINE};border-radius:10px;padding:12px 14px;margin-bottom:6px">'
                f'<div class="kpi-sub">{yr}년 ({span})</div>'
                f'<div style="font-size:22px;font-weight:800;font-variant-numeric:tabular-nums">{fmt(tot)}'
                f'<small style="font-size:14px;margin-left:2px">{unit}</small></div>'
                f'<div class="kpi-sub" style="margin-top:4px">{note}</div></div>',
                unsafe_allow_html=True)


def _chip(d):
    """증감률 → 색 칩 (▲ 초록 / ▼ 빨강)."""
    if d is None:
        return '<span style="color:#98A2B3">–</span>'
    up = d >= 0
    bg, fg = ("#ECFDF3", "#067647") if up else ("#FEF3F2", "#B42318")
    return (f'<span style="display:inline-block;min-width:64px;text-align:center;padding:3px 8px;border-radius:8px;'
            f'background:{bg};color:{fg};font-weight:700">{"▲" if up else "▼"} {abs(d):.1f}%</span>')


def _keep_month_order(side: str, changed: str):
    ss = st.session_state
    k1, k2 = f"yy{side}_m1", f"yy{side}_m2"
    if ss[k2] < ss[k1]:
        if changed == "m1":
            ss[k2] = ss[k1]
        else:
            ss[k1] = ss[k2]


SIDE_COLORS = {2: {"A": "#C2561C", "B": BLUE},
               3: {"A": "#98A2B3", "B": "#C2561C", "C": BLUE}}


def yoy_pair_picker():
    """2개 또는 3개 기간을 각각 [연도] [시작 월] ~ [끝 월]로 고른다."""
    years = sorted({y // 100 for y in YMS})
    ss = st.session_state
    ly, lm = LATEST // 100, LATEST % 100
    k = 3 if st.session_state.get("yy_cnt") == "3개" else 2
    sides = ["A", "B", "C"][:k]
    yr_def = {2: {"A": ly - 1, "B": ly}, 3: {"A": ly - 2, "B": ly - 1, "C": ly}}[k]
    for side in sides:
        dy = yr_def[side] if yr_def[side] in years else years[0]
        if ss.get(f"yy{side}_y") not in years:
            ss[f"yy{side}_y"] = dy
        if ss.get(f"yy{side}_m1") not in range(1, 13):
            ss[f"yy{side}_m1"] = 1
        if ss.get(f"yy{side}_m2") not in range(1, 13):
            ss[f"yy{side}_m2"] = lm
    # 한 줄: 비교할 데이터 | [2개|3개] | [A · 2024년 1~11월 ▾] | [B …] | ([C …])  — 버튼을 누르면 연도·월 고르기
    cols = st.columns([0.9, 0.95] + [1.55] * k + ([0.01] if k == 3 else [1.55]), vertical_alignment="center")
    cols[0].markdown('<div class="card-h" style="font-size:14px;white-space:nowrap">비교할 데이터</div>',
                     unsafe_allow_html=True)
    with cols[1]:
        st.segmented_control("비교 개수", ["2개", "3개"], default="2개", key="yy_cnt", label_visibility="collapsed",
                             on_change=lambda: [st.session_state.pop(f"yy{x}_{f}", None) for x in "ABC" for f in ("y", "m1", "m2")])
    tint = {2: {"A": "orange", "B": "blue"}, 3: {"A": "gray", "B": "orange", "C": "blue"}}[k]
    out = {}
    for j, side in enumerate(sides):
        y0, a0, b0 = ss[f"yy{side}_y"], ss[f"yy{side}_m1"], ss[f"yy{side}_m2"]
        a0, b0 = min(a0, b0), max(a0, b0)
        rng = f"{a0}월" if a0 == b0 else f"{a0}~{b0}월"
        with cols[2 + j]:
            with st.popover(f":{tint[side]}[**{side}**] · {y0}년 {rng}".replace("~", "\\~"), use_container_width=True):
                st.markdown(f"**{side} 기간 고르기**")
                y = st.selectbox("연도", years, key=f"yy{side}_y", format_func=lambda v: f"{v}년")
                m1 = st.selectbox("시작 월", list(range(1, 13)), key=f"yy{side}_m1", format_func=lambda v: f"{v}월",
                                  on_change=_keep_month_order, args=(side, "m1"))
                m2 = st.selectbox("끝 월", list(range(1, 13)), key=f"yy{side}_m2", format_func=lambda v: f"{v}월",
                                  on_change=_keep_month_order, args=(side, "m2"))
        if m2 < m1:
            m1, m2 = m2, m1
        out[side] = (y, m1, m2)
    return out


def year_table(series: pd.Series, unit: str, denom: pd.Series | None = None):
    """2~3개 기간을 각각 고른 연도·달로: 꺾은선 + 표. 행은 각 기간의 n번째 달끼리.
    denom을 주면 '비율' 보기: 달마다 series ÷ denom × 100 (%), 기간 값은 합계끼리 나눈 비율, 비교는 %p."""
    rate = denom is not None
    if rate:
        unit = "%"
    sel = yoy_pair_picker()
    sides = list(sel.keys())
    k = len(sides)
    colors = SIDE_COLORS[k]
    def val(yr, m):
        ym_ = yr * 100 + m
        if ym_ not in YMS:
            return None
        if rate:
            d_ = float(denom.get(ym_, 0))
            return float(series.get(ym_, 0)) / d_ * 100 if d_ else None
        return int(series.get(ym_, 0))

    def agg(yr, ms):
        """여러 달을 합친 값: 건수는 합계, 비율은 (합계 ÷ 합계)."""
        ms = [m for m in ms if val(yr, m) is not None]
        if not ms:
            return None
        if rate:
            num = sum(float(series.get(yr * 100 + m, 0)) for m in ms)
            den = sum(float(denom.get(yr * 100 + m, 0)) for m in ms)
            return num / den * 100 if den else None
        return sum(val(yr, m) for m in ms)

    fv = (lambda x: f"{x:.1f}") if rate else fmt  # 값 표시

    def nd(yr, ms):
        """비율 보기에서 '몇 건 중 몇 건': (채널 건수, 유입경로 응답 수)"""
        ms = [m for m in ms if val(yr, m) is not None]
        return (int(sum(series.get(yr * 100 + m, 0) for m in ms)), int(sum(denom.get(yr * 100 + m, 0) for m in ms)))

    def nd_txt(yr, ms):
        x_, y_ = nd(yr, ms)
        return f"{fmt(x_)} / {fmt(y_)}건"

    def ch_(a_, b_):  # 증감 칩: 건수는 증감률, 비율은 %p
        if a_ is None or b_ is None:
            return _chip(None)
        if rate:
            d_ = b_ - a_
            up = d_ >= 0
            bg, fg = ("#ECFDF3", "#067647") if up else ("#FEF3F2", "#B42318")
            return (f'<span style="display:inline-block;min-width:64px;text-align:center;padding:3px 8px;border-radius:8px;'
                    f'background:{bg};color:{fg};font-weight:700">{"▲" if up else "▼"} {abs(d_):.1f}%p</span>')
        return _chip(pct(b_ - a_, a_) if a_ else None)
    months = {sd: list(range(sel[sd][1], sel[sd][2] + 1)) for sd in sides}
    n = max(len(v) for v in months.values())
    span = lambda yr, x1, x2: f"{yr}년 {x1}월" if x1 == x2 else f"{yr}년 {x1}~{x2}월"
    labels = {sd: span(*sel[sd]) for sd in sides}
    same_months = all(months[sd] == months[sides[0]] for sd in sides)

    def mon(sd, i):
        return months[sd][i] if i < len(months[sd]) else None

    def v(sd, i):
        m = mon(sd, i)
        return val(sel[sd][0], m) if m is not None else None

    def row_label(i):
        ms_ = [mon(sd, i) for sd in sides]
        present = [m for m in ms_ if m is not None]
        if len(set(present)) == 1:  # 같은 달끼리 비교하는 줄
            return f"{present[0]}월"
        return " → ".join(f"{m}월" if m is not None else "–" for m in ms_)

    row_lab = [row_label(i) for i in range(n)]
    same_months = all(len({mon(sd, i) for sd in sides if mon(sd, i) is not None}) == 1 for i in range(n))

    # 고른 기간을 따르는 카드: 각 기간 합계 + 바로 앞 기간 대비 (두 쪽 다 데이터가 있는 달끼리)
    def paired(b_, a_):
        rows = [i for i in range(n) if v(a_, i) is not None and v(b_, i) is not None]
        sa_ = agg(sel[a_][0], [mon(a_, i) for i in rows]) if rows else 0
        sb_ = agg(sel[b_][0], [mon(b_, i) for i in rows]) if rows else 0
        ms_b = [mon(b_, i) for i in rows]
        return sa_, sb_, rows, ms_b

    cc = st.columns(k)
    for j, sd in enumerate(sides):
        yr_, m1_, m2_ = sel[sd]
        have = [m for m in months[sd] if val(yr_, m) is not None]
        tot_ = agg(yr_, have) or 0
        sub = (f"응답 {nd_txt(yr_, have)} · 데이터 {len(have)}개월" if rate
               else f"데이터 {len(have)}개월 · 월평균 {fmt(tot_ / max(len(have), 1))}{unit}")
        miss = [m for m in months[sd] if val(yr_, m) is None]
        if miss:
            sub += f" · {', '.join(f'{m}월' for m in miss)} 데이터 없음"
        cmp_html = ""
        if j > 0:
            prev_sd = sides[j - 1]
            sa_, sb_, rows, ms_b = paired(sd, prev_sd)
            if rows:
                rng = f"{ms_b[0]}~{ms_b[-1]}월" if len(ms_b) > 1 and same_months else (f"{len(rows)}개월" if not same_months else f"{ms_b[0]}월")
                cmp_html = (f'<div class="kpi-sub" style="margin-top:6px">{prev_sd} 대비 {ch_(sa_, sb_)}'
                            f'<br>같은 달({rng}) 기준 · {fv(sa_)} → {fv(sb_)}{unit}'
                            + (f' ({nd_txt(sel[prev_sd][0], [mon(prev_sd, i) for i in rows])} → '
                               f'{nd_txt(yr_, [mon(sd, i) for i in rows])})' if rate else "") + '</div>')
        cc[j].markdown(
            f'<div style="border:1px solid {LINE};border-radius:10px;padding:12px 14px;height:100%;min-height:{150 if k > 1 else 0}px;box-sizing:border-box">'
            f'<div class="kpi-sub"><span class="badge" style="background:{colors[sd]};color:#fff;margin-right:6px">{sd}</span>{labels[sd]}</div>'
            f'<div style="font-size:24px;font-weight:800;font-variant-numeric:tabular-nums;margin-top:4px">{fv(tot_)}'
            f'<small style="font-size:14px;margin-left:2px">{unit}</small></div>'
            f'<div class="kpi-sub">{sub}</div>{cmp_html}</div>', unsafe_allow_html=True)

    # 꺾은선
    fig = go.Figure()
    for j, sd in enumerate(sides):
        main = j == k - 1
        ys = [v(sd, i) for i in range(n)]
        cd_ = [(f" ({'{:,}'.format(nd(sel[sd][0], [mon(sd, i)])[0])}/{'{:,}'.format(nd(sel[sd][0], [mon(sd, i)])[1])}건)"
                if (rate and mon(sd, i) is not None and ys[i] is not None) else "") for i in range(n)]
        fig.add_scatter(customdata=cd_, x=row_lab, y=ys, name=f"{sd} · {labels[sd]}", mode="lines+markers+text", connectgaps=False,
                        line=dict(color=colors[sd], width=3.5 if main else 2.5),
                        marker=dict(size=8 if main else 6, color=colors[sd]),
                        text=[fv(x) if x is not None else "" for x in ys] if (main or k == 2) else None,
                        textposition="top center" if main else "bottom center", cliponaxis=False,
                        textfont=dict(size=12, color=INK if main else colors[sd]),
                        hovertemplate=f"{sd} · {labels[sd]} %{{x}}  %{{y:{'.1f' if rate else ','}}}{unit}%{{customdata}}<extra></extra>")
    allv = [x for sd in sides for x in (v(sd, i) for i in range(n)) if x is not None]
    fig.update_layout(height=330, margin=dict(l=0, r=0, t=36, b=0), plot_bgcolor="#fff", paper_bgcolor="#fff",
                      font=dict(family="Noto Sans KR, sans-serif", size=12, color=INK),
                      legend=dict(orientation="h", y=1.15, x=0), hovermode="x unified",
                      yaxis=dict(gridcolor="#F2F4F7", range=[0, max(allv or [1]) * 1.25], fixedrange=True,
                                 ticksuffix="%" if rate else ""),
                      xaxis=dict(showgrid=False, fixedrange=True, type="category", range=[-0.5, n - 0.5]))
    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

    # 표: 값 열 k개 + 증감률 열 (B vs A, C vs B)
    pairs = [(sides[j], sides[j - 1]) for j in range(1, k)]
    dot = lambda c: f'<span style="display:inline-block;width:10px;height:10px;border-radius:2px;background:{c};margin-right:6px"></span>'
    head = (f'<th style="text-align:left">{"월" if same_months else " → ".join(sides) + " 월"}</th>'
            + "".join(f'<th>{dot(colors[sd])}{sd} · {labels[sd]}</th>' for sd in sides)
            + (f"<th>증감 (B−A){'<div class=kpi-sub>%p</div>' if rate else ''}</th>" if k == 2 else "")
            + "".join(f'<th style="background:#EEF4FF;color:#1B4A80">{b_} vs {a_}<div class="kpi-sub">{"차이 (%p)" if rate else "증감률"}</div></th>'
                      for b_, a_ in pairs))
    body, skipped = "", []
    for i in range(n):
        vals = {sd: v(sd, i) for sd in sides}
        missing = any(mon(sd, i) is not None and vals[sd] is None for sd in sides)
        if missing:
            skipped.append(row_lab[i])
        def cell_(sd):
            if vals[sd] is None:
                return "<td>–</td>"
            t_ = f"<b>{fv(vals[sd])}</b>" if sd == sides[-1] else fv(vals[sd])
            if rate:
                x_, y_ = nd(sel[sd][0], [mon(sd, i)])
                t_ += f'<div class="kpi-sub">{fmt(x_)} / {fmt(y_)}건</div>'
            return f"<td>{t_}</td>"
        cells = "".join(cell_(sd) for sd in sides)
        if k == 2:
            a_, b_ = vals["A"], vals["B"]
            cells += (f'<td style="color:{"#067647" if (b_ or 0) - (a_ or 0) >= 0 else "#B42318"}">'
                      f'{(f"{b_ - a_:+.1f}" if rate else f"{b_ - a_:+,}")}</td>'
                      if a_ is not None and b_ is not None else "<td>–</td>")
        for b_, a_ in pairs:
            x, y = vals[a_], vals[b_]
            cells += f'<td>{ch_(x, y) if (x is not None and y is not None and (x or rate)) else _chip(None)}</td>'
        style = ' style="opacity:.45"' if any(x is None for x in vals.values()) else ""
        body += f'<tr{style}><th style="text-align:left">{row_lab[i]}</th>{cells}</tr>'
    # 합계
    tot, cnt = {}, {}
    for sd in sides:
        vs = [val(sel[sd][0], m) for m in months[sd] if val(sel[sd][0], m) is not None]
        tot[sd], cnt[sd] = (agg(sel[sd][0], months[sd]) or 0), len(vs)
    diff_len = len(set(cnt.values())) > 1
    foot = f'<tr class="tot"><th style="text-align:left">{"기간 전체" if rate else "합계"}</th>' + "".join(
        f'<td><b>{fv(tot[sd])}</b><div class="kpi-sub">'
        + (f"{nd_txt(sel[sd][0], months[sd])} · {cnt[sd]}개월" if rate
           else f"{cnt[sd]}개월 · 월평균 {fmt(tot[sd] / max(cnt[sd], 1))}") + '</div></td>'
        for sd in sides)
    if k == 2:
        sa_, sb_, _, _ = paired("B", "A")
        d = sb_ - sa_
        foot += (f'<td style="color:{"#067647" if d >= 0 else "#B42318"}"><b>{(f"{d:+.1f}" if rate else f"{d:+,}")}</b>'
                 f'<div class="kpi-sub">같은 달끼리</div></td>')
    for b_, a_ in pairs:
        sa_, sb_, rows, ms_b = paired(b_, a_)
        note_ = (f"같은 달({ms_b[0]}~{ms_b[-1]}월) 합계" if (same_months and len(ms_b) > 1) else f"같은 달 {len(rows)}개월 합계") if rows else ""
        foot += (f'<td>{ch_(sa_, sb_) if rows else _chip(None)}'
                 f'<div class="kpi-sub" style="margin-top:4px">{note_}</div></td>')
    foot += "</tr>"
    st.markdown(
        f"""<style>
.yt {{ width:100%; border-collapse:separate; border-spacing:0; font-size:14px; margin-top:6px; }}
.yt th, .yt td {{ padding:9px 14px; border-bottom:1px solid {LINE}; text-align:right; font-variant-numeric:tabular-nums; }}
.yt thead th {{ background:#F9FAFB; color:{INK}; font-weight:700; font-size:13px; }}
.yt tbody th {{ font-weight:600; color:{INK}; }}
.yt tbody tr:hover td, .yt tbody tr:hover th {{ background:#F9FAFB; }}
.yt tr.tot th, .yt tr.tot td {{ border-top:2px solid {INK}; border-bottom:none; vertical-align:top; }}
</style>
<div style="overflow-x:auto"><table class="yt"><thead><tr>{head}</tr></thead><tbody>{body}{foot}</tbody></table></div>""",
        unsafe_allow_html=True)
    if skipped:
        cap(f"{', '.join(skipped)}은 데이터가 없는 달이 있어서 그 줄의 증감률은 빼고, 합계는 데이터가 있는 달만 더했어요.")
    if diff_len:
        cap("기간마다 데이터가 있는 개월 수가 달라서, 증감·증감률은 두 기간 모두 데이터가 있는 달끼리만 비교했어요.")


def render_trend():
    who = "전 지점" if branch == ALL else branch
    cap(f"왼쪽 기간과 상관없이 전체 연도를 겹쳐서 보여 줘요. 지점은 왼쪽 '지점'을 따릅니다 (지금: {who}).")
    rv = rec if branch == ALL else rec[rec.branch == branch]
    hv = heads if branch == ALL else heads[heads.branch == branch]
    ch = rv[rv.kind == P.KIND_CHANNEL]

    opts = ["신환 수", "바이럴", "채널별"]
    c1, c2 = st.columns([1.3, 1.7], vertical_alignment="bottom")
    with c1:
        what = st.segmented_control("무엇을 볼까요", opts, default="채널별" if CH != ALL_CH else "신환 수",
                                    key=f"tr_what_{CH}") or "신환 수"
    sel_ch = None
    if what == "채널별":
        ch_opts = ch.groupby("label").n.sum().sort_values(ascending=False)
        ch_opts = ch_opts[ch_opts > 0].index.tolist()
        with c2:
            sel_ch = st.selectbox("채널", ch_opts, key=f"tr_ch_{CH}",
                                  index=ch_opts.index(CH) if CH in ch_opts else None,
                                  placeholder="채널을 고르세요",
                                  format_func=lambda c: f"{c} (바이럴)" if c in P.VIRAL else c)
        if not sel_ch:
            cap("선택한 채널이 없어요.")

    with (st.container(border=True) if what != "채널별" else st.empty()):
        if what == "신환 수":
            card_head(f"월별 신환 추이 · {escape(who)}", "연도별 월 비교")
            series = hv.groupby("ym").patients.sum()
            year_table(series, "명")
        elif what == "바이럴":
            # 바이럴 채널을 골라서 보기 (처음엔 전부 선택)
            have = set(ch[ch.viral].label.unique())
            vopts = [c for c in P.VIRAL if c in have]
            kv = "tr_viral_sel"
            if kv not in st.session_state:
                st.session_state[kv] = list(vopts)
            st.session_state[kv] = [c for c in st.session_state[kv] if c in vopts]
            vsel_title = st.empty()
            b1, b2 = st.columns([5, 1], vertical_alignment="bottom")
            with b1:
                vsel = st.pills("바이럴 채널", vopts, selection_mode="multi", key=kv) or []
            with b2:
                if set(st.session_state.get(kv) or []) == set(vopts):
                    st.button("전체 해제", key="tr_viral_none", use_container_width=True,
                              on_click=lambda: st.session_state.update({kv: []}))
                else:
                    st.button("전체 선택", key="tr_viral_all", use_container_width=True,
                              on_click=lambda: st.session_state.update({kv: list(vopts)}))
            all_on = set(vsel) == set(vopts)
            st.session_state["_tr_viral_label"] = "바이럴 전체" if all_on else " + ".join(vsel)
            with vsel_title.container():
                card_head(f"월별 {'바이럴' if all_on else escape(' + '.join(vsel)) or '바이럴'} 유입 건수 · {escape(who)}",
                          "바이럴 채널 전체 (중복응답 포함)" if all_on else
                          ("고른 채널만 더한 응답 수 (중복응답 포함)" if vsel else "선택한 채널이 없어요"))
            if vsel:
                vir_n = ch[ch.label.isin(vsel)].groupby("ym").n.sum()
                year_table(vir_n, "건")
            else:
                cap("선택한 채널이 없어요.")
    if what == "바이럴" and st.session_state.get("tr_viral_sel"):
        vsel = st.session_state["tr_viral_sel"]
        with st.container(border=True):
            lab = st.session_state.get("_tr_viral_label", "바이럴")
            card_head(f"월별 {escape(lab)} 비율 · {escape(who)}",
                      f"{'바이럴' if lab == '바이럴 전체' else '고른 채널'} 응답 ÷ 전체 경로 응답 (%)")
            tot = ch.groupby("ym").n.sum()
            vir = ch[ch.label.isin(vsel)].groupby("ym").n.sum().reindex(tot.index, fill_value=0)
            rate = (vir / tot * 100).round(1)
            fig_series = rate
            # 비율은 소수점까지 보여야 해서 따로 그림
            fig = go.Figure()
            years = sorted({y // 100 for y in YMS})
            colors = year_colors(years)
            for i, yr in enumerate(years):
                months = [y % 100 for y in YMS if y // 100 == yr]
                vals = [float(fig_series.get(yr * 100 + m, 0)) for m in months]
                latest = yr == years[-1]
                fig.add_scatter(x=[f"{m}월" for m in months], y=vals, name=f"{yr}년",
                                mode="lines+markers+text" if latest else "lines+markers",
                                line=dict(width=3.5 if latest else 2.2, color=colors[i]),
                                text=[f"{v:.1f}%" for v in vals] if latest else None, textposition="top center",
                                cliponaxis=False,
                                hovertemplate=f"{yr}년 %{{x}}  %{{y:.1f}}%<extra></extra>")
            fig.update_layout(height=380, margin=dict(l=0, r=0, t=30, b=0), plot_bgcolor="#fff", paper_bgcolor="#fff",
                              font=dict(family="Noto Sans KR, sans-serif", size=13, color=INK),
                              legend=dict(orientation="h", y=1.12, x=0), hovermode="x unified",
                              xaxis=dict(categoryorder="array", categoryarray=[f"{m}월" for m in range(1, 13)],
                                         showgrid=False, fixedrange=True, range=[-0.5, 11.5]),
                              yaxis=dict(gridcolor="#F2F4F7", ticksuffix="%", fixedrange=True))
            st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})
    if sel_ch:
        with st.container(border=True):
            if st.session_state.get("tr_ch_mode") not in ("건수", "비율"):
                st.session_state["tr_ch_mode"] = "건수"
            h1_, h2_ = st.columns([5, 1.4], vertical_alignment="top")
            with h2_, st.container(key="kwunit_trch"):
                ch_mode = st.segmented_control("보기", ["건수", "비율"], key="tr_ch_mode",
                                               label_visibility="collapsed") or "건수"
            with h1_:
                card_head(f"{escape(sel_ch)} 유입 추이 · {escape(who)}",
                          "건수 · 연도별 월 비교" if ch_mode == "건수"
                          else "비율 = 그 달 유입경로 응답 중 이 채널 비중 (%) · 연도별 월 비교")
            series = ch[ch.label == sel_ch].groupby("ym").n.sum()
            if ch_mode == "비율":
                year_table(series, "%", denom=ch.groupby("ym").n.sum())
            else:
                year_table(series, "건")


# ── 검색키워드 ───────────────────────────────────────────────────────
KW_CAT_COLOR = {"브랜드(람스·365mc)": BLUE, "연관키워드": ORANGE, "시술·고민": "#DD2590", "부위": "#0E9384",
                "지역+검색": "#7A5AF8", "기타": "#98A2B3"}


def kw_chip(k, n, strong=False):
    bg, fg = ("#E3ECF7", "#1B4A80") if strong else ("#F2F4F7", INK)
    return (f'<span style="display:inline-flex;gap:4px;padding:3px 10px;border-radius:12px;font-size:13px;'
            f'margin:0 4px 4px 0;background:{bg};color:{fg}">{escape(str(k))}<b>{fmt(n)}</b></span>')


def kw_period_pop(key: str, tag: str, opts: list[int], color: str):
    """표 머리글: 위에 '기간 A' 이름, 아래에 누르면 시작·끝을 고르는 기간 칸."""
    s_, e_ = sorted((st.session_state[key + "_s"], st.session_state[key + "_e"]))
    lab = _span([s_, e_]) if s_ != e_ else ym_label(s_)
    st.markdown(f'<div style="font-size:12px;font-weight:700;color:{INK};margin:0 0 2px 2px;white-space:nowrap">'
                f'<span style="display:inline-block;width:8px;height:8px;border-radius:2px;background:{color};margin-right:5px"></span>'
                f'{tag}</div>', unsafe_allow_html=True)
    with st.popover(lab, use_container_width=True):
        st.selectbox("시작", opts, key=key + "_s", format_func=ym_label, on_change=_keep_order, args=(key, "s"))
        st.selectbox("끝", opts, key=key + "_e", format_func=ym_label, on_change=_keep_order, args=(key, "e"))


def kw_delta(n, pv) -> str:
    """증감: 반올림한 정수 %, 한 줄 색 글자 (▲ 18% / ▼ 34%), 비교값이 0이면 '신규'."""
    if not pv:
        return ('<span style="display:inline-block;padding:1px 8px;border-radius:10px;background:#F2F4F7;'
                f'color:{MUTED};font-size:12px;white-space:nowrap">신규</span>')
    d = round((n - pv) / pv * 100)
    up = d >= 0
    return (f'<span style="color:{"#067647" if up else "#B42318"};font-weight:700;white-space:nowrap">'
            f'{"▲" if up else "▼"} {abs(d):,}%</span>')


def kw_table(head, body: str, min_w=0, max_h=None, cols=None):
    st.markdown(
        f"""<style>
.kt {{ width:100%; border-collapse:collapse !important; border:none !important; font-size:14px; }}
.kt tr {{ border:none !important; }}
.kt th, .kt td {{ padding:0 12px; height:44px; border:none !important; border-bottom:1px solid #F2F4F7 !important;
                 text-align:right; font-variant-numeric:tabular-nums; vertical-align:middle; white-space:nowrap; }}
.kt td.l, .kt th.l {{ white-space:normal; }}
.kt thead th {{ background:#fff; color:{MUTED}; font-weight:600; font-size:12px; vertical-align:bottom; height:auto; padding:8px 12px; border-bottom:1px solid {LINE} !important; }}
.kt tbody th {{ font-weight:600; }}
.kt .l {{ text-align:left; }}
.kt tbody tr:hover td, .kt tbody tr:hover th {{ background:#F9FAFB; }}
</style><div style="overflow-x:auto{';max-height:%dpx;overflow-y:auto' % max_h if max_h else ''}">
<table class="kt" style="min-width:{min_w}px;table-layout:{'fixed' if cols else 'auto'}">{''.join(f'<col style="width:{c}%">' for c in cols) if cols else ''}{f'<thead><tr>{head}</tr></thead>' if head else ''}<tbody>{body}</tbody></table></div>""",
        unsafe_allow_html=True)


def render_keywords():
    if KM is None:
        if KW_ERR:
            st.error(f"검색키워드 파일을 읽지 못했어요: {KW_ERR}")
        else:
            st.info("검색키워드 데이터가 없어요. 관리자가 왼쪽 올리기 칸에 포털검색어 정리 파일이나 "
                    "'설문 제출 통계' 엑셀을 올리면 나와요.")
        return
    kyms = sorted(KM.ym.unique().tolist())
    KOPT = kyms[::-1]  # 최근 달이 맨 위
    ss = st.session_state
    # 기간 A·B: 표 머리글에서 직접 고름 (왼쪽 기간과는 따로). 처음엔 최근 해 1월~최근 달 vs 1년 전 같은 달
    ly = kyms[-1]
    a_s = ly // 100 * 100 + 1 if ly // 100 * 100 + 1 in kyms else kyms[0]
    defaults = {"kwA_s": a_s, "kwA_e": ly,
                "kwB_s": a_s - 100 if a_s - 100 in kyms else kyms[0],
                "kwB_e": ly - 100 if ly - 100 in kyms else kyms[0]}
    for key_, d in defaults.items():
        if ss.get(key_) not in KOPT:
            ss[key_] = d

    def span_of(t):
        s_, e_ = sorted((ss[t + "_s"], ss[t + "_e"]))
        return [y for y in kyms if s_ <= y <= e_]

    sel, prev = span_of("kwA"), span_of("kwB")
    if branch != ALL and branch not in set(KM.branch):
        alias = {v: f"{k}365mc" for k, v in KW.HOSPITAL_MAP.items()}.get(branch)
        st.info(f"{branch}{'(' + alias + ')' if alias else ''}의 검색키워드 데이터가 아직 없어요. "
                f"(지금 데이터가 있는 지점: {', '.join(sorted(KM.branch.unique()))} · 쓰는 파일: {KW_SRC})")
        return
    has_p = bool(prev)
    cmp_name, cmp_short = "비교 기간 B", "B"
    M_ = KM if branch == ALL else KM[KM.branch == branch]
    K_ = KK if branch == ALL else KK[KK.branch == branch]
    m, k = M_[M_.ym.isin(sel)], K_[K_.ym.isin(sel)]
    m_branches = m.branch.nunique()
    mp, kp = (M_[M_.ym.isin(prev)], K_[K_.ym.isin(prev)]) if has_p else (None, None)
    cur_lab, prev_lab = _span(sel), (_span(prev) if has_p else None)
    who = f"지점 {m_branches}곳" if branch == ALL else branch
    inflow, survey, written = int(m.inflow.sum()), int(m.survey.sum()), int(m.written.sum())
    p_inflow = int(mp.inflow.sum()) if has_p else 0
    p_survey = int(mp.survey.sum()) if has_p else 0
    n_kw = len(k)
    vc = k.kw.value_counts()
    vp = kp.kw.value_counts() if has_p else pd.Series(dtype=int)

    k1, k2, k3, k4 = st.columns(4)
    with k1, st.container(border=True, key="eqkw1"):
        kpi("검색키워드", fmt(inflow), "건", [f"{cur_lab} · {who}", delta_line(inflow, p_inflow).replace("전년 동기", cmp_name) if has_p else ""])
    with k2, st.container(border=True, key="eqkw2"):
        kpi(f"{KW_DENOM} 중 검색키워드 비율", f"{pct(inflow, survey):.1f}", "%",
            [f"{KW_DENOM} {fmt(survey)}{KW_DENOM_UNIT} 중", f"{cmp_name} {pct(p_inflow, p_survey):.1f}%" if has_p else ""])
    with k3, st.container(border=True, key="eqkw3"):
        kpi("검색어를 적은 응답", fmt(written if KW_BY_PERSON else n_kw), "건",
            [f"유입의 {pct(written if KW_BY_PERSON else n_kw, inflow):.0f}% · 체크만 {fmt(max(inflow - written, 0))}건",
             ("검색어 여러 개 적으면 검색어마다 한 번씩 셈" if KW_BY_PERSON
              else f"사이트(네이버·구글 등) {fmt(max(written - n_kw, 0))}건")])
    with k4, st.container(border=True, key="eqkw4"):
        if vc.empty:
            kpi("가장 많이 쓴 검색어", "-", "", ["적힌 검색어가 없어요"])
        else:
            kpi("가장 많이 쓴 검색어", escape(str(vc.index[0])), "",
                [f"{fmt(vc.iloc[0])}건 · 검색어 적은 응답의 {pct(vc.iloc[0], n_kw):.0f}%",
                 f"검색어 종류 {k.kw.nunique()}개"], BLUE)

    a, b = st.columns([1.3, 1])
    with a, st.container(border=True):
        TOPN_OPTS = [15, 30, 50, "전체"]
        if ss.get("kw_topn") not in TOPN_OPTS:
            ss["kw_topn"] = 15
        if ss.get("kw_topcat") not in ["전체 유형"] + KW.CATEGORIES:
            ss["kw_topcat"] = "전체 유형"
        th1, th2, th3 = st.columns([2.2, 1.3, 0.9], vertical_alignment="top")
        with th2:
            topcat = st.selectbox("유형", ["전체 유형"] + [c for c in KW.CATEGORIES if c != "기타" or (k.cat == "기타").any()],
                                  key="kw_topcat", label_visibility="collapsed")
        with th3:
            topn = st.selectbox("개수", TOPN_OPTS, key="kw_topn", label_visibility="collapsed",
                                format_func=lambda x: f"{x}개" if x != "전체" else "전체")
        with th1:
            card_head(f"검색어 순위 {'TOP ' + str(topn) if topn != '전체' else '전체'}"
                      + (f" · {topcat}" if topcat != "전체 유형" else ""), "띄어쓰기·오타만 다른 검색어는 하나로 묶음")
        h1, h2, h3, h4 = st.columns([28, 30, 26, 16], gap="small", vertical_alignment="bottom")
        h1.markdown(f'<div style="font-size:12px;font-weight:600;color:{MUTED};padding:0 0 8px 12px">#&nbsp;&nbsp;&nbsp;&nbsp;검색어</div>',
                    unsafe_allow_html=True)
        with h2:
            kw_period_pop("kwA", "기간 A", KOPT, BLUE)
        with h3:
            kw_period_pop("kwB", "비교 기간 B", KOPT, "#B9C3D0")
        h4.markdown(f'<div style="font-size:12px;font-weight:600;color:{MUTED};text-align:right;padding:0 12px 8px 0">증감</div>',
                    unsafe_allow_html=True)
        if not has_p:
            cap("비교 기간 B에 검색키워드 데이터가 없어서 비교는 빠져요.")
        vc_ = (k[k.cat == topcat].kw.value_counts() if topcat != "전체 유형" else vc)
        top = vc_ if topn == "전체" else vc_.head(int(topn))
        if top.empty:
            cap("기간 A에 적힌 검색어가 없어요.")
        else:
            mx = top.max()
            body = ""
            for i, (kw, n) in enumerate(top.items(), 1):
                row = (f'<td style="color:{MUTED}">{i}</td><th class="l">{escape(str(kw))}</th>'
                       f'<td class="l"><div style="display:flex;align-items:center;gap:8px">'
                       f'<div style="flex:1;height:10px;background:#F2F4F7;border-radius:5px">'
                       f'<div style="width:{n / mx * 100:.0f}%;height:10px;background:{BLUE};border-radius:5px"></div></div>'
                       f'<b style="width:40px;text-align:right">{fmt(n)}</b></div></td>')
                if has_p:
                    pv = int(vp.get(kw, 0))
                    row += f'<td style="color:{MUTED}">{fmt(pv)}</td><td>{kw_delta(n, pv)}</td>'
                else:
                    row += '<td></td><td></td>'
                body += f"<tr>{row}</tr>"
            kw_table(None, body, cols=(6, 22, 30, 26, 16), max_h=720 if len(top) > 15 else None)
    with b, st.container(border=True):
        card_head("검색어 유형", "검색어를 적은 응답 기준 · 어떤 생각으로 검색했는지")
        cc = k.cat.value_counts()
        cpv = kp.cat.value_counts() if has_p else pd.Series(dtype=int)
        html = ""
        for c in sorted(KW.CATEGORIES, key=lambda c_: -int(cc.get(c_, 0))):
            v = int(cc.get(c, 0))
            if not v and c == "기타":
                continue
            sh = pct(v, n_kw)
            ptxt = (f' <span style="color:{MUTED};font-size:12px">({cmp_short} {pct(int(cpv.get(c, 0)), len(kp)):.1f}%)</span>'
                    if has_p else "")
            html += (f'<div style="padding:8px 0;border-bottom:1px solid {LINE}">'
                     f'<div style="display:flex;justify-content:space-between;font-size:14px"><b>{c}</b>'
                     f'<span>{fmt(v)}건 · <b>{sh:.1f}%</b>{ptxt}</span></div>'
                     f'<div style="height:10px;background:#F2F4F7;border-radius:5px;margin-top:6px">'
                     f'<div style="width:{sh:.1f}%;height:10px;background:{KW_CAT_COLOR[c]};border-radius:5px"></div></div></div>')
        html += (f'<div style="margin-top:12px;margin-bottom:14px;font-size:12px;color:{MUTED};line-height:1.7">'
                 + "".join(f'<div><b style="color:{INK}">{c}</b> 예: {e}</div>' for c, e in KW.CAT_EXAMPLES.items())
                 + "</div>")
        st.markdown(html if n_kw else "적힌 검색어가 없어요.", unsafe_allow_html=True)

    def _word_counts(df, fn):
        c_ = {}
        for kw_, n_ in df.kw.value_counts().items():
            for w in fn(kw_):
                c_[w] = c_.get(w, 0) + int(n_)
        return pd.Series(c_, dtype=int).sort_values(ascending=False)

    def _bars_html(cur, prv, color, small=False):
        """막대 + 건수(기간 A) + 비교 기간 B 건수 + 증감"""
        mx = max(int(cur.max()), 1)
        fs, hh = (13, 8) if small else (14, 10)
        head = (f'<div style="display:grid;grid-template-columns:120px 1fr 44px 44px 64px;gap:10px;font-size:11px;'
                f'color:{MUTED};padding:0 0 4px"><span></span><span></span><span style="text-align:right">기간 A</span>'
                f'<span style="text-align:right">{"B" if has_p else ""}</span><span style="text-align:right">{"증감" if has_p else ""}</span></div>')
        rows = ""
        for w, v in cur.head(15).items():
            pv = int(prv.get(w, 0))
            rows += (f'<div style="display:grid;grid-template-columns:120px 1fr 44px 44px 64px;gap:10px;align-items:center;'
                     f'padding:4px 0;font-size:{fs}px"><b style="white-space:nowrap;overflow:hidden;text-overflow:ellipsis"'
                     f' title="{escape(str(w))}">{escape(str(w))}</b>'
                     f'<div style="height:{hh}px;background:#F2F4F7;border-radius:5px"><div style="width:{v / mx * 100:.0f}%;'
                     f'height:{hh}px;background:{color};border-radius:5px"></div></div>'
                     f'<b style="text-align:right">{fmt(v)}</b>'
                     f'<span style="text-align:right;color:{MUTED}">{fmt(pv) if has_p else ""}</span>'
                     f'<span style="text-align:right">{kw_delta(v, pv) if has_p else ""}</span></div>')
        return head + rows

    def _pair_counts(df, pair_fn, group, none_label):
        det, kws = {}, {}
        for kw_, n_ in df.kw.value_counts().items():
            for g_, d_ in pair_fn(kw_):
                if g_ == group:
                    lab_ = d_ or none_label.format(group)
                    det[lab_] = det.get(lab_, 0) + int(n_)
                    kws[kw_] = int(n_)
        return pd.Series(det, dtype=int).sort_values(ascending=False), kws

    def _detail_box(det, detp, kws, left_title, right_title="들어간 검색어"):
        """회색 상자: 왼쪽 세부 표(A · B · 증감), 오른쪽 검색어 목록"""
        rows = "".join(
            f'<tr><td style="padding:6px 0">{escape(str(w))}</td><td style="text-align:right;font-weight:700">{fmt(v)}</td>'
            f'<td style="text-align:right;color:{MUTED}">{fmt(int(detp.get(w, 0))) if has_p else ""}</td>'
            f'<td style="text-align:right">{kw_delta(v, int(detp.get(w, 0))) if has_p else ""}</td></tr>'
            for w, v in det.items())
        kl = "".join(
            f'<div style="display:flex;justify-content:space-between;gap:10px;padding:5px 0;border-bottom:1px dashed #EAECF0;'
            f'font-size:13px"><span>{escape(str(x))}</span><b>{fmt(n)}</b></div>'
            for x, n in sorted(kws.items(), key=lambda t: -t[1]))
        return (f'<div class="dbox" style="background:#F9FAFB;border-radius:0 0 10px 10px;padding:14px 16px 16px;display:flex;gap:22px;'
                f'margin:0 0 6px">'
                f'<div style="flex:1;min-width:0"><div style="font-size:12px;color:{MUTED};margin-bottom:4px">{left_title}</div>'
                f'<table style="width:100%;font-size:13px;border-collapse:collapse;font-variant-numeric:tabular-nums">'
                f'<tr style="color:{MUTED};font-size:11px"><td></td><td style="text-align:right">A</td>'
                f'<td style="text-align:right">{"B" if has_p else ""}</td><td style="text-align:right">{"증감" if has_p else ""}</td></tr>'
                f'{rows}</table></div>'
                f'<div style="flex:1;min-width:0"><div style="font-size:12px;color:{MUTED};margin-bottom:4px">{right_title}</div>'
                f'{kl or "–"}</div></div>')

    def _tabs(label, opts, key_):
        """부위 이름 / 지점 이름 탭 (밑줄 탭 모양)"""
        if ss.get(key_) not in opts:
            ss[key_] = opts[0]
        with st.container(key=f"kwtabs_{key_}"):
            return st.radio(label, opts, key=key_, horizontal=True, label_visibility="collapsed")

    def _region_card():
        """지점 탭 → 그 지점에 실제로 온 신환이 검색어에 적은 지역 (먼 지역도 그대로)"""
        def lab_(c_, s_):
            return f"{c_} (단독)" if s_ is None else f"{c_} · {s_}"

        def by_branch(df):
            tot, det, kws = {}, {}, {}
            for (br_, kw_), n_ in df.groupby(["branch", "kw"]).size().items():
                pr = KW.region_pairs(kw_)
                if not pr:
                    continue
                tot[br_] = tot.get(br_, 0) + int(n_)
                for c_, s_ in pr:
                    det.setdefault(br_, {})
                    det[br_][lab_(c_, s_)] = det[br_].get(lab_(c_, s_), 0) + int(n_)
                kws.setdefault(br_, {})[kw_] = int(n_)
            return tot, det, kws

        tot, det, kws = by_branch(k)
        _t, detp, _k = by_branch(kp) if has_p else ({}, {}, {})
        with st.container(border=True, key="eqkwregion"):
            card_head("어느 지역으로 검색했나", None)
            if not tot:
                cap("기간 A에 지역이 들어간 검색어가 없어요.")
                return
            opts = sorted(tot, key=lambda b_: -tot[b_])
            if branch in opts and ss.get("kw_region_pick") not in opts:
                ss["kw_region_pick"] = branch
            br = _tabs("지점", opts, "kw_region_pick") or opts[0]
            cur = pd.Series(det.get(br, {}), dtype=int).sort_values(ascending=False)
            st.markdown(_detail_box(cur, pd.Series(detp.get(br, {}), dtype=int), kws.get(br, {}),
                                    f"{escape(br)} 신환이 검색한 지역"), unsafe_allow_html=True)

    def _word_card(title, sub, fn, pair_fn, color, key_, none_label):
        """위: 부위 묶음 막대 / 아래: 부위 탭 + 회색 상자(세부 표 · 검색어 목록)"""
        cur = _word_counts(k, fn)
        prv = _word_counts(kp, fn) if has_p else pd.Series(dtype=int)
        if fn is KW.parts_of:  # 부위는 정해진 순서로 (복부 > 팔 > 허벅지 > 지방이식 > 얼굴 > 종아리)
            cur = cur.reindex([g for g in KW.PART_ORDER if g in cur.index])
        with st.container(border=True, key="eqkwpart"):
            card_head(title, None)
            if cur.empty:
                cap("기간 A에 해당하는 검색어가 없어요.")
                return
            st.markdown(_bars_html(cur, prv, color), unsafe_allow_html=True)
            pick = _tabs("부위", cur.index.tolist(), key_)
            if pick:
                det, kws = _pair_counts(k, pair_fn, pick, none_label)
                detp, _ = _pair_counts(kp, pair_fn, pick, none_label) if has_p else (pd.Series(dtype=int), {})
                st.markdown(_detail_box(det, detp, kws, f"{escape(pick)} 세부 부위"), unsafe_allow_html=True)

    w1, w2 = st.columns(2)
    with w1:
        _word_card("어떤 부위를 검색했나", "부위 6개로 묶음 · 유형과 상관없이",
                   KW.parts_of, KW.part_pairs, "#0E9384", "kw_part_pick", "{}")
    with w2:
        _region_card()

    with st.container(border=True):
        if ss.get("kw_unit") not in ("월별", "연도별"):
            ss["kw_unit"] = "월별"
        years_all = sorted({y // 100 for y in kyms}, reverse=True)
        if ss.get("kw_month_year") not in years_all:
            ss["kw_month_year"] = years_all[0]
        t1, t3, t2 = st.columns([4.2, 1.1, 1.4], vertical_alignment="top")
        with t2, st.container(key="kwunit"):
            unit = st.segmented_control("보기", ["월별", "연도별"], key="kw_unit",
                                        label_visibility="collapsed") or "월별"
        if unit == "월별":
            with t3:
                m_year = st.selectbox("연도", years_all, key="kw_month_year", label_visibility="collapsed",
                                      format_func=lambda y: f"{y}년")
        with t1:
            if unit == "월별":
                card_head("월별 많이 나온 검색어", f"{m_year}년 · 달마다 상위 5개 · 진한 칩이 그 달 1위")
            else:
                card_head("연도별 많이 나온 검색어", "해마다 상위 5개 · 진한 칩이 그 해 1위")
        if unit == "월별":
            grp = {ym: [ym] for ym in kyms[::-1] if ym // 100 == m_year}
            lab_of = ym_label
            col1 = "월"
            MM, KK2 = M_, K_
        else:
            years = sorted({y // 100 for y in kyms}, reverse=True)
            grp = {yr: [y for y in kyms if y // 100 == yr] for yr in years}

            def lab_of(yr):
                ms = [y % 100 for y in grp[yr]]
                part = "" if len(ms) == 12 else f" ({ms[0]}~{ms[-1]}월)"
                return f"{yr}년{part}"
            col1 = "연도"
            MM, KK2 = M_, K_
        body = ""
        for g_, months in grp.items():
            mm_ = MM[MM.ym.isin(months)]
            kk_ = KK2[KK2.ym.isin(months)]
            t = kk_.kw.value_counts().head(5)
            chips = "".join(kw_chip(kw, n, j == 0) for j, (kw, n) in enumerate(t.items())) or \
                f'<span class="kpi-sub">적힌 검색어 없음</span>'
            inf, sv = int(mm_.inflow.sum()), int(mm_.survey.sum())
            body += (f'<tr><th>{lab_of(g_)}</th><td><b>{fmt(inf)}</b></td>'
                     f'<td>{fmt(int(mm_.written.sum()) if KW_BY_PERSON else len(kk_))} <span style="color:{MUTED}">({pct(inf, sv):.1f}%)</span></td>'
                     f'<td class="l">{chips}</td></tr>')
        head = (f'<th style="width:{14 if unit == "연도별" else 10}%">{col1}</th><th style="width:11%">검색키워드</th>'
                '<th style="width:14%">응답 수 (비율)</th><th class="l">많이 나온 검색어 (건수)</th>')
        kw_table(head, body, min_w=760, max_h=640)
        # 표 아래 한 줄 정리
        if unit == "월별":
            scope_k, scope_lab = KK2[KK2.ym // 100 == m_year], f"{m_year}년"
        else:
            scope_k = KK2
            ys = sorted({y // 100 for y in kyms})
            scope_lab = f"{ys[0]}~{ys[-1]}년" if len(ys) > 1 else f"{ys[0]}년"
        top3 = scope_k.kw.value_counts().head(3)
        if not top3.empty:
            rank = " ".join(f'<b>{i}. {escape(str(kw))}</b> <span style="color:{MUTED}">({fmt(n)}건)</span>'
                            for i, (kw, n) in enumerate(top3.items(), 1))
            st.markdown(f'<div style="margin:12px 0 14px;font-size:15px;line-height:1.6">'
                        f'<span style="color:{MUTED}">›</span> {scope_lab} 제일 많이 나온 검색어 : &nbsp;{rank}</div>',
                        unsafe_allow_html=True)

    if branch == ALL:
        with st.container(border=True):
            card_head("지점별 검색키워드", "유입 많은 순 · 상위 검색어 3개")
            g = m.groupby("branch")[["inflow", "survey"]].sum().sort_values("inflow", ascending=False)
            gp = mp.groupby("branch").inflow.sum() if has_p else pd.Series(dtype=int)
            body = ""
            for br, r in g.iterrows():
                t = k[k.branch == br].kw.value_counts().head(3)
                chips = "".join(kw_chip(kw, n, j == 0) for j, (kw, n) in enumerate(t.items())) or \
                    f'<span class="kpi-sub">-</span>'
                row = f'<th class="l">{escape(br)}</th><td><b>{fmt(r.inflow)}</b></td>'
                if has_p:
                    pv = int(gp.get(br, 0))
                    row += f'<td style="color:{MUTED}">{fmt(pv)}</td><td>{kw_delta(r.inflow, pv)}</td>'
                row += f'<td>{pct(r.inflow, r.survey):.1f}%</td><td class="l">{chips}</td>'
                body += f"<tr>{row}</tr>"
            head = (f'<th class="l" style="width:12%">지점</th><th>유입<div class="kpi-sub">{cur_lab}</div></th>'
                    + (f'<th>{cmp_name}<div class="kpi-sub">{prev_lab}</div></th><th>증감</th>' if has_p else "")
                    + '<th>설문 중 비율</th><th class="l" style="width:42%">많이 나온 검색어</th>')
            kw_table(head, body, min_w=820)

    # ── 엑셀: 화면에 있는 표 전부 ──
    lab_a, lab_b = f"기간 A {cur_lab}", (f"비교 B {prev_lab}" if has_p else "비교 B")
    vpb = vp if has_p else pd.Series(dtype=int)

    def _rate(a_, b_):
        return round((a_ - b_) / b_ * 100) if b_ else None

    rank = pd.DataFrame([(i, kw_, KW.category(kw_), int(n_), int(vpb.get(kw_, 0)), _rate(int(n_), int(vpb.get(kw_, 0))))
                         for i, (kw_, n_) in enumerate(vc.items(), 1)],
                        columns=["순위", "검색어", "유형", lab_a, lab_b, "증감률(%)"])
    ccx = k.cat.value_counts()
    cpx = kp.cat.value_counts() if has_p else pd.Series(dtype=int)
    types = pd.DataFrame([(c, int(ccx.get(c, 0)), round(pct(int(ccx.get(c, 0)), n_kw), 1),
                           int(cpx.get(c, 0)), round(pct(int(cpx.get(c, 0)), len(kp)), 1) if has_p else None)
                          for c in sorted(KW.CATEGORIES, key=lambda c_: -int(ccx.get(c_, 0)))],
                         columns=["유형", lab_a, "비중(%)", lab_b, "B 비중(%)"])

    def _words_df(fn, col):
        a_ = _word_counts(k, fn)
        b_ = _word_counts(kp, fn) if has_p else pd.Series(dtype=int)
        rows_ = []
        for w in a_.index.union(b_.index):
            kws = k[k.kw.map(lambda x: w in fn(x))].kw.value_counts()
            rows_.append((w, int(a_.get(w, 0)), int(b_.get(w, 0)), _rate(int(a_.get(w, 0)), int(b_.get(w, 0))),
                          ", ".join(f"{x}({n})" for x, n in kws.items())))
        return (pd.DataFrame(rows_, columns=[col, lab_a, lab_b, "증감률(%)", "들어간 검색어(건수)"])
                .sort_values(lab_a, ascending=False))

    def _pairs_df(pair_fn, c1, c2, none_label):
        def cnt(df):
            c_ = {}
            for kw_, n_ in df.kw.value_counts().items():
                for g_, d_ in pair_fn(kw_):
                    key_ = (g_, d_ or none_label.format(g_))
                    c_[key_] = c_.get(key_, 0) + int(n_)
            return c_
        a_, b_ = cnt(k), (cnt(kp) if has_p else {})
        rows_ = [(g_, d_, a_.get((g_, d_), 0), b_.get((g_, d_), 0), _rate(a_.get((g_, d_), 0), b_.get((g_, d_), 0)))
                 for g_, d_ in set(a_) | set(b_)]
        return (pd.DataFrame(rows_, columns=[c1, c2, lab_a, lab_b, "증감률(%)"])
                .sort_values([c1, lab_a], ascending=[True, False]))

    def _branch_region_df():
        """지점(신환이 실제로 간 곳) × 검색어에 적은 지역"""
        def cnt(df):
            c_ = {}
            for (br_, kw_), n_ in df.groupby(["branch", "kw"]).size().items():
                for ci, sb in KW.region_pairs(kw_):
                    key_ = (br_, f"{ci} (단독)" if sb is None else f"{ci} · {sb}")
                    c_[key_] = c_.get(key_, 0) + int(n_)
            return c_
        a_, b_ = cnt(k), (cnt(kp) if has_p else {})
        rows_ = [(br_, rg, a_.get((br_, rg), 0), b_.get((br_, rg), 0), _rate(a_.get((br_, rg), 0), b_.get((br_, rg), 0)))
                 for br_, rg in set(a_) | set(b_)]
        return (pd.DataFrame(rows_, columns=["지점", "검색한 지역", lab_a, lab_b, "증감률(%)"])
                .sort_values(["지점", lab_a], ascending=[True, False]))

    def _by(df_m, df_k, keycol, keys, labf):
        out_ = []
        for g_ in keys:
            mm_ = df_m[df_m[keycol] == g_] if keycol != "ym" else df_m[df_m.ym.isin(g_ if isinstance(g_, list) else [g_])]
            kk_ = df_k[df_k[keycol] == g_] if keycol != "ym" else df_k[df_k.ym.isin(g_ if isinstance(g_, list) else [g_])]
            inf, sv = int(mm_.inflow.sum()), int(mm_.survey.sum())
            resp = int(mm_.written.sum()) if KW_BY_PERSON else len(kk_)
            t5 = kk_.kw.value_counts().head(5)
            out_.append((labf(g_), inf, resp, round(pct(inf, sv), 1), ", ".join(f"{x}({n})" for x, n in t5.items())))
        return pd.DataFrame(out_, columns=["구분", "검색키워드", "검색어 적은 응답", f"{KW_DENOM} 중 비율(%)", "많이 나온 검색어(건수)"])

    years_x = sorted({y // 100 for y in kyms}, reverse=True)
    monthly = _by(M_, K_, "ym", kyms[::-1], ym_label).rename(columns={"구분": "월"})
    yearly = _by(M_, K_, "ym", [[y for y in kyms if y // 100 == yr] for yr in years_x],
                 lambda g_: f"{g_[0] // 100}년").rename(columns={"구분": "연도"})
    branches = _by(m, k, "branch", m.groupby("branch").inflow.sum().sort_values(ascending=False).index.tolist(),
                   lambda b_: b_).rename(columns={"구분": "지점"})
    summary = pd.DataFrame([
        ("기간", cur_lab, prev_lab or "-"),
        ("지점", who, who),
        ("검색키워드", inflow, p_inflow if has_p else None),
        (f"{KW_DENOM} 수", survey, p_survey if has_p else None),
        (f"{KW_DENOM} 중 검색키워드 비율(%)", round(pct(inflow, survey), 1), round(pct(p_inflow, p_survey), 1) if has_p else None),
        ("검색어를 적은 응답", written if KW_BY_PERSON else n_kw, None),
        ("체크만", max(inflow - written, 0), None),
        ("가장 많이 쓴 검색어", vc.index[0] if not vc.empty else "-", vpb.index[0] if has_p and not vpb.empty else "-"),
        ("검색어 종류", k.kw.nunique(), kp.kw.nunique() if has_p else None),
    ], columns=["항목", "기간 A", "비교 기간 B"])
    detail = (k.assign(연월=k.ym.map(ym_label)).groupby(["연월", "branch", "cat", "kw"]).size()
              .rename("건수").reset_index().rename(columns={"branch": "지점", "cat": "유형", "kw": "검색어"}))
    kw_xlsx = to_xlsx({"요약": summary, "검색어 순위(전체)": rank, "검색어 유형": types,
                       "부위별": _words_df(KW.parts_of, "부위"),
                       "부위 세부": _pairs_df(KW.part_pairs, "부위", "적힌 부위", "{}"),
                       "지역별": _words_df(KW.regions_of, "지역"),
                       "지역 세부": _pairs_df(KW.region_pairs, "시·도", "구·동", "{} (단독)"),
                       "지점별 검색 지역": _branch_region_df(),
                       "월별": monthly, "연도별": yearly, "지점별": branches, "상세(연월·지점·검색어)": detail})
    kw_name = f"{CFG.FILE_PREFIX}_검색키워드_{who.replace(' ', '')}_{cur_lab.replace('~', '-')}.xlsx"
    st.download_button("검색키워드 엑셀 내려받기", kw_xlsx, file_name=kw_name, mime=XLSX_MIME, key="dl_kw_bottom")
    DL_SLOT.download_button("검색키워드 엑셀 내려받기", kw_xlsx, file_name=kw_name, mime=XLSX_MIME,
                            use_container_width=True, key="dl_kw_top")


# ── 탭 ───────────────────────────────────────────────────────────────
views = [("현황", render_overview if branch == ALL else render_branch),
         ("연도별 추이", render_trend),
         ("기간 비교", render_compare),
         ("검색키워드", render_keywords)]
# 검색키워드 데이터가 있으면 config와 상관없이 탭을 보여 줌
if not getattr(CFG, "SHOW_KEYWORDS", True) and KM is None:
    views = [v for v in views if v[0] != "검색키워드"]
# st.tabs는 화면 위쪽 내용이 조금만 달라져도(버튼 클릭 등) 첫 탭으로 돌아가는 문제가 있어서,
# 고른 메뉴를 session_state에 기억하는 가로 메뉴로 바꿈. 고른 화면만 그려서 더 빠름.
NAV = [v[0] for v in views]
if st.session_state.get("nav") not in NAV:
    st.session_state.nav = NAV[0]
with st.container(key="navbar"):
    picked_view = st.radio("화면", NAV, key="nav", horizontal=True, label_visibility="collapsed")
dict(views)[picked_view]()
