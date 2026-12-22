"""검색키워드(포털검색어) 정리 파일 읽기.

파일: '람스지점_포탈검색어_지점별월별정리_2024-2026.xlsx' 같은 정리본 (시트 '상세 목록', '지점별 월별 검색어').
- 지점별 월별 검색어 → 지점·월마다 전체 설문 수, 포털검색 유입 건수(검색어 기재 + 미기재)
- 상세 목록        → 응답 한 줄마다 '묶음 검색어'

검색어 정리 규칙
- 네이버·구글 같은 사이트·앱 이름만 적은 응답은 검색어로 치지 않는다 (SITE_WORDS).
- 오타는 TYPO 로 합친다.
- 유형: 지역+검색 > 브랜드(람스·365mc) > 부위 > 시술·고민 > 기타 순서로 먼저 걸리는 것.
"""
from __future__ import annotations

import io
import re
import warnings

import openpyxl
import pandas as pd

import parser as P

warnings.filterwarnings("ignore", message="Workbook contains no default style")

BRANCH_MAP = {"ALL NEW 강남본점(신사)": "강남본점", "해운대 람스 스페셜센터": "해운대점", "교대점(서울병원)": "교대점"}

TYPO = {"다아어트": "다이어트", "디이어트": "다이어트", "네어버": "네이버", "자방제거": "지방제거", "자방추출": "지방추출", "림스": "람스", "라ㅁ": "람스", "네아버": "네이버", "네치버": "네이버", "넹브": "네이버"}

# 사이트·앱 이름(어디서 검색했는지)과 의미 없는 응답 → 검색어에서 뺌
SITE_WORDS = ["네이버", "naver", "구글", "google", "다음", "블로그", "지도", "chatgpt", "gpt", "지피티",
              "바비톡", "성예사", "인스타", "유튜브", "여우야", "검색", "당근", "인터넷", "ai", "konest"]
NOISE = {"/", "#", "ㅂ", "ㄹ", "제일 유명해서", "알고있음", "."}

REGIONS = ["강남", "신사", "영등포", "수원", "분당", "노원", "천안", "천호", "일산", "안양", "평촌", "범계", "신촌",
           "홍대", "청주", "해운대", "부천", "성신", "서현", "인계동", "동탄", "강서", "강동", "서울", "부산", "대구",
           "인천", "대전", "광주", "부평", "송도", "청라", "마포", "잠실", "목동", "신중동", "창원", "세종", "서면", "울산", "김해", "포항",
           # 2026.12 추가: 그 밖의 시·군과 동네 (동네는 아래 _REGION_NAME에서 시로 묶음)
           "전주", "제주", "김포", "파주", "고양", "용인", "성남", "화성", "평택", "오산", "안산", "시흥", "광명", "하남", "남양주",
           "의정부", "이천", "원주", "춘천", "강릉", "아산", "익산", "군산", "목포", "여수", "순천", "진주", "양산", "구미", "경주",
           "경산", "거제", "통영", "서초", "송파", "용산", "종로", "성수", "건대", "여의도", "왕십리", "광교", "판교", "위례", "미사",
           "다산", "운정", "배곧", "검단", "구월", "주안", "수성", "동성로", "둔산", "유성", "노은", "도안", "충장로", "센텀",
           "광안리", "남포", "연산동", "부전", "상동"]
BRAND = ["람스", "365", "mc", "함스", "람수"]
PART = ["허파고리", "골반", "다리", "뒷볼록", "심부볼", "승모근", "앞벅지", "뒷벅지", "힙라인", "샤넬라인", "윗배", "투턱", "볼살", "발목", "배파가리", "겨드랑이", "어깨", "허리", "팔", "허벅지", "이중턱", "복부", "뱃살", "배", "종아리", "얼굴", "옆구리", "승마살", "부유방",
        "러브핸들", "등", "턱", "무릎", "하체", "엉덩이", "가슴", "아랫배"]
# 연관키워드: 지방흡입·지방추출·지방주사 같은 '지방 시술' 검색어
FAT = ["지방", "지흡", "흡입", "추출", "분해", "dca", "hpl", "fat"]
# 시술·고민: 다이어트·체외충격파·고주파 같은 다른 시술·고민 검색어
TREAT = ["다이어트", "힙", "v라인", "브이라인", "빼프팅", "재수술", "초음파", "성형", "체외충격파", "고주파", "여유증", "카복시", "비만", "위고비", "마운자로", "삭센다", "셀룰라이트",
         "살", "체형", "브이올렛", "윤곽", "보톡스", "줄기세포", "시술", "클리닉", "병원", "주사", "슈링크", "인모드",
         "리프팅", "부종", "붓기", "탄력"]
CATEGORIES = ["브랜드(람스·365mc)", "연관키워드", "시술·고민", "부위", "지역+검색", "기타"]
CAT_EXAMPLES = {
    "브랜드(람스·365mc)": "람스, 무한람스, 팔뚝 람스, 365mc",
    "연관키워드": "지방흡입, 지방추출주사, 지방주사, 지방분해, 지흡",
    "시술·고민": "다이어트, 체외충격파, 고주파, 위고비, 비만",
    "부위": "팔뚝, 허파고리, 이중턱, 허벅지",
    "지역+검색": "수원 람스, 천안 지방흡입, 노원 다이어트",
}


def _key(k: str) -> str:
    return str(k).lower().replace(" ", "")


# 검색어에서 아예 빼는 말
DROP_WORDS = {"bbl", "베이저"}


# ── 검색어 다듬기 (모든 파일 형식에 똑같이) ─────────────────────────────
# 1) '네이버 람스 잘하는 곳', '네이버/대구 지방분해주사' → 어디서 검색했는지(사이트 이름)는 빼고 검색어만
_SITE_PREFIX = re.compile(r"^\s*(네이버|naver|구글|google|다음|유튜브|인스타그램|인스타)\s*(에서|으로|로|에)?\s*[/.,·:]*\s*", re.I)
# 2) '영화관에서 광고본거 생각나서 지방흡입 검색', '지방흡입 찾아보다 나옴' 같은 문장 → 핵심 검색어만
_SENTENCE = ("검색", "찾아", "나옴", "나와서", "보다가", "보다 ", "생각나서", "광고", "보고", "봤")
_CORE = ["지방흡입", "지방추출주사", "지방분해주사", "지방추출", "지방분해", "지방주사", "지흡", "무한람스", "람스", "365mc"]


def clean_kw(kw: str) -> str:
    t = re.sub(r"\s+", " ", str(kw)).strip()
    for a_, b_ in (("분햐", "분해"), ("흡읍", "흡입"), ("흡임", "흡입"), ("흡압", "흡입"), ("지방흠입", "지방흡입"),
                   ("이증턱", "이중턱")):  # 자주 나오는 오타
        t = t.replace(a_, b_)
    t2 = _SITE_PREFIX.sub("", t).strip(" /.,·")
    if t2 and t2 != t:
        t = t2
    # '다이어트 검색', '인천람스검색' → 끝에 붙은 '검색'은 뺌
    t3 = re.sub(r"\s*(을|를)?\s*(검색(했어요|했음|했다|함|해서|해봄|했)?|찾아봄|찾아봤어요)\s*$", "", t).strip()
    if t3:
        t = t3
    if any(w in t for w in _SENTENCE) and len(t.replace(" ", "")) >= 7:
        low = t.lower()
        for c in _CORE:
            if c in low.replace(" ", ""):
                return c
    return t


def unify_spacing(K: pd.DataFrame) -> pd.DataFrame:
    """띄어쓰기만 다른 검색어('인천람스' / '인천 람스')는 가장 많이 쓴 모양 하나로."""
    if K.empty:
        return K
    key = K.kw.map(_nk)
    best = K.assign(_k=key).groupby(["_k", "kw"]).size().reset_index(name="n") \
        .sort_values(["_k", "n"], ascending=[True, False]).drop_duplicates("_k").set_index("_k").kw
    K = K.assign(kw=key.map(best))
    K["cat"] = K.kw.map(category)
    return K


def is_site(k: str) -> bool:
    """사이트·앱 이름만 적었거나 의미 없는 응답(또는 빼기로 한 말)이면 True."""
    s = _key(k)
    if s in DROP_WORDS:
        return True
    if str(k).strip() in NOISE or not s:
        return True
    if category(k) != "기타":
        return False  # '네이버 람스'처럼 진짜 검색어가 같이 있으면 남김
    return any(w in s for w in SITE_WORDS)


def category(k: str) -> str:
    s = _key(k)
    if any(r in s for r in REGIONS):
        return "지역+검색"
    if any(b in s for b in BRAND):
        return "브랜드(람스·365mc)"
    if any(p in s for p in PART):
        return "부위"
    if any(f in s for f in FAT):
        return "연관키워드"
    if any(t in s for t in TREAT):
        return "시술·고민"
    return "기타"


def is_keyword_file(data: bytes) -> bool:
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True)
        return (("상세 목록" in wb.sheetnames and "지점별 월별 검색어" in wb.sheetnames)
                or ("묶음 기준" in wb.sheetnames and "전지점" in wb.sheetnames))
    except Exception:
        return False


# ── 지점별 시트 형식 (수술/지방흡입 검색키워드 정리) ───────────────────────
# 시트마다 한 지점: 줄 = 검색어, 칸 = '24.1월' 같은 월. 맨 위 두 줄은
# '검색어 적은 인원', '체크만 하고 검색어 안 씀'. 설문 수가 없어서 survey = 0 (앱에서 신환 수로 채움).
_SKIP_SHEETS = {"전지점", "지점별 합계", "묶음 기준"}


def _ym_short(v) -> int | None:
    m = re.match(r"\s*(\d{2}|20\d{2})\.(\d{1,2})월?", str(v or ""))
    if not m:
        return None
    y = int(m.group(1))
    return (y if y > 100 else 2000 + y) * 100 + int(m.group(2))


def load_by_branch_sheets(wb) -> tuple[pd.DataFrame, pd.DataFrame, dict]:
    M, K, alias = {}, [], {}
    if "묶음 기준" in wb.sheetnames:  # 실제로 적힌 표현 → 묶은 검색어
        for r in _rows(wb["묶음 기준"], ("묶은 검색어",)):
            kw = str(r.get("묶은 검색어") or "").strip()
            raw = str(r.get("실제로 적힌 표현 (인원)") or "")
            if not kw:
                continue
            alias.setdefault(_nk(kw), kw)
            for part in re.split(r",\s*(?![^()]*\))", raw):
                t = re.sub(r"\s*\(\d+\)\s*$", "", part).strip()
                if t:
                    alias[re.sub(r"\s+", " ", t)] = kw
                    alias.setdefault(_nk(t), kw)
    for ws in wb.worksheets:
        if ws.title in _SKIP_SHEETS:
            continue
        br = _branch(ws.title)
        if br in P.EXCLUDE_BRANCHES:
            continue
        head = None
        for row in ws.iter_rows(values_only=True):
            if head is None:
                if row and str(row[0] or "").strip() == "검색어":
                    head = [_ym_short(c) for c in row]
                continue
            name = str(row[0] or "").strip()
            if not name:
                continue
            for j, cell in enumerate(row):
                ym = head[j] if j < len(head) else None
                if not ym:
                    continue
                n = _num(cell)
                rec = M.setdefault((ym, br), {"written": 0, "check": 0})
                if name == "검색어 적은 인원":
                    rec["written"] += n
                elif name.startswith("체크만"):
                    rec["check"] += n
                elif n:
                    kw = clean_kw(TYPO.get(name, name))
                    if is_site(kw):
                        continue
                    K += [(ym, br, kw, category(kw))] * n
    Mdf = pd.DataFrame([(ym, br, 0, v["written"] + v["check"], v["written"]) for (ym, br), v in M.items()],
                       columns=["ym", "branch", "survey", "inflow", "written"])
    Kdf = pd.DataFrame(K, columns=["ym", "branch", "kw", "cat"])
    if Mdf.empty:
        raise ValueError("지점 시트에서 '검색어' 줄을 찾지 못했어요.")
    return Mdf.sort_values(["ym", "branch"]).reset_index(drop=True), unify_spacing(Kdf), alias


def _ym(v) -> int | None:
    m = re.match(r"\s*(20\d{2})\.(\d{1,2})", str(v or ""))
    return int(m.group(1)) * 100 + int(m.group(2)) if m else None


def _rows(ws, must: tuple[str, ...]):
    """제목 줄(must 글자가 다 들어간 줄)을 찾아 그 아래 줄을 {열 이름: 값}으로 돌려준다."""
    head = None
    for row in ws.iter_rows(values_only=True):
        cells = [str(c).strip() if c is not None else "" for c in row]
        if head is None:
            if all(any(m == c for c in cells) for m in must):
                head = cells
            continue
        yield dict(zip(head, row))


# 병원급 지점은 검색키워드 파일에 'OO365mc' 또는 'OO병원' 이름으로 나옴 → 대시보드 지점명으로 맞춤
HOSPITAL_MAP = {"서울": "교대점", "대구": "대구점", "대전": "대전점", "부산": "부산점", "인천": "인천점"}


def _branch(b) -> str:
    b = str(b or "").strip()
    if b in BRANCH_MAP:
        return BRANCH_MAP[b]
    # '서울365mc', '서울365mc병원', '대구병원' 같은 병원급 이름
    m = re.match(r"^\s*(서울|대구|대전|부산|인천)\s*(365\s*mc|병원)", b, re.I)
    if m:
        return HOSPITAL_MAP[m.group(1)]
    return b


def _num(v) -> int:
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return 0


def _nk(t: str) -> str:
    return re.sub(r"\s+", "", str(t)).lower()


def normalize(text: str, alias: dict) -> str:
    """원문 검색어 → 묶음 검색어. 정리 파일에서 배운 짝(alias)을 먼저 쓰고, 없으면 띄어쓰기만 정리."""
    t = re.sub(r"\s+", " ", str(text)).strip()
    if t in alias:
        return alias[t]
    k = _nk(t)
    if k in alias:
        return alias[k]
    return TYPO.get(t, t)


def load(data: bytes) -> tuple[pd.DataFrame, pd.DataFrame, dict]:
    """(M, K)
    M: ym, branch, survey(전체 설문 수), inflow(포털검색 유입), written(검색어 기재)
    K: ym, branch, kw(정리된 검색어), cat(유형)   ← 사이트 이름만 적은 응답은 빠짐
    alias: 원문 → 묶음 검색어 (월별 원본 파일의 검색어를 같은 이름으로 묶을 때 씀)
    """
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=False)
    if "묶음 기준" in wb.sheetnames and "전지점" in wb.sheetnames:
        return load_by_branch_sheets(wb)
    M = []
    for r in _rows(wb["지점별 월별 검색어"], ("지점", "월")):
        ym = _ym(r.get("월"))
        br = _branch(r.get("지점"))
        if not ym or not br or br in P.EXCLUDE_BRANCHES:
            continue
        w = _num(r.get("검색어 기재"))
        nw = _num(r.get("검색어 미기재(체크만)"))
        M.append((ym, br, _num(r.get("전체 설문 수")), w + nw, w))
    K, alias = [], {}
    for r in _rows(wb["상세 목록"], ("월", "지점")):
        ym = _ym(r.get("월"))
        br = _branch(r.get("지점"))
        kw = r.get("묶음 검색어")
        raw = r.get("검색어(원문)")
        if kw is not None and raw is not None and str(kw).strip():
            alias[re.sub(r"\s+", " ", str(raw)).strip()] = str(kw).strip()
            alias.setdefault(_nk(raw), str(kw).strip())
            alias.setdefault(_nk(kw), str(kw).strip())
        if not ym or not br or br in P.EXCLUDE_BRANCHES or kw is None or not str(kw).strip():
            continue
        kw = clean_kw(TYPO.get(str(kw).strip(), str(kw).strip()))
        if is_site(kw):
            continue
        K.append((ym, br, kw, category(kw)))
    M = pd.DataFrame(M, columns=["ym", "branch", "survey", "inflow", "written"])
    K = pd.DataFrame(K, columns=["ym", "branch", "kw", "cat"])
    if M.empty:
        raise ValueError("'지점별 월별 검색어' 시트에서 데이터를 찾지 못했어요.")
    return M, unify_spacing(K), alias


# ── 월별 원본 파일 ('설문 제출 통계' 엑셀, 응답자 한 줄씩) ─────────────────
# 포탈검색어 칸: '1' = 체크만, 글자 = 적어 준 검색어. 이름·주소 같은 개인정보는 읽지 않는다.
def _raw_header(ws):
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        cells = [str(c).strip() if c is not None else "" for c in row]
        if "지점" in cells and "일자" in cells and any("포탈검색" in c or "포털검색" in c for c in cells):
            return i, cells
        if i > 15:
            break
    return None, None


def is_raw_file(data: bytes) -> bool:
    try:
        ws = openpyxl.load_workbook(io.BytesIO(data), read_only=True).worksheets[0]
        return _raw_header(ws)[0] is not None
    except Exception:
        return False


def parse_raw(data: bytes) -> list[dict]:
    """[{ym, branch, survey, texts}] — texts: 포털검색을 고른 사람마다 적은 글자 ('' = 체크만)."""
    ws = openpyxl.load_workbook(io.BytesIO(data), read_only=True).worksheets[0]
    hi, head = _raw_header(ws)
    if hi is None:
        raise ValueError("'지점·일자·포탈검색어' 칸을 찾지 못했어요. 설문 제출 통계 파일이 맞는지 확인해 주세요.")
    ci_b, ci_d = head.index("지점"), head.index("일자")
    ci_p = next(i for i, c in enumerate(head) if "포탈검색" in c or "포털검색" in c)
    out: dict[tuple, dict] = {}
    for row in ws.iter_rows(min_row=hi + 2, values_only=True):
        br = _branch(row[ci_b] if len(row) > ci_b else "")
        m = re.match(r"\s*(20\d{2})-(\d{1,2})", str(row[ci_d] if len(row) > ci_d else ""))
        if not br or br == "합계" or not m:
            continue
        ym = int(m.group(1)) * 100 + int(m.group(2))
        rec = out.setdefault((ym, br), {"ym": ym, "branch": br, "survey": 0, "texts": []})
        rec["survey"] += 1
        v = row[ci_p] if len(row) > ci_p else None
        if v is None or str(v).strip() in ("", "0"):
            continue
        t = str(v).strip()
        rec["texts"].append("" if re.fullmatch(r"1(\.0)?", t) else t)
    if not out:
        raise ValueError("응답 줄을 찾지 못했어요.")
    return sorted(out.values(), key=lambda r: (r["ym"], r["branch"]))


def split_multi(t: str) -> list[str]:
    """'지방흡입, 람스' / '지흡/팔뚝' 처럼 여러 개 적은 검색어를 나눔."""
    parts = [p.strip() for p in re.split(r"[,/、\n]+|\s{2,}", str(t)) if p.strip()]
    return parts or [str(t).strip()]


def apply_raw(M: pd.DataFrame, K: pd.DataFrame, alias: dict, recs: list[dict], split: bool = False):
    """월별 원본에서 나온 지점·월은 정리 파일 값을 지우고 이것으로 바꾼다."""
    recs = [r for r in recs if r["branch"] not in P.EXCLUDE_BRANCHES]
    if not recs:
        return M, K
    keys = {(r["ym"], r["branch"]) for r in recs}
    keep_m = [(y, b) not in keys for y, b in zip(M.ym, M.branch)]
    keep_k = [(y, b) not in keys for y, b in zip(K.ym, K.branch)]
    m_rows, k_rows = [], []
    for r in recs:
        texts = r["texts"]
        written = sum(1 for t in texts if t)
        m_rows.append((r["ym"], r["branch"], r["survey"], len(texts), written))
        for t in texts:
            if not t:
                continue
            for t2 in (split_multi(t) if split else [t]):  # split: 검색어마다 한 번씩 (지방흡입 앱 정리 방식)
                kw = clean_kw(normalize(t2, alias))
                if is_site(kw):
                    continue
                k_rows.append((r["ym"], r["branch"], kw, category(kw)))
    M2 = pd.concat([M[keep_m], pd.DataFrame(m_rows, columns=M.columns)], ignore_index=True)
    K2 = pd.concat([K[keep_k], pd.DataFrame(k_rows, columns=K.columns)], ignore_index=True)
    return M2.sort_values(["ym", "branch"]).reset_index(drop=True), unify_spacing(K2)


# ── 부위·지역 단어 뽑기 (유형과 상관없이 검색어 안에 들어 있는 부위·지역) ──────────
# 부위는 크게 6개로 묶음 (위에서부터 먼저 걸리는 말 기준). '이식'이 들어가면 지방이식 하나로만 셈
PART_GROUPS = {
    "팔": ["팔뚝", "팔", "부유방", "뒷볼록", "승모근", "겨드랑이", "어깨", "등"],
    "허벅지": ["허벅지", "승마살", "앞벅지", "뒷벅지", "힙라인", "무릎", "샤넬라인", "하체", "다리", "엉덩이"],
    "복부": ["복부", "배", "뱃살", "윗배", "아랫배", "옆구리", "러브핸들", "허리"],
    "얼굴": ["얼굴", "이중턱", "투턱", "턱", "심부볼", "볼살", "브이라인", "v라인"],
    "지방이식": ["지방이식", "이식", "허파고리", "배파가리", "가슴", "골반"],
    "종아리": ["종아리", "발목"],
}
PART_ORDER = ["복부", "팔", "허벅지", "지방이식", "얼굴", "종아리"]  # 화면에 보이는 순서
_PART_WORDS = sorted(((w, g) for g, ws in PART_GROUPS.items() for w in ws), key=lambda x: -len(x[0]))
_REGION_ORDER = sorted(REGIONS, key=len, reverse=True)
# 세부 지역(동네·구) → 시·도. 여기 없는 지역 이름은 그 자체가 시·도 단위
REGION_PARENT = {
    # 서울
    "강남": "서울", "신사": "서울", "영등포": "서울", "노원": "서울", "천호": "서울", "신촌": "서울", "홍대": "서울", "성신": "서울",
    "강서": "서울", "강동": "서울", "마포": "서울", "잠실": "서울", "목동": "서울", "서초": "서울", "송파": "서울", "용산": "서울",
    "종로": "서울", "성수": "서울", "건대": "서울", "여의도": "서울", "왕십리": "서울",
    # 부산·대구·인천·광주·대전
    "서면": "부산", "해운대": "부산", "센텀": "부산", "광안리": "부산", "남포": "부산", "연산동": "부산", "부전": "부산",
    "수성": "대구", "동성로": "대구",
    "송도": "인천", "부평": "인천", "청라": "인천", "구월": "인천", "주안": "인천", "검단": "인천",
    "충장로": "광주",
    "둔산": "대전", "유성": "대전", "노은": "대전", "도안": "대전",
    # 경기 등
    "분당": "성남", "서현": "성남", "판교": "성남", "일산": "고양", "평촌": "안양", "범계": "안양", "인계동": "수원", "광교": "수원",
    "신중동": "부천", "상동": "부천", "동탄": "화성", "배곧": "시흥", "운정": "파주", "다산": "남양주", "미사": "하남", "위례": "성남",
}


def _find(words, order, names, k):
    s = _key(k)
    out = []
    for w in order:
        if w in s:
            nm = names.get(w, w)
            if nm not in out:
                out.append(nm)
            s = s.replace(w, " ")  # '이중턱' 뒤에 '턱'이 또 잡히지 않게
    return out


def parts_of(k: str) -> list[str]:
    """부위 묶음: '팔뚝 지방흡입' → ['팔'], '부산 팔 허벅지' → ['팔', '허벅지'], '가슴지방이식' → ['지방이식']"""
    s = _key(k)
    for r in _REGION_ORDER:  # '영등포'의 '등'처럼 지역 이름 안의 글자가 부위로 잡히지 않게
        s = s.replace(r, " ")
    if "이식" in s or "허파고리" in s or "배파가리" in s:
        return ["지방이식"]
    out = []
    for w, g in _PART_WORDS:
        if w in s:
            if g not in out:
                out.append(g)
            s = s.replace(w, " ")
    return out


def region_pairs(k: str) -> list[tuple[str, str | None]]:
    """[(시·도, 세부 지역)] — '유성 람스' → [('대전', '유성')], '대전 지흡' → [('대전', None)]"""
    s = _key(k)
    out = {}
    for w in _REGION_ORDER:
        if w in s:
            city = REGION_PARENT.get(w, w)
            sub = w if w != city else None
            if city not in out or (out[city] is None and sub):
                out[city] = sub
            s = s.replace(w, " ")
    return list(out.items())


def regions_of(k: str) -> list[str]:
    """시·도 단위: '부산지방흡입' → ['부산'], '송도 람스' → ['인천']"""
    return [c for c, _ in region_pairs(k)]


def part_pairs(k: str) -> list[tuple[str, str]]:
    """[(부위 묶음, 실제로 적힌 부위)] — '부유방 지흡' → [('팔', '부유방')]"""
    s = _key(k)
    for r in _REGION_ORDER:
        s = s.replace(r, " ")
    if "이식" in s or "허파고리" in s or "배파가리" in s:
        for w, _g in _PART_WORDS:  # 어느 부위에 이식했는지 (가슴, 골반, 엉덩이, 허파고리…)
            if w in s and w not in ("지방이식", "이식"):
                return [("지방이식", {"팔": "팔뚝"}.get(w, w))]
        return [("지방이식", "지방이식")]
    out = {}
    for w, g in _PART_WORDS:
        if w in s:
            out.setdefault(g, {"팔": "팔뚝"}.get(w, w))
            s = s.replace(w, " ")
    return list(out.items())
