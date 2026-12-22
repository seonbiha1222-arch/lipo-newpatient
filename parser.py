"""람스 월별 신환조사 엑셀 → 분석용 표(DataFrame) 변환.

엑셀 한 파일 = 한 달. 지점마다 시트가 하나씩 있고, 시트 4행에
'지역 / 인원', '경로 / 인원', '바이럴 신환고객 / 인원' 머리글이 있다.
카페 이름은 '카페' 셀의 메모(코멘트)에 "여우야3 / 다이렉트1" 처럼 적혀 있다.
"""
from __future__ import annotations

import io
import re
from pathlib import Path

import openpyxl
import pandas as pd

# ── 설정 ────────────────────────────────────────────────────────────
# 화면에서 뺄 지점 (폐점 등)
EXCLUDE_BRANCHES = {"구리점"}

# 바이럴로 보는 유입 경로
# (엑셀의 '바이럴 신환고객' 칸에 들어가는 항목과 같게 맞춤. 2026년부터 AI검색 추가)
VIRAL = ["블로그", "포털검색어", "온라인추천", "카페", "인스타그램", "유튜브", "기타후기", "어플", "틱톡", "AI검색"]

# 표기 통일
BRANCH_MAP = {"안양평촌": "안양평촌점"}
CHANNEL_MAP = {
    "온라인광고(인스타그램, 유튜브광고 등)": "온라인광고",
    "신문, 잡지": "신문,잡지",
    "라디오 광고": "라디오광고",
    "아파트 관리비 광고": "아파트관리",
    "아파트관리광고": "아파트관리",
    "포탈검색어": "포털검색어",
    "엘리베이터 광고": "엘리베이터광고",
    "제휴, 협력기관": "제휴,협력기관",
    "제휴,협력업체": "제휴,협력기관",
    "맥미걸 방송": "맥미걸",
    "맥미걸방송": "맥미걸",
    "AI검색(GPT/제미나이/클로드)": "AI검색",
}
CAFE_MAP = {
    "멕마워": "멕마웨", "맥마웨": "멕마웨", "메이크마이웨딩": "멕마웨",
    "파룸": "파우더룸",
    "다이렉트": "다이렉트웨딩", "다이렉트웨딩카페": "다이렉트웨딩",
    "청라맘": "청라맘스", "청람맘스": "청라맘스", "청라맘카페": "청라맘스", "달콤한청라맘스": "청라맘스",
    "줌마렐라": "천안줌마렐라",
    "맘블리": "청주맘블리",
    "송도맘라운지": "송도맘",
}

SIDO = ["서울", "경기", "인천", "대전", "대구", "부산", "울산", "광주", "세종",
        "충북", "충남", "전북", "전남", "경북", "경남", "강원", "제주"]
SIDO_TYPO = {"보산": "부산", "겨기": "경기", "경감": "경남", "경부": "경북", "청북": "충북", "정북": "전북"}

KIND_REGION, KIND_CHANNEL, KIND_VIRAL = "region", "channel", "viral"


def _norm(s) -> str:
    return re.sub(r"\s+", " ", str(s)).strip()


def sido_of(region: str) -> str:
    for typo, real in SIDO_TYPO.items():
        if region.startswith(typo):
            return real
    for s in SIDO:
        if region.startswith(s):
            return s
    return "해외·기타"


def year_month_from_name(name: str, folder_year: int | None = None) -> tuple[int, int] | None:
    """'2024년 03월', '2025년01월', '26년 1월', '2025_12' 등에서 (연도, 월)을 찾는다.
    맥에서 압축한 파일은 한글이 풀어 쓴 글자(NFD)이거나 '#Ub144' 처럼 바뀌어 있어서 먼저 되돌린다."""
    import unicodedata
    name = re.sub(r"#U([0-9a-fA-F]{4})", lambda m_: chr(int(m_.group(1), 16)), str(name))
    name = unicodedata.normalize("NFC", name)
    m = re.search(r"(\d{2,4})\s*년\s*_?\s*(\d{1,2})\s*월", name)
    if not m:
        m = re.search(r"(20\d{2})[_\-. ]+(\d{1,2})(?!\d)", name)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        if y < 100:
            y += 2000
        if 1 <= mo <= 12:
            return y, mo
    m = re.search(r"(\d{1,2})\s*월", name)
    if m and folder_year:
        return folder_year, int(m.group(1))
    return None


# 카페 이름 묶기 (위에서부터 먼저 걸리는 것). 글자에 이 말이 들어 있으면 그 카페로 봄
CAFE_RULES = [
    (("멕마웨", "멬마웨", "맥마웨", "메이크마이", "매이크마이", "메이즈마이", "마이웨딩"), "멕마웨"),
    (("다이렉트", "다이랙트", "다렉", "다이엑트"), None),   # 아래에서 결혼준비 / 웨딩으로 나눔
    (("여우", "여유야"), "여우야"),
    (("여성시대",), "여성시대"),
    (("아띠아모", "아띠"), "아띠아모"),
    (("송도맘",), "송도맘"),
    (("청라맘", "청람맘", "달콤한청라"), "청라맘스"),
    (("파우더룸", "파의더룸", "파룸", "파워룸"), "파우더룸"),
    (("대구맘",), "대구맘"),                       # 대구맘 = 대구맘카페 = 대구맘까페
    (("대전세종", "대세맘"), "대세맘"),            # 대전세종 = 대전세종맘 = 대세맘
    (("모델나라", "뷰티나라"), "뷰티모델나라"),
    (("맘스캠프", "맘캠"), "맘스캠프"),
    (("일산아지매", "일지매"), "일산아지매"),
    (("검단", "검블리"), "검단맘"),                 # 검단맘 = 검단신도시맘카페 = 검단맘블리
    (("노은맘",), "노은맘카페"),
    (("지방흡입술로살뺀", "지방흡입으로살뺀", "지흡지살", "지살사", "지살자"), "지살사"),
    (("가아사", "가야사"), "가아사"),
    (("김행나",), "김행나"),
    (("시흥맘", "시맘수"), "시맘수"),               # 시맘수 = 시흥맘카페 = 시흥맘들의수다(방)
    (("맘스홀릭",), "맘스홀릭베이비"),             # 맘스홀릭 = 맘스홀릭베이비
    (("러브양산맘", "양산러브맘"), "러브양산맘"),    # 러브양산맘 = 양산러브맘카폐
    (("도담도담",), "도담도담맘"),
    (("줌마렐라",), "천안줌마렐라"),
    (("맘블리",), "청주맘블리"),
]
# 카페 이름이 아닌 응답 → '카페명 없음'
CAFE_NOT_NAME = {"네이버", "naver", "네이뱌", "네어버", "네이버카페", "다음", "다음카페", "모름", "기억안남", "받음", "차",
                 "결혼", "웨딩", "결혼카페", "카페", "까페", "무슨카페", "아니면", "결혼준비", "맘카페", "블로그", "인스타그램", "유투브", "당근",
                 "지방흡입", "다아어트", "카페후기글", "일산", "지방지", "후기", "ㅇ", "모르겠음", "검색"}
# 이 말이 들어 있으면 카페 이름이 아님 → '카페명 없음' (네이버검색, 댓글어디선가봤음, 모르겠어요 등)
CAFE_NOT_NAME_PART = ("검색", "댓글", "모르", "기억", "눈팅", "인기글")
# 카페가 아니라 앱 → 아예 뺌
CAFE_DROP = {"강남언니", "마실장", "마실장님"}
# 한 줄에 여러 카페를 적었을 때 따로 셀 수 있는 '알려진 카페' (위 규칙의 이름 + 아래)
CAFE_KNOWN = {to for _, to in CAFE_RULES if to} | {"다이렉트웨딩", "성예사", "씨씨앙", "지앤지", "논사모", "오늘체험단",
                                                  "레몬테라스", "혀니웨딩", "제이웨딩", "에브리웨딩", "달청맘", "해피돌싱"}


def cafe_name(name: str) -> str:
    k = re.sub(r"[\s._\-()?]+", "", str(name)).lower()
    if k in CAFE_DROP:
        return None
    if not k or k in CAFE_NOT_NAME or re.fullmatch(r"[ㄱ-ㅎㅏ-ㅣ]+", k):
        return "카페명 없음"
    for words, to in CAFE_RULES:  # '네이버 여우야'처럼 앞에 다른 말이 붙어도 카페 이름이 먼저
        if any(w in k for w in words):
            if to is None:  # 다이렉트 계열은 모두 같은 카페 (다이렉트웨딩 = 다이렉트결혼준비 = 다이렉트 = 다이렉트웨딩준비)
                return "다이렉트웨딩"
            return to
    if any(w in k for w in CAFE_NOT_NAME_PART) or k.startswith("네이버"):
        return "카페명 없음"
    return CAFE_MAP.get(name, CAFE_MAP.get(k, re.sub(r"\s+", "", str(name))))


def cafe_names(name: str) -> list[str]:
    """한 줄에 카페를 여러 개 적었으면 카페마다 따로 ('성예사 강남언니 여우야' → ['성예사', '여우야']).
    알려진 카페가 2개 이상 나올 때만 나누고, 아니면 줄 전체를 카페 하나로 봄."""
    name = re.sub(r"검단\s*맘\s*블리", "검단맘블리", str(name))  # '검단 맘블리'는 카페 하나
    tokens = [t for t in re.split(r"[\s.·,/&+]+", name) if t]
    if len(tokens) > 1:
        found = []
        for t in tokens:
            nm = cafe_name(t)
            if nm in CAFE_KNOWN and nm not in found:
                found.append(nm)
        if len(found) >= 2:
            return found
    nm = cafe_name(name)
    return [] if nm is None else [nm]


def parse_cafe_memo(text: str | None) -> list[tuple[str, int]]:
    """'여우야4\\n다이렉트 1\\n' → [('여우야', 4), ('다이렉트', 1)]"""
    if not text:
        return []
    out = []
    # '대구맘365'는 카페 이름 (대구맘3651 = 대구맘365 1명, 대구맘365 1 = 1명, 대구맘 365 = 1명)
    text = re.sub(r"대구맘\s*365\s*(\d+)?", lambda m_: f"대구맘{m_.group(1) or 1}", text)
    # 숫자 바로 뒤에 글자가 붙은 경우(365mc, 365블로그)는 인원수가 아니라 이름의 일부
    for name, n in re.findall(r"([^\d\n/,]+?)\s*(\d+)(?![A-Za-z가-힣])", text):
        name = name.strip(" -·:")
        if not name:
            continue
        n = int(n)
        if n == 365:  # '대구맘 365' 처럼 365(병원 이름)를 같이 적은 경우 → 1명
            n = 1
        for nm in cafe_names(name):  # 강남언니 등 카페가 아닌 앱은 빠짐, 여러 카페는 카페마다 n건
            out.append((nm, n))
    return out


def parse_workbook(src, year: int, month: int):
    """한 달 파일 → (rows, heads, cafes, fixes) 리스트."""
    wb = openpyxl.load_workbook(src)  # 메모를 읽으려면 read_only가 아니어야 함
    rows, heads, cafes, fixes = [], [], [], []
    for ws in wb.worksheets:
        title = _norm(ws.title)
        if "바이럴" in title and "유입" in title:
            continue  # 요약 시트
        branch = BRANCH_MAP.get(title, title)

        # 머리글(4행 근처)에서 열 위치 찾기
        cols, hdr_row = {}, None
        for r in range(1, 8):
            found = {}
            for c in ws[r]:
                v = _norm(c.value or "")
                if v == "지역" and KIND_REGION not in found:
                    found[KIND_REGION] = c.column
                elif v == "경로":
                    found[KIND_CHANNEL] = c.column
                elif v.startswith("바이럴"):
                    found[KIND_VIRAL] = c.column
            if KIND_CHANNEL in found:
                cols, hdr_row = found, r
                break
        if not cols:
            continue

        # 신환 수: C2 '신환51명' (가끔 '신원'으로 오타)
        head = None
        for cell in (ws.cell(2, 3), ws.cell(2, 2), ws.cell(2, 4)):
            m = re.search(r"(\d+)\s*명", str(cell.value or ""))
            if m:
                head = int(m.group(1))
                break

        memo_by_kind = {}
        for kind, col in cols.items():
            r = hdr_row + 1
            region_sum = 0
            while r <= ws.max_row:
                lab = ws.cell(r, col).value
                n = ws.cell(r, col + 1).value
                if lab is None or _norm(lab) == "":
                    break
                lab = _norm(lab)
                if isinstance(n, (int, float)):
                    if kind == KIND_CHANNEL:
                        lab = CHANNEL_MAP.get(lab, lab)
                    rows.append((year, month, branch, kind, lab, int(n)))
                    if kind == KIND_REGION:
                        region_sum += int(n)
                    if lab == "카페" and ws.cell(r, col).comment is not None:
                        memo_by_kind[kind] = ws.cell(r, col).comment.text
                r += 1
            if kind == KIND_REGION:
                if head is None:
                    head = region_sum
                elif region_sum > head:
                    # 지역별 인원 합계가 맨 위 신환 수보다 많을 수는 없으므로 맨 위 칸 오타로 보고 합계를 쓴다
                    fixes.append((year, month, branch, head, region_sum))
                    head = region_sum

        memo = memo_by_kind.get(KIND_VIRAL) or memo_by_kind.get(KIND_CHANNEL)
        for name, n in parse_cafe_memo(memo):
            cafes.append((year, month, branch, name, n))
        heads.append((year, month, branch, head or 0))
    return rows, heads, cafes, fixes


def load(files: list[tuple[str, object, int | None]]):
    """files: [(파일이름, 경로나 바이트, 폴더연도)] → (records, heads, cafes, log).

    같은 연·월 파일이 여러 개면 목록에서 나중 것이 이긴다(업로드가 폴더보다 우선).
    """
    picked: dict[tuple[int, int], tuple[str, object]] = {}
    log = []
    for name, src, fy in files:
        ym = year_month_from_name(name, fy)
        if not ym:
            log.append(f"연·월을 못 찾아 건너뜀: {name}")
            continue
        picked[ym] = (name, src)

    R, H, C = [], [], []
    for (y, m), (name, src) in sorted(picked.items()):
        try:
            data = io.BytesIO(src) if isinstance(src, (bytes, bytearray)) else src
            r, h, c, fx = parse_workbook(data, y, m)
        except Exception as e:  # 깨진 파일 하나 때문에 전체가 멈추지 않게
            log.append(f"읽기 실패: {name} ({e})")
            continue
        R += r
        H += h
        C += c
        for fy_, fm, fb, was, now in fx:
            if fb not in EXCLUDE_BRANCHES:
                log.append(f"보정: {fy_}.{fm:02d} {fb} 신환 {was}명 → {now}명 (시트 맨 위 칸이 지역별 인원 합계보다 작아서 합계로 바꿈)")

    rec = pd.DataFrame(R, columns=["year", "month", "branch", "kind", "label", "n"])
    heads = pd.DataFrame(H, columns=["year", "month", "branch", "patients"])
    cafes = pd.DataFrame(C, columns=["year", "month", "branch", "cafe", "n"])
    if EXCLUDE_BRANCHES:
        rec = rec[~rec.branch.isin(EXCLUDE_BRANCHES)]
        heads = heads[~heads.branch.isin(EXCLUDE_BRANCHES)]
        cafes = cafes[~cafes.branch.isin(EXCLUDE_BRANCHES)]
    rec = rec.copy()
    rec["sido"] = [sido_of(l) if k == KIND_REGION else None for k, l in zip(rec.kind, rec.label)]
    rec["viral"] = rec.kind.eq(KIND_CHANNEL) & rec.label.isin(VIRAL)
    return rec.reset_index(drop=True), heads.reset_index(drop=True), cafes.reset_index(drop=True), log


def files_in_folder(folder: str | Path) -> list[tuple[str, object, int | None]]:
    """data/2024/*.xlsx 형태의 폴더를 읽어 load()에 넘길 목록을 만든다."""
    out = []
    for p in sorted(Path(folder).rglob("*.xlsx")):
        if p.name.startswith("~$"):
            continue  # 엑셀 임시파일
        fy = int(p.parent.name) if p.parent.name.isdigit() and len(p.parent.name) == 4 else None
        out.append((p.name, str(p), fy))
    return out
