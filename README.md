# 365mc 지방흡입 신환 유입 대시보드 (Streamlit)

람스 신환 대시보드와 **같은 코드**이고, `config.py`만 다릅니다.
(앞으로 람스 앱을 고치면 app.py · parser.py · auth.py · storage.py 를 그대로 가져와도 되고, config.py만 이 파일을 유지하세요.)

## 파일
```
app.py            화면
parser.py         엑셀 읽기 (람스와 같음)
auth.py           로그인·회원 관리 (람스와 같은 Supabase 회원 표를 씀)
storage.py        앱에서 올린 파일 저장 (Supabase 저장 공간 'lipo-data' — 람스와 따로)
config.py         이 앱 이름·저장 공간 (지방흡입용)
keywords.py       검색키워드 (지방흡입 앱에서는 탭을 숨김)
requirements.txt
data/2024, 2025, 2026   월별 '수술 신환조사' 엑셀 (24년 1월 ~ 26년 11월)
```

## 배포 (처음 한 번)
1. GitHub에 새 저장소를 만들고(예: lipo-inflow, Private) 이 폴더 안의 파일을 모두 올립니다.
2. share.streamlit.io → Create app → 그 저장소 · main · app.py
3. Advanced settings → Python 3.12, Secrets 에 람스 앱과 **똑같은 내용**을 넣습니다 ([admin], [supabase]).
4. Deploy

## 새 달 추가
- 앱: 관리자 로그인 → 왼쪽 '월별 신환조사 .xlsx 올리기' → 앱에 저장하기
- 또는 GitHub: data/2026/ 에 '26년 12월 수술 신환조사.xlsx' 처럼 올리기
