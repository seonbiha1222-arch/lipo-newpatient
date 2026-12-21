"""앱마다 다른 것만 여기에. (람스 앱 / 지방흡입 앱이 나머지 코드는 똑같이 씀)"""
BRAND = "365mc 지방흡입"              # 사이드바·로그인 화면 맨 위 작은 글자
TITLE = "지방흡입 신환 유입 대시보드"   # 사이드바·로그인 화면 제목
PAGE_TITLE = "지방흡입 신환 대시보드"   # 브라우저 탭 이름
FILE_PREFIX = "지방흡입"               # 내려받는 CSV 파일 이름 앞
BUCKET = "lipo-data"                  # Supabase 저장 공간 이름 (람스 앱과 따로)
SHOW_KEYWORDS = True                  # 검색키워드 탭
KW_BY_PERSON = True                   # 검색키워드: 분모는 신환 수, 여러 개 적은 검색어는 하나씩 나눠서 셈
