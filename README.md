# 알라딘 베스트셀러 엑셀 추출기

알라딘 Open API를 사용해 **카테고리별 베스트셀러 200권**을 조회하고 엑셀(.xlsx)로 저장하는 데스크톱 프로그램입니다.

## 기능

- 국내도서 / 외국도서 / 전자책 몰 선택
- 4,800여 개 카테고리 검색·선택
- 베스트셀러 최대 200권 조회 (API 페이지 자동 수집)
- 미리보기 테이블 표시
- 엑셀 저장: 순위, 도서명, 저자, 출판사, 출간일, 정가, 판매가, 세일즈포인트, 평점, ISBN13, 카테고리, 알라딘 링크

## 실행 방법

### 1. 의존성 설치 및 실행 (Windows)

`run.bat` 더블클릭

또는

```bash
pip install -r requirements.txt
python main.py
```

### 2. 알라딘 TTBKey 발급

1. [알라딘 OpenAPI 안내](https://blog.aladin.co.kr/openapi/6695306) 방문
2. 마이페이지 → OpenAPI 신청 (승인 1~2일 소요)
3. 발급된 TTBKey를 프로그램 상단에 입력 후 「키 저장」

## 파일 구조

```
aladin_bestseller_exporter/
├── main.py               # GUI 메인 (tkinter)
├── aladin_client.py      # 알라딘 API 클라이언트
├── excel_export.py       # 엑셀 저장 모듈
├── categories.py         # 카테고리 CSV 로더
├── config.py             # 설정(API 키) 저장/불러오기
├── aladin_categories.csv # 알라딘 카테고리 분류 데이터
├── requirements.txt      # 의존성
└── run.bat               # Windows 실행 스크립트
```

## 요구사항

- Python 3.9 이상
- requests
- openpyxl

## 출처

도서 DB 제공: [알라딘 인터넷서점](https://www.aladin.co.kr)
