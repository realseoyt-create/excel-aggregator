# 엑셀 취합 자동화

부서별로 제출된 월간 지출 엑셀 파일을 자동으로 읽어 전사 요약 리포트를 생성합니다.

## 사용법

```bash
pip install openpyxl

# 샘플 데이터 생성
python3 create_samples.py

# 취합 실행 (기본: input/ → output/summary.xlsx)
python3 aggregate.py

# 경로 직접 지정
python3 aggregate.py my_input/ my_output/report.xlsx
```

## 입력 형식

`input/` 폴더에 부서별 xlsx 파일을 넣습니다.  
파일명 첫 번째 `_` 앞이 부서명으로 인식됩니다.  
예: `개발팀_2025년6월_지출내역.xlsx`

| 날짜 | 담당자 | 항목 | 금액(원) | 비고 |
|------|--------|------|----------|------|

## 출력

`output/summary.xlsx` — 4개 시트:
- **전사 요약**: 부서별 합계 및 비율
- **항목별 요약**: 항목별 전사 합계
- **부서×항목**: 크로스탭
- **원본 데이터**: 전체 원본 레코드
