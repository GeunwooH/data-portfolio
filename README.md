# PDF·엑셀·데이터 정리 / Korean subtitles

공개 데이터로 만든 before/after 작업 사례 7건과 가상 자료 사례 3건입니다: https://geunwooh.github.io/data-portfolio/

- A. PDF 표 → 엑셀 + 검산 시트 (국가데이터처 2024 인구주택총조사 보도자료)
- B. 양식이 다른 CSV 3개 취합 (World Bank 인구 데이터, CC BY 4.0)
- C. 공개 웹 목록 → 엑셀 리포트 (books.toscrape.com)
- D. 31초 영어 영상 → 한국어 SRT (VOA Learning English, public domain)
- H. 월별 출생등록 CSV 12개 → 한 통합 문서 (행정안전부, CP949)
- I. 입찰 결과 PDF → 엑셀 (IBK서비스 공개 개찰결과표)
- J. 영어 영상 → 한국어·영어 자막 트랙 MP4 (VOA Learning English, public domain)
- E·F·G. 가상 자료: CSV 합치기·중복 제거, 월별 시트 12개 → 보고서, 영수증 스캔 → 지출 표

결과 파일은 `samples/`에 있습니다. 설치 없이 브라우저에서 돌려 보는 페이지: [PDF 표 → 엑셀](https://geunwooh.github.io/data-portfolio/demo/), [엑셀·CSV 합치기](https://geunwooh.github.io/data-portfolio/merge/) (파일은 업로드되지 않습니다).

도구는 MIT 라이선스로 공개했습니다: [pdf2xlsx-checksum](https://github.com/GeunwooH/pdf2xlsx-checksum) (검산 시트, 시험한 정확도와 스캔본 한계, 빈 검산 템플릿 포함), [xlmerge-checksum](https://github.com/GeunwooH/xlmerge-checksum).

## English

Before/after samples built from public data (cases A-D, H-J) plus three synthetic ones (E-G), with every input and output file downloadable: https://geunwooh.github.io/data-portfolio/#en

- Browser tools, nothing uploaded: [PDF table to Excel](https://geunwooh.github.io/data-portfolio/demo/) and [merge Excel/CSV files](https://geunwooh.github.io/data-portfolio/merge/), each with a checksum sheet.
- What the checksum sheet proves, and two cases where it said OK and was still wrong: [A checksum sheet for PDF-to-Excel and CSV merges](https://dev.to/geunwooh/a-checksum-sheet-for-pdf-to-excel-and-csv-merges-5fbg).
- The articles on the site are Korean with an English summary at the end.
- Ordering from outside Korea: [Contra](https://contra.com/s/7ARNssZQ-pdf-tables-to-clean-excel-with-a-checksum-sheet), see [order page](https://geunwooh.github.io/data-portfolio/order/#en).
