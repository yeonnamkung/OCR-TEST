# OCR_V2

파일(이미지, PDF, Office, HWP, HWPX)을 올리면 텍스트를 돌려주는 ASP.NET Core(.NET 8) 웹 API. 이미지·PDF는 Tesseract(한글+영어), 그 외는 파일 안의 글자를 직접 읽습니다.

- [설치 가이드](docs/설치가이드.md) — Windows·Linux 설치, 설정, 빌드
- [사용 설명서](docs/사용설명서.md) — 웹 화면, API, 오류 코드

소스는 `src/OcrApi`, 한글·영어 언어 데이터는 `tessdata`에 있습니다.
