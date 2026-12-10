# MXKPCS 변경 및 배포 내역 — 2026-12-10

## 정밀분석 상세 화면

- XRF 측정 등록 시 이미 저장된 원본 파일을 정밀분석 상세 화면에서 다시 확인할 수 있도록 `기존 원본 열기` 버튼을 제공한다.
- 기존 원본이 확인된 측정 건에서는 XRF 원본 재업로드를 차단하여 SharePoint 문서 라이브러리의 중복 파일 생성을 방지한다.
- 기존 파일이 없는 레거시 측정 또는 원본 업로드 실패 건에만 `누락 원본 등록` 기능을 제공한다.
- `기존 원본 열기`는 SharePoint Excel 웹 뷰어를 새 탭으로 열며, 실제 저장 파일 `C-20.xls`로 동작을 확인했다.
- 정밀분석 성적서 PDF 업로드와 원소별 결과 입력 절차는 기존과 동일하다.

## 로컬 실행 환경

- 로컬 Vercel API 브리지가 원격 응답의 HTTP 상태와 허용된 응답 헤더를 그대로 전달하도록 개선했다.
- JSON뿐 아니라 사진과 문서 같은 바이너리 응답도 UTF-8 변환 없이 원본 바이트로 전달한다.
- `HEAD` 요청과 `Content-Type`, `Cache-Control`, `Content-Disposition`, `ETag`, `Last-Modified` 전달을 지원한다.
- 로컬 브리지 응답 파서 회귀 테스트 명령 `npm run test:local-bridge`를 추가했다.

## 검증

- `npm run test:trend` 통과
- `npm run test:files` 통과
- `npm run test:local-bridge` 통과
- `npm run build` 프로덕션 빌드 통과
- 로컬 UI 및 SharePoint API 브리지 HTTP 200 확인
- SharePoint Excel 웹 뷰어에서 기존 XRF 원본 표시 확인

## 반영 대상

1. GitHub 소스 저장소: `LeeSeolHwa123/MXKPCS`
2. GitHub 사내 서버 배포 저장소: `LeeSeolHwa123/MXKPCS-server-deploy`
3. Vercel 운영 프로젝트: `mxkpcs`
