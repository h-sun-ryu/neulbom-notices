# 광주·전남 늘봄 공고 — 정적 웹 (GitHub Pages)

`광주·전남 늘봄 공고` 미니앱을 **GitHub Pages 정적 사이트**로 옮긴 패키지입니다.
서버 없이 `index.html` + `data/notices.json` + `data/yoy.json` 만으로 동작하고,
GitHub Actions 가 하루 두 번(06:00 · 12:00 KST) 공고를 새로 모아 데이터를 갱신합니다.

## 폴더 구성

```
web-export/                       ← 이 폴더를 저장소 루트로 올리면 됩니다
├─ index.html                     정적 웹 페이지 (미니앱 화면 그대로 + OG 메타태그)
├─ og-banner.png                  카카오톡·SNS 미리보기 배너 (1200×630)
├─ data/
│   ├─ notices.json               공고 목록(늘봄허브·신나는 방과후·전남 교육청) + 광주 학교 정보
│   └─ yoy.json                   미공고학교(작년 비교) 데이터
├─ scripts/
│   ├─ update_data.py             공고 수집·갱신 스크립트 (독립 실행)
│   ├─ seed_state.py              미니앱 SQLite → 초기 상태 시드 도구 (1회용)
│   └─ state/
│       ├─ historical.json        광주 학교 정보 · 26/25학년도 비교 데이터 · 전남 교육청 공고(시드)
│       └─ cache.json             공고별 상세(수업 요일·첨부 목록) · 첨부 일정 추출 캐시
└─ .github/workflows/refresh.yml  매일 06:00·12:00 자동 갱신 + Pages 배포
```

## 배포 정보 (현재)

- 저장소: <https://github.com/h-sun-ryu/neulbom-notices> (Public)
- 배포 주소: <https://h-sun-ryu.github.io/neulbom-notices/>
- Pages 소스: **GitHub Actions** (`build_type: workflow`), 워크플로 `.github/workflows/refresh.yml`
- Workflow permissions: **Read and write permissions** (워크플로가 갱신 데이터를 커밋·푸시)
- 첫 배포는 **Actions → 늘봄 공고 데이터 자동 갱신 · GitHub Pages → Run workflow** 로 수동 실행했고,
  이후로는 매일 06:00·12:00 KST 에 자동 실행됩니다.

처음부터 다시 배포하려면:

1. GitHub 에 새 공개 저장소를 만듭니다.
2. **이 폴더(`web-export/`)의 내용을 저장소 루트로** 올립니다.
   ```bash
   cd web-export
   git init
   git add -A
   git commit -m "광주·전남 늘봄 공고 정적 웹"
   git branch -M main
   git remote add origin https://github.com/h-sun-ryu/neulbom-notices.git
   git push -u origin main
   ```
3. 저장소 **Settings → Pages → Build and deployment → Source** 를 **GitHub Actions** 로 바꿉니다.
4. 저장소 **Settings → Actions → General → Workflow permissions** 를
   **Read and write permissions** 로 맞춥니다.
5. **Actions → 늘봄 공고 데이터 자동 갱신 · GitHub Pages → Run workflow** 를 한 번 실행합니다.
6. 배포 주소는 `https://h-sun-ryu.github.io/neulbom-notices/` 입니다.

## 카카오톡 미리보기 (OG)

`index.html` `<head>` 에 아래 메타 태그가 들어 있습니다(배포 주소 기준 **절대경로**).

```html
<meta property="og:title" content="광주·전남 늘봄 공고">
<meta property="og:description" content="광주·전남 늘봄 강사 모집공고를 한눈에 확인하세요.">
<meta property="og:type" content="website">
<meta property="og:url" content="https://h-sun-ryu.github.io/neulbom-notices/">
<meta property="og:site_name" content="광주·전남 늘봄 공고">
<meta property="og:locale" content="ko_KR">
<meta property="og:image" content="https://h-sun-ryu.github.io/neulbom-notices/og-banner.png">
<meta name="twitter:card" content="summary_large_image">
<meta name="twitter:image" content="https://h-sun-ryu.github.io/neulbom-notices/og-banner.png">
```

카카오톡에서 예전 미리보기가 캐시로 남아 있으면 카카오 디벨로퍼스
[Share Debugger](https://developers.kakao.com/tool/clear/og) 에서 캐시를 비워야 새 배너가 보입니다.

> 다른 계정·저장소 이름으로 옮기면 `index.html` 의 `og:url`·`og:image`·`twitter:image`·`canonical`
> 절대경로를 새 주소로 바꿔야 합니다.

## 자동 갱신 흐름

- 트리거: `cron: '0 21,3 * * *'` (UTC) = 매일 **06:00 · 12:00 KST**, 그리고 수동 `workflow_dispatch`
- `scripts/update_data.py` 가 하는 일
  1. 늘봄허브 `neulbomhub.kosac.re.kr` 학교별 요청 공고(광주 `R0500` · 전남 `R1300`,
     오늘−14일 ~ 오늘+60일) 목록을 페이지 단위로 수집
  2. 신나는 방과후 `after.gen.go.kr` (광주늘봄지원센터 늘봄학교 외부강사 구인, 2026-12-14 등록분부터) 수집
  3. 처음 보는 공고(또는 추출 규칙 버전이 바뀐 공고)만 상세 페이지 + 첨부파일(HWP·HWPX·PDF·DOCX 등)을 받아
     **서류접수 · 서류발표 · 면접 · 최종발표 · 수업 요일 · 대표 과목**을 뽑아 `scripts/state/cache.json` 에 저장
  4. `data/notices.json` · `data/yoy.json` 재생성 (미공고학교 비교의 `모집중/마감` 상태도 매번 오늘 날짜로 계산)
  5. 바뀐 내용이 있으면 워크플로가 `data/` 와 `scripts/state/` 를 커밋·푸시하고 Pages 로 배포
- 실패에 강함: 목록 수집이 실패하면 직전 `data/notices.json` 의 목록을 유지하고(갱신 시각도 그대로),
  한 실행에서 다 못 끝낸 공고는 다음 실행(6시간 뒤)에서 이어서 처리합니다.
- 페이지의 **마지막 자동 갱신** 표시는 `data/notices.json` 의 `updated_ts`(마지막으로 목록을 실제로 받은 시각)입니다.

### 로컬에서 직접 돌려보기

```bash
cd web-export
pip install requests lxml pymupdf pypdf openpyxl python-docx
python scripts/update_data.py            # 사이트에서 최신 공고 수집 → data/ 갱신
python scripts/update_data.py --offline  # 네트워크 없이 캐시만으로 data/ 다시 만들기

# 정적 페이지 미리보기
python -m http.server 8000               # → http://localhost:8000/
```

`update_data.py` 옵션: `--max-new` (한 번에 상세·첨부를 처리할 공고 수, 기본 40),
`--time-budget` (초, 기본 420), `--offline`.

### 초기 상태 다시 만들기 (필요할 때만)

`scripts/state/` 는 미니앱 `neulbom.sqlite3` 에서 한 번 시드한 값입니다.

```bash
python scripts/seed_state.py --sqlite /경로/neulbom.sqlite3
```

## 미니앱과 달라진 점

| 미니앱 | 정적 웹 |
|---|---|
| `api/load`·`api/yoy`·`api/fill` 서버 호출 | `data/notices.json`·`data/yoy.json` 파일을 읽음 |
| 카드 하단 첨부파일 다운로드 버튼 | **원문 공고 보기 ↗** 버튼 (늘봄허브/신나는 방과후/전남 교육청 원문 페이지로 이동) |
| 새로고침 버튼 → 서버에서 다시 수집 | 새로고침 버튼 → 정적 데이터 파일을 캐시 없이 다시 읽음 |
| `마지막 업데이트 · … 기준` | `마지막 자동 갱신: YYYY-MM-DD HH:MM` |
| 관심공고(찜)·배경변경(테마) | 그대로 브라우저 `localStorage` 에 저장 (기기별) |
