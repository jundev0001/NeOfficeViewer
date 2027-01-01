# NeOfficeViewer (네오피스뷰어)

[![Obsidian Community Plugin](https://img.shields.io/badge/Obsidian-Community%20Plugin-7C3AED?logo=obsidian&logoColor=white)](https://community.obsidian.md/plugins/ne-office-viewer)
[![GitHub Release](https://img.shields.io/github/v/release/jundev0001/NeOfficeViewer?color=2563EB)](https://github.com/jundev0001/NeOfficeViewer/releases)
[![Platforms](https://img.shields.io/badge/Platforms-Desktop%20%26%20Mobile-10B981)](#개인정보-보호-및-오프라인-보장)
[![Offline](https://img.shields.io/badge/Privacy-100%25%20Offline-0EA5E9)](#개인정보-보호-및-오프라인-보장)
[![License: MIT](https://img.shields.io/badge/License-MIT-F59E0B)](LICENSE)

[English Documentation (README)](README.md) · [Obsidian 커뮤니티 디렉터리](https://community.obsidian.md/plugins/ne-office-viewer) · [GitHub Releases](https://github.com/jundev0001/NeOfficeViewer/releases)

**NeOfficeViewer**는 옵시디언 데스크톱과 모바일에서 워드, 엑셀, 파워포인트, OpenDocument(`.odt`, `.odp`, `.ods`), RTF, 한글, TIFF 등 26개 파일 형식을 오프라인으로 엽니다. 쿼리 연산자로 여러 문서의 본문을 한 번에 검색하고, 슬라이드나 셀 범위를 노트에 임베드할 수 있습니다.

[![노트 안에서 2번 슬라이드와 표를 함께 보고 원본으로 이동하는 NeOfficeViewer 데모 영상을 확인하세요.](./docs/media/eclipse.webp)](https://github.com/jundev0001/NeOfficeViewer/raw/refs/heads/main/docs/media/eclipse.mp4)

[한국어 영상 · 20초 · 1080p 60fps MP4](https://github.com/jundev0001/NeOfficeViewer/raw/refs/heads/main/docs/media/eclipse.mp4) · [월식 관측회 예제 · ZIP](https://github.com/jundev0001/NeOfficeViewer/raw/refs/heads/main/docs/media/eclipse.zip)

압축을 옵시디언 보관함의 한 폴더에 풀고 **오피스 및 한글 문서 전체 검색** 명령으로 `월식`을 검색해 보세요.

---

## 왜 NeOfficeViewer인가요?

| 비교 항목 | NeOfficeViewer | 기존 오피스 뷰어 플러그인 |
| --- | --- | --- |
| **오프라인 개인정보 보호** | 100% 로컬 처리 — 외부 네트워크 통신·클라우드 프리뷰 없음, 순수 JS Brotli q11 + Base91 WASM 압축으로 `main.js` 약 4 MB (~24%) 경량화 | 외부 온라인 뷰어 iframe에 의존하는 경우 다수 |
| **데스크톱 · 모바일 지원** | Windows, macOS, Linux, iOS, Android 동일 지원 (`isDesktopOnly: false`), 한국어·영어·일본어·중국어 간체 4개 언어 UI | Node.js/Electron 의존으로 데스크톱 전용인 경우 많음 |
| **수식 처리** | Word/PPT OMML & 한글 수식 → LaTeX 자동 변환 및 **원클릭 복사** | 수식 깨짐, 누락, 또는 복사 불가 |
| **레거시 미디어 · 폰트** | **TIFF, EMF / EMF+ / EMZ, WMF / WMZ, DIB** 오프라인 디코딩 + 임베드 폰트(`.odttf`/`.ttf`/`.otf`) 및 Symbol/Wingdings 유니코드 정규화 | 이미지 누락, `?` 기호 깨짐, 폰트 대체 오류 |
| **대용량 엑셀/CSV** | 5만 행+ 60fps 가상화 그리드, OOXML·`.ods` 서식, 열별 고유값 필터 팝오버, 수식 바, 열 리사이즈, 실시간 합계/평균 | 대용량 시트 열람 시 UI 멈춤 |
| **아래한글 (HWP/HWPX)** | 오프라인 `@rhwp/core` WebAssembly 엔진 내장 + IndexedDB `parsed_cache` 무-WASM 콜드 스타트 페이지 보기 | 미지원 |
| **Obsidian 지식 연동** | 읽기 뷰·라이브 프리뷰 인라인 임베드, Ctrl/Cmd 호버 미리보기, 쿼리 연산자 지원 IndexedDB 전체 검색, 문서별 위치·배율·테마 기억, 분할 창 컴패니언 노트, 인쇄/PDF 최적화 | 단순 파일 뷰어이거나 볼트에 불필요한 파일 자동 생성 |

---

## 지원 파일 형식 (5개 패밀리, 총 26개 확장자)

| 형식 패밀리 | 지원 확장자 | 주요 기능 |
| --- | --- | --- |
| **Word 문서** | `.docx`, `.docm`, `.dotx`, `.dotm`, `.doc`, **`.rtf`**, **`.odt`** | 페이지 보기/연속 보기 전환, 변경 내용 추적 토글, 클릭 시 본문 앵커로 이동하는 접이식 `word/comments.xml` 검토 주석 패널, 인라인 목차(TOC)·개요 사이드바, 문서 임베드 폰트(`.odttf`/`.ttf`/`.otf`) 로드, OMML 수식 LaTeX 변환, OOXML 차트·SmartArt SVG 렌더링, IndexedDB `parsed_cache` 고속 재열람, 무의존성 오프라인 `.odt`·`.rtf` 및 구형 바이너리 `.doc` 파서 |
| **PowerPoint 프레젠테이션** | `.pptx`, `.pptm`, `.ppsx`, `.potx`, `.potm`, `.ppt`, **`.odp`** | 지연 미디어 디코딩 기반 고속 열기, 슬라이드 전체 보기 그리드(`Shift+G`), 가상화 썸네일 레일(`t`), 슬라이드 번호 점프(`g`), `Ctrl+Wheel`·터치 핀치 줌 및 스와이프 이동, 집중 모드(`f`/`Esc`)·전체 화면(`Shift+F`), 오프라인 `Copy PNG` 슬라이드 복사, 발표자 노트, 임베드·크로스플랫폼 폰트, OMML 수식·차트·복합 EMF/EMF+ 벡터 렌더링, 무의존성 오프라인 `.odp` 및 구형 `.ppt` 지원 |
| **Excel 및 표 데이터** | `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xls`, **`.ods`**, `.csv`, `.tsv` | 5만 행 이상 60fps 가상화 그리드, 열별 고유값 필터 팝오버, 읽기 전용 열 정렬·실시간 행 필터, RFC 4180 필터링 CSV 및 GFM 마크다운 복사, OOXML·`.ods` 셀 서식(폰트·배경색·테두리·테마색), 외부·내부 `#Sheet!Cell` 하이퍼링크, 열 너비 드래그 조절·더블클릭 자동 맞춤, 틀 고정, 병합 셀, 수식 입력줄, 합계/평균/개수 계산, 무의존성 오프라인 `.ods` 및 UTF-8 / EUC-KR(CP949) CSV 자동 감지 |
| **한글 문서 (Hangul)** | `.hwp`, `.hwpx` | [`@rhwp/core`](https://github.com/edwardkim/rhwp) 오프라인 WebAssembly 엔진(순수 JS Brotli q11 + Base91 압축 WASM), IndexedDB `parsed_cache` 기반 무-WASM 콜드 스타트 페이지 보기(SVG), 연속 보기(HTML) 이미지 PNG 복사 및 표 원클릭 GFM 마크다운 복사, 한글 수식 스크립트 LaTeX 변환, 배포용·암호 문서 지원 |
| **TIFF 이미지** | `.tif`, `.tiff` | 순수 JS `utif2` 디코더, 단일/다중 페이지 썸네일 레일, 페이지 번호 직접 점프, 맞춤/확대·축소/90° 회전, 좌우·상하 반전, 터치 스와이프·핀치 줌, 해상도·DPI 메타데이터 표시, 현재 페이지 PNG 클립보드 복사 |

---

## 핵심 기능

### 1. 보관함에서 검색하고 노트에 넣기

마크다운 노트 안에 문서의 특정 슬라이드, 셀 범위, 제목 섹션, 페이지를 바로 임베드할 수 있습니다(읽기 뷰 + CodeMirror 6 라이브 프리뷰).

```markdown
![[presentation.pptx#slide=3]]
![[presentation.pptx#slide=2-5]]
![[data.xlsx#Sheet1!A1:F20]]
![[data.xlsx#Sheet1]]
![[report.docx#Overview]]
![[document.hwp#page=2]]
![[document.hwpx#page=1]]
![[scan.tiff#page=2]]
```

- **라이브 프리뷰 커서 인식 & 호버 미리보기**: 커서가 임베드 줄 밖이면 미리보기 카드로 표시하고 커서를 옮기면 원본 `![[...]]` 텍스트를 편집할 수 있으며, `Ctrl` / `Cmd`를 누른 채 내부 오피스·한글 링크에 마우스를 올리면 실시간 팝오버 미리보기가 열립니다.
- **원클릭 위치 링크 & 출처 포함 인용 복사**: 열람 중인 문서에서 현재 위치 링크(`[[deck.pptx#slide=3]]`, `Shift` 클릭 시 임베드)나 출처가 포함된 `> [!quote]` 콜아웃을 클릭 한 번으로 복사합니다.
- **워밍 IndexedDB 파워 검색 & 활성 노트 링크 삽입**: 볼트에 캐시 파일이나 숨김 폴더를 남기지 않고 브라우저 **IndexedDB**에 워밍 색인 캐시와 메인 스레드 비차단 증분 색인(`path + mtime + size`)을 유지합니다. 형식 필터 칩과 쿼리 연산자(`"구문"`, `-제외`, `type:`, `ext:`, `path:`)로 결과를 좁히고, 결과 클릭으로 해당 위치로 바로 이동하거나 **링크 삽입** 버튼·`Shift+Enter`로 활성 노트에 `[[path#subpath]]` 링크를 즉시 삽입합니다.

뷰어에서 **Shift** 키를 누른 채 링크 아이콘을 클릭하면 임베드 링크가 복사됩니다. 노트에 붙여넣고 커서를 다음 줄로 옮기면 미리보기가 나타납니다. **해당 위치로 열기**를 누르면 원본으로 돌아갑니다.

### 2. 영구 콜드 스타트 캐시, 문서 상태 기억 및 인쇄/PDF 출력
- **IndexedDB `parsed_cache` 콜드 스타트 가속**: Word 파싱 결과를 캐시해 재열람 속도를 높이고, 한글 페이지 보기(SVG)는 **WASM을 초기화하지 않고도 콜드 스타트**로 바로 표시합니다(볼트 내 캐시 파일 미생성).
- **문서별 위치·배율·테마 기억 (`rememberDocumentState`)**: 문서를 다시 열 때 마지막 슬라이드·시트·페이지 위치, 확대 배율, 문서별 스마트 다크 모드 설정을 자동으로 복원합니다.
- **깔끔한 인쇄 및 PDF 저장**: 전용 `@media print` 스타일로 뷰어 UI를 숨기고, 가상화된 Excel 시트와 한글 페이지를 실체화해 인쇄 및 PDF 저장 결과를 정돈합니다.
- **접근성 툴바 및 단축키 모달**: 좁은 창에서도 키보드로 탐색 가능한 툴바 오버플로 메뉴를 제공하며, `?` 키로 뷰어 키보드 단축키 모달을 바로 열 수 있습니다.

### 3. 형식별 파워 도구 & LaTeX 수식 클릭 복사
- **LaTeX 수식**: Word/PowerPoint의 **OMML 수식**과 한글(HWP/HWPX)의 **한글 수식 스크립트**를 `$...$` / `$$...$$` LaTeX 코드로 자동 변환합니다. 수식이나 하단 수식 칩을 클릭하면 즉시 클립보드에 복사됩니다.
- **PowerPoint · ODP**: **슬라이드 전체 보기 그리드**(`Shift+G`), 슬라이드 번호 직접 점프(`g`), 썸네일 레일 토글(`t`), 발표자 노트, 오프라인 슬라이드 **Copy PNG** 복사, **집중 모드**(`f`/`Esc`) 및 **전체 화면**(`Shift+F`), 터치 스와이프·핀치 줌, 사진과 도표 색상을 보존하는 **스마트 다크 모드**를 지원합니다.
- **Word · ODT · RTF**: 페이지 보기와 연속 보기 전환, **변경 내용 추적** 표시 토글, 주석 클릭 시 해당 본문 위치로 바로 이동하는 앵커 점프, 인라인 목차(TOC) 및 개요 사이드바를 제공합니다.
- **TIFF · 한글**: TIFF 페이지 번호 점프, 좌우·상하 반전, 90° 회전, 터치 스와이프·핀치 줌을 지원하며, 한글 연속 보기에서는 본문 이미지를 바로 PNG로 복사할 수 있습니다.

### 4. 60fps 가상화 Excel·ODS 그리드 & 한국어 CSV 자동 감지
- 50,000행 이상의 대형 스프레드시트도 뷰포트에 보이는 셀만 가상 렌더링해 60fps로 부드럽게 스크롤되며, 무의존성 오프라인 `.ods`를 함께 지원합니다.
- OOXML 및 `.ods` 셀 서식(폰트, 테마 색상, 배경 채우기, 4면 테두리, 정렬, 줄바꿈), 틀 고정, 병합 셀, 클릭 가능한 외부·내부 `#Sheet!Cell` 하이퍼링크를 그대로 유지합니다.
- **열별 고유값 필터 팝오버**, 원본 파일을 건드리지 않는 열 헤더 정렬(오름차순/내림차순/원본)과 실시간 행 필터, 수식 입력줄 확인, 열 경계 드래그 리사이즈(더블클릭 자동 맞춤), 실시간 **개수/합계/평균/최소/최대** 계산을 지원합니다.
- 선택 영역 **GFM 마크다운 표 / TSV** 복사는 물론, 필터링된 표시 행만 **RFC 4180 CSV**로 복사(**필터된 CSV 복사**)할 수 있습니다.
- 국내 환경에서 자주 쓰이는 **EUC-KR(CP949) 인코딩 CSV/TSV**도 한글 깨짐 없이 자동 인식합니다.

### 5. 레거시 미디어·폰트 처리 및 보안 무해화(Sanitization)
- 문서 내부의 **TIFF, EMF/EMF+/EMZ**(복합 EMF+ 벡터 도형·변환·그래디언트·다중 이미지 포함), **WMF/WMZ, DIB/BMP, SVG** 이미지를 오프라인으로 직접 디코딩해 깨짐 없이 표시합니다.
- Word·PowerPoint 문서에 임베드된 폰트(`.odttf`, `.ttf`, `.otf`)를 자동 로드하고, 크로스플랫폼 로컬 폰트 별칭과 레거시 **Symbol / Wingdings / Webdings / MT Extra** 기호의 표준 유니코드 변환을 지원합니다.
- 매크로 포함 문서(`.docm`, `.dotm`, `.pptm`, `.potm`, `.xlsm`, `.xltm`)에서 **VBA 매크로**, **ActiveX 컨트롤**, 외부 **추적 픽셀**을 제거하고 모든 HTML/SVG를 **DOMPurify**로 정화합니다.
- ECMA-376 표준/Agile 암호화 OOXML 문서와 암호 설정된 HWP/HWPX 문서를 안전한 비밀번호 입력 모달로 열어볼 수 있습니다.

### 6. 사용자 선택형(Opt-In) 컴패니언 요약 노트 & 인용문 추가
- 문서를 단순히 열람할 때는 볼트에 **어떠한 `.md` 파일도 자동 생성하지 않습니다**.
- 필요할 때만 툴바 버튼(`Shift` 클릭 또는 **문서 옆에 컴패니언 노트 열기** 명령으로 분할 창에 함께 열기), 파일 탐색기 우클릭 메뉴(**컴패니언 마크다운 노트 생성** / **마크다운으로 내보내기**), 또는 명령어 팔레트에서 직접 실행합니다.
- **컴패니언 노트에 인용문 추가** 기능으로 출처 링크가 포함된 `> [!quote]` 콜아웃을 기존 메모를 덮어쓰지 않고 안전하게 덧붙일 수 있습니다.
- 기존 컴패니언 노트가 있으면 덮어쓰지 않고 바로 열어 사용자의 메모를 보호합니다.

### 7. 유연한 확장자 충돌 방지 및 설정
- 설정 탭에서 형식별(`Word`, `PowerPoint`, `Excel`, `CSV/TSV`, `한글`, `TIFF`) 활성화 여부를 개별 제어할 수 있습니다.
- 다른 플러그인이 `.csv`나 `.tif` 등을 이미 점유한 경우에도 충돌한 확장자만 안전하게 건너뛰고 나머지 확장자를 정상 로드합니다.

---

## 설치 방법

### Obsidian 커뮤니티 플러그인에서 설치 (권장)
1. Obsidian에서 **설정 → 커뮤니티 플러그인**을 엽니다.
2. **탐색**을 눌러 `NeOfficeViewer`를 검색하거나 [Obsidian 커뮤니티 디렉터리](https://community.obsidian.md/plugins/ne-office-viewer)에서 바로 엽니다.
3. **설치** 후 **활성화**합니다.

### 수동 설치
1. [GitHub Releases](https://github.com/jundev0001/NeOfficeViewer/releases)에서 최신 릴리스의 `main.js`, `manifest.json`, `styles.css` 파일을 다운로드합니다.
2. 볼트 내 `.obsidian/plugins/ne-office-viewer/` 폴더를 생성하고 세 파일을 복사합니다.
3. Obsidian을 재시작한 뒤 **설정 → 커뮤니티 플러그인**에서 **NeOfficeViewer**를 활성화합니다.

---

## 개인정보 보호 및 오프라인 보장
- **외부 네트워크 통신 없음**: 문서 파싱, 복호화, 미디어 변환, WASM 실행, 전체 텍스트 색인이 모두 사용자 기기 내부에서 완결됩니다.
- **경량 오프라인 번들**: 내장 한글 WebAssembly 바이너리에 순수 JS **Brotli q11 + Base91** 압축을 적용해 `main.js` 크기를 약 4 MB(~24%) 줄이면서도 네트워크 호출 없는 100% 오프라인 동작을 유지합니다.
- **검증된 재현 빌드**: 모든 릴리스 자산(`main.js`, `manifest.json`, `styles.css`)은 GitHub Actions에서 재현 빌드되며 GitHub 빌드 출처 증명(Attestation)이 포함됩니다.
- **데스크톱·모바일 동일 지원**: Node.js 또는 Electron 런타임 API를 전혀 사용하지 않아 Windows, macOS, Linux, iOS, Android에서 동일하게 동작합니다.
- **4개 언어 자동 현지화**: Obsidian 언어 설정에 맞춰 **영어(English)**, **한국어**, **일본어(日本語)**, **중국어 간체(简体中文)** UI와 알림 메시지가 자동으로 전환됩니다.

## 개발 및 검증

```bash
npm ci
npm run check   # 타입 검사 + ESLint(경고 0개) + Vitest 통합 테스트 + 프로덕션 빌드
```

아키텍처 안내, 오프라인·Obsidian Scorecard 준수 규칙 및 PR 체크리스트는 [CONTRIBUTING.md](CONTRIBUTING.md)를 참고하세요.

## 라이선스 및 오픈소스 고지

본 프로젝트는 [MIT 라이선스](LICENSE)를 따릅니다.

### 감사 인사
빠르고 완성도 높은 오픈소스 Rust/WebAssembly 아래한글(`.hwp` / `.hwpx`) 엔진을 만들어 공개해 주신 [**rhwp**](https://github.com/edwardkim/rhwp) (`@rhwp/core`, MIT 라이선스) 제작자 [Edward Kim](https://github.com/edwardkim) 님과 기여자분들께 깊이 감사드립니다. NeOfficeViewer의 오프라인 한글 문서 뷰어 기능은 `@rhwp/core`를 기반으로 동작합니다.

또한 NeOfficeViewer는 `docx-preview`, `@aiden0z/pptx-renderer`, `@file-viewer/ppt`, `@e965/xlsx`, `utif2`, `rtf.js`, `fflate`, `brotli`, `cfb`, `jszip`, `dompurify` 등의 오픈소스 소프트웨어를 포함하고 있으며, 상세한 라이선스 전문과 저작권 고지는 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)에서 확인할 수 있습니다.

사진은 [NASA / Michael DeMocker](https://www.nasa.gov/image-article/total-lunar-eclipse/)가 촬영했습니다.

영상 도구 모음 아이콘 · [Lucide](https://github.com/lucide-icons/lucide) ([license](./docs/media/lucide-license.txt))
