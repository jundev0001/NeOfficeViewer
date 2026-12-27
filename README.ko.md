# NeOfficeViewer (네오피스뷰어)

[English Documentation (README)](README.md)

**NeOfficeViewer**는 데스크톱(Windows, macOS, Linux)과 모바일(iOS, Android) 모두 지원하는(`isDesktopOnly: false`) **100% 오프라인 Obsidian 오피스·한글·TIFF 통합 뷰어 플러그인**입니다. 외부 서버 전송이나 Node.js/Electron 의존성 없이, 볼트 내 **Word, PowerPoint, Excel/CSV/TSV, 한글(HWP/HWPX), 다중 페이지 TIFF** 문서를 바로 열고, 수식 LaTeX 복사, 인라인 마크다운 임베드, 선택적 컴패니언 노트 생성, IndexedDB 기반 전체 텍스트 검색까지 한 번에 활용할 수 있습니다.

## 지원 파일 형식 (5개 패밀리, 총 22개 확장자)

| 형식 패밀리 | 지원 확장자 | 주요 기능 |
| --- | --- | --- |
| **Word 문서** | `.docx`, `.docm`, `.dotx`, `.dotm`, `.doc` | 페이지 보기/연속 보기 전환, 문서 임베드 폰트(`.odttf`/`.ttf`/`.otf`) 로드, 목차(Outline) 사이드바, OMML 수식 LaTeX 변환, OOXML 차트·SmartArt SVG 렌더링, 구형 바이너리 `.doc` 및 RTF 폴백 파서 |
| **PowerPoint 프레젠테이션** | `.pptx`, `.pptm`, `.ppsx`, `.potx`, `.potm`, `.ppt` | 지연 미디어 디코딩 기반 고속 열기, 가상화 썸네일 레일(`t`), 슬라이드 번호 점프(`g`), `Ctrl+Wheel` 줌, 집중 모드(`f`/`Esc`), 임베드·크로스플랫폼 폰트, OMML 수식·차트·복합 EMF/EMF+ 벡터 렌더링, 구형 `.ppt` 지원 |
| **Excel 및 표 데이터** | `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xls`, `.csv`, `.tsv` | 5만 행 이상 60fps 가상화 그리드, OOXML 셀 서식(폰트·배경색·테두리·테마색), 외부·내부 `#Sheet!Cell` 하이퍼링크, 열 너비 드래그 조절·더블클릭 자동 맞춤, 틀 고정, 병합 셀, 수식 입력줄, 합계/평균/개수 계산, UTF-8 / EUC-KR(CP949) CSV 자동 감지 |
| **한글 문서 (Hangul)** | `.hwp`, `.hwpx` | [`@rhwp/core`](https://github.com/edwardkim/rhwp) 오프라인 WebAssembly 엔진(인라인 gzip WASM 지연 초기화), 페이지 보기(SVG) + 연속 보기(리플로우 HTML), 한글 수식 스크립트 LaTeX 변환, 배포용 문서 및 암호 문서 지원 |
| **TIFF 이미지** | `.tif`, `.tiff` | 순수 JS `utif2` 디코더, 단일/다중 페이지 썸네일 레일, 맞춤/확대·축소/90° 회전, 해상도·DPI 메타데이터 표시, 현재 페이지 PNG 클립보드 복사 |

## 핵심 기능

### 1. LaTeX 수식 변환 및 클릭 복사
- Word/PowerPoint의 **OMML 수식**과 한글(HWP/HWPX)의 **한글 수식 스크립트**를 자동으로 `$...$` / `$$...$$` LaTeX 문법으로 변환합니다.
- 문서 내 수식이나 페이지 하단 수식 칩을 클릭하면 즉시 클립보드에 LaTeX 코드가 복사되어 Obsidian 노트에 바로 붙여넣을 수 있습니다.

### 2. 레거시 미디어·폰트 처리 및 보안 무해화(Sanitization)
- 문서 내부의 **TIFF, EMF/EMF+/EMZ**(복합 EMF+ 벡터 도형·변환·그래디언트·다중 이미지 포함), **WMF/WMZ, DIB/BMP, SVG** 이미지를 오프라인으로 직접 디코딩해 깨짐 없이 표시합니다.
- Word·PowerPoint 문서에 임베드된 폰트(`.odttf`, `.ttf`, `.otf`)를 자동 로드하고, 크로스플랫폼 로컬 폰트 별칭과 레거시 **Symbol / Wingdings / Webdings / MT Extra** 기호의 표준 유니코드 변환을 지원합니다.
- 매크로 포함 문서(`.docm`, `.dotm`, `.pptm`, `.potm`, `.xlsm`, `.xltm`)에서 **VBA 매크로**와 **ActiveX 컨트롤**, 외부 **추적 픽셀(Tracking Pixel)**을 제거하고 모든 HTML/SVG를 **DOMPurify**로 정화합니다. 활성 콘텐츠가 제거되면 툴바에 안전 처리 배지가 표시됩니다.
- ECMA-376 표준/Agile 암호화 OOXML 문서와 암호 설정된 HWP/HWPX 문서를 안전한 비밀번호 입력 모달로 열어볼 수 있습니다.

### 3. 60fps 가상화 Excel 그리드 & 한국어 CSV 자동 감지
- 50,000행 이상의 대형 스프레드시트도 뷰포트에 보이는 셀만 가상 렌더링해 60fps로 부드럽게 스크롤됩니다.
- 셀 선택 시 하단 상태바에 **합계(Sum), 평균(Avg), 개수(Count)**가 실시간 계산되며, 선택한 영역을 GFM 마크다운 표나 TSV로 즉시 복사할 수 있습니다.
- 국내 환경에서 자주 쓰이는 **EUC-KR(CP949) 인코딩 CSV/TSV**도 한글 깨짐 없이 자동 인식합니다.

### 4. `@rhwp/core` 오프라인 WebAssembly 한글 뷰어
- 별도 외부 프로그램이나 인터넷 연결 없이 번들된 `@rhwp/core` WebAssembly 모듈을 지연 압축 해제하여 `.hwp` (HWP 5.0 / 배포용 문서) 및 `.hwpx` 문서를 렌더링합니다.
- **페이지 보기(SVG)**: 원본 문서의 레이아웃과 쪽 구성을 그대로 재현하며 `IntersectionObserver` 기반으로 필요한 페이지만 렌더링합니다.
- **연속 보기(HTML)**: 화면 너비에 맞춰 본문·표·이미지와 클릭 복사 가능한 수식을 편안하게 읽을 수 있습니다.

### 5. 원본 종이 색상 기본 유지 + 스마트 다크 모드
- 기본적으로 원본 문서의 종이 색상(`#ffffff`)과 잉크 색상을 유지해 표 강조색·도형·차트가 왜곡되지 않습니다.
- 어두운 테마에서 눈의 피로를 줄이고 싶을 때는 툴바 버튼이나 명령어(**스마트 다크 모드 전환**)로 **스마트 다크 모드**를 켤 수 있으며, 문서 배경은 부드럽게 반전하면서도 사진·캔버스·SVG 차트의 색상은 원래대로 보존합니다.

### 6. 인라인 마크다운 임베드 (읽기 뷰 + CodeMirror 6 라이브 프리뷰)
마크다운 노트 안에 문서의 특정 슬라이드, 셀 범위, 제목 섹션, 페이지를 바로 임베드할 수 있습니다.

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

- `#subpath`를 생략하면 형식에 맞는 기본 위치(첫 번째 슬라이드, 첫 번째 시트, 1페이지)를 자동으로 표시합니다.
- **지연 렌더링(`IntersectionObserver`)**: 임베드가 많은 노트에서도 화면에 보이는 카드만 렌더링해 스크롤 성능을 유지합니다.
- **라이브 프리뷰 커서 인식**: 커서가 임베드 줄 밖으로 나가면 인라인 미리보기 카드로 렌더링되고, 커서를 임베드 줄로 옮기면 즉시 원본 `![[...]]` 마크다운 텍스트가 나타나 손쉽게 편집할 수 있습니다.
- **해당 위치로 열기**: 모든 임베드 카드 상단 바에는 파일명, 위치 배지(`#slide=3`, `#Sheet1!A1:F20` 등), 그리고 클릭 한 번으로 해당 위치로 바로 이동하는 **해당 위치로 열기** 버튼이 제공됩니다.

### 7. 사용자 선택형(Opt-In) 컴패니언 요약 노트 & 마크다운 내보내기
- 문서를 단순히 열람할 때는 볼트에 **어떠한 `.md` 파일도 자동 생성하지 않습니다**.
- 필요할 때만 툴바 버튼, 파일 탐색기 우클릭 메뉴(**컴패니언 마크다운 노트 생성** / **마크다운으로 내보내기**), 또는 명령어 팔레트에서 직접 실행합니다.
- 생성된 컴패니언 노트에는 YAML 프론트매터(`source`, `format`, `extracted`), 클릭 이동 가능한 목차 링크(`[[file.pptx#slide=1|Slide 1]]`), 추출된 본문·표, 그리고 `$...$` LaTeX 수식이 깔끔하게 정리됩니다.
- 지정된 `컴패니언 노트 저장 폴더`(비워 두면 원본 파일과 같은 폴더)에 이미 노트가 존재하면 기존 편집 내용을 덮어쓰지 않고 해당 노트를 바로 엽니다.

### 8. IndexedDB 기반 볼트 전체 텍스트 검색
- 명령어 팔레트 또는 왼쪽 리본 아이콘에서 **오피스 및 한글 문서 전체 검색**을 실행할 수 있습니다.
- 볼트 안에 캐시 파일이나 숨김 폴더를 남기지 않고 브라우저 **IndexedDB**에만 `path + mtime + size` 기준으로 증분 색인을 저장합니다.
- 변경되지 않은 파일은 재파싱을 건너뛰며, 암호로 잠긴 문서는 오류 없이 안전하게 건너뜁니다.
- 한글·영문 검색어를 즉시 매칭해 형식 배지(`PPTX`, `HWPX`, `XLSX` 등), 위치 배지(`Slide 3`, `Sheet2`, `Page 2`), 하이라이트된 스니펫을 보여 주고, 클릭 또는 `Enter` 키로 해당 문서의 정확한 위치로 점프합니다.

### 9. 유연한 확장자 충돌 방지 및 설정
- 설정 탭에서 형식별(`Word`, `PowerPoint`, `Excel`, `CSV/TSV`, `한글`, `TIFF`) 활성화 여부를 개별 제어할 수 있습니다.
- 다른 커뮤니티 플러그인이 `.csv`나 `.tif` 같은 일부 확장자를 이미 등록해 둔 경우에도 충돌한 확장자만 안전하게 건너뛰고 나머지 모든 확장자를 정상 로드합니다.

## 설치 방법

### Obsidian 커뮤니티 플러그인에서 설치 (권장)
1. Obsidian에서 **설정 → 커뮤니티 플러그인**을 엽니다.
2. **탐색**을 눌러 `NeOfficeViewer`를 검색합니다.
3. **설치** 후 **활성화**합니다.

### 수동 설치
1. [GitHub Releases](https://github.com/jundev0001/NeOfficeViewer/releases)에서 최신 릴리스의 `main.js`, `manifest.json`, `styles.css` 파일을 다운로드합니다.
2. 볼트 내 `.obsidian/plugins/ne-office-viewer/` 폴더를 생성하고 세 파일을 복사합니다.
3. Obsidian을 재시작한 뒤 **설정 → 커뮤니티 플러그인**에서 **NeOfficeViewer**를 활성화합니다.

## 개인정보 보호 및 오프라인 보장
- **외부 네트워크 통신 없음**: 문서 파싱, 복호화, 미디어 변환, WASM 실행, 전체 텍스트 색인이 모두 사용자 기기 내부에서 완결됩니다.
- **데스크톱·모바일 동일 지원**: Node.js 또는 Electron 런타임 API를 전혀 사용하지 않아 Windows, macOS, Linux, iOS, Android에서 동일하게 동작합니다.
- **한국어/영어 자동 현지화**: Obsidian 언어 설정에 맞춰 UI와 알림 메시지가 자동으로 전환됩니다.

## 개발 및 검증

```bash
npm ci
npm run check   # 타입 검사 + ESLint(경고 0개) + Vitest 통합 테스트 + 프로덕션 빌드
```

## 라이선스 및 오픈소스 고지

본 프로젝트는 [MIT 라이선스](LICENSE)를 따릅니다.

### 감사 인사
빠르고 완성도 높은 오픈소스 Rust/WebAssembly 아래한글(`.hwp` / `.hwpx`) 엔진을 만들어 공개해 주신 [**rhwp**](https://github.com/edwardkim/rhwp) (`@rhwp/core`, MIT 라이선스) 제작자 [Edward Kim](https://github.com/edwardkim) 님과 기여자분들께 깊이 감사드립니다. NeOfficeViewer의 오프라인 한글 문서 뷰어 기능은 `@rhwp/core`를 기반으로 동작합니다.

또한 NeOfficeViewer는 `docx-preview`, `@aiden0z/pptx-renderer`, `@file-viewer/ppt`, `@e965/xlsx`, `utif2`, `rtf.js`, `fflate`, `cfb`, `jszip`, `dompurify` 등의 오픈소스 소프트웨어를 포함하고 있으며, 상세한 라이선스 전문과 저작권 고지는 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)에서 확인할 수 있습니다.
