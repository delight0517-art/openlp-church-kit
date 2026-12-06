# OpenLP Church Kit `v1.1.0`

교회 예배 방송 환경(Windows 듀얼 모니터 + PowerPoint/영상/가사 송출)에 맞게 **OpenLP 3.1.x**의 불편한 기본 동작과 크래시 원인을 해결하는 오픈소스 개선 키트입니다.

---

## 주요 기능 (v1.1.0)

1. **예배 중 대형 화면 로고 차단 (`logo hide on startup`)**
   - OpenLP 실행 시 보조 디스플레이(교회 대형 화면)에 큰 OpenLP 로고가 바로 뜨지 않도록 자동 설정합니다.
2. **원본 글꼴/레이아웃 보존 + 고속 캐시 슬라이드 처리 (`openlp_launcher`)**
   - OpenLP 내부의 불안정한 COM 프레젠테이션 플러그인(`0x80010108` 크래시 및 LibreOffice COM 프리징 원인)을 격리하고, 런처가 PowerPoint 원본 글꼴·서식을 그대로 보존해 `1280×720 JPG` 슬라이드로 빠르게 추출·캐싱(`%LOCALAPPDATA%\OpenLP_SlideCache`)합니다.
   - 한 번 연 PPT 파일은 캐시를 재사용해 재실행 시 즉시 열리며, 변환에 사용된 백그라운드 COM 프로세스는 PID 추적 후 즉시 정리되어 PowerPoint 앱(`F5` 슬라이드 쇼)을 방해하지 않습니다.
3. **바탕화면 아이콘 드래그 앤 드롭 실행**
   - 바탕화면의 `OpenLP.lnk` 아이콘 위로 **PPT(`.ppt`/`.pptx`), PDF, 영상(`.mp4` 등), 이미지, 또는 폴더 통째로** 끌어다 놓으면 OpenLP가 바로 실행되며 예배 순서에 자동 로드됩니다.
4. **중복 실행 충돌 방지**
   - 실행 전 멈춰 있는 `OpenLP` 프로세스 및 창 없는 유령 `POWERPNT` 프로세스를 자동 정리하여 중복 실행/COM 충돌을 방지합니다.
5. **0.5초 헤매기 방지(디바운스) + 0.3초 페이드 인/아웃**
   - 조종자 화면(`라이브` 패널)에서는 즉시 이동하고, 전체화면 출력은 0.5초 이내 빠른 이동 시 중간 슬라이드를 건너뛰고 **최종 선택한 슬라이드만 0.3초 페이드 인/아웃**으로 송출합니다.
   - `페이드_시간_설정.bat`을 실행해 페이드 시간과 디바운스 딜레이를 초 단위로 손쉽게 바꿀 수 있습니다.
6. **깔끔한 UI·글꼴·디버그 로깅**
   - 한국어 UI(`ko`), `Fusion` 스타일, `QT_FONT_DPI=88` + `FreeType` 폰트 렌더링, 4단 예배 패널 레이아웃을 적용합니다.
   - 문제 발생 시 `%APPDATA%\openlp\openlp.log` (`-l debug`)와 `launcher_debug.log`에 상세 로그가 기록됩니다.

---

## 설치 방법 (Windows)

### 방법 A: 단독 설치 프로그램 사용 (가장 쉬움, 권장)
1. **OpenLP 3.1.x**가 설치되어 있어야 합니다.
2. [Releases](https://github.com/delight0517-art/openlp-church-kit/releases/latest)에서 **`OpenLP-Church-Kit-Setup.exe`**를 내려받아 실행합니다.
3. **설치하기 (Install)** 버튼을 누르면 자동으로 OpenLP 경로를 찾아 적용합니다.
4. 완료 후 바탕화면의 **`OpenLP.lnk`** 아이콘을 실행하거나 PPT/폴더/영상을 아이콘 위로 끌어다 놓아 사용합니다.

### 방법 B: 소스/ZIP으로 직접 설치
1. 압축 해제 후 **`설치하기.bat`**을 더블클릭합니다.

### 페이드 / 딜레이 시간 바꾸기
- OpenLP 설치 폴더 안의 **`페이드_시간_설정.bat`**을 더블클릭하고 원하는 초 단위(예: `0.3`, `0.5`)를 입력합니다.

### 다크 테마 켜기 (선택)
- OpenLP 상단 메뉴 **`설정 → OpenLP 설정 → 일반 → UI 설정 → 인터페이스 테마`**에서 **`Default Dark`** 선택 후 재시작합니다.

---

## 복구(제거) 방법
- Windows **`설정 → 앱 → 설치된 앱`**에서 **OpenLP Church Kit**을 선택해 제거하거나, **`OpenLP-Church-Kit-Setup.exe`**를 다시 실행해 **제거하기 (Uninstall)** 버튼을 누릅니다. (수동 설치 시 **`제거하기.bat`** 실행)
- 원본 `display.js` / `display.css` / 기본 테마 백업(`.bak`), 레지스트리 백업(`openlp_registry_backup.reg`), 기본 `OpenLP.lnk` 바로가기로 원상 복구되고 설치된 보조 파일과 슬라이드 캐시가 정리됩니다.

## 라이선스
- MIT License ([LICENSE](LICENSE))
