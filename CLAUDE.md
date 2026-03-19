# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## 실행

```bash
# 의존성 설치 (최초 1회)
pip install -r requirements.txt
python -m pywin32_postinstall -install   # COM 모듈 등록

# 앱 실행
python main.py

# 테스트용 PPTX/DOCX 파일 생성 (test/ 디렉토리에 샘플 파일도 있음)
python create_test_files.py
```

> Windows 전용 앱이다. `win32com`(pywin32)이 필요하므로 Windows + PowerPoint/한글 설치 환경에서만 동작한다.

## 아키텍처

PPT 슬라이드를 이미지로 렌더링하면서 도형 편집까지 가능한 PyQt5 스토리보드 뷰어.

```
main.py
  └─ MainWindow (ui/main_window.py)
       ├─ PptViewerPanel  (ui/ppt_viewer.py)   ← 왼쪽: 썸네일 + 큰 이미지
       ├─ DocViewerPanel  (ui/doc_viewer.py)   ← 오른쪽: 텍스트 뷰어 (QTextEdit)
       └─ ShapePropertiesDialog                ← 도형 삽입/편집 다이얼로그 (같은 파일)

core/
  ├─ ppt_extractor.py  — python-pptx 기반 텍스트/도형 추출·편집·저장
  ├─ ppt_renderer.py   — win32com으로 슬라이드→PNG 렌더링 (1920×1080 고정)
  ├─ word_handler.py   — python-docx 기반 Word 문서 로드/저장
  └─ hwp_handler.py    — win32com(HWP COM API)으로 HWP 문서 로드/저장

utils/
  └─ worker.py         — RenderWorker (전체 슬라이드), SingleSlideRenderWorker (단건 재렌더링)

test/                  — 실제 HWP/PPTX 샘플 파일 (수동 테스트용)
```

### 핵심 데이터 구조 — PptExtractor 캐시

`PptExtractor._slide_shapes`는 슬라이드별 shape 정보를 `(left, top, width, height, text, real_idx, depth)` 튜플 리스트로 캐시한다.

- **`real_idx`**: python-pptx의 `slide.shapes[real_idx]`에 대응. GroupShape 자식은 `real_idx = -1`이며 직접 편집 불가.
- **`depth`**: 그룹 중첩 깊이 (최상위 도형은 `0`). GroupShape 자식은 재귀적으로 flat하게 펼쳐서 저장됨.
- shape 추가/삭제 시 인덱스가 바뀌므로 반드시 `_refresh_slide_cache(slide_idx)`를 호출해야 한다. 모든 도형 수정 메서드(`update_shape_*`, `add_shape`, `delete_shape`)가 이 패턴을 따른다.

좌표계: EMU(English Metric Units)를 기본으로 사용하고, PNG 픽셀 좌표로 변환할 때 `RENDER_W/slide_width`, `RENDER_H/slide_height` 비율을 곱한다.

### 데이터 흐름 — PPT 열기

1. `MainWindow.open_ppt()` 호출
2. **메인 스레드**: `PptExtractor.load()` → python-pptx로 슬라이드 텍스트/도형 캐시 구축
3. **별도 스레드** (`RenderWorker`): `PptRenderer`가 win32com으로 슬라이드를 PNG로 렌더링
   - `slide_ready(int, str)` 시그널 → `PptViewerPanel.add_slide()` → 썸네일 점진 표시
   - `finished(list)` 또는 `error(str)` 시그널로 완료/오류 통보

### 데이터 흐름 — 도형 편집 후 재렌더링

도형 편집/삽입/삭제 → `PptExtractor`가 python-pptx 객체를 수정 + 캐시 갱신 → `_rerender_slide()` → 임시 pptx 저장 → `SingleSlideRenderWorker`가 해당 슬라이드만 다시 PNG 렌더링 → `PptViewerPanel.update_slide()` → 썸네일·큰 이미지 갱신. `_ppt_dirty` 플래그로 미저장 변경 추적.

### 데이터 흐름 — 문서 열기

`MainWindow.open_doc()`이 확장자를 보고 `WordHandler`(docx) 또는 `HwpHandler`(hwp)를 선택해 텍스트를 추출한 뒤 `DocViewerPanel.set_text()`로 전달한다. 문서 패널은 직접 편집 가능한 QTextEdit이며, 종료 시 원본 텍스트와 비교해 변경 여부를 판단한다.

### 검색 흐름

`MainWindow.on_search()` →
- `PptExtractor.search()` → 히트 슬라이드 0-based 인덱스 목록 → `PptViewerPanel.mark_search_hits()` (빨간 배경)
- `PptExtractor.search_with_boxes()` → 히트 shape의 PNG 좌표 → `PptViewerPanel.set_highlight_boxes()` (노란 오버레이)
- `DocViewerPanel.highlight_all()` → 노란 하이라이트 + 매칭 오프셋 목록 저장
- `DocViewerPanel.navigate_to(index)` → 현재 위치 빨간 배경, `ensureCursorVisible()`

문서 패널에서 텍스트를 드래그 선택하면 `text_selected` 시그널 → 자동으로 검색창에 반영 후 검색 실행.

## COM / 스레드 주의사항

- `RenderWorker.run()`과 `SingleSlideRenderWorker.run()` 시작/종료 시 반드시 `pythoncom.CoInitialize()` / `CoUninitialize()` 쌍 호출
- win32com에 전달하는 파일 경로는 반드시 `os.path.abspath()` 처리
- `PptRenderer`는 워커 스레드 내부에서만 생성·사용하고, 완료 후 `renderer.close()` 호출
- HWP 보안 모듈: `"SecurityModule"` → `"FilePathCheckerModuleExample"` 순서로 시도 (`hwp_handler.py`)
- `HwpHandler`는 앱 종료 시 `close()` → `Quit()` 호출 필요 (`MainWindow.closeEvent`)
- `PptExtractor`는 메인 스레드 전용 (python-pptx는 COM이 아니라 스레드 안전 이슈 없음), `PptRenderer`는 워커 스레드 전용 (COM 기반)

## 임시 파일

- `PptRenderer`와 `MainWindow` 각각 `tempfile.mkdtemp()`로 임시 디렉토리 생성
- 도형 편집 시 `_rerender_slide()`가 `self._tmp_dir`에 `render_temp.pptx`를 저장해 COM 렌더러에 전달
- `MainWindow.closeEvent()`에서 `shutil.rmtree()`로 정리

## UI 기능 참고

- 패널 분리/복원: `FloatingPanel`로 PPT/문서 패널을 독립 창으로 띄울 수 있음. 복원 시 `_splitter`에 재삽입
- 상하/좌우 배치 전환: `QSplitter` orientation 토글
- 종료 시 미저장 확인: PPT(`_ppt_dirty`)와 문서(원본 텍스트 비교) 각각 체크 후 저장/폐기/취소 선택
