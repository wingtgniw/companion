import os
import shutil
import tempfile

from PyQt5.QtWidgets import (
    QMainWindow, QWidget, QHBoxLayout, QSplitter,
    QToolBar, QAction, QLineEdit, QPushButton, QLabel,
    QFileDialog, QStatusBar, QDialog, QVBoxLayout,
    QDialogButtonBox, QTextEdit, QFormLayout,
    QComboBox, QDoubleSpinBox, QColorDialog, QMessageBox,
    QCheckBox, QMenu, QShortcut
)
from PyQt5.QtCore import Qt, QSize, pyqtSignal
from PyQt5.QtGui import QColor, QKeySequence, QCursor

from ui.ppt_viewer import PptViewerPanel
from ui.doc_viewer import DocViewerPanel
from core.ppt_extractor import PptExtractor
from core.word_handler import WordHandler
from core.hwp_handler import HwpHandler
from utils.worker import RenderWorker, SingleSlideRenderWorker


class FloatingPanel(QDialog):
    """패널을 독립 창으로 띄우는 컨테이너"""
    panel_closed = pyqtSignal()

    def __init__(self, widget: QWidget, title: str, parent=None):
        super().__init__(parent, Qt.Window)
        self.setWindowTitle(title)
        self.resize(900, 650)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.addWidget(widget)

    def closeEvent(self, event):
        self.panel_closed.emit()
        super().closeEvent(event)


class ShapePropertiesDialog(QDialog):
    SHAPES = [
        ("직사각형",       "RECTANGLE"),
        ("둥근 직사각형",  "ROUNDED_RECTANGLE"),
        ("타원",           "OVAL"),
        ("오른쪽 화살표",  "RIGHT_ARROW"),
        ("왼쪽 화살표",   "LEFT_ARROW"),
        ("위쪽 화살표",   "UP_ARROW"),
        ("아래쪽 화살표", "DOWN_ARROW"),
        ("텍스트 상자",   "TEXT_BOX"),
    ]
    FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 60, 72]

    def __init__(self, slide_w_emu: int, slide_h_emu: int, props=None, parent=None):
        super().__init__(parent)
        self._slide_w = slide_w_emu
        self._slide_h = slide_h_emu
        self._is_edit = props is not None
        self._fill_color = QColor(70, 130, 180)
        self._font_color = QColor(0, 0, 0)
        self.setWindowTitle("도형 편집" if self._is_edit else "도형 삽입")
        self.resize(440, 500)
        self._build_ui(props or {})

    def _build_ui(self, props: dict):
        layout = QFormLayout(self)

        # 1. 도형 종류
        self._type_combo = QComboBox()
        for label, _ in self.SHAPES:
            self._type_combo.addItem(label)
        if self._is_edit:
            # edit 모드: 현재 타입 선택 후 비활성화
            shape_type = props.get("shape_type", "")
            for i, (_, key) in enumerate(self.SHAPES):
                if key == shape_type:
                    self._type_combo.setCurrentIndex(i)
                    break
            self._type_combo.setEnabled(False)
        layout.addRow("도형 종류:", self._type_combo)

        # 2. 위치/크기 (%)
        sw, sh = self._slide_w, self._slide_h

        def to_pct(emu_val, total):
            return emu_val / total * 100 if total else 0.0

        left_pct   = to_pct(props.get("left",  0), sw)
        top_pct    = to_pct(props.get("top",   0), sh)
        width_pct  = to_pct(props.get("width",  sw * 0.5), sw)
        height_pct = to_pct(props.get("height", sh * 0.3), sh)

        self._left_spin   = self._pct_spin(left_pct   if self._is_edit else 25)
        self._top_spin    = self._pct_spin(top_pct    if self._is_edit else 25)
        self._width_spin  = self._pct_spin(width_pct  if self._is_edit else 50)
        self._height_spin = self._pct_spin(height_pct if self._is_edit else 30)
        layout.addRow("왼쪽 위치 (%):", self._left_spin)
        layout.addRow("위쪽 위치 (%):", self._top_spin)
        layout.addRow("너비 (%):",      self._width_spin)
        layout.addRow("높이 (%):",      self._height_spin)

        # 3. 채우기 색
        fill_rgb = props.get("fill_rgb")
        if fill_rgb is not None:
            self._fill_color = QColor(*fill_rgb)
        self._fill_btn = QPushButton()
        self._fill_btn.setFixedHeight(24)
        self._refresh_color_btn(self._fill_btn, self._fill_color)
        self._fill_btn.clicked.connect(self._pick_fill_color)
        layout.addRow("채우기 색:", self._fill_btn)

        # 4. 텍스트
        self._text_edit = QTextEdit()
        self._text_edit.setFixedHeight(80)
        self._text_edit.setPlainText(props.get("text", ""))
        layout.addRow("텍스트:", self._text_edit)

        # 5. 폰트 이름
        self._font_name_edit = QLineEdit()
        self._font_name_edit.setText(props.get("font_name") or "맑은 고딕")
        layout.addRow("글꼴:", self._font_name_edit)

        # 6. 폰트 크기
        self._font_size_combo = QComboBox()
        self._font_size_combo.setEditable(True)
        for sz in self.FONT_SIZES:
            self._font_size_combo.addItem(str(sz))
        size_pt = props.get("font_size_pt")
        if size_pt is not None:
            self._font_size_combo.setEditText(str(int(size_pt)))
        else:
            self._font_size_combo.setEditText("18")
        layout.addRow("크기 (pt):", self._font_size_combo)

        # 7. 굵기/기울임
        style_widget = QWidget()
        style_layout = QHBoxLayout(style_widget)
        style_layout.setContentsMargins(0, 0, 0, 0)
        self._bold_chk   = QCheckBox("굵게")
        self._italic_chk = QCheckBox("기울임")
        self._bold_chk.setChecked(bool(props.get("font_bold", False)))
        self._italic_chk.setChecked(bool(props.get("font_italic", False)))
        style_layout.addWidget(self._bold_chk)
        style_layout.addWidget(self._italic_chk)
        style_layout.addStretch()
        layout.addRow("스타일:", style_widget)

        # 8. 글자 색
        font_color_rgb = props.get("font_color_rgb")
        if font_color_rgb is not None:
            self._font_color = QColor(*font_color_rgb)
        self._font_color_btn = QPushButton()
        self._font_color_btn.setFixedHeight(24)
        self._refresh_color_btn(self._font_color_btn, self._font_color)
        self._font_color_btn.clicked.connect(self._pick_font_color)
        layout.addRow("글자 색:", self._font_color_btn)

        # 9. OK / Cancel
        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.accepted.connect(self.accept)
        btns.rejected.connect(self.reject)
        layout.addRow(btns)

    @staticmethod
    def _pct_spin(default: float) -> QDoubleSpinBox:
        sp = QDoubleSpinBox()
        sp.setRange(0, 100)
        sp.setValue(default)
        sp.setSuffix(" %")
        sp.setDecimals(1)
        return sp

    @staticmethod
    def _refresh_color_btn(btn: QPushButton, color: QColor):
        brightness = color.red() * 0.299 + color.green() * 0.587 + color.blue() * 0.114
        fg = "#000" if brightness > 128 else "#fff"
        btn.setStyleSheet(
            f"background-color:{color.name()}; color:{fg}; border:1px solid #888;"
        )
        btn.setText(color.name())

    def _pick_fill_color(self):
        c = QColorDialog.getColor(self._fill_color, self)
        if c.isValid():
            self._fill_color = c
            self._refresh_color_btn(self._fill_btn, self._fill_color)

    def _pick_font_color(self):
        c = QColorDialog.getColor(self._font_color, self)
        if c.isValid():
            self._font_color = c
            self._refresh_color_btn(self._font_color_btn, self._font_color)

    def get_params(self) -> dict:
        _, shape_type = self.SHAPES[self._type_combo.currentIndex()]
        sw, sh = self._slide_w, self._slide_h
        try:
            font_size = float(self._font_size_combo.currentText())
        except ValueError:
            font_size = 18.0
        return {
            "shape_type": shape_type,
            "left":   int(sw * self._left_spin.value()   / 100),
            "top":    int(sh * self._top_spin.value()    / 100),
            "width":  int(sw * self._width_spin.value()  / 100),
            "height": int(sh * self._height_spin.value() / 100),
            "fill_rgb":       (self._fill_color.red(), self._fill_color.green(), self._fill_color.blue()),
            "text":           self._text_edit.toPlainText(),
            "font_name":      self._font_name_edit.text() or None,
            "font_size_pt":   font_size,
            "font_bold":      self._bold_chk.isChecked(),
            "font_italic":    self._italic_chk.isChecked(),
            "font_color_rgb": (self._font_color.red(), self._font_color.green(), self._font_color.blue()),
        }


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("PPT + Word/HWP 스토리보드 뷰어")
        self.resize(1400, 800)

        self._ppt_extractor: PptExtractor | None = None
        self._doc_handler = None
        self._render_worker: RenderWorker | None = None
        self._single_render_worker: SingleSlideRenderWorker | None = None
        self._tmp_dir: str = tempfile.mkdtemp(prefix="ppt_viewer_main_")
        self._float_ppt: FloatingPanel | None = None
        self._float_doc: FloatingPanel | None = None
        self._ppt_dirty: bool = False
        self._doc_original_text: str = ""
        self._ppt_hit_list: list = []
        self._ppt_hit_cursor: int = -1
        self._selected_shape: tuple = None  # (slide_idx, shape_idx)

        self._setup_ui()
        self._update_button_states()

    def _setup_ui(self):
        toolbar = QToolBar("메인 툴바")
        toolbar.setIconSize(QSize(20, 20))
        self.addToolBar(toolbar)

        open_ppt_action = QAction("PPT 열기", self)
        open_ppt_action.triggered.connect(self.open_ppt)
        toolbar.addAction(open_ppt_action)

        open_doc_action = QAction("Word/HWP 열기", self)
        open_doc_action.triggered.connect(self.open_doc)
        toolbar.addAction(open_doc_action)

        toolbar.addSeparator()

        self._search_edit = QLineEdit()
        self._search_edit.setPlaceholderText("검색어 입력...")
        self._search_edit.setFixedWidth(200)
        self._search_edit.returnPressed.connect(self.on_search)
        toolbar.addWidget(self._search_edit)

        search_btn = QPushButton("검색")
        search_btn.clicked.connect(self.on_search)
        toolbar.addWidget(search_btn)

        toolbar.addSeparator()

        ppt_prev_btn = QPushButton("◀")
        ppt_prev_btn.setFixedWidth(28)
        ppt_prev_btn.setToolTip("이전 PPT 매칭 슬라이드")
        ppt_prev_btn.clicked.connect(self.ppt_prev_match)
        toolbar.addWidget(ppt_prev_btn)

        self._ppt_match_label = QLabel(" PPT 0/0 ")
        toolbar.addWidget(self._ppt_match_label)

        ppt_next_btn = QPushButton("▶")
        ppt_next_btn.setFixedWidth(28)
        ppt_next_btn.setToolTip("다음 PPT 매칭 슬라이드")
        ppt_next_btn.clicked.connect(self.ppt_next_match)
        toolbar.addWidget(ppt_next_btn)

        toolbar.addSeparator()

        doc_prev_btn = QPushButton("◀")
        doc_prev_btn.setFixedWidth(28)
        doc_prev_btn.setToolTip("이전 문서 매칭")
        doc_prev_btn.clicked.connect(self.on_prev)
        toolbar.addWidget(doc_prev_btn)

        self._match_label = QLabel(" 문서 0/0 ")
        toolbar.addWidget(self._match_label)

        doc_next_btn = QPushButton("▶")
        doc_next_btn.setFixedWidth(28)
        doc_next_btn.setToolTip("다음 문서 매칭")
        doc_next_btn.clicked.connect(self.on_next)
        toolbar.addWidget(doc_next_btn)

        toolbar.addSeparator()

        self._save_ppt_btn = QPushButton("PPT 저장")
        self._save_ppt_btn.clicked.connect(self.save_ppt)
        toolbar.addWidget(self._save_ppt_btn)

        self._insert_btn = QPushButton("도형 삽입")
        self._insert_btn.clicked.connect(self.insert_shape)
        toolbar.addWidget(self._insert_btn)

        toolbar.addSeparator()

        self._save_doc_btn = QPushButton("문서 저장")
        self._save_doc_btn.clicked.connect(self.save_doc)
        toolbar.addWidget(self._save_doc_btn)

        self._save_all_btn = QPushButton("모두 저장")
        self._save_all_btn.clicked.connect(self.save_all)
        toolbar.addWidget(self._save_all_btn)

        toolbar.addSeparator()

        # 상하/좌우 배치 전환
        self._layout_btn = QPushButton("↕ 상하 배치")
        self._layout_btn.setCheckable(True)
        self._layout_btn.setToolTip("패널 배치를 상하/좌우로 전환")
        self._layout_btn.clicked.connect(self._toggle_layout)
        toolbar.addWidget(self._layout_btn)

        # PPT 패널 분리
        self._detach_ppt_btn = QPushButton("□ PPT 분리")
        self._detach_ppt_btn.setCheckable(True)
        self._detach_ppt_btn.setToolTip("PPT 뷰어를 별도 창으로 분리")
        self._detach_ppt_btn.clicked.connect(self._toggle_ppt_detach)
        toolbar.addWidget(self._detach_ppt_btn)

        # 문서 패널 분리
        self._detach_doc_btn = QPushButton("□ 문서 분리")
        self._detach_doc_btn.setCheckable(True)
        self._detach_doc_btn.setToolTip("문서 뷰어를 별도 창으로 분리")
        self._detach_doc_btn.clicked.connect(self._toggle_doc_detach)
        toolbar.addWidget(self._detach_doc_btn)

        # 중앙 위젯
        central = QWidget()
        self.setCentralWidget(central)
        layout = QHBoxLayout(central)
        layout.setContentsMargins(4, 4, 4, 4)

        self._splitter = QSplitter(Qt.Horizontal)
        self._ppt_panel = PptViewerPanel()
        self._doc_panel = DocViewerPanel()

        self._splitter.addWidget(self._ppt_panel)
        self._splitter.addWidget(self._doc_panel)
        self._ppt_panel.shape_double_clicked.connect(self._on_shape_double_clicked)
        self._ppt_panel.shape_clicked.connect(self._on_shape_clicked)
        self._ppt_panel.shape_right_clicked.connect(self._on_shape_right_clicked)
        self._ppt_panel.slide_selected.connect(self._on_slide_selected)
        self._ppt_panel.tree_shape_selected.connect(self._on_tree_shape_selected)
        self._doc_panel.text_selected.connect(self._on_doc_text_selected)
        self._splitter.setStretchFactor(0, 1)
        self._splitter.setStretchFactor(1, 1)

        layout.addWidget(self._splitter)

        self._status = QStatusBar()
        self.setStatusBar(self._status)
        self._status.showMessage("준비")

        # Delete 단축키 — 선택된 도형 삭제
        self._del_shortcut = QShortcut(QKeySequence(Qt.Key_Delete), self)
        self._del_shortcut.activated.connect(self._delete_shape)

    # ------------------------------------------------------------------
    # 배치 전환 (좌우 ↔ 상하)
    # ------------------------------------------------------------------

    def _toggle_layout(self, checked: bool):
        if checked:
            self._splitter.setOrientation(Qt.Vertical)
            self._layout_btn.setText("↔ 좌우 배치")
        else:
            self._splitter.setOrientation(Qt.Horizontal)
            self._layout_btn.setText("↕ 상하 배치")

    # ------------------------------------------------------------------
    # 패널 분리 / 복원
    # ------------------------------------------------------------------

    def _toggle_ppt_detach(self, checked: bool):
        if checked:
            self._float_ppt = FloatingPanel(self._ppt_panel, "PPT 뷰어", self)
            self._float_ppt.panel_closed.connect(self._on_ppt_redock)
            self._detach_ppt_btn.setText("■ PPT 복원")
            self._float_ppt.show()
        else:
            if self._float_ppt:
                # 버튼으로 복원 시 signal 중복 방지
                self._float_ppt.panel_closed.disconnect(self._on_ppt_redock)
                self._float_ppt.close()
            self._on_ppt_redock()

    def _on_ppt_redock(self):
        """PPT 패널을 스플리터 첫 번째 위치에 복원"""
        self._splitter.insertWidget(0, self._ppt_panel)
        self._ppt_panel.show()
        self._detach_ppt_btn.setChecked(False)
        self._detach_ppt_btn.setText("□ PPT 분리")
        self._float_ppt = None
        self._ppt_panel.refresh_view()

    def _toggle_doc_detach(self, checked: bool):
        if checked:
            self._float_doc = FloatingPanel(self._doc_panel, "문서 뷰어", self)
            self._float_doc.panel_closed.connect(self._on_doc_redock)
            self._detach_doc_btn.setText("■ 문서 복원")
            self._float_doc.show()
        else:
            if self._float_doc:
                self._float_doc.panel_closed.disconnect(self._on_doc_redock)
                self._float_doc.close()
            self._on_doc_redock()

    def _on_doc_redock(self):
        """문서 패널을 스플리터 두 번째 위치에 복원"""
        self._splitter.insertWidget(1, self._doc_panel)
        self._doc_panel.show()
        self._detach_doc_btn.setChecked(False)
        self._detach_doc_btn.setText("□ 문서 분리")
        self._float_doc = None

    # ------------------------------------------------------------------
    # 파일 열기
    # ------------------------------------------------------------------

    def open_ppt(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "PPT 파일 선택", "", "PowerPoint Files (*.ppt *.pptx)"
        )
        if not path:
            return

        if self._render_worker and self._render_worker.isRunning():
            self._render_worker.stop()
            self._render_worker.wait()

        self._ppt_panel.clear()
        self._ppt_match_label.setText(" PPT 0/0 ")
        self._match_label.setText(" 문서 0/0 ")
        self._ppt_hit_list = []
        self._ppt_hit_cursor = -1
        self._selected_shape = None
        self._status.showMessage("PPT 렌더링 중...")
        self._ppt_dirty = False

        self._ppt_extractor = PptExtractor()
        try:
            self._ppt_extractor.load(path)
        except Exception as e:
            self._ppt_extractor = None
            self._update_button_states()
            self._status.showMessage(f"PPT 텍스트 추출 실패: {e}")
            return

        self.setWindowTitle(f"스토리보드 뷰어 — {os.path.basename(path)}")
        self._update_button_states()
        self._ppt_panel.populate_text_tree(self._ppt_extractor._slide_shapes)
        self._render_worker = RenderWorker(path, parent=self)
        self._render_worker.slide_ready.connect(self._on_slide_ready)
        self._render_worker.finished.connect(self._on_render_finished)
        self._render_worker.error.connect(self._on_render_error)
        self._render_worker.start()

    def open_doc(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Word/HWP 파일 선택", "",
            "Word/HWP Files (*.docx *.doc *.hwp)"
        )
        if not path:
            return

        ext = os.path.splitext(path)[1].lower()
        try:
            if ext in (".docx", ".doc"):
                handler = WordHandler()
                handler.load(path)
            elif ext == ".hwp":
                handler = HwpHandler()
                handler.load(path)
            else:
                self._status.showMessage(f"지원하지 않는 형식: {ext}")
                return

            if isinstance(self._doc_handler, HwpHandler):
                self._doc_handler.close()

            self._doc_handler = handler
            full_text = handler.get_full_text()
            self._doc_original_text = full_text
            self._doc_panel.set_text(full_text)
            self._update_button_states()
            self._status.showMessage(f"문서 로드 완료: {os.path.basename(path)}")
        except Exception as e:
            self._status.showMessage(f"문서 열기 실패: {e}")

    # ------------------------------------------------------------------
    # 검색
    # ------------------------------------------------------------------

    def on_search(self):
        keyword = self._search_edit.text().strip()
        if not keyword:
            self._ppt_panel.clear_search_marks()
            self._ppt_panel.clear_highlight_boxes()
            self._doc_panel.clear_highlights()
            self._ppt_hit_list = []
            self._ppt_hit_cursor = -1
            self._ppt_match_label.setText(" PPT 0/0 ")
            self._match_label.setText(" 문서 0/0 ")
            return

        if self._ppt_extractor:
            hit_indices = self._ppt_extractor.search(keyword)
            self._ppt_hit_list = hit_indices
            self._ppt_hit_cursor = 0 if hit_indices else -1
            self._ppt_panel.mark_search_hits(hit_indices)
            boxes = self._ppt_extractor.search_with_boxes(keyword)
            self._ppt_panel.set_highlight_boxes(boxes)
            if hit_indices:
                self._ppt_panel.navigate_to_slide(hit_indices[0])
        else:
            self._ppt_hit_list = []
            self._ppt_hit_cursor = -1
        self._update_ppt_match_label()

        self._doc_panel.clear_highlights()
        doc_count = self._doc_panel.highlight_all(keyword)
        if doc_count > 0:
            self._doc_panel.navigate_to(0)
        self._update_doc_match_label()

        ppt_n = len(self._ppt_hit_list)
        doc_n = self._doc_panel.match_count
        self._status.showMessage(f"검색: PPT {ppt_n}건, 문서 {doc_n}건")

    def _on_doc_text_selected(self, text: str):
        self._search_edit.setText(text)
        self.on_search()

    def ppt_next_match(self):
        if not self._ppt_hit_list:
            return
        self._ppt_hit_cursor = (self._ppt_hit_cursor + 1) % len(self._ppt_hit_list)
        self._ppt_panel.navigate_to_slide(self._ppt_hit_list[self._ppt_hit_cursor])
        self._update_ppt_match_label()

    def ppt_prev_match(self):
        if not self._ppt_hit_list:
            return
        self._ppt_hit_cursor = (self._ppt_hit_cursor - 1) % len(self._ppt_hit_list)
        self._ppt_panel.navigate_to_slide(self._ppt_hit_list[self._ppt_hit_cursor])
        self._update_ppt_match_label()

    def _update_ppt_match_label(self):
        total = len(self._ppt_hit_list)
        if total > 0:
            self._ppt_match_label.setText(f" PPT {self._ppt_hit_cursor + 1}/{total} ")
        else:
            self._ppt_match_label.setText(" PPT 0/0 ")

    def on_next(self):
        self._doc_panel.next_match()
        self._update_doc_match_label()

    def on_prev(self):
        self._doc_panel.prev_match()
        self._update_doc_match_label()

    def _update_doc_match_label(self):
        total = self._doc_panel.match_count
        current = self._doc_panel.current_match_index
        if total > 0:
            self._match_label.setText(f" 문서 {current + 1}/{total} ")
        else:
            self._match_label.setText(" 문서 0/0 ")

    def _update_button_states(self):
        has_ppt = self._ppt_extractor is not None
        has_doc = self._doc_handler is not None
        self._save_ppt_btn.setEnabled(has_ppt)
        self._insert_btn.setEnabled(has_ppt)
        self._save_doc_btn.setEnabled(has_doc)
        self._save_all_btn.setEnabled(has_ppt or has_doc)

    # ------------------------------------------------------------------
    # 렌더 워커 시그널 핸들러
    # ------------------------------------------------------------------

    def _on_slide_ready(self, index_1based: int, png_path: str):
        self._ppt_panel.add_slide(index_1based, png_path)
        self._status.showMessage(f"PPT 렌더링 중… ({index_1based}번 슬라이드)")

    def _on_render_finished(self, paths: list):
        self._status.showMessage(f"PPT 렌더링 완료 ({len(paths)}장)")

    def _on_render_error(self, msg: str):
        self._status.showMessage(f"렌더링 오류: {msg}")

    # ------------------------------------------------------------------
    # 슬라이드 전환 — 선택 해제
    # ------------------------------------------------------------------

    def _on_slide_selected(self, idx: int):
        if self._selected_shape and self._selected_shape[0] != idx:
            self._selected_shape = None
            self._ppt_panel.clear_selection()

    def _on_tree_shape_selected(self, slide_idx: int, shape_idx: int):
        if not self._ppt_extractor:
            return
        self._selected_shape = (slide_idx, shape_idx)
        bbox = self._ppt_extractor.get_shape_bbox_png(slide_idx, shape_idx)
        self._ppt_panel.set_selected_box(bbox)
        self._status.showMessage(f"슬라이드 {slide_idx + 1} · 도형 {shape_idx + 1} 선택")

    # ------------------------------------------------------------------
    # Shape 선택 / 편집 / 삭제
    # ------------------------------------------------------------------

    def _on_shape_clicked(self, slide_idx: int, px: int, py: int):
        if not self._ppt_extractor:
            return
        shape_idx = self._ppt_extractor.hit_shape(slide_idx, px, py)
        if shape_idx < 0:
            self._selected_shape = None
            self._ppt_panel.clear_selection()
            return
        self._selected_shape = (slide_idx, shape_idx)
        bbox = self._ppt_extractor.get_shape_bbox_png(slide_idx, shape_idx)
        self._ppt_panel.set_selected_box(bbox)
        self._status.showMessage(f"슬라이드 {slide_idx + 1} · 도형 {shape_idx + 1} 선택")

    def _on_shape_right_clicked(self, slide_idx: int, px: int, py: int):
        if not self._ppt_extractor:
            return
        shape_idx = self._ppt_extractor.hit_shape(slide_idx, px, py)
        menu = QMenu(self)
        if shape_idx >= 0:
            self._selected_shape = (slide_idx, shape_idx)
            self._ppt_panel.set_selected_box(
                self._ppt_extractor.get_shape_bbox_png(slide_idx, shape_idx))
            shapes = self._ppt_extractor._slide_shapes[slide_idx]
            editable = shape_idx < len(shapes) and shapes[shape_idx][5] >= 0
            edit_act = delete_act = None
            if editable:
                edit_act   = menu.addAction("속성 편집…")
                delete_act = menu.addAction("도형 삭제")
                menu.addSeparator()
            insert_act = menu.addAction("도형 삽입…")
            action = menu.exec_(QCursor.pos())
            if action and action == edit_act:
                self._edit_selected_shape()
            elif action and action == delete_act:
                self._delete_shape()
            elif action and action == insert_act:
                self.insert_shape()
        else:
            self._selected_shape = None
            self._ppt_panel.clear_selection()
            insert_act = menu.addAction("도형 삽입…")
            if menu.exec_(QCursor.pos()) == insert_act:
                self.insert_shape()

    def _on_shape_double_clicked(self, slide_idx: int, px: int, py: int):
        if not self._ppt_extractor:
            return
        shape_idx = self._ppt_extractor.hit_shape(slide_idx, px, py)
        if shape_idx < 0:
            return
        self._selected_shape = (slide_idx, shape_idx)
        self._ppt_panel.set_selected_box(
            self._ppt_extractor.get_shape_bbox_png(slide_idx, shape_idx))
        self._edit_selected_shape()

    def _edit_selected_shape(self):
        if not self._ppt_extractor or self._selected_shape is None:
            return
        slide_idx, shape_idx = self._selected_shape
        shapes = self._ppt_extractor._slide_shapes[slide_idx]
        if shape_idx < len(shapes) and shapes[shape_idx][5] < 0:
            self._status.showMessage("그룹 내부 도형은 개별 편집할 수 없습니다.")
            return
        props = self._ppt_extractor.get_shape_properties(slide_idx, shape_idx)
        dlg = ShapePropertiesDialog(
            self._ppt_extractor._slide_width,
            self._ppt_extractor._slide_height,
            props=props, parent=self)
        if dlg.exec_() != QDialog.Accepted:
            return
        self._apply_shape_properties(slide_idx, shape_idx, dlg.get_params())

    def _apply_shape_properties(self, slide_idx: int, shape_idx: int, params: dict):
        ext = self._ppt_extractor
        try:
            ext.update_shape_geometry(slide_idx, shape_idx,
                params["left"], params["top"], params["width"], params["height"])
            ext.update_shape_fill(slide_idx, shape_idx, params["fill_rgb"])
            ext.update_shape_text(slide_idx, shape_idx, params["text"])
            ext.update_shape_font(slide_idx, shape_idx,
                params.get("font_name"), params.get("font_size_pt"),
                params.get("font_bold"), params.get("font_italic"),
                params.get("font_color_rgb"))
            self._ppt_dirty = True
            self._ppt_panel.set_selected_box(
                ext.get_shape_bbox_png(slide_idx, shape_idx))
            self._ppt_panel.refresh_slide_node(slide_idx, ext._slide_shapes[slide_idx])
            self._rerender_slide(slide_idx)
        except Exception as e:
            self._status.showMessage(f"도형 속성 적용 실패: {e}")

    def _delete_shape(self):
        if not self._ppt_extractor or self._selected_shape is None:
            return
        slide_idx, shape_idx = self._selected_shape
        shapes = self._ppt_extractor._slide_shapes[slide_idx]
        if shape_idx < len(shapes) and shapes[shape_idx][5] < 0:
            self._status.showMessage("그룹 내부 도형은 개별 삭제할 수 없습니다.")
            return
        try:
            self._ppt_extractor.delete_shape(slide_idx, shape_idx)
            self._selected_shape = None
            self._ppt_panel.clear_selection()
            self._ppt_dirty = True
            self._ppt_panel.refresh_slide_node(slide_idx, self._ppt_extractor._slide_shapes[slide_idx])
            self._rerender_slide(slide_idx)
            self._status.showMessage("도형 삭제 완료")
        except Exception as e:
            self._status.showMessage(f"도형 삭제 실패: {e}")

    def _rerender_slide(self, slide_0based: int):
        if not self._ppt_extractor:
            return
        png_path = self._ppt_panel.get_png_path(slide_0based)
        if not png_path:
            return
        # 편집 내용을 temp 파일에 저장해 렌더러가 반영하도록 함
        temp_pptx = os.path.join(self._tmp_dir, "render_temp.pptx")
        self._ppt_extractor.save_as(temp_pptx)
        if self._single_render_worker and self._single_render_worker.isRunning():
            try:
                self._single_render_worker.finished.disconnect()
                self._single_render_worker.error.disconnect()
            except Exception:
                pass
        self._single_render_worker = SingleSlideRenderWorker(
            temp_pptx, slide_0based, png_path, parent=self
        )
        self._single_render_worker.finished.connect(self._on_single_render_done)
        self._single_render_worker.error.connect(self._on_render_error)
        self._single_render_worker.start()
        self._status.showMessage("슬라이드 재렌더링 중…")

    def _on_single_render_done(self, slide_0based: int, png_path: str):
        self._ppt_panel.update_slide(slide_0based, png_path)
        self._status.showMessage("슬라이드 재렌더링 완료")

    def save_ppt(self):
        if not self._ppt_extractor:
            return
        try:
            self._ppt_extractor.save()
            self._ppt_dirty = False
            self._status.showMessage("PPT 저장 완료")
        except Exception as e:
            self._status.showMessage(f"PPT 저장 실패: {e}")

    def save_doc(self):
        if not self._doc_handler:
            return
        try:
            new_text = self._doc_panel.toPlainText()
            self._doc_handler.save(new_text)
            self._doc_original_text = new_text
            self._status.showMessage("문서 저장 완료")
        except Exception as e:
            self._status.showMessage(f"문서 저장 실패: {e}")

    def save_all(self):
        errors = []
        if self._ppt_extractor:
            try:
                self._ppt_extractor.save()
                self._ppt_dirty = False
            except Exception as e:
                errors.append(f"PPT: {e}")
        if self._doc_handler:
            try:
                new_text = self._doc_panel.toPlainText()
                self._doc_handler.save(new_text)
                self._doc_original_text = new_text
            except Exception as e:
                errors.append(f"문서: {e}")
        if errors:
            self._status.showMessage("저장 실패 — " + " / ".join(errors))
        else:
            saved = []
            if self._ppt_extractor:
                saved.append("PPT")
            if self._doc_handler:
                saved.append("문서")
            self._status.showMessage("저장 완료: " + " + ".join(saved) if saved else "저장할 파일 없음")

    def insert_shape(self):
        if not self._ppt_extractor:
            self._status.showMessage("PPT 파일을 먼저 열어주세요.")
            return
        slide_idx = self._ppt_panel.current_slide_index()
        if slide_idx < 0:
            self._status.showMessage("슬라이드를 먼저 선택해주세요.")
            return
        dlg = ShapePropertiesDialog(
            self._ppt_extractor._slide_width,
            self._ppt_extractor._slide_height,
            props=None, parent=self)
        if dlg.exec_() != QDialog.Accepted:
            return
        p = dlg.get_params()
        try:
            self._ppt_extractor.add_shape(
                slide_idx, p["shape_type"],
                p["left"], p["top"], p["width"], p["height"],
                p["fill_rgb"], p["text"])
            # 삽입 후 폰트 적용
            new_idx = len(self._ppt_extractor._slide_shapes[slide_idx]) - 1
            self._ppt_extractor.update_shape_font(
                slide_idx, new_idx,
                p.get("font_name"), p.get("font_size_pt"),
                p.get("font_bold"), p.get("font_italic"),
                p.get("font_color_rgb"))
            self._ppt_dirty = True
            self._ppt_panel.refresh_slide_node(slide_idx, self._ppt_extractor._slide_shapes[slide_idx])
            self._rerender_slide(slide_idx)
            self._status.showMessage("도형 삽입 완료")
        except Exception as e:
            self._status.showMessage(f"도형 삽입 실패: {e}")

    # ------------------------------------------------------------------
    # 종료
    # ------------------------------------------------------------------

    def closeEvent(self, event):
        # 미저장 변경 사항 확인
        dirty = []
        if self._ppt_dirty:
            dirty.append("PPT")
        if self._doc_handler and self._doc_panel.toPlainText() != self._doc_original_text:
            dirty.append("문서")
        if dirty:
            msg = QMessageBox(self)
            msg.setWindowTitle("저장하지 않은 변경 사항")
            msg.setText(f"{', '.join(dirty)}에 저장하지 않은 변경 사항이 있습니다.")
            msg.setInformativeText("저장하고 종료하시겠습니까?")
            msg.setStandardButtons(
                QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel
            )
            msg.setDefaultButton(QMessageBox.Save)
            msg.button(QMessageBox.Save).setText("저장 후 종료")
            msg.button(QMessageBox.Discard).setText("저장하지 않고 종료")
            msg.button(QMessageBox.Cancel).setText("취소")
            ret = msg.exec_()
            if ret == QMessageBox.Cancel:
                event.ignore()
                return
            if ret == QMessageBox.Save:
                if "PPT" in dirty:
                    try:
                        self._ppt_extractor.save()
                    except Exception:
                        pass
                if "문서" in dirty:
                    try:
                        self._doc_handler.save(self._doc_panel.toPlainText())
                    except Exception:
                        pass

        # 플로팅 창 먼저 정리 (signal 연결 끊고 닫기)
        for attr, disconnect_fn in (
            ("_float_ppt", self._on_ppt_redock),
            ("_float_doc", self._on_doc_redock),
        ):
            win = getattr(self, attr)
            if win:
                try:
                    win.panel_closed.disconnect()
                except Exception:
                    pass
                win.close()
                setattr(self, attr, None)

        if self._render_worker and self._render_worker.isRunning():
            self._render_worker.stop()
            self._render_worker.wait()

        if self._single_render_worker and self._single_render_worker.isRunning():
            self._single_render_worker.wait()

        if isinstance(self._doc_handler, HwpHandler):
            self._doc_handler.close()

        if os.path.exists(self._tmp_dir):
            shutil.rmtree(self._tmp_dir, ignore_errors=True)

        super().closeEvent(event)
