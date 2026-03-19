from PyQt5.QtWidgets import (
    QWidget, QHBoxLayout, QListWidget, QListWidgetItem,
    QScrollArea, QLabel, QSizePolicy, QSplitter, QTreeWidget, QTreeWidgetItem
)
from PyQt5.QtCore import Qt, pyqtSignal, QSize
from PyQt5.QtGui import QPixmap, QColor, QIcon, QPainter, QBrush, QPen


THUMB_W = 160
THUMB_H = 90

# 깊이별 하이라이트 색상: (채우기, 테두리)
DEPTH_HIGHLIGHT_COLORS = [
    (QColor(255, 255, 0, 80),   QColor(255, 140, 0, 220)),     # depth 0: 노랑/주황
    (QColor(100, 255, 200, 80), QColor(0, 180, 120, 220)),     # depth 1: 초록/청록
    (QColor(200, 150, 255, 80), QColor(140, 50, 220, 220)),    # depth 2: 보라
    (QColor(255, 160, 190, 80), QColor(220, 60, 100, 220)),    # depth 3: 분홍
    (QColor(150, 210, 255, 80), QColor(40, 120, 220, 220)),    # depth 4+: 파랑
]


class ClickableLabel(QLabel):
    double_clicked = pyqtSignal(int, int)  # (x, y) 레이블 내 좌표
    single_clicked = pyqtSignal(int, int)  # (x, y) 레이블 내 좌표
    right_clicked  = pyqtSignal(int, int)  # (x, y) 레이블 내 좌표

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self.single_clicked.emit(event.x(), event.y())
        elif event.button() == Qt.RightButton:
            self.right_clicked.emit(event.x(), event.y())
        super().mousePressEvent(event)

    def mouseDoubleClickEvent(self, event):
        self.double_clicked.emit(event.x(), event.y())
        super().mouseDoubleClickEvent(event)


class PptViewerPanel(QWidget):
    slide_selected      = pyqtSignal(int)          # 0-based index
    shape_double_clicked = pyqtSignal(int, int, int)  # (slide_0based, png_px, png_py)
    shape_clicked       = pyqtSignal(int, int, int)   # (slide_0based, png_px, png_py)
    shape_right_clicked = pyqtSignal(int, int, int)   # (slide_0based, png_px, png_py)
    tree_shape_selected = pyqtSignal(int, int)         # (slide_0based, shape_idx)

    def __init__(self, parent=None):
        super().__init__(parent)
        self._png_paths: list = []
        self._current_index: int = -1
        self._hit_indices: set = set()
        self._highlight_boxes: dict = {}
        self._selected_box: tuple = None  # (x, y, w, h) PNG 픽셀
        self._setup_ui()

    def _setup_ui(self):
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(2)

        # 왼쪽: 썸네일 + 텍스트 트리를 세로 분할
        self._left_splitter = QSplitter(Qt.Vertical)
        self._left_splitter.setFixedWidth(280)

        # 썸네일 목록
        self._list = QListWidget()
        self._list.setIconSize(QSize(THUMB_W, THUMB_H))
        self._list.setViewMode(QListWidget.IconMode)
        self._list.setResizeMode(QListWidget.Adjust)
        self._list.setSpacing(4)
        self._list.currentRowChanged.connect(self._on_row_changed)
        self._left_splitter.addWidget(self._list)

        # 텍스트 트리
        self._text_tree = QTreeWidget()
        self._text_tree.setHeaderLabels(["슬라이드 텍스트"])
        self._text_tree.itemClicked.connect(self._on_tree_clicked)
        self._left_splitter.addWidget(self._text_tree)

        self._left_splitter.setStretchFactor(0, 1)
        self._left_splitter.setStretchFactor(1, 1)
        layout.addWidget(self._left_splitter)

        # 큰 이미지 영역
        self._scroll = QScrollArea()
        self._scroll.setAlignment(Qt.AlignCenter)
        self._scroll.setWidgetResizable(False)

        self._img_label = ClickableLabel()
        self._img_label.setAlignment(Qt.AlignCenter)
        self._img_label.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Ignored)
        self._img_label.double_clicked.connect(self._on_img_double_clicked)
        self._img_label.single_clicked.connect(self._on_img_single_clicked)
        self._img_label.right_clicked.connect(self._on_img_right_clicked)
        self._scroll.setWidget(self._img_label)

        layout.addWidget(self._scroll, stretch=1)

    def add_slide(self, index_1based: int, png_path: str):
        """슬라이드 하나 추가 (렌더 완료 시 호출)"""
        pixmap = QPixmap(png_path)
        thumb = pixmap.scaled(THUMB_W, THUMB_H, Qt.KeepAspectRatio, Qt.SmoothTransformation)
        item = QListWidgetItem(QIcon(thumb), f"{index_1based}")
        item.setData(Qt.UserRole, png_path)
        item.setSizeHint(QSize(THUMB_W + 10, THUMB_H + 20))
        self._list.addItem(item)
        self._png_paths.append(png_path)

        if self._list.count() == 1:
            self._list.setCurrentRow(0)

    def clear(self):
        self._list.clear()
        self._png_paths.clear()
        self._hit_indices.clear()
        self._highlight_boxes.clear()
        self._selected_box = None
        self._current_index = -1
        self._img_label.clear()
        self._text_tree.clear()

    def mark_search_hits(self, indices: list):
        """히트 슬라이드 배경 빨간색 표시 (0-based)"""
        self._hit_indices = set(indices)
        for row in range(self._list.count()):
            item = self._list.item(row)
            if row in self._hit_indices:
                item.setBackground(QColor(220, 60, 60))
                item.setForeground(QColor(255, 255, 255))
            else:
                item.setBackground(QColor(0, 0, 0, 0))
                item.setForeground(QColor(0, 0, 0))

    def clear_search_marks(self):
        self.mark_search_hits([])

    def set_highlight_boxes(self, boxes: dict):
        """shape 하이라이트 박스 설정. boxes: {slide_0based: [(x,y,w,h), ...]}"""
        self._highlight_boxes = boxes
        if self._current_index >= 0:
            self._show_slide(self._current_index)

    def clear_highlight_boxes(self):
        self._highlight_boxes = {}
        if self._current_index >= 0:
            self._show_slide(self._current_index)

    def set_selected_box(self, box: tuple):
        """선택된 도형 파란 점선 테두리 표시. box=(x,y,w,h) PNG 픽셀, None이면 해제"""
        self._selected_box = box
        if self._current_index >= 0:
            self._show_slide(self._current_index)

    def clear_selection(self):
        self.set_selected_box(None)

    def navigate_to_slide(self, index_0based: int):
        if 0 <= index_0based < self._list.count():
            self._list.setCurrentRow(index_0based)

    def _on_row_changed(self, row: int):
        if row < 0:
            return
        self._current_index = row
        self._show_slide(row)
        self.slide_selected.emit(row)

    def _show_slide(self, row: int):
        if row < 0 or row >= len(self._png_paths):
            return
        png_path = self._png_paths[row]
        pixmap = QPixmap(png_path)
        if pixmap.isNull():
            return

        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.Antialiasing)

        if row in self._highlight_boxes:
            for box in self._highlight_boxes[row]:
                if len(box) > 4:
                    x, y, w, h, depth = box
                else:
                    x, y, w, h = box
                    depth = 0
                ci = min(depth, len(DEPTH_HIGHLIGHT_COLORS) - 1)
                fill, border = DEPTH_HIGHLIGHT_COLORS[ci]
                painter.setBrush(QBrush(fill))
                painter.setPen(QPen(border, 3))
                painter.drawRect(int(x), int(y), int(w), int(h))

        if self._selected_box is not None:
            x, y, w, h = self._selected_box
            painter.setPen(QPen(QColor(0, 120, 215), 4, Qt.DashLine))
            painter.setBrush(Qt.NoBrush)
            painter.drawRect(int(x), int(y), int(w), int(h))

        painter.end()

        available = self._scroll.viewport().size()
        scaled = pixmap.scaled(available, Qt.KeepAspectRatio, Qt.SmoothTransformation)
        self._img_label.setPixmap(scaled)
        self._img_label.resize(scaled.size())

    def _label_to_png(self, lx: int, ly: int):
        """레이블 좌표 → PNG(1920×1080) 픽셀 좌표 변환"""
        sw, sh = self._img_label.width(), self._img_label.height()
        if sw <= 0 or sh <= 0:
            return -1, -1
        return int(lx * 1920 / sw), int(ly * 1080 / sh)

    def _on_img_double_clicked(self, lx: int, ly: int):
        if self._current_index < 0:
            return
        px, py = self._label_to_png(lx, ly)
        if px >= 0:
            self.shape_double_clicked.emit(self._current_index, px, py)

    def _on_img_single_clicked(self, lx: int, ly: int):
        if self._current_index < 0:
            return
        px, py = self._label_to_png(lx, ly)
        if px >= 0:
            self.shape_clicked.emit(self._current_index, px, py)

    def _on_img_right_clicked(self, lx: int, ly: int):
        if self._current_index < 0:
            return
        px, py = self._label_to_png(lx, ly)
        if px >= 0:
            self.shape_right_clicked.emit(self._current_index, px, py)

    def update_slide(self, slide_0based: int, png_path: str):
        """슬라이드 PNG가 갱신된 후 썸네일·큰 이미지 업데이트"""
        if slide_0based < 0 or slide_0based >= len(self._png_paths):
            return
        pixmap = QPixmap(png_path)
        if pixmap.isNull():
            return
        thumb = pixmap.scaled(THUMB_W, THUMB_H, Qt.KeepAspectRatio, Qt.SmoothTransformation)
        item = self._list.item(slide_0based)
        if item:
            item.setIcon(QIcon(thumb))
        if self._current_index == slide_0based:
            self._show_slide(slide_0based)

    def get_png_path(self, slide_0based: int) -> str:
        if 0 <= slide_0based < len(self._png_paths):
            return self._png_paths[slide_0based]
        return ""

    def current_slide_index(self) -> int:
        return self._current_index

    def refresh_view(self):
        if self._current_index >= 0:
            self._show_slide(self._current_index)

    def populate_text_tree(self, slide_shapes: list):
        """전체 트리를 slide_shapes 데이터로 (재)빌드 — 깊이 기반 계층 구조"""
        self._text_tree.clear()
        for slide_idx, shapes in enumerate(slide_shapes):
            root = QTreeWidgetItem(self._text_tree, [f"슬라이드 {slide_idx + 1}"])
            root.setData(0, Qt.UserRole, ("slide", slide_idx))
            self._build_shape_tree(root, slide_idx, shapes)
        self._text_tree.expandAll()

    def refresh_slide_node(self, slide_idx: int, shapes: list):
        """특정 슬라이드 노드만 갱신"""
        root = self._text_tree.topLevelItem(slide_idx)
        if root is None:
            return
        root.takeChildren()
        self._build_shape_tree(root, slide_idx, shapes)
        root.setExpanded(True)

    def _build_shape_tree(self, root, slide_idx: int, shapes: list):
        """shapes 리스트를 depth 기반으로 계층적 트리 노드로 구축"""
        # 깊이별 트리 노드 색상 (전경색)
        depth_fg = [
            QColor(0, 0, 0),        # depth 0: 검정
            QColor(0, 140, 80),      # depth 1: 초록
            QColor(80, 50, 180),     # depth 2: 보라
            QColor(200, 50, 80),     # depth 3: 분홍
            QColor(30, 100, 200),    # depth 4+: 파랑
        ]
        # stack: (depth, QTreeWidgetItem) — 현재 레벨의 부모 노드 추적
        stack = [(-1, root)]

        for shape_idx in range(len(shapes)):
            shape = shapes[shape_idx]
            depth = shape[6] if len(shape) > 6 else 0
            text = shape[4]

            # 부모 찾기: depth보다 작은 레벨까지 pop
            while len(stack) > 1 and stack[-1][0] >= depth:
                stack.pop()
            parent = stack[-1][1]

            # 표시 라벨 결정
            has_text = text and text.strip()
            # 다음 shape이 더 깊으면 이 shape은 컨테이너(그룹)
            is_container = (shape_idx + 1 < len(shapes)
                           and len(shapes[shape_idx + 1]) > 6
                           and shapes[shape_idx + 1][6] > depth)

            if has_text:
                display = text.replace("\n", " ").strip()
                if len(display) > 60:
                    display = display[:57] + "..."
                if is_container:
                    display = f"[그룹] {display}"
            elif is_container:
                display = "[그룹]"
            else:
                continue  # 텍스트 없고 컨테이너도 아닌 도형은 건너뛰기

            node = QTreeWidgetItem(parent, [display])
            node.setData(0, Qt.UserRole, ("shape", slide_idx, shape_idx))
            node.setToolTip(0, text if text else "[그룹 도형]")

            # 깊이별 전경색
            ci = min(depth, len(depth_fg) - 1)
            node.setForeground(0, depth_fg[ci])

            stack.append((depth, node))

    def _on_tree_clicked(self, item: QTreeWidgetItem, column: int):
        data = item.data(0, Qt.UserRole)
        if not data:
            return
        if data[0] == "slide":
            self.navigate_to_slide(data[1])
        elif data[0] == "shape":
            slide_idx, shape_idx = data[1], data[2]
            self.navigate_to_slide(slide_idx)
            self.tree_shape_selected.emit(slide_idx, shape_idx)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if self._current_index >= 0:
            self._show_slide(self._current_index)
