from PyQt5.QtWidgets import QTextEdit
from PyQt5.QtGui import QTextCharFormat, QColor, QTextCursor, QTextDocument, QBrush
from PyQt5.QtCore import Qt, pyqtSignal


HIGHLIGHT_YELLOW = QColor(255, 245, 100)   # 비활성 매칭: 연한 노란색
HIGHLIGHT_ACTIVE_BG = QColor(220, 50, 50)  # 현재 매칭: 빨간 배경
HIGHLIGHT_ACTIVE_FG = QColor(255, 255, 255)  # 현재 매칭: 흰 글자


class DocViewerPanel(QTextEdit):
    text_selected = pyqtSignal(str)  # 드래그로 선택된 텍스트

    def __init__(self, parent=None):
        super().__init__(parent)
        self._matches: list = []   # 각 매칭의 문자 오프셋(anchor)
        self._current_match: int = -1
        self._keyword: str = ""

    def set_text(self, text: str):
        self.setPlainText(text)  # setPlainText가 모든 포맷 초기화
        self._matches = []
        self._current_match = -1
        self._keyword = ""

    def highlight_all(self, keyword: str) -> int:
        """모든 매칭에 노란 하이라이트 적용, 매칭 수 반환"""
        self.clear_highlights()
        self._keyword = keyword
        self._matches = []
        self._current_match = -1

        if not keyword:
            return 0

        fmt_yellow = QTextCharFormat()
        fmt_yellow.setBackground(QBrush(HIGHLIGHT_YELLOW))
        fmt_yellow.setForeground(QBrush(QColor(0, 0, 0)))

        # 대소문자 무시 검색
        flags = QTextDocument.FindFlags()
        cursor = self.document().find(keyword, 0, flags)
        while not cursor.isNull():
            self._matches.append(cursor.anchor())
            cursor.setCharFormat(fmt_yellow)
            cursor = self.document().find(keyword, cursor, flags)

        return len(self._matches)

    def navigate_to(self, index: int):
        """index번째 매칭으로 이동, 현재 위치 주황색 표시"""
        if not self._matches:
            return

        index = index % len(self._matches)
        old_index = self._current_match
        self._current_match = index

        # 이전 활성 → 노란색 복원 (글자색 초기화)
        if 0 <= old_index < len(self._matches) and old_index != index:
            self._set_match_color(old_index, HIGHLIGHT_YELLOW, QColor(0, 0, 0))

        # 새 활성 → 빨간 배경 + 흰 글자
        self._set_match_color(index, HIGHLIGHT_ACTIVE_BG, HIGHLIGHT_ACTIVE_FG)

        # 선택 없이 위치만 이동 (선택 시 시스템 회색이 하이라이트를 덮는 문제 방지)
        cursor = QTextCursor(self.document())
        cursor.setPosition(self._matches[index])
        self.setTextCursor(cursor)
        self.ensureCursorVisible()

    def _set_match_color(self, index: int, bg: QColor, fg: QColor = None):
        fmt = QTextCharFormat()
        fmt.setBackground(QBrush(bg))
        if fg is not None:
            fmt.setForeground(QBrush(fg))
        cursor = QTextCursor(self.document())
        cursor.setPosition(self._matches[index])
        cursor.movePosition(QTextCursor.Right, QTextCursor.KeepAnchor, len(self._keyword))
        cursor.setCharFormat(fmt)

    def next_match(self):
        if not self._matches:
            return
        self.navigate_to((self._current_match + 1) % len(self._matches))

    def prev_match(self):
        if not self._matches:
            return
        self.navigate_to((self._current_match - 1) % len(self._matches))

    def clear_highlights(self):
        """모든 하이라이트 제거"""
        cursor = QTextCursor(self.document())
        cursor.select(QTextCursor.Document)
        fmt = QTextCharFormat()
        fmt.setBackground(QBrush(Qt.NoBrush))  # 배경 없음 (투명 아님)
        cursor.setCharFormat(fmt)
        self._matches = []
        self._current_match = -1
        self._keyword = ""

    def mouseReleaseEvent(self, event):
        super().mouseReleaseEvent(event)
        text = self.textCursor().selectedText().strip()
        if text:
            self.text_selected.emit(text)

    @property
    def match_count(self) -> int:
        return len(self._matches)

    @property
    def current_match_index(self) -> int:
        return self._current_match
