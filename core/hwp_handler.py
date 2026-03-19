import os
from typing import List


class HwpHandler:
    def __init__(self):
        self._hwp = None
        self._full_text: str = ""
        self._hwp_path: str = ""

    def load(self, hwp_path: str):
        import win32com.client
        abs_path = os.path.abspath(hwp_path)
        self._hwp_path = abs_path

        self._hwp = win32com.client.Dispatch("HWPFrame.HwpObject")

        # 보안 모듈 등록 시도 (버전에 따라 모듈명 다름)
        for module_name in ("SecurityModule", "FilePathCheckerModuleExample"):
            try:
                self._hwp.RegisterModule("FilePathCheckDLL", module_name)
                break
            except Exception:
                continue

        self._hwp.Open(abs_path, "HWP", "forceopen:true")
        self._full_text = self._extract_text()

    def _extract_text(self) -> str:
        def _clean(t: str) -> str:
            t = t.replace("\ufeff", "").replace("\x00", "")
            t = t.replace("\r\n", "\n").replace("\r", "\n")
            return t.strip()

        # 방법 1: GetTextFile (UNICODE 포맷으로 한글 인코딩 보장)
        try:
            text = self._hwp.GetTextFile("UNICODE", "")
            if text:
                return _clean(text)
        except Exception:
            pass

        # 방법 2: InitScan / GetText 루프
        try:
            self._hwp.InitScan()
            lines = []
            try:
                while True:
                    state, text = self._hwp.GetText()
                    if state == 0:  # 문서 끝
                        break
                    if text:
                        lines.append(text)
            finally:
                self._hwp.ReleaseScan()
            result = "\n".join(lines)
            return _clean(result)
        except Exception:
            pass

        return ""

    def get_full_text(self) -> str:
        return self._full_text

    def search(self, keyword: str) -> List[int]:
        if not keyword or not self._full_text:
            return []
        keyword_lower = keyword.lower()
        text_lower = self._full_text.lower()
        offsets = []
        start = 0
        while True:
            idx = text_lower.find(keyword_lower, start)
            if idx == -1:
                break
            offsets.append(idx)
            start = idx + 1
        return offsets

    def _replace_content(self, new_text: str):
        """COM API를 통해 문서 전체 텍스트 교체 (서식 손실)"""
        self._hwp.HAction.Run("MoveDocBegin")
        self._hwp.HAction.Run("SelectAll")
        self._hwp.HAction.Run("Delete")
        lines = new_text.split('\n')
        for i, line in enumerate(lines):
            param = self._hwp.HParameterSet.HInsertText
            self._hwp.HAction.GetDefault("InsertText", param.HSet)
            param.Text = line
            self._hwp.HAction.Execute("InsertText", param.HSet)
            if i < len(lines) - 1:
                self._hwp.HAction.Run("BreakPara")

    def save(self, new_text: str = None):
        if self._hwp is None:
            return
        if new_text is not None:
            self._replace_content(new_text)
        self._hwp.Save()

    def save_as(self, path: str, new_text: str = None):
        if self._hwp is None:
            return
        if new_text is not None:
            self._replace_content(new_text)
        self._hwp.SaveAs(os.path.abspath(path), "HWP", "")

    def close(self):
        try:
            if self._hwp is not None:
                self._hwp.Quit()
                self._hwp = None
        except Exception:
            pass
