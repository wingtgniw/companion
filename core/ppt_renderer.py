import os
import tempfile


class PptRenderer:
    def __init__(self):
        self._ppt_app = None
        self._presentation = None
        self._tmp_dir = tempfile.mkdtemp(prefix="ppt_viewer_")

    def open(self, ppt_path: str):
        import win32com.client

        abs_path = os.path.abspath(ppt_path)
        self._ppt_app = win32com.client.Dispatch("PowerPoint.Application")

        # Visible=False 는 일부 환경에서 거부됨 → 예외 무시하고 진행
        try:
            self._ppt_app.Visible = False
        except Exception:
            pass

        self._presentation = self._ppt_app.Presentations.Open(
            abs_path, ReadOnly=True, Untitled=False, WithWindow=False
        )
        return self._presentation.Slides.Count

    def render_slide(self, slide_index: int) -> str:
        """슬라이드를 PNG로 렌더링, 파일 경로 반환 (1-based index)"""
        out_path = os.path.abspath(
            os.path.join(self._tmp_dir, f"slide_{slide_index:04d}.png")
        )
        slide = self._presentation.Slides(slide_index)
        slide.Export(out_path, "PNG", 1920, 1080)
        return out_path

    def render_slide_to(self, slide_1based: int, out_path: str) -> str:
        """지정 경로에 슬라이드를 PNG로 렌더링 (1-based index)"""
        out_path = os.path.abspath(out_path)
        self._presentation.Slides(slide_1based).Export(out_path, "PNG", 1920, 1080)
        return out_path

    @property
    def slide_count(self) -> int:
        if self._presentation is None:
            return 0
        return self._presentation.Slides.Count

    @property
    def tmp_dir(self) -> str:
        return self._tmp_dir

    def close(self):
        try:
            if self._presentation is not None:
                self._presentation.Close()
                self._presentation = None
        except Exception:
            pass
        try:
            if self._ppt_app is not None:
                self._ppt_app.Quit()
                self._ppt_app = None
        except Exception:
            pass
