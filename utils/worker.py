from PyQt5.QtCore import QThread, pyqtSignal


class SingleSlideRenderWorker(QThread):
    finished = pyqtSignal(int, str)   # (slide_0based, png_path)
    error = pyqtSignal(str)

    def __init__(self, ppt_path: str, slide_0based: int, out_png_path: str, parent=None):
        super().__init__(parent)
        self._ppt_path = ppt_path
        self._slide_0based = slide_0based
        self._out_png_path = out_png_path

    def run(self):
        import pythoncom
        pythoncom.CoInitialize()
        try:
            from core.ppt_renderer import PptRenderer
            renderer = PptRenderer()
            try:
                renderer.open(self._ppt_path)
                renderer.render_slide_to(self._slide_0based + 1, self._out_png_path)
                self.finished.emit(self._slide_0based, self._out_png_path)
            finally:
                renderer.close()
        except Exception as e:
            self.error.emit(str(e))
        finally:
            pythoncom.CoUninitialize()


class RenderWorker(QThread):
    slide_ready = pyqtSignal(int, str)   # (1-based index, png_path)
    finished = pyqtSignal(list)          # list of png_paths (ordered)
    error = pyqtSignal(str)

    def __init__(self, ppt_path: str, parent=None):
        super().__init__(parent)
        self._ppt_path = ppt_path
        self._running = True

    def stop(self):
        self._running = False

    def run(self):
        import pythoncom
        pythoncom.CoInitialize()
        try:
            from core.ppt_renderer import PptRenderer
            renderer = PptRenderer()
            try:
                count = renderer.open(self._ppt_path)
                paths = []
                for i in range(1, count + 1):
                    if not self._running:
                        break
                    png_path = renderer.render_slide(i)
                    paths.append(png_path)
                    self.slide_ready.emit(i, png_path)
                self.finished.emit(paths)
            finally:
                renderer.close()
        except Exception as e:
            self.error.emit(str(e))
        finally:
            pythoncom.CoUninitialize()
