from typing import List


class WordHandler:
    def __init__(self):
        self._paragraphs: List[str] = []
        self._full_text: str = ""
        self._doc = None
        self._docx_path: str = ""

    def load(self, docx_path: str):
        from docx import Document
        self._doc = Document(docx_path)
        self._docx_path = docx_path
        self._paragraphs = [para.text for para in self._doc.paragraphs]
        self._full_text = "\n".join(self._paragraphs)

    def _apply_text(self, new_text: str):
        """편집된 텍스트를 Document 단락에 반영 (서식 최대한 보존)"""
        lines = new_text.split('\n')
        paras = self._doc.paragraphs
        for i, para in enumerate(paras):
            line = lines[i] if i < len(lines) else ""
            if para.runs:
                para.runs[0].text = line
                for r in para.runs[1:]:
                    r.text = ""
            else:
                para.add_run(line)
        # 단락 수보다 줄이 많으면 새 단락 추가
        for line in lines[len(paras):]:
            self._doc.add_paragraph(line)

    def save(self, new_text: str = None):
        if self._doc is None:
            return
        if new_text is not None:
            self._apply_text(new_text)
        self._doc.save(self._docx_path)

    def save_as(self, path: str, new_text: str = None):
        if self._doc is None:
            return
        if new_text is not None:
            self._apply_text(new_text)
        self._doc.save(path)

    def get_full_text(self) -> str:
        return self._full_text

    def search(self, keyword: str) -> List[int]:
        """키워드 매칭 위치의 문자 오프셋 목록 반환"""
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
