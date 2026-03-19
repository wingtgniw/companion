from typing import List

from pptx.enum.shapes import MSO_SHAPE_TYPE

RENDER_W = 1920
RENDER_H = 1080


class PptExtractor:
    def __init__(self):
        self._slide_texts: List[str] = []
        self._slide_shapes: list = []   # 슬라이드별 shape (left, top, width, height, text, real_idx, depth) EMU 목록
        self._slide_width: int = 1
        self._slide_height: int = 1
        self._prs = None
        self._ppt_path: str = ""

    # ------------------------------------------------------------------
    # GroupShape / Table 텍스트 추출 헬퍼
    # ------------------------------------------------------------------

    @staticmethod
    def _extract_table_text(shape) -> str:
        """Table shape의 모든 셀 텍스트를 줄바꿈으로 결합해 반환"""
        parts = []
        for row in shape.table.rows:
            for cell in row.cells:
                t = cell.text.strip()
                if t:
                    parts.append(t)
        return "\n".join(parts)

    @staticmethod
    def _collect_group_children(group_shape) -> list:
        """GroupShape 내부 자식 도형의 (left, top, width, height, text, -1, depth) 리스트 반환.
        좌표는 그룹 로컬→슬라이드 좌표로 변환하며, 중첩 그룹을 재귀 처리한다."""
        _NS = '{http://schemas.openxmlformats.org/drawingml/2006/main}'

        def _children(grp, grp_slide_x, grp_slide_y,
                      grp_slide_w, grp_slide_h, depth):
            results = []
            grp_sp = grp._element
            xfrm = grp_sp.find(f'.//{_NS}xfrm')

            ch_off_x = ch_off_y = 0
            ch_ext_cx = grp_slide_w or 1
            ch_ext_cy = grp_slide_h or 1

            if xfrm is not None:
                ch_off = xfrm.find(f'{_NS}chOff')
                ch_ext = xfrm.find(f'{_NS}chExt')
                if ch_off is not None and ch_ext is not None:
                    ch_off_x = int(ch_off.get('x', 0))
                    ch_off_y = int(ch_off.get('y', 0))
                    ch_ext_cx = int(ch_ext.get('cx', 1)) or 1
                    ch_ext_cy = int(ch_ext.get('cy', 1)) or 1

            scale_x = grp_slide_w / ch_ext_cx
            scale_y = grp_slide_h / ch_ext_cy

            for child in grp.shapes:
                sl = grp_slide_x + (child.left - ch_off_x) * scale_x
                st = grp_slide_y + (child.top - ch_off_y) * scale_y
                sw = child.width * scale_x
                sh = child.height * scale_y

                if child.shape_type == MSO_SHAPE_TYPE.GROUP:
                    text = child.text_frame.text if child.has_text_frame else ""
                    results.append((int(sl), int(st), int(sw), int(sh), text, -1, depth))
                    results.extend(
                        _children(child, sl, st, sw, sh, depth + 1))
                elif hasattr(child, 'has_table') and child.has_table:
                    text = PptExtractor._extract_table_text(child)
                    results.append((int(sl), int(st), int(sw), int(sh), text, -1, depth))
                else:
                    text = child.text_frame.text if child.has_text_frame else ""
                    results.append((int(sl), int(st), int(sw), int(sh), text, -1, depth))
            return results

        return _children(group_shape,
                         group_shape.left, group_shape.top,
                         group_shape.width, group_shape.height, 1)

    # ------------------------------------------------------------------

    def _refresh_slide_cache(self, slide_idx: int):
        slide = self._prs.slides[slide_idx]
        shapes_info = []
        texts = []
        for real_idx, shape in enumerate(slide.shapes):
            # 텍스트 추출 — Table이면 셀 텍스트
            if hasattr(shape, 'has_table') and shape.has_table:
                text = self._extract_table_text(shape)
            else:
                text = shape.text_frame.text if shape.has_text_frame else ""

            shapes_info.append((
                shape.left, shape.top, shape.width, shape.height,
                text, real_idx, 0
            ))
            if text.strip():
                texts.append(text)

            # GroupShape 자식들을 별도 항목으로 추가
            if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                for child_info in self._collect_group_children(shape):
                    shapes_info.append(child_info)
                    if child_info[4].strip():
                        texts.append(child_info[4])

        self._slide_shapes[slide_idx] = shapes_info
        self._slide_texts[slide_idx] = "\n".join(texts)

    def load(self, ppt_path: str):
        from pptx import Presentation
        prs = Presentation(ppt_path)
        self._prs = prs
        self._ppt_path = ppt_path
        self._slide_width = prs.slide_width
        self._slide_height = prs.slide_height
        n = len(prs.slides)
        self._slide_texts  = [""] * n
        self._slide_shapes = [[] for _ in range(n)]
        for i in range(n):
            self._refresh_slide_cache(i)

    def hit_shape(self, slide_idx: int, png_px: int, png_py: int) -> int:
        """PNG 픽셀 좌표에서 hit된 첫 번째 shape의 인덱스 반환 (없으면 -1)"""
        if slide_idx < 0 or slide_idx >= len(self._slide_shapes):
            return -1
        scale_x = RENDER_W / self._slide_width
        scale_y = RENDER_H / self._slide_height
        emu_x = png_px / scale_x
        emu_y = png_py / scale_y
        for i, shape in enumerate(self._slide_shapes[slide_idx]):
            left, top, width, height = shape[0], shape[1], shape[2], shape[3]
            real_idx = shape[5]
            if real_idx < 0:
                continue
            if left <= emu_x <= left + width and top <= emu_y <= top + height:
                return i
        return -1

    def get_shape_text(self, slide_idx: int, shape_idx: int) -> str:
        if slide_idx < 0 or slide_idx >= len(self._slide_shapes):
            return ""
        shapes = self._slide_shapes[slide_idx]
        if shape_idx < 0 or shape_idx >= len(shapes):
            return ""
        return shapes[shape_idx][4]

    def update_shape_text(self, slide_idx: int, shape_idx: int, new_text: str):
        """서식을 보존하며 shape 텍스트 교체, 캐시 갱신"""
        if self._prs is None:
            return
        shapes = self._slide_shapes[slide_idx]
        if shape_idx < 0 or shape_idx >= len(shapes):
            return
        real_idx = shapes[shape_idx][5]
        if real_idx < 0:
            return
        shape = self._prs.slides[slide_idx].shapes[real_idx]
        if not shape.has_text_frame:
            return
        tf = shape.text_frame
        new_lines = new_text.split('\n')
        for i, para in enumerate(tf.paragraphs):
            line = new_lines[i] if i < len(new_lines) else ""
            if para.runs:
                para.runs[0].text = line
                for r in para.runs[1:]:
                    r.text = ""
            else:
                para.add_run().text = line
        self._refresh_slide_cache(slide_idx)

    def add_shape(self, slide_idx: int, shape_type: str,
                  left: int, top: int, width: int, height: int,
                  fill_rgb: tuple, text: str):
        """슬라이드에 도형 추가, 캐시 갱신"""
        from pptx.util import Emu
        from pptx.dml.color import RGBColor
        slide = self._prs.slides[slide_idx]
        if shape_type == "TEXT_BOX":
            shape = slide.shapes.add_textbox(Emu(left), Emu(top), Emu(width), Emu(height))
        else:
            from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
            mso_type = getattr(MSO_AUTO_SHAPE_TYPE, shape_type)
            shape = slide.shapes.add_shape(mso_type, Emu(left), Emu(top), Emu(width), Emu(height))
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor(*fill_rgb)
        if text:
            shape.text_frame.text = text
        self._refresh_slide_cache(slide_idx)

    def get_shape_bbox_png(self, slide_idx: int, shape_idx: int) -> tuple:
        """shape의 PNG 픽셀 좌표 (x, y, w, h) 반환"""
        if slide_idx < 0 or slide_idx >= len(self._slide_shapes):
            return (0, 0, 0, 0)
        shapes = self._slide_shapes[slide_idx]
        if shape_idx < 0 or shape_idx >= len(shapes):
            return (0, 0, 0, 0)
        left, top, width, height = shapes[shape_idx][:4]
        scale_x = RENDER_W / self._slide_width
        scale_y = RENDER_H / self._slide_height
        return (int(left * scale_x), int(top * scale_y),
                int(width * scale_x), int(height * scale_y))

    def get_shape_properties(self, slide_idx: int, shape_idx: int) -> dict:
        """shape의 속성 dict 반환"""
        real_idx = self._slide_shapes[slide_idx][shape_idx][5]
        if real_idx < 0:
            return {"editable": False, "text": self._slide_shapes[slide_idx][shape_idx][4]}
        shape = self._prs.slides[slide_idx].shapes[real_idx]

        props = {
            "left": shape.left, "top": shape.top,
            "width": shape.width, "height": shape.height,
            "slide_w": self._slide_width, "slide_h": self._slide_height,
        }
        # 도형 타입
        try:
            if shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                props["shape_type"] = shape.auto_shape_type.name
            elif shape.shape_type == MSO_SHAPE_TYPE.TEXT_BOX:
                props["shape_type"] = "TEXT_BOX"
            else:
                props["shape_type"] = "OTHER"
        except Exception:
            props["shape_type"] = "OTHER"

        # 채우기 색 (solid가 아니면 None)
        try:
            from pptx.enum.dml import PP_FILL
            if shape.fill.type == PP_FILL.SOLID:
                rgb = shape.fill.fore_color.rgb
                props["fill_rgb"] = (rgb.red, rgb.green, rgb.blue)
            else:
                props["fill_rgb"] = None
        except Exception:
            props["fill_rgb"] = None

        # 텍스트
        props["text"] = shape.text_frame.text if shape.has_text_frame else ""

        # 폰트 (첫 번째 run 기준)
        props.update(font_name=None, font_size_pt=None,
                     font_bold=False, font_italic=False, font_color_rgb=None)
        if shape.has_text_frame:
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    try:
                        props["font_name"]      = run.font.name
                        props["font_size_pt"]   = run.font.size.pt if run.font.size else None
                        props["font_bold"]      = bool(run.font.bold)
                        props["font_italic"]    = bool(run.font.italic)
                        c = run.font.color.rgb
                        props["font_color_rgb"] = (c.red, c.green, c.blue)
                    except Exception:
                        pass
                    break
                else:
                    continue
                break
        return props

    def update_shape_geometry(self, slide_idx: int, shape_idx: int,
                               left: int, top: int, width: int, height: int):
        """shape 위치/크기 변경"""
        from pptx.util import Emu
        real_idx = self._slide_shapes[slide_idx][shape_idx][5]
        if real_idx < 0:
            return
        shape = self._prs.slides[slide_idx].shapes[real_idx]
        shape.left = Emu(left)
        shape.top = Emu(top)
        shape.width = Emu(width)
        shape.height = Emu(height)
        self._refresh_slide_cache(slide_idx)

    def update_shape_fill(self, slide_idx: int, shape_idx: int, fill_rgb: tuple):
        """shape 채우기 색 변경"""
        from pptx.dml.color import RGBColor
        real_idx = self._slide_shapes[slide_idx][shape_idx][5]
        if real_idx < 0:
            return
        shape = self._prs.slides[slide_idx].shapes[real_idx]
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor(*fill_rgb)
        self._refresh_slide_cache(slide_idx)

    def update_shape_font(self, slide_idx: int, shape_idx: int,
                           name, size_pt, bold, italic, color_rgb):
        """모든 단락의 모든 run에 폰트 적용"""
        from pptx.util import Pt
        from pptx.dml.color import RGBColor
        real_idx = self._slide_shapes[slide_idx][shape_idx][5]
        if real_idx < 0:
            return
        shape = self._prs.slides[slide_idx].shapes[real_idx]
        if not shape.has_text_frame:
            return
        for para in shape.text_frame.paragraphs:
            for run in para.runs:
                if name is not None:       run.font.name = name
                if size_pt is not None:    run.font.size = Pt(size_pt)
                if bold is not None:       run.font.bold = bold
                if italic is not None:     run.font.italic = italic
                if color_rgb is not None:  run.font.color.rgb = RGBColor(*color_rgb)

    def delete_shape(self, slide_idx: int, shape_idx: int):
        """도형 삭제"""
        real_idx = self._slide_shapes[slide_idx][shape_idx][5]
        if real_idx < 0:
            return
        shape = self._prs.slides[slide_idx].shapes[real_idx]
        shape.element.getparent().remove(shape.element)
        self._refresh_slide_cache(slide_idx)

    def save(self):
        if self._prs and self._ppt_path:
            self._prs.save(self._ppt_path)

    def save_as(self, path: str):
        if self._prs:
            self._prs.save(path)

    def get_slide_text(self, slide_index: int) -> str:
        """0-based index"""
        if 0 <= slide_index < len(self._slide_texts):
            return self._slide_texts[slide_index]
        return ""

    def search(self, keyword: str) -> List[int]:
        """키워드가 포함된 슬라이드의 0-based 인덱스 목록 반환"""
        if not keyword:
            return []
        keyword_lower = keyword.lower()
        return [
            i for i, text in enumerate(self._slide_texts)
            if keyword_lower in text.lower()
        ]

    def search_with_boxes(self, keyword: str) -> dict:
        """키워드가 포함된 shape의 PNG 픽셀 좌표 박스 반환
        반환: {slide_0based_index: [(x, y, w, h, depth), ...], ...}
        """
        if not keyword or not self._slide_shapes:
            return {}
        keyword_lower = keyword.lower()
        scale_x = RENDER_W / self._slide_width
        scale_y = RENDER_H / self._slide_height
        result = {}
        for idx, shapes_info in enumerate(self._slide_shapes):
            boxes = []
            for shape in shapes_info:
                left, top, width, height, text = shape[0], shape[1], shape[2], shape[3], shape[4]
                depth = shape[6]
                if keyword_lower in text.lower():
                    boxes.append((
                        left * scale_x,
                        top * scale_y,
                        width * scale_x,
                        height * scale_y,
                        depth,
                    ))
            if boxes:
                result[idx] = boxes
        return result
