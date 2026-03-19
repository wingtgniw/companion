# -*- coding: utf-8 -*-
"""테스트용 스토리보드 PPTX와 원고 DOCX 생성 스크립트"""

import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from docx import Document
from docx.shared import Pt as DPt, RGBColor as DRGBColor


SLIDES_DATA = [
    {
        "title": "S#01  오프닝 / 도입부",
        "scene": "[씬 1] 새벽 도시 전경. 한강 위로 안개가 피어오른다.",
        "dialogue": "NA: 어느 도시에나 잊혀진 이야기가 있다. 이것은 그 중 하나다.",
        "note": "EXT. 한강 – 새벽 05:30 / 드론샷 → 타이틀 인",
    },
    {
        "title": "S#02  주인공 등장",
        "scene": "[씬 2] 낡은 아파트 옥상. 주인공 지우(28)가 난간에 기대어 커피를 마신다.",
        "dialogue": "지우: (혼잣말) 오늘도 어김없이 시작이네.",
        "note": "INT./EXT. 옥상 – 연속 / 핸드헬드 클로즈업",
    },
    {
        "title": "S#03  사건의 발단",
        "scene": "[씬 3] 지우의 핸드폰에 모르는 번호로 문자가 온다. '당신만이 진실을 알고 있습니다.'",
        "dialogue": "지우: (당황하며) 이게 무슨...",
        "note": "INSERT SHOT – 핸드폰 화면 / 긴장감 조성 BGM 시작",
    },
    {
        "title": "S#04  첫 번째 단서",
        "scene": "[씬 4] 지우가 문자 발신지를 추적해 폐공장 창고에 도착한다.",
        "dialogue": "지우: 누구야? 거기 누구 있어?",
        "note": "EXT. 폐공장 – 낮 / 와이드샷 후 줌인",
    },
    {
        "title": "S#05  조력자 등장",
        "scene": "[씬 5] 어둠 속에서 현수(35)가 나타난다. 그는 실종된 기자였다.",
        "dialogue": "현수: 찾아와줄 줄 알았어. 우리 시간이 없어.",
        "note": "INT. 창고 – 저조도 조명 / 반측면 조명으로 인물 강조",
    },
    {
        "title": "S#06  갈등 고조",
        "scene": "[씬 6] 현수가 내미는 USB에는 고위 관료의 비리 영상이 담겨 있다.",
        "dialogue": "지우: 이걸 왜 나한테?\n현수: 당신 아버지가 부탁했으니까.",
        "note": "CU – USB 클로즈업 / 배경음 OFF → 침묵 강조",
    },
    {
        "title": "S#07  추격전",
        "scene": "[씬 7] 공장 밖에서 검은 SUV 두 대가 진입한다. 지우와 현수는 뒷문으로 탈출한다.",
        "dialogue": "현수: 뛰어!\n지우: (뛰면서) 저 사람들이 누구야!",
        "note": "EXT./INT. 폐공장 – 핸드헬드 / 빠른 컷 편집",
    },
    {
        "title": "S#08  은신처",
        "scene": "[씬 8] 지하철 역사 근처 오래된 인쇄소. 현수의 거점이다.",
        "dialogue": "현수: 여기서 24시간은 버틸 수 있어.\n지우: 아버지가 살아 있어?",
        "note": "INT. 인쇄소 – 밤 / 따뜻한 조명, 안정감",
    },
    {
        "title": "S#09  반전",
        "scene": "[씬 9] 현수가 보여주는 사진 속 인물 – 지우의 아버지가 비리 연루자 명단에 있다.",
        "dialogue": "지우: (충격) 이게... 아버지가 그쪽 사람이었다고?\n현수: 당신이 직접 확인해야 해.",
        "note": "CU – 명단 클로즈업 후 지우 리액션 / 감정 BGM",
    },
    {
        "title": "S#10  클라이맥스",
        "scene": "[씬 10] 새벽, 지우가 단독으로 비리 현장을 찾아간다. 카메라를 들고.",
        "dialogue": "NA: 진실은 언제나 두 개의 얼굴을 가지고 있다. 어느 쪽을 택할 것인가.",
        "note": "EXT. 청사 – 새벽 / 오프닝과 대칭 구도, 타이틀 아웃",
    },
]


def create_storyboard_pptx(path: str):
    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    blank_layout = prs.slide_layouts[6]

    for data in SLIDES_DATA:
        slide = prs.slides.add_slide(blank_layout)

        # 배경 (짙은 남색)
        bg = slide.background.fill
        bg.solid()
        bg.fore_color.rgb = RGBColor(0x1A, 0x1A, 0x2E)

        # 타이틀
        tb = slide.shapes.add_textbox(Inches(0.4), Inches(0.15), Inches(12.5), Inches(0.85))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = data["title"]
        p.font.size = Pt(28)
        p.font.bold = True
        p.font.color.rgb = RGBColor(0xE9, 0x4F, 0x37)

        # 씬 설명
        tb2 = slide.shapes.add_textbox(Inches(0.4), Inches(1.1), Inches(12.5), Inches(2.0))
        tf2 = tb2.text_frame
        tf2.word_wrap = True
        p2 = tf2.paragraphs[0]
        p2.text = data["scene"]
        p2.font.size = Pt(18)
        p2.font.color.rgb = RGBColor(0xE0, 0xE0, 0xE0)

        # 대사 헤더
        tb3 = slide.shapes.add_textbox(Inches(0.4), Inches(3.2), Inches(12.5), Inches(2.4))
        tf3 = tb3.text_frame
        tf3.word_wrap = True
        p3h = tf3.paragraphs[0]
        p3h.text = "[ 대사 ]"
        p3h.font.size = Pt(13)
        p3h.font.bold = True
        p3h.font.color.rgb = RGBColor(0xF6, 0xC9, 0x0E)

        for line in data["dialogue"].split("\n"):
            p3 = tf3.add_paragraph()
            p3.text = line
            p3.font.size = Pt(16)
            p3.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

        # 촬영 메모
        tb4 = slide.shapes.add_textbox(Inches(0.4), Inches(5.9), Inches(12.5), Inches(0.85))
        tf4 = tb4.text_frame
        tf4.word_wrap = True
        p4 = tf4.paragraphs[0]
        p4.text = "[ 촬영 메모 ]  " + data["note"]
        p4.font.size = Pt(13)
        p4.font.italic = True
        p4.font.color.rgb = RGBColor(0x88, 0xC0, 0xD0)

    prs.save(path)
    print(f"PPTX 저장: {path}  ({os.path.getsize(path):,} bytes, {len(SLIDES_DATA)} slides)")


def create_manuscript_docx(path: str):
    doc = Document()

    # 제목
    title = doc.add_heading("진실의 두 얼굴", level=0)

    doc.add_paragraph("장르: 스릴러 / 드라마")
    doc.add_paragraph("작가: 홍길동")
    doc.add_paragraph("버전: v1.0 (2026.03)")
    doc.add_paragraph("")

    MANUSCRIPT = [
        ("S#01  오프닝 / 도입부", 1,
         "새벽 다섯 시 삼십 분. 한강 위로 안개가 낮게 깔린다. 도시는 아직 잠들어 있고, 강물만이 말없이 흐른다.",
         "NA(내레이션): 어느 도시에나 잊혀진 이야기가 있다. 이것은 그 중 하나다."),

        ("S#02  주인공 등장", 1,
         "낡은 아파트 옥상. 주인공 지우(28세, 프리랜서 사진작가)가 녹슨 난간에 기대어 커피를 홀짝인다. 피곤한 눈빛, 하지만 예민한 관찰자의 시선.",
         "지우: (혼잣말) 오늘도 어김없이 시작이네."),

        ("S#03  사건의 발단", 1,
         "지우의 핸드폰이 진동한다. 발신자 미표시. 문자 한 통. '당신만이 진실을 알고 있습니다.'",
         "지우: (당황하며) 이게 무슨..."),

        ("S#04  첫 번째 단서", 1,
         "지우는 문자에 첨부된 좌표를 따라 도심 외곽 폐공장에 도착한다. 낮인데도 으스스한 기운이 감돈다. 창고 문은 살짝 열려 있다.",
         "지우: 누구야? 거기 누구 있어?"),

        ("S#05  조력자 등장", 1,
         "어둠 속에서 남자가 나타난다. 현수(35세). 3년 전 실종 처리된 탐사 기자. 야윈 얼굴에 초조함이 가득하다.",
         "현수: 찾아와줄 줄 알았어. 우리 시간이 없어."),

        ("S#06  갈등 고조", 1,
         "현수가 낡은 재킷 안주머니에서 USB를 꺼낸다. 손이 떨린다. 그 안에는 고위 관료와 건설업자 사이의 로비 영상이 담겨 있다.",
         "지우: 이걸 왜 나한테?\n현수: 당신 아버지가 부탁했으니까."),

        ("S#07  추격전", 1,
         "그 순간 엔진 소리. 공장 정문으로 검은 SUV 두 대가 먼지를 일으키며 진입한다. 현수는 지우의 손을 잡아끈다.",
         "현수: 뛰어!\n지우: (뛰면서) 저 사람들이 누구야!"),

        ("S#08  은신처", 1,
         "지하철 2호선 합정역 인근 오래된 인쇄소. 현수가 미리 준비해둔 은신처다. 바닥에 노트북과 파일 박스가 어지럽게 쌓여 있다.",
         "현수: 여기서 24시간은 버틸 수 있어.\n지우: 아버지가 살아 있어?"),

        ("S#09  반전", 1,
         "현수가 노트북 화면을 연다. 스크롤되는 명단. 지우의 눈이 커진다. 아버지의 이름이 비리 연루자 목록 세 번째 줄에 있다.",
         "지우: (충격) 이게... 아버지가 그쪽 사람이었다고?\n현수: 당신이 직접 확인해야 해."),

        ("S#10  클라이맥스", 1,
         "다시 새벽. 지우가 홀로 청사 앞에 선다. 손에는 카메라. 눈빛은 단단하다. 오프닝의 한강 안개와 대칭을 이루는 구도.",
         "NA(내레이션): 진실은 언제나 두 개의 얼굴을 가지고 있다. 어느 쪽을 택할 것인가."),
    ]

    for scene_title, level, desc, dialogue in MANUSCRIPT:
        doc.add_heading(scene_title, level=level)
        doc.add_paragraph(desc)
        for line in dialogue.split("\n"):
            p = doc.add_paragraph(line)
            p.paragraph_format.left_indent = DPt(24)
        doc.add_paragraph("")

    doc.save(path)
    print(f"DOCX 저장: {path}  ({os.path.getsize(path):,} bytes)")


if __name__ == "__main__":
    create_storyboard_pptx("test_storyboard.pptx")
    create_manuscript_docx("test_manuscript_scenario.docx")
    print("완료!")
