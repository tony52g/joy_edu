#!/usr/bin/env python3
"""
중학교 1학년 Reading 스킬 향상을 위한 교육용 PPT 생성
Unit 1: Are You Ready? - What's in Your School Survival Kit?
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# === Color Palette ===
ORANGE = RGBColor(0xF4, 0x7B, 0x20)
DARK_ORANGE = RGBColor(0xE0, 0x60, 0x00)
BLUE = RGBColor(0x2E, 0x86, 0xC1)
DARK_BLUE = RGBColor(0x1A, 0x5B, 0x8C)
GREEN = RGBColor(0x27, 0xAE, 0x60)
DARK_GREEN = RGBColor(0x1E, 0x8C, 0x4C)
RED = RGBColor(0xE7, 0x4C, 0x3C)
PURPLE = RGBColor(0x8E, 0x44, 0xAD)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x33, 0x33, 0x33)
LIGHT_GRAY = RGBColor(0xF5, 0xF5, 0xF5)
GRAY = RGBColor(0x95, 0xA5, 0xA6)
YELLOW = RGBColor(0xFF, 0xD9, 0x3D)
LIGHT_YELLOW = RGBColor(0xFF, 0xF8, 0xE1)
LIGHT_BLUE = RGBColor(0xEB, 0xF5, 0xFB)
LIGHT_GREEN = RGBColor(0xEA, 0xFB, 0xEA)
LIGHT_ORANGE = RGBColor(0xFF, 0xF0, 0xE0)
LIGHT_PURPLE = RGBColor(0xF4, 0xEC, 0xF7)
CORAL = RGBColor(0xFF, 0x6B, 0x6B)
TEAL = RGBColor(0x00, 0xB8, 0x9C)


def add_shape_bg(slide, color, left=0, top=0, width=None, height=None):
    """배경 사각형 추가"""
    w = width or prs.slide_width
    h = height or prs.slide_height
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, w, h)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape


def add_rounded_rect(slide, left, top, width, height, color, border_color=None):
    """둥근 모서리 사각형 추가"""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(2)
    else:
        shape.line.fill.background()
    return shape


def add_text_box(slide, left, top, width, height, text, font_size=18,
                 color=BLACK, bold=False, alignment=PP_ALIGN.LEFT,
                 font_name="맑은 고딕"):
    """텍스트 박스 추가"""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    return txBox


def add_circle(slide, left, top, size, color):
    """원형 추가"""
    shape = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, size, size)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape


def add_rich_textbox(slide, left, top, width, height):
    """서식이 다른 텍스트를 추가할 수 있는 텍스트박스"""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    txBox.text_frame.word_wrap = True
    return txBox


def add_paragraph(text_frame, text, font_size=18, color=BLACK, bold=False,
                  alignment=PP_ALIGN.LEFT, font_name="맑은 고딕",
                  space_after=Pt(6), space_before=Pt(0)):
    """텍스트 프레임에 새 paragraph 추가"""
    if len(text_frame.paragraphs) == 1 and text_frame.paragraphs[0].text == "":
        p = text_frame.paragraphs[0]
    else:
        p = text_frame.add_paragraph()
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    p.space_after = space_after
    p.space_before = space_before
    return p


# ============================================================
# SLIDE 1: 표지 (Title Slide)
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank

# 배경 그라데이션 효과 (상단 오렌지, 하단 흰색)
add_shape_bg(slide, ORANGE, top=0, height=Inches(4.2))
add_shape_bg(slide, WHITE, top=Inches(4.2), height=Inches(3.3))

# 장식 원
add_circle(slide, Inches(0.3), Inches(0.3), Inches(1.2), RGBColor(0xFF, 0x9E, 0x50))
add_circle(slide, Inches(11.5), Inches(0.5), Inches(0.8), RGBColor(0xFF, 0x9E, 0x50))
add_circle(slide, Inches(10.8), Inches(5.8), Inches(1.0), RGBColor(0xFF, 0xE0, 0xB2))

# Unit 표시
add_rounded_rect(slide, Inches(4.8), Inches(0.5), Inches(3.7), Inches(0.7), DARK_ORANGE)
add_text_box(slide, Inches(4.8), Inches(0.5), Inches(3.7), Inches(0.7),
             "Unit 1  |  Reading Skills", 22, WHITE, True, PP_ALIGN.CENTER)

# 메인 타이틀
add_text_box(slide, Inches(1.5), Inches(1.5), Inches(10.3), Inches(1.2),
             "Are You Ready?", 52, WHITE, True, PP_ALIGN.CENTER)

add_text_box(slide, Inches(1.5), Inches(2.6), Inches(10.3), Inches(1.0),
             "What's in Your School Survival Kit?", 36, RGBColor(0xFF, 0xF0, 0xD0), True, PP_ALIGN.CENTER)

# 서브 타이틀 (한글)
add_text_box(slide, Inches(2.5), Inches(4.5), Inches(8.3), Inches(0.8),
             "중학교 1학년 영어 Reading 능력 향상 프로그램", 28, DARK_ORANGE, True, PP_ALIGN.CENTER)

# 학습 목표 박스
box = add_rounded_rect(slide, Inches(3.0), Inches(5.5), Inches(7.3), Inches(1.5), LIGHT_ORANGE, ORANGE)
txb = add_rich_textbox(slide, Inches(3.3), Inches(5.6), Inches(6.8), Inches(1.4))
add_paragraph(txb.text_frame, "Today's Learning Goals", 20, ORANGE, True, PP_ALIGN.CENTER)
add_paragraph(txb.text_frame, "1. 핵심 어휘를 익히고 문맥 속에서 이해하기", 16, BLACK, False, PP_ALIGN.LEFT)
add_paragraph(txb.text_frame, "2. 본문을 읽고 내용을 정확히 파악하기", 16, BLACK, False, PP_ALIGN.LEFT)
add_paragraph(txb.text_frame, "3. 읽은 내용을 요약하고 표현하기", 16, BLACK, False, PP_ALIGN.LEFT)


# ============================================================
# SLIDE 2: 학습 목표 상세
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_shape_bg(slide, WHITE)

# 상단 바
add_shape_bg(slide, BLUE, height=Inches(1.0))
add_text_box(slide, Inches(0.5), Inches(0.15), Inches(12), Inches(0.7),
             "Learning Objectives  |  학습 목표", 32, WHITE, True, PP_ALIGN.LEFT)

# 4개 목표 카드
goals = [
    ("Vocabulary", "핵심 어휘 학습", "본문에 나오는 20개 핵심\n단어를 예문과 함께 학습", ORANGE, LIGHT_ORANGE),
    ("Pre-Reading", "읽기 전 활동", "배경지식을 활성화하고\n본문 내용을 예측해보기", BLUE, LIGHT_BLUE),
    ("Reading", "본문 읽기", "본문을 단계별로 읽으며\n핵심 내용을 파악하기", GREEN, LIGHT_GREEN),
    ("Post-Reading", "읽기 후 활동", "본문 내용을 요약하고\n자신의 생각을 표현하기", PURPLE, LIGHT_PURPLE),
]

for i, (eng, kor, desc, accent, bg) in enumerate(goals):
    x = Inches(0.5 + i * 3.2)
    y = Inches(1.5)

    # 카드 배경
    add_rounded_rect(slide, x, y, Inches(2.9), Inches(5.3), bg, accent)

    # 숫자 원
    circle = add_circle(slide, x + Inches(1.05), y + Inches(0.3), Inches(0.8), accent)
    add_text_box(slide, x + Inches(1.05), y + Inches(0.35), Inches(0.8), Inches(0.7),
                 str(i + 1), 30, WHITE, True, PP_ALIGN.CENTER)

    # 영어 제목
    add_text_box(slide, x + Inches(0.2), y + Inches(1.3), Inches(2.5), Inches(0.5),
                 eng, 22, accent, True, PP_ALIGN.CENTER)

    # 한글 제목
    add_text_box(slide, x + Inches(0.2), y + Inches(1.8), Inches(2.5), Inches(0.5),
                 kor, 18, BLACK, True, PP_ALIGN.CENTER)

    # 구분선
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x + Inches(0.5), y + Inches(2.4), Inches(1.9), Pt(2))
    line.fill.solid()
    line.fill.fore_color.rgb = accent
    line.line.fill.background()

    # 설명
    add_text_box(slide, x + Inches(0.3), y + Inches(2.7), Inches(2.3), Inches(2.0),
                 desc, 16, BLACK, False, PP_ALIGN.CENTER)


# ============================================================
# SLIDE 3: Vocabulary (1) - 핵심 어휘 1~10
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_shape_bg(slide, WHITE)

add_shape_bg(slide, ORANGE, height=Inches(1.0))
add_text_box(slide, Inches(0.5), Inches(0.15), Inches(12), Inches(0.7),
             "Step 1  |  Vocabulary  핵심 어휘 (1~10)", 32, WHITE, True, PP_ALIGN.LEFT)

vocab1 = [
    ("favorite", "가장 좋아하는", "What's your favorite color?"),
    ("twin", "쌍둥이", "Please introduce your twin sister."),
    ("remember", "기억하다", "This is Ben. Do you remember him?"),
    ("erase", "지우다", "Don't erase the line."),
    ("same", "같은", "My sister and I have the same nose."),
    ("uniform", "교복, 유니폼", "The tie is part of the school uniform."),
    ("smile", "미소", "She says hello with a smile on her face."),
    ("mistake", "실수", "Everyone makes mistakes."),
    ("subject", "과목", "Math is my favorite subject."),
    ("survival kit", "생존 키트", "I have a survival kit in my car."),
]

# 좌측 5개, 우측 5개
for col in range(2):
    for row in range(5):
        idx = col * 5 + row
        word, meaning, example = vocab1[idx]

        x = Inches(0.3 + col * 6.5)
        y = Inches(1.2 + row * 1.2)

        # 번호 원
        num_circle = add_circle(slide, x, y + Inches(0.1), Inches(0.45), ORANGE)
        add_text_box(slide, x, y + Inches(0.13), Inches(0.45), Inches(0.4),
                     f"{idx+1:02d}", 14, WHITE, True, PP_ALIGN.CENTER)

        # 단어 카드
        card = add_rounded_rect(slide, x + Inches(0.55), y, Inches(5.7), Inches(1.05), LIGHT_ORANGE)

        # 영어 단어
        add_text_box(slide, x + Inches(0.7), y + Inches(0.05), Inches(2.0), Inches(0.45),
                     word, 20, DARK_ORANGE, True)

        # 한글 뜻
        add_text_box(slide, x + Inches(2.7), y + Inches(0.05), Inches(1.5), Inches(0.45),
                     meaning, 16, BLACK, False)

        # 예문
        add_text_box(slide, x + Inches(0.7), y + Inches(0.5), Inches(5.3), Inches(0.45),
                     f"Ex) {example}", 14, GRAY, False)


# ============================================================
# SLIDE 4: Vocabulary (2) - 핵심 어휘 11~20
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_shape_bg(slide, WHITE)

add_shape_bg(slide, ORANGE, height=Inches(1.0))
add_text_box(slide, Inches(0.5), Inches(0.15), Inches(12), Inches(0.7),
             "Step 1  |  Vocabulary  핵심 어휘 (11~20)", 32, WHITE, True, PP_ALIGN.LEFT)

vocab2 = [
    ("tightly", "꽉, 단단히", "She hugs him tightly."),
    ("Band-Aid", "반창고", "Do you need a Band-Aid?"),
    ("learn", "배우다", "You learn from your mistakes."),
    ("nervous", "긴장한", "I get nervous about the exam."),
    ("mirror", "거울", "He looks in the mirror every morning."),
    ("get hurt", "다치다, 상처받다", "Soccer players often get hurt."),
    ("angry", "화난", "He's really angry at me."),
    ("sticky note", "붙임쪽지", "I write his number on a sticky note."),
    ("go away", "사라지다", "My worries go away."),
    ("magician", "마술사", "He is a magician for the party."),
]

for col in range(2):
    for row in range(5):
        idx = col * 5 + row
        word, meaning, example = vocab2[idx]

        x = Inches(0.3 + col * 6.5)
        y = Inches(1.2 + row * 1.2)

        num_circle = add_circle(slide, x, y + Inches(0.1), Inches(0.45), ORANGE)
        add_text_box(slide, x, y + Inches(0.13), Inches(0.45), Inches(0.4),
                     f"{idx+11}", 14, WHITE, True, PP_ALIGN.CENTER)

        card = add_rounded_rect(slide, x + Inches(0.55), y, Inches(5.7), Inches(1.05), LIGHT_ORANGE)

        add_text_box(slide, x + Inches(0.7), y + Inches(0.05), Inches(2.0), Inches(0.45),
                     word, 20, DARK_ORANGE, True)

        add_text_box(slide, x + Inches(2.7), y + Inches(0.05), Inches(1.5), Inches(0.45),
                     meaning, 16, BLACK, False)

        add_text_box(slide, x + Inches(0.7), y + Inches(0.5), Inches(5.3), Inches(0.45),
                     f"Ex) {example}", 14, GRAY, False)


# ============================================================
# SLIDE 5: Vocabulary Quiz
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_shape_bg(slide, WHITE)

add_shape_bg(slide, ORANGE, height=Inches(1.0))
add_text_box(slide, Inches(0.5), Inches(0.15), Inches(12), Inches(0.7),
             "Step 1  |  Vocabulary Quiz  어휘 확인 퀴즈", 32, WHITE, True, PP_ALIGN.LEFT)

# 설명
add_text_box(slide, Inches(0.5), Inches(1.2), Inches(12), Inches(0.5),
             "다음 영어 단어의 뜻을 맞춰 봅시다! (Match the words with their meanings)", 18, BLACK, False, PP_ALIGN.CENTER)

quiz_items = [
    ("1. favorite", "(   )", "a. 긴장한"),
    ("2. remember", "(   )", "b. 가장 좋아하는"),
    ("3. nervous", "(   )", "c. 실수"),
    ("4. mistake", "(   )", "d. 기억하다"),
    ("5. survival kit", "(   )", "e. 미소"),
    ("6. smile", "(   )", "f. 생존 키트"),
    ("7. mirror", "(   )", "g. 사라지다"),
    ("8. get hurt", "(   )", "h. 거울"),
    ("9. tightly", "(   )", "i. 상처받다"),
    ("10. go away", "(   )", "j. 꽉, 단단히"),
]

# 좌측: 영어 단어, 우측: 한글 뜻
for i, (eng, blank, kor) in enumerate(quiz_items):
    y = Inches(1.9 + i * 0.52)

    bg_color = LIGHT_ORANGE if i % 2 == 0 else WHITE
    add_rounded_rect(slide, Inches(1.5), y, Inches(10.3), Inches(0.48), bg_color)

    add_text_box(slide, Inches(1.7), y + Inches(0.05), Inches(3.0), Inches(0.38),
                 eng, 17, DARK_ORANGE, True)

    add_text_box(slide, Inches(5.0), y + Inches(0.05), Inches(1.5), Inches(0.38),
                 blank, 17, GRAY, False, PP_ALIGN.CENTER)

    add_text_box(slide, Inches(7.0), y + Inches(0.05), Inches(4.0), Inches(0.38),
                 kor, 17, BLACK, False)


# ============================================================
# SLIDE 6: Pre-Reading - 읽기 전 활동
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_shape_bg(slide, WHITE)

add_shape_bg(slide, BLUE, height=Inches(1.0))
add_text_box(slide, Inches(0.5), Inches(0.15), Inches(12), Inches(0.7),
             "Step 2  |  Pre-Reading  읽기 전 활동", 32, WHITE, True, PP_ALIGN.LEFT)

# 질문 섹션
add_text_box(slide, Inches(0.5), Inches(1.3), Inches(12), Inches(0.6),
             "Think & Share!  생각하고 나누기", 26, BLUE, True, PP_ALIGN.CENTER)

questions = [
    ("Q1", "What is a 'survival kit'?\n'생존 키트'란 무엇일까요? 어떤 물건들이 들어있을까요?"),
    ("Q2", "중학교 첫날, 어떤 기분이었나요?\nHow did you feel on the first day of middle school?"),
    ("Q3", "학교생활에서 꼭 필요한 물건이 있다면?\nWhat items do you need for school life?"),
]

colors = [BLUE, TEAL, PURPLE]
bg_colors = [LIGHT_BLUE, RGBColor(0xE8, 0xF8, 0xF5), LIGHT_PURPLE]

for i, (q_num, q_text) in enumerate(questions):
    y = Inches(2.1 + i * 1.7)

    # 질문 카드
    add_rounded_rect(slide, Inches(1.0), y, Inches(11.3), Inches(1.5), bg_colors[i], colors[i])

    # Q번호
    q_circle = add_rounded_rect(slide, Inches(1.3), y + Inches(0.3), Inches(0.8), Inches(0.8), colors[i])
    add_text_box(slide, Inches(1.3), y + Inches(0.4), Inches(0.8), Inches(0.6),
                 q_num, 20, WHITE, True, PP_ALIGN.CENTER)

    # 질문 텍스트
    add_text_box(slide, Inches(2.4), y + Inches(0.2), Inches(9.5), Inches(1.1),
                 q_text, 18, BLACK, False)


# ============================================================
# SLIDE 7: Reading - 본문 읽기 (1) Ms. Seo의 소개
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_shape_bg(slide, WHITE)

add_shape_bg(slide, GREEN, height=Inches(1.0))
add_text_box(slide, Inches(0.5), Inches(0.15), Inches(12), Inches(0.7),
             "Step 3  |  Reading  본문 읽기 (Part 1)", 32, WHITE, True, PP_ALIGN.LEFT)

add_text_box(slide, Inches(0.5), Inches(1.1), Inches(12), Inches(0.5),
             "Ms. Seo's School Survival Kit  서 선생님의 학교 생존 키트", 22, GREEN, True, PP_ALIGN.CENTER)

# 본문 텍스트 - 영어
eng_box = add_rounded_rect(slide, Inches(0.4), Inches(1.7), Inches(6.2), Inches(5.3), LIGHT_GREEN, GREEN)
txb = add_rich_textbox(slide, Inches(0.7), Inches(1.85), Inches(5.6), Inches(5.0))
tf = txb.text_frame

passages = [
    ("Hello, everyone!", True),
    ("Welcome to my class!", False),
    ("", False),
    ("I'm Ms. Seo, your English teacher.", False),
    ("Today is the first day of middle school.", False),
    ("Are you nervous?", True),
    ("", False),
    ("I'm also nervous, but I feel okay", False),
    ("with this box.", False),
    ("This box is my school survival kit.", True),
    ("", False),
    ("I have many things in it.", False),
    ("First, I have some sticky notes.", False),
    ("I use them on the first day.", False),
    ("I write your names and remember them.", False),
    ("", False),
    ("Next, I have some candy.", False),
    ("These are for you.", False),
    ("They're sweet, like your smiles.", True),
]

for text, is_bold in passages:
    color = DARK_GREEN if is_bold else BLACK
    add_paragraph(tf, text, 15, color, is_bold, space_after=Pt(3))

# 한글 해석
kor_box = add_rounded_rect(slide, Inches(6.8), Inches(1.7), Inches(6.2), Inches(5.3), LIGHT_YELLOW, RGBColor(0xDD, 0xBB, 0x00))
txb2 = add_rich_textbox(slide, Inches(7.1), Inches(1.85), Inches(5.6), Inches(5.0))
tf2 = txb2.text_frame

kor_passages = [
    "안녕하세요, 여러분!",
    "제 수업에 오신 것을 환영합니다!",
    "",
    "저는 서 선생님이고, 여러분의 영어 선생님이에요.",
    "오늘은 중학교 첫날이네요.",
    "긴장되나요?",
    "",
    "저도 긴장되지만,",
    "이 상자가 있어서 괜찮아요.",
    "이 상자는 저의 학교 생존 키트예요.",
    "",
    "저는 이 안에 많은 것을 가지고 있답니다.",
    "첫째로, 붙임쪽지가 있어요.",
    "저는 그것들을 첫날에 사용한답니다.",
    "여러분의 이름을 적어서 기억해요.",
    "",
    "다음으로 사탕이 있어요.",
    "이것들은 여러분을 위한 거예요.",
    "그것들은 여러분의 미소처럼 달콤하답니다.",
]

for text in kor_passages:
    add_paragraph(tf2, text, 14, BLACK, False, space_after=Pt(3))


# ============================================================
# SLIDE 8: Reading - 본문 읽기 (2) 학생들의 Survival Kit
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_shape_bg(slide, WHITE)

add_shape_bg(slide, GREEN, height=Inches(1.0))
add_text_box(slide, Inches(0.5), Inches(0.15), Inches(12), Inches(0.7),
             "Step 3  |  Reading  본문 읽기 (Part 2)", 32, WHITE, True, PP_ALIGN.LEFT)

add_text_box(slide, Inches(0.5), Inches(1.1), Inches(12), Inches(0.5),
             "What do students want in their survival kits?  학생들은 무엇을 원할까?", 22, GREEN, True, PP_ALIGN.CENTER)

# Ms. Seo 질문
q_box = add_rounded_rect(slide, Inches(0.5), Inches(1.7), Inches(12.3), Inches(0.8), RGBColor(0xD5, 0xF5, 0xE3), GREEN)
add_text_box(slide, Inches(0.8), Inches(1.8), Inches(11.7), Inches(0.6),
             "Ms. Seo: \"Now, what do you want in your school survival kit?\"", 18, DARK_GREEN, True)

# 4명의 학생 카드
students = [
    ("Somin", "A mirror!",
     "I look in the mirror\nand say,\n\"Just be you!\"",
     "거울을 보고\n\"그냥 너답게 해!\"\n라고 말해요.",
     BLUE, LIGHT_BLUE),
    ("Jiwon", "A stress ball!",
     "I hold the ball tightly.\nThen my stress\ngoes away.",
     "공을 꽉 쥐면\n스트레스가\n사라져요.",
     TEAL, RGBColor(0xE8, 0xF8, 0xF5)),
    ("Mike", "An eraser!",
     "It erases my mistakes.\nI start all over again!",
     "실수를 지워주고\n다시 시작해요!",
     ORANGE, LIGHT_ORANGE),
    ("Emily", "A Band-Aid!",
     "My feelings get hurt\nsometimes.\nBut with it, I'm okay.",
     "감정이 상처받아도\n반창고가 있어서\n괜찮아요.",
     RED, RGBColor(0xFD, 0xED, 0xEC)),
]

for i, (name, item, eng_text, kor_text, accent, bg) in enumerate(students):
    x = Inches(0.3 + i * 3.25)
    y = Inches(2.7)

    # 카드
    add_rounded_rect(slide, x, y, Inches(3.0), Inches(4.5), bg, accent)

    # 이름
    name_bg = add_rounded_rect(slide, x + Inches(0.3), y + Inches(0.2), Inches(2.4), Inches(0.5), accent)
    add_text_box(slide, x + Inches(0.3), y + Inches(0.22), Inches(2.4), Inches(0.45),
                 name, 20, WHITE, True, PP_ALIGN.CENTER)

    # 아이템
    add_text_box(slide, x + Inches(0.2), y + Inches(0.85), Inches(2.6), Inches(0.45),
                 item, 20, accent, True, PP_ALIGN.CENTER)

    # 구분선
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x + Inches(0.5), y + Inches(1.35), Inches(2.0), Pt(1.5))
    line.fill.solid()
    line.fill.fore_color.rgb = accent
    line.line.fill.background()

    # 영어 텍스트
    add_text_box(slide, x + Inches(0.2), y + Inches(1.5), Inches(2.6), Inches(1.5),
                 eng_text, 14, BLACK, False, PP_ALIGN.CENTER)

    # 한글 해석
    add_text_box(slide, x + Inches(0.2), y + Inches(3.1), Inches(2.6), Inches(1.2),
                 kor_text, 13, GRAY, False, PP_ALIGN.CENTER)


# ============================================================
# SLIDE 9: Reading Strategy - 읽기 전략
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_shape_bg(slide, WHITE)

add_shape_bg(slide, PURPLE, height=Inches(1.0))
add_text_box(slide, Inches(0.5), Inches(0.15), Inches(12), Inches(0.7),
             "Reading Strategy  |  읽기 전략 배우기", 32, WHITE, True, PP_ALIGN.LEFT)

strategies = [
    ("Skimming\n훑어 읽기",
     "글 전체를 빠르게 읽으며\n주제(main idea)를 파악해요",
     "이 글의 주제는?\n→ 학교 생존 키트에 대한 이야기",
     BLUE, LIGHT_BLUE),
    ("Scanning\n찾아 읽기",
     "필요한 정보만 골라서\n빠르게 찾아 읽어요",
     "Somin이 원하는 물건은?\n→ A mirror (거울)",
     GREEN, LIGHT_GREEN),
    ("Guessing\n추측하며 읽기",
     "모르는 단어의 뜻을\n문맥에서 추측해요",
     "survival kit = 생존에 필요한\n물건들이 든 상자",
     ORANGE, LIGHT_ORANGE),
    ("Summarizing\n요약하기",
     "읽은 내용의 핵심을\n짧게 정리해요",
     "누가? 무엇을? 왜?\n로 정리하면 쉬워요!",
     PURPLE, LIGHT_PURPLE),
]

for i, (title, desc, example, accent, bg) in enumerate(strategies):
    x = Inches(0.3 + i * 3.25)
    y = Inches(1.3)

    # 카드
    add_rounded_rect(slide, x, y, Inches(3.0), Inches(5.8), bg, accent)

    # 전략 번호
    add_rounded_rect(slide, x + Inches(0.9), y + Inches(0.3), Inches(1.2), Inches(0.5), accent)
    add_text_box(slide, x + Inches(0.9), y + Inches(0.32), Inches(1.2), Inches(0.45),
                 f"Strategy {i+1}", 16, WHITE, True, PP_ALIGN.CENTER)

    # 전략 이름
    add_text_box(slide, x + Inches(0.2), y + Inches(1.0), Inches(2.6), Inches(0.9),
                 title, 20, accent, True, PP_ALIGN.CENTER)

    # 설명
    add_text_box(slide, x + Inches(0.2), y + Inches(2.1), Inches(2.6), Inches(1.2),
                 desc, 15, BLACK, False, PP_ALIGN.CENTER)

    # Example 박스
    add_rounded_rect(slide, x + Inches(0.2), y + Inches(3.5), Inches(2.6), Inches(2.0), WHITE, accent)
    add_text_box(slide, x + Inches(0.3), y + Inches(3.6), Inches(2.4), Inches(0.35),
                 "Example", 14, accent, True, PP_ALIGN.CENTER)
    add_text_box(slide, x + Inches(0.3), y + Inches(4.0), Inches(2.4), Inches(1.3),
                 example, 14, BLACK, False, PP_ALIGN.CENTER)


# ============================================================
# SLIDE 10: Reading Comprehension (1) - True or False
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_shape_bg(slide, WHITE)

add_shape_bg(slide, GREEN, height=Inches(1.0))
add_text_box(slide, Inches(0.5), Inches(0.15), Inches(12), Inches(0.7),
             "Step 4  |  Reading Check  내용 이해 확인 (T/F)", 32, WHITE, True, PP_ALIGN.LEFT)

add_text_box(slide, Inches(0.5), Inches(1.2), Inches(12), Inches(0.5),
             "본문 내용과 일치하면 T(True), 일치하지 않으면 F(False)를 쓰세요.", 18, BLACK, False, PP_ALIGN.CENTER)

tf_questions = [
    ("Ms. Seo is a math teacher.", "F", "She is an English teacher."),
    ("Today is the first day of middle school.", "T", "본문 첫 부분에 언급됨"),
    ("Ms. Seo is not nervous at all.", "F", "She is also nervous."),
    ("Ms. Seo has sticky notes in her kit.", "T", "이름을 적어 기억하기 위해"),
    ("The candy is for Ms. Seo.", "F", "These are for the students."),
    ("Somin wants a stress ball.", "F", "Somin wants a mirror."),
    ("Mike wants an eraser to erase his mistakes.", "T", "실수를 지우고 다시 시작"),
    ("Emily's feelings never get hurt.", "F", "Her feelings get hurt sometimes."),
]

for i, (question, answer, hint) in enumerate(tf_questions):
    y = Inches(1.9 + i * 0.65)

    bg_color = LIGHT_GREEN if i % 2 == 0 else WHITE
    add_rounded_rect(slide, Inches(0.5), y, Inches(12.3), Inches(0.58), bg_color)

    # 번호
    add_text_box(slide, Inches(0.7), y + Inches(0.08), Inches(0.5), Inches(0.4),
                 f"{i+1}.", 17, GREEN, True)

    # 문제
    add_text_box(slide, Inches(1.2), y + Inches(0.08), Inches(7.0), Inches(0.4),
                 question, 17, BLACK, False)

    # 답 칸
    ans_box = add_rounded_rect(slide, Inches(8.5), y + Inches(0.08), Inches(0.6), Inches(0.4), WHITE, GREEN)
    add_text_box(slide, Inches(8.5), y + Inches(0.08), Inches(0.6), Inches(0.4),
                 "(   )", 14, GRAY, False, PP_ALIGN.CENTER)

    # 힌트
    add_text_box(slide, Inches(9.3), y + Inches(0.08), Inches(3.3), Inches(0.4),
                 f"Hint: {hint}", 13, GRAY, False)


# ============================================================
# SLIDE 11: Reading Comprehension (2) - 빈칸 채우기
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_shape_bg(slide, WHITE)

add_shape_bg(slide, GREEN, height=Inches(1.0))
add_text_box(slide, Inches(0.5), Inches(0.15), Inches(12), Inches(0.7),
             "Step 4  |  Fill in the Blanks  빈칸 채우기", 32, WHITE, True, PP_ALIGN.LEFT)

# 보기 박스
word_box = add_rounded_rect(slide, Inches(1.0), Inches(1.2), Inches(11.3), Inches(0.8), LIGHT_GREEN, GREEN)
add_text_box(slide, Inches(1.3), Inches(1.25), Inches(1.0), Inches(0.7),
             "<보기>", 16, GREEN, True)
add_text_box(slide, Inches(2.3), Inches(1.35), Inches(9.5), Inches(0.5),
             "nervous    class    school    sticky    remember    smiles    stress    mistakes    feelings    you",
             17, BLACK, True, PP_ALIGN.CENTER)

fill_questions = [
    ("1", "Welcome to my ____________ !", "class"),
    ("2", "I'm also ____________ , but I feel okay with this box.", "nervous"),
    ("3", "First, I have some ____________ notes.", "sticky"),
    ("4", "I write your names and ____________ them.", "remember"),
    ("5", "They're sweet, like your ____________ .", "smiles"),
    ("6", "Then my ____________ goes away.", "stress"),
    ("7", "It erases my ____________ . I start all over again!", "mistakes"),
    ("8", "My ____________ get hurt sometimes.", "feelings"),
    ("9", "Just be ____________ !", "you"),
]

for i, (num, question, answer) in enumerate(fill_questions):
    y = Inches(2.3 + i * 0.55)

    bg_color = LIGHT_GREEN if i % 2 == 0 else WHITE
    add_rounded_rect(slide, Inches(1.0), y, Inches(11.3), Inches(0.5), bg_color)

    add_text_box(slide, Inches(1.3), y + Inches(0.05), Inches(10.5), Inches(0.4),
                 f"{num}. {question}", 17, BLACK, False)


# ============================================================
# SLIDE 12: Key Expressions - 핵심 표현 정리
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_shape_bg(slide, WHITE)

add_shape_bg(slide, TEAL, height=Inches(1.0))
add_text_box(slide, Inches(0.5), Inches(0.15), Inches(12), Inches(0.7),
             "Key Expressions  |  핵심 표현 정리", 32, WHITE, True, PP_ALIGN.LEFT)

expressions = [
    ("Welcome to ~", "~에 오신 것을 환영합니다",
     "Welcome to my class!", "제 수업에 오신 것을 환영합니다!", BLUE),
    ("feel okay with ~", "~가 있어서 괜찮다",
     "I feel okay with this box.", "이 상자가 있어서 괜찮아요.", GREEN),
    ("What do you want in ~?", "~에 무엇을 원하나요?",
     "What do you want in your kit?", "키트에 무엇을 원하나요?", ORANGE),
    ("Just be you!", "그냥 너답게 해!",
     "I say, 'Just be you!'", "나는 '그냥 너답게 해!'라고 말해요.", PURPLE),
    ("start all over again", "처음부터 다시 시작하다",
     "I start all over again!", "처음부터 다시 시작해요!", RED),
    ("go away", "사라지다",
     "My stress goes away.", "스트레스가 사라져요.", TEAL),
]

for i, (expr, meaning, eng_ex, kor_ex, accent) in enumerate(expressions):
    y = Inches(1.3 + i * 1.0)

    # 카드
    add_rounded_rect(slide, Inches(0.5), y, Inches(12.3), Inches(0.9),
                     LIGHT_BLUE if i % 2 == 0 else RGBColor(0xF8, 0xF9, 0xFA))

    # 번호
    num_c = add_circle(slide, Inches(0.7), y + Inches(0.15), Inches(0.55), accent)
    add_text_box(slide, Inches(0.7), y + Inches(0.17), Inches(0.55), Inches(0.5),
                 str(i+1), 18, WHITE, True, PP_ALIGN.CENTER)

    # 표현
    add_text_box(slide, Inches(1.5), y + Inches(0.05), Inches(3.5), Inches(0.4),
                 expr, 18, accent, True)

    # 뜻
    add_text_box(slide, Inches(1.5), y + Inches(0.45), Inches(3.5), Inches(0.35),
                 meaning, 14, GRAY, False)

    # 예문
    add_text_box(slide, Inches(5.5), y + Inches(0.05), Inches(3.5), Inches(0.4),
                 eng_ex, 15, BLACK, False)
    add_text_box(slide, Inches(9.2), y + Inches(0.05), Inches(3.3), Inches(0.4),
                 kor_ex, 14, GRAY, False)


# ============================================================
# SLIDE 13: Grammar in Context - be동사
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_shape_bg(slide, WHITE)

add_shape_bg(slide, DARK_BLUE, height=Inches(1.0))
add_text_box(slide, Inches(0.5), Inches(0.15), Inches(12), Inches(0.7),
             "Grammar in Reading  |  본문 속 문법 - be동사", 32, WHITE, True, PP_ALIGN.LEFT)

# be동사 규칙 표
table_bg = add_rounded_rect(slide, Inches(0.5), Inches(1.2), Inches(6.0), Inches(3.5), LIGHT_BLUE, BLUE)

# 표 내용
txb = add_rich_textbox(slide, Inches(0.8), Inches(1.3), Inches(5.5), Inches(3.3))
tf = txb.text_frame
add_paragraph(tf, "be동사: ~이다, ~있다, ~하다", 20, BLUE, True, PP_ALIGN.CENTER)
add_paragraph(tf, "", 8, BLACK, False)
add_paragraph(tf, "I  +  am       (I'm)", 17, BLACK, False, space_after=Pt(4))
add_paragraph(tf, "You / We / They  +  are   (You're)", 17, BLACK, False, space_after=Pt(4))
add_paragraph(tf, "He / She / It  +  is       (He's)", 17, BLACK, False, space_after=Pt(4))
add_paragraph(tf, "", 8, BLACK, False)
add_paragraph(tf, "부정: be동사 + not", 16, RED, True, space_after=Pt(4))
add_paragraph(tf, "  isn't / aren't", 16, RED, False, space_after=Pt(4))
add_paragraph(tf, "의문: Be동사 + 주어 ~?", 16, PURPLE, True, space_after=Pt(4))
add_paragraph(tf, "  Are you nervous?", 16, PURPLE, False)

# 본문에서 찾기
example_bg = add_rounded_rect(slide, Inches(6.8), Inches(1.2), Inches(6.2), Inches(3.5), LIGHT_YELLOW, RGBColor(0xDD, 0xBB, 0x00))
txb2 = add_rich_textbox(slide, Inches(7.1), Inches(1.3), Inches(5.6), Inches(3.3))
tf2 = txb2.text_frame
add_paragraph(tf2, "본문에서 be동사 찾기!", 20, DARK_ORANGE, True, PP_ALIGN.CENTER)
add_paragraph(tf2, "", 8, BLACK, False)

be_examples = [
    "I'm Ms. Seo. (I am)",
    "Today is the first day.",
    "Are you nervous?",
    "I'm also nervous.",
    "This box is my survival kit.",
    "These are for you.",
    "They're sweet. (They are)",
    "I'm okay. (I am)",
]

for ex in be_examples:
    add_paragraph(tf2, f"  {ex}", 15, BLACK, False, space_after=Pt(3))

# 연습 문제
practice_bg = add_rounded_rect(slide, Inches(0.5), Inches(5.0), Inches(12.3), Inches(2.2), LIGHT_GREEN, GREEN)
txb3 = add_rich_textbox(slide, Inches(0.8), Inches(5.1), Inches(11.7), Inches(2.0))
tf3 = txb3.text_frame
add_paragraph(tf3, "Practice!  알맞은 be동사를 넣어 봅시다", 20, GREEN, True)
add_paragraph(tf3, "", 6, BLACK, False)
add_paragraph(tf3, "1. I _______ ready for school.  (am / are / is)", 16, BLACK, False, space_after=Pt(4))
add_paragraph(tf3, "2. He _______ hungry.  (am / are / is)", 16, BLACK, False, space_after=Pt(4))
add_paragraph(tf3, "3. _______ you all in the same class?  (Am / Are / Is)", 16, BLACK, False, space_after=Pt(4))
add_paragraph(tf3, "4. They _______ my cousins.  (isn't / aren't)", 16, BLACK, False)


# ============================================================
# SLIDE 14: Grammar in Context - 일반동사
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_shape_bg(slide, WHITE)

add_shape_bg(slide, DARK_BLUE, height=Inches(1.0))
add_text_box(slide, Inches(0.5), Inches(0.15), Inches(12), Inches(0.7),
             "Grammar in Reading  |  본문 속 문법 - 일반동사", 32, WHITE, True, PP_ALIGN.LEFT)

# 일반동사 규칙
rule_bg = add_rounded_rect(slide, Inches(0.5), Inches(1.2), Inches(6.0), Inches(3.0), LIGHT_PURPLE, PURPLE)
txb = add_rich_textbox(slide, Inches(0.8), Inches(1.3), Inches(5.5), Inches(2.8))
tf = txb.text_frame
add_paragraph(tf, "일반동사 현재형", 20, PURPLE, True, PP_ALIGN.CENTER)
add_paragraph(tf, "", 6, BLACK, False)
add_paragraph(tf, "3인칭 단수(He/She/It): 동사 + -(e)s", 16, BLACK, True, space_after=Pt(4))
add_paragraph(tf, "  대부분: +s  (loves, plays)", 15, BLACK, False, space_after=Pt(3))
add_paragraph(tf, "  -o/-s/-x/-ch/-sh: +es  (does, goes)", 15, BLACK, False, space_after=Pt(3))
add_paragraph(tf, "  자음+y: y→i +es  (studies)", 15, BLACK, False, space_after=Pt(3))
add_paragraph(tf, "", 6, BLACK, False)
add_paragraph(tf, "부정: do/does + not + 동사원형", 16, RED, True, space_after=Pt(3))
add_paragraph(tf, "의문: Do/Does + 주어 + 동사원형?", 16, BLUE, True)

# 본문 예시
ex_bg = add_rounded_rect(slide, Inches(6.8), Inches(1.2), Inches(6.2), Inches(3.0), LIGHT_YELLOW, RGBColor(0xDD, 0xBB, 0x00))
txb2 = add_rich_textbox(slide, Inches(7.1), Inches(1.3), Inches(5.6), Inches(2.8))
tf2 = txb2.text_frame
add_paragraph(tf2, "본문에서 일반동사 찾기!", 20, DARK_ORANGE, True, PP_ALIGN.CENTER)
add_paragraph(tf2, "", 6, BLACK, False)

verb_examples = [
    "I have many things in it.",
    "I use them on the first day.",
    "I write your names.",
    "I hold the ball tightly.",
    "It erases my mistakes.",
    "My stress goes away.",
    "My feelings get hurt.",
]

for ex in verb_examples:
    add_paragraph(tf2, f"  {ex}", 15, BLACK, False, space_after=Pt(3))

# 연습 문제
practice_bg = add_rounded_rect(slide, Inches(0.5), Inches(4.5), Inches(12.3), Inches(2.7), LIGHT_GREEN, GREEN)
txb3 = add_rich_textbox(slide, Inches(0.8), Inches(4.6), Inches(11.7), Inches(2.5))
tf3 = txb3.text_frame
add_paragraph(tf3, "Practice!  괄호 안의 동사를 알맞은 형태로 바꿔 봅시다", 20, GREEN, True)
add_paragraph(tf3, "", 6, BLACK, False)
add_paragraph(tf3, "1. Jack _________ his teeth three times a day. (brush)", 16, BLACK, False, space_after=Pt(4))
add_paragraph(tf3, "2. The baby often _________ at night. (cry)", 16, BLACK, False, space_after=Pt(4))
add_paragraph(tf3, "3. Laura and Sue often _________ to the beach. (go)", 16, BLACK, False, space_after=Pt(4))
add_paragraph(tf3, "4. She _________ _________ good today. (not feel)", 16, BLACK, False, space_after=Pt(4))
add_paragraph(tf3, "5. _________ they _________ a bus to work? (take)", 16, BLACK, False)


# ============================================================
# SLIDE 15: Summary - 본문 요약 활동
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_shape_bg(slide, WHITE)

add_shape_bg(slide, PURPLE, height=Inches(1.0))
add_text_box(slide, Inches(0.5), Inches(0.15), Inches(12), Inches(0.7),
             "Step 5  |  Summary  본문 요약하기", 32, WHITE, True, PP_ALIGN.LEFT)

# 요약문 완성
summary_bg = add_rounded_rect(slide, Inches(0.5), Inches(1.2), Inches(12.3), Inches(3.5), LIGHT_PURPLE, PURPLE)
txb = add_rich_textbox(slide, Inches(0.8), Inches(1.3), Inches(11.7), Inches(3.3))
tf = txb.text_frame
add_paragraph(tf, "보기에서 알맞은 말을 골라 요약문을 완성해 봅시다", 20, PURPLE, True, PP_ALIGN.CENTER)
add_paragraph(tf, "", 6, BLACK, False)

# 보기
add_paragraph(tf, "<보기>  Band-Aid    nervous    candy    mirror", 18, DARK_ORANGE, True, PP_ALIGN.CENTER)
add_paragraph(tf, "", 8, BLACK, False)
add_paragraph(tf, "Our English teacher, Ms. Seo, has a school survival kit.", 17, BLACK, False, space_after=Pt(4))
add_paragraph(tf, "She is _____________ on the first day of middle school,", 17, BLACK, False, space_after=Pt(4))
add_paragraph(tf, "but she is okay with it.", 17, BLACK, False, space_after=Pt(4))
add_paragraph(tf, "She has sticky notes and some _____________ in it.", 17, BLACK, False, space_after=Pt(8))
add_paragraph(tf, "What do our classmates want in their school survival kits?", 17, BLACK, False, space_after=Pt(4))
add_paragraph(tf, "Somin chooses a _____________ for her kit,", 17, BLACK, False, space_after=Pt(4))
add_paragraph(tf, "Jiwon chooses a stress ball, Mike chooses an eraser,", 17, BLACK, False, space_after=Pt(4))
add_paragraph(tf, "and Emily chooses a _____________.", 17, BLACK, False)

# My Survival Kit 활동
my_kit_bg = add_rounded_rect(slide, Inches(0.5), Inches(5.0), Inches(12.3), Inches(2.2), LIGHT_ORANGE, ORANGE)
txb2 = add_rich_textbox(slide, Inches(0.8), Inches(5.1), Inches(11.7), Inches(2.0))
tf2 = txb2.text_frame
add_paragraph(tf2, "My School Survival Kit  나만의 학교 생존 키트 만들기", 22, ORANGE, True, PP_ALIGN.CENTER)
add_paragraph(tf2, "", 8, BLACK, False)
add_paragraph(tf2, "What do you want in YOUR school survival kit? Why?", 18, BLACK, True, PP_ALIGN.CENTER)
add_paragraph(tf2, "", 6, BLACK, False)
add_paragraph(tf2, "I want a/an _________________ in my school survival kit.", 17, BLACK, False, PP_ALIGN.CENTER, space_after=Pt(4))
add_paragraph(tf2, "Because _________________________________________________.", 17, BLACK, False, PP_ALIGN.CENTER)


# ============================================================
# SLIDE 16: Word Ordering - 문장 배열 연습
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_shape_bg(slide, WHITE)

add_shape_bg(slide, TEAL, height=Inches(1.0))
add_text_box(slide, Inches(0.5), Inches(0.15), Inches(12), Inches(0.7),
             "Step 6  |  Word Order  문장 배열 연습", 32, WHITE, True, PP_ALIGN.LEFT)

add_text_box(slide, Inches(0.5), Inches(1.2), Inches(12), Inches(0.5),
             "주어진 단어를 순서대로 바르게 배열하여 문장을 완성해 봅시다.", 18, BLACK, False, PP_ALIGN.CENTER)

order_questions = [
    ("1", "be / you / just", "I look in the mirror and say, \"__________________!\"", "Just be you!"),
    ("2", "goes / stress / away / my", "I hold the ball tightly. Then ____________________.", "my stress goes away"),
    ("3", "all / again / over", "I start ____________________!", "all over again"),
    ("4", "am / I / Sally", "____________________.", "I am Sally"),
    ("5", "my friend little Fox / This / is", "____________________.", "This is my friend little Fox"),
    ("6", "they / boys / are not", "____________________.", "They are not boys"),
]

for i, (num, words, sentence, answer) in enumerate(order_questions):
    y = Inches(1.8 + i * 0.9)

    bg = RGBColor(0xE8, 0xF8, 0xF5) if i % 2 == 0 else WHITE
    add_rounded_rect(slide, Inches(0.5), y, Inches(12.3), Inches(0.8), bg, TEAL)

    # 번호
    num_c = add_circle(slide, Inches(0.7), y + Inches(0.15), Inches(0.5), TEAL)
    add_text_box(slide, Inches(0.7), y + Inches(0.17), Inches(0.5), Inches(0.45),
                 num, 16, WHITE, True, PP_ALIGN.CENTER)

    # 단어 조각
    word_bg = add_rounded_rect(slide, Inches(1.4), y + Inches(0.1), Inches(3.5), Inches(0.35), YELLOW)
    add_text_box(slide, Inches(1.5), y + Inches(0.1), Inches(3.3), Inches(0.35),
                 f"( {words} )", 14, BLACK, True, PP_ALIGN.CENTER)

    # 문장
    add_text_box(slide, Inches(5.0), y + Inches(0.1), Inches(7.5), Inches(0.6),
                 sentence, 16, BLACK, False)


# ============================================================
# SLIDE 17: Wrap-Up & Reflection
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_shape_bg(slide, WHITE)

# 상단 그라데이션
add_shape_bg(slide, ORANGE, height=Inches(3.5))

add_text_box(slide, Inches(1.5), Inches(0.5), Inches(10.3), Inches(0.8),
             "Great Job!", 48, WHITE, True, PP_ALIGN.CENTER)

add_text_box(slide, Inches(1.5), Inches(1.3), Inches(10.3), Inches(0.6),
             "오늘의 학습을 정리해 봅시다", 28, RGBColor(0xFF, 0xE0, 0xB0), True, PP_ALIGN.CENTER)

# 체크리스트
checklist_bg = add_rounded_rect(slide, Inches(1.5), Inches(2.3), Inches(10.3), Inches(4.7), WHITE, ORANGE)
txb = add_rich_textbox(slide, Inches(2.0), Inches(2.5), Inches(9.3), Inches(4.3))
tf = txb.text_frame

add_paragraph(tf, "Today's Checklist  오늘 배운 것 확인하기", 24, ORANGE, True, PP_ALIGN.CENTER)
add_paragraph(tf, "", 10, BLACK, False)

checklist = [
    "Unit 1의 핵심 어휘 20개를 학습했다.",
    "읽기 전략(Skimming, Scanning, Guessing, Summarizing)을 이해했다.",
    "본문 'What's in Your School Survival Kit?'를 읽고 내용을 이해했다.",
    "Ms. Seo와 학생들이 선택한 survival kit 물건과 이유를 파악했다.",
    "be동사와 일반동사를 본문 속에서 구별할 수 있다.",
    "본문 내용을 요약하고, 나만의 survival kit을 만들어 발표할 수 있다.",
]

for item in checklist:
    add_paragraph(tf, f"  {item}", 17, BLACK, False, space_after=Pt(10))

# 격려 메시지
add_text_box(slide, Inches(1.5), Inches(7.1), Inches(10.3), Inches(0.4),
             "Let's have a great year!  좋은 한 해를 보내도록 합시다!", 18, ORANGE, True, PP_ALIGN.CENTER)

# ============================================================
# 저장
# ============================================================
output_path = "/Users/jun/tony_claude/joy_edu/Unit1_Reading_Skills.pptx"
prs.save(output_path)
print(f"PPT 파일 생성 완료: {output_path}")
