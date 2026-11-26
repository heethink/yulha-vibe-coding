# -*- coding: utf-8 -*-
import pptx
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

def create_presentation():
    prs = pptx.Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    # Color Palette - High Contrast Dark Mode
    BG_DARK = RGBColor(15, 23, 42)        # #0f172a Deep Slate Navy
    CARD_BG = RGBColor(30, 41, 59)        # #1e293b Slate 800
    CARD_BORDER = RGBColor(51, 65, 85)    # #334155 Slate 700
    TEXT_WHITE = RGBColor(255, 255, 255)  # #ffffff
    TEXT_MUTED = RGBColor(148, 163, 184)  # #94a3b8 Slate 400
    TEXT_LIGHT = RGBColor(226, 232, 240)  # #e2e8f0 Slate 200

    # Accent Colors (Vibrant for distance visibility)
    CYAN = RGBColor(56, 189, 248)         # #38bdf8
    AMBER = RGBColor(251, 191, 36)        # #fbbf24
    GREEN = RGBColor(52, 211, 153)        # #34d399
    ROSE = RGBColor(248, 113, 113)        # #f87171
    PURPLE = RGBColor(167, 139, 250)      # #a78bfa
    BLUE_ACCENT = RGBColor(59, 130, 246)  # #3b82f6

    FONT_FAMILY = "Apple SD Gothic Neo"

    def set_bg(slide):
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
        bg.fill.solid()
        bg.fill.fore_color.rgb = BG_DARK
        bg.line.color.rgb = BG_DARK
        return bg

    def add_header(slide, badge, title, subtitle=None, badge_color=CYAN):
        # Badge
        badge_box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(0.55), Inches(3.2), Inches(0.48))
        badge_box.fill.solid()
        badge_box.fill.fore_color.rgb = CARD_BG
        badge_box.line.color.rgb = badge_color
        badge_box.line.width = Pt(1.5)
        tf = badge_box.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.15)
        tf.margin_top = Inches(0.08)
        p = tf.paragraphs[0]
        p.text = badge
        p.font.name = FONT_FAMILY
        p.font.size = Pt(15)
        p.font.bold = True
        p.font.color.rgb = badge_color

        # Title
        title_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.1), Inches(11.7), Inches(0.8))
        tf_t = title_box.text_frame
        tf_t.word_wrap = True
        tf_t.margin_left = tf_t.margin_right = tf_t.margin_top = tf_t.margin_bottom = 0
        p_t = tf_t.paragraphs[0]
        p_t.text = title
        p_t.font.name = FONT_FAMILY
        p_t.font.size = Pt(32)
        p_t.font.bold = True
        p_t.font.color.rgb = TEXT_WHITE

        if subtitle:
            sub_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.85), Inches(11.7), Inches(0.5))
            tf_s = sub_box.text_frame
            tf_s.word_wrap = True
            tf_s.margin_left = tf_s.margin_right = tf_s.margin_top = tf_s.margin_bottom = 0
            p_s = tf_s.paragraphs[0]
            p_s.text = subtitle
            p_s.font.name = FONT_FAMILY
            p_s.font.size = Pt(18)
            p_s.font.bold = False
            p_s.font.color.rgb = TEXT_MUTED

    def add_card(slide, left, top, width, height, title, items, badge_num=None, accent_color=CYAN, card_bg=CARD_BG):
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
        card.fill.solid()
        card.fill.fore_color.rgb = card_bg
        card.line.color.rgb = CARD_BORDER
        card.line.width = Pt(1.5)

        tf = card.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.3)
        tf.margin_right = Inches(0.3)
        tf.margin_top = Inches(0.3)
        tf.margin_bottom = Inches(0.2)

        # Title paragraph
        p = tf.paragraphs[0]
        if badge_num:
            run_num = p.add_run()
            run_num.text = f"{badge_num}  "
            run_num.font.name = FONT_FAMILY
            run_num.font.size = Pt(22)
            run_num.font.bold = True
            run_num.font.color.rgb = accent_color

        run_title = p.add_run()
        run_title.text = title
        run_title.font.name = FONT_FAMILY
        run_title.font.size = Pt(22)
        run_title.font.bold = True
        run_title.font.color.rgb = TEXT_WHITE

        for item in items:
            p_item = tf.add_paragraph()
            p_item.font.name = FONT_FAMILY
            p_item.font.size = Pt(17)
            p_item.space_before = Pt(8)
            
            if isinstance(item, tuple):
                # (highlight_prefix, normal_text)
                r_pre = p_item.add_run()
                r_pre.text = item[0] + " "
                r_pre.font.bold = True
                r_pre.font.color.rgb = accent_color
                r_text = p_item.add_run()
                r_text.text = item[1]
                r_text.font.bold = False
                r_text.font.color.rgb = TEXT_LIGHT
            else:
                r_text = p_item.add_run()
                r_text.text = item
                r_text.font.bold = False
                r_text.font.color.rgb = TEXT_LIGHT

    # ==========================================
    # SLIDE 1: Title Slide
    # ==========================================
    s1 = prs.slides.add_slide(blank_layout)
    set_bg(s1)

    # Title box
    tbox = s1.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(11.333), Inches(3.5))
    tf1 = tbox.text_frame
    tf1.word_wrap = True

    p0 = tf1.paragraphs[0]
    p0.text = "AI 바이브코딩 실전 실습 가이드"
    p0.font.name = FONT_FAMILY
    p0.font.size = Pt(24)
    p0.font.bold = True
    p0.font.color.rgb = CYAN

    p1 = tf1.add_paragraph()
    p1.text = "코딩 한 줄 없이 만드는\n4가지 실전 웹 & AI 프로젝트"
    p1.font.name = FONT_FAMILY
    p1.font.size = Pt(46)
    p1.font.bold = True
    p1.font.color.rgb = TEXT_WHITE
    p1.space_before = Pt(16)

    p2 = tf1.add_paragraph()
    p2.text = "💡 원하는 것을 말로 정확히 설명하고, 확인하고, 대화로 고쳐나가는 바이브코딩 워크숍"
    p2.font.name = FONT_FAMILY
    p2.font.size = Pt(20)
    p2.font.color.rgb = AMBER
    p2.space_before = Pt(20)

    # Bottom Meta Bar
    meta = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.0), Inches(5.8), Inches(11.333), Inches(0.9))
    meta.fill.solid()
    meta.fill.fore_color.rgb = CARD_BG
    meta.line.color.rgb = CARD_BORDER
    tf_m = meta.text_frame
    p_m = tf_m.paragraphs[0]
    p_m.text = "🎯 실습 1 : 빵집 랜딩페이지    |    🎯 실습 2 : 별 받기 게임    |    🎯 실습 3 : 3D 태양계    |    🎯 실습 4 : 허공 그림판"
    p_m.font.name = FONT_FAMILY
    p_m.font.size = Pt(18)
    p_m.font.bold = True
    p_m.font.color.rgb = TEXT_LIGHT
    p_m.alignment = PP_ALIGN.CENTER

    # ==========================================
    # SLIDE 2: 4 Practice Overview
    # ==========================================
    s2 = prs.slides.add_slide(blank_layout)
    set_bg(s2)
    add_header(s2, "TODAY'S ROADMAP", "오늘 우리가 직접 만들어볼 4가지 결과물", "쉬운 기초 웹페이지부터 고난도 3D 인터랙션과 AI 비전까지 순서대로 정복합니다.", CYAN)

    w = 2.7
    h = 4.4
    top_pos = 2.4
    cards_data = [
        ("01", "동네 빵집 웹", CYAN, [
            ("주제", "오늘굽는빵 랜딩페이지"),
            ("방식", "프롬프트 4대 공식 한번에 요청"),
            ("학습", "HTML 파일 저장 & 브라우저 실행"),
            ("핵심", "코딩 0줄로 완성 웹사이트")
        ]),
        ("02", "별 받기 게임", GREEN, [
            ("주제", "하늘에서 별 받는 미니게임"),
            ("방식", "계획 모드로 AI와 질문/답변"),
            ("학습", "규칙·조작·난이도 단계적 기획"),
            ("핵심", "아이디어만으로 게임 제작")
        ]),
        ("03", "3D 태양계", AMBER, [
            ("주제", "마우스로 돌려보는 입체 우주"),
            ("방식", "Three.js 3D 라이브러리 활용"),
            ("학습", "시점 회전/줌, 행성 클릭 정보"),
            ("핵심", "복잡한 3D 그래픽 즉시 구현")
        ]),
        ("04", "허공 그림판", ROSE, [
            ("주제", "AI 손인식 제스처 그림판"),
            ("방식", "MediaPipe 21개 관절 추적"),
            ("학습", "검지로 그리기, 🖐️로 지우기"),
            ("핵심", "웹캠 AI 비전 인터랙션")
        ])
    ]
    for i, (num, title, color, items) in enumerate(cards_data):
        l_pos = 0.8 + i * 2.95
        add_card(s2, l_pos, top_pos, w, h, title, items, badge_num=num, accent_color=color)

    # ==========================================
    # SLIDE 3: Usage Limits Warning
    # ==========================================
    s3 = prs.slides.add_slide(blank_layout)
    set_bg(s3)
    add_header(s3, "IMPORTANT NOTICE", "⚠️ 필수 확인! ChatGPT / Codex 사용량 한도 안내", "에이전트 기능은 무제한이 아닙니다. 수업 실습을 완주하기 위해 꼭 지켜주세요.", ROSE)

    # Two big warning cards
    add_card(s3, 0.8, 2.4, 5.7, 4.4, "5시간 단위 한도", [
        ("의미", "짧은 시간에 몰아 쓰는 양을 제한하는 한도"),
        ("다 쓰면", "표시된 시간이 지나 초기화될 때까지 대기 필요"),
        ("영향", "요청이 너무 길거나 잦은 재요청 시 급격히 소진"),
        ("주의", "무의미한 연속 재생성을 피하고 신중히 프롬프트 전송")
    ], badge_num="01", accent_color=ROSE)

    add_card(s3, 6.8, 2.4, 5.7, 4.4, "주간 사용 한도 (Weekly)", [
        ("의미", "일주일 동안 쓸 수 있는 전체 총 사용량"),
        ("다 쓰면", "5시간 한도가 남아있어도 다음 주까지 사용 불가!"),
        ("공유", "Codex, Work, 워크스페이스 에이전트가 공유"),
        ("수업 팁", "개인 작업은 주말/수업 후에! 수업 시간을 위해 아껴두기")
    ], badge_num="02", accent_color=AMBER)

    # ==========================================
    # SLIDE 4: Practice 1 Overview & Prompt Formula
    # ==========================================
    s4 = prs.slides.add_slide(blank_layout)
    set_bg(s4)
    add_header(s4, "실습 1 · 무작정 만들어보기", "동네 빵집 '오늘굽는빵' 랜딩 페이지 제작", "설명은 미루고 일단 하나 완성합니다! 코딩 없이 웹사이트가 만들어지는 놀라움을 경험해보세요.", CYAN)

    add_card(s4, 0.8, 2.4, 3.7, 4.4, "실습 목표 & 도구", [
        ("만들 것", "동네 빵집 '오늘굽는빵' 랜딩페이지"),
        ("역할", "메뉴, 영업시간, 오시는 길을 한눈에 소개"),
        ("사용 도구 1", "ChatGPT 데스크톱 앱 (코드 작성 & 미리보기)"),
        ("사용 도구 2", "크롬 브라우저 (내 컴퓨터에서 열어보기)"),
        ("목표", "코딩 0줄로 완성 파일 직접 열기")
    ], badge_num="GOAL", accent_color=CYAN)

    add_card(s4, 4.8, 2.4, 7.7, 4.4, "💡 성공하는 프롬프트 4대 공식", [
        ("1. 내용 (Information)", "가게 이름, 메뉴와 가격, 영업시간, 주소 등 화면에 담길 필수 정보"),
        ("2. 구성 (Configuration)", "어떤 순서로 보여줄지 (히어로 ➔ 대표메뉴 ➔ 스토리 ➔ 영업시간 ➔ 오시는길)"),
        ("3. 동작 & 디자인 (UI/UX)", "메뉴 필터링, 영업중 배지, 따뜻한 빵집 색상(#fffaf3), 반응형 모바일 메뉴"),
        ("4. 결과 형식 (Format)", "index.html 단일 파일로 CSS/JS 포함 + 컴퓨터에서 여는 방법 3줄 안내")
    ], badge_num="FORMULA", accent_color=AMBER)

    # ==========================================
    # SLIDE 5: Practice 1 - Step 1 Prompt Summary
    # ==========================================
    s5 = prs.slides.add_slide(blank_layout)
    set_bg(s5)
    add_header(s5, "실습 1 · STEP 1", "ChatGPT에게 프롬프트 한 번에 요청하기", "빈틈없는 구체적 요청문으로 AI가 짐작할 틈 없이 완벽한 결과물을 유도합니다.", CYAN)

    add_card(s5, 0.8, 2.4, 5.7, 4.4, "프롬프트 핵심 요구조건", [
        ("가게 정보", "오늘굽는빵 / 07:00~20:00(월 휴무) / 서울시 바이브구"),
        ("페이지 구성", "상단바 ➔ 첫화면(히어로) ➔ 6개 메뉴 ➔ 스토리 ➔ 영업시간 ➔ 오시는길 ➔ 후기 ➔ 푸터"),
        ("메뉴 필터", "전체 / 식사빵(바게트 등) / 간식빵 필터 탭 동작"),
        ("영업 배지", "현재 시각(Asia/Seoul) 기준 실시간 '영업 중' 배지"),
        ("주소 복사", "버튼 클릭 시 주소 복사 + 2초간 안내 메시지")
    ], badge_num="01", accent_color=CYAN)

    add_card(s5, 6.8, 2.4, 5.7, 4.4, "디자인 & 기술 필수 제약", [
        ("따뜻한 톤", "배경 크림색(#fffaf3), 글자 갈색(#3b2a1a), 강조 주황(#e07a1f)"),
        ("반응형", "모바일(360px) 1열 / 태블릿 2열 / PC 3열 그리드"),
        ("모바일 메뉴", "모바일에서는 ☰ 햄버거 버튼으로 부드럽게 열림/닫힘"),
        ("순수 코드", "외부 이미지/폰트 없이 시스템 폰트와 이모지만 사용"),
        ("결과 파일", "생략 없이 HTML·CSS·JS 모두 들어간 index.html 1개")
    ], badge_num="02", accent_color=GREEN)

    # ==========================================
    # SLIDE 6: Practice 1 - Step 2 & 3 Save & Open
    # ==========================================
    s6 = prs.slides.add_slide(blank_layout)
    set_bg(s6)
    add_header(s6, "실습 1 · STEP 2 & 3", "ChatGPT 안에서 확인하고 내 컴퓨터에 저장하기", "화면 안에서 미리보고, 내 컴퓨터 브라우저에서 직접 더블클릭해 실행합니다.", CYAN)

    w3 = 3.7
    add_card(s6, 0.8, 2.4, w3, 4.4, "Step 2 · 미리보기 확인", [
        ("1. 미리보기 클릭", "답변 우측 상단 '미리보기' 버튼 클릭"),
        ("2. 상단 메뉴 클릭", "각 구역으로 부드럽게 스크롤 이동 확인"),
        ("3. 필터 버튼 클릭", "식사빵/간식빵 탭 누를 때 메뉴 필터링"),
        ("4. 영업시간 배지", "오늘 요일 하이라이트 및 실시간 배지 확인")
    ], badge_num="02", accent_color=CYAN)

    add_card(s6, 4.8, 2.4, w3, 4.4, "Step 3 · 내 컴퓨터 저장", [
        ("1. 폴더 생성", "바탕화면에 'bakery' 새 폴더 만들기"),
        ("2. 파일 다운로드", "index.html 다운로드 받아 bakery 폴더에 저장"),
        ("3. 파일명 주의", "반드시 이름이 'index.html'이어야 함"),
        ("4. 더블 클릭", "크롬 브라우저에서 파일 열고 확인")
    ], badge_num="03", accent_color=AMBER)

    add_card(s6, 8.8, 2.4, w3, 4.4, "💡 다운로드 링크가 없을 때", [
        ("윈도우 (Windows)", "메모장에 코드 붙여넣기 ➔ 다른 이름으로 저장 ➔ 형식 '모든 파일' ➔ 인코딩 'UTF-8' ➔ index.html"),
        ("맥 (Mac)", "텍스트 편집기 실행 ➔ 포맷: '일반 텍스트 만들기' ➔ 붙여넣기 ➔ index.html 저장"),
        ("주의", "index.html.txt 로 저장되지 않게 주의!")
    ], badge_num="TIP", accent_color=ROSE)

    # ==========================================
    # SLIDE 7: Practice 1 - Step 4 & 5 Responsive & Annotate
    # ==========================================
    s7 = prs.slides.add_slide(blank_layout)
    set_bg(s7)
    add_header(s7, "실습 1 · STEP 4 & 5", "모바일 반응형 테스트 & 주석 기능으로 수정하기", "코드 1줄도 수정하지 마세요! 바꾸고 싶은 곳을 짚고 '말'로 지시합니다.", CYAN)

    add_card(s7, 0.8, 2.4, 5.7, 4.4, "Step 4 · 모바일 화면처럼 보기", [
        ("창 크기 줄이기", "브라우저 오른쪽 끝을 마우스로 잡고 좁게 줄이기"),
        ("메뉴 1열 변환", "3열로 늘어서던 메뉴 카드가 세로 1줄로 정렬"),
        ("햄버거 버튼", "상단 메뉴가 ☰ 버튼으로 접히는지 확인"),
        ("열림 & 닫힘", "☰ 누르면 펼쳐지고, 메뉴 누르면 이동 후 자동 닫힘")
    ], badge_num="04", accent_color=CYAN)

    add_card(s7, 6.8, 2.4, 5.7, 4.4, "Step 5 · 주석(Comment)으로 고치기", [
        ("원하는 곳 선택", "미리보기 화면에서 바꾸고 싶은 글자/영역 클릭"),
        ("주석 예시 1", "'가게 이름을 [달콤한 베이커리]로 바꿔줘'"),
        ("주석 예시 2", "'대표 메뉴에 [🍰 딸기 케이크 6,500원]을 추가해줘'"),
        ("주석 예시 3", "'배경색을 따뜻한 연한 민트색으로 바꿔줘'"),
        ("결과 확인", "바뀐 index.html 다시 다운로드 ➔ 브라우저 새로고침(F5)")
    ], badge_num="05", accent_color=GREEN)

    # ==========================================
    # SLIDE 8: Practice 2 Overview & Comparison
    # ==========================================
    s8 = prs.slides.add_slide(blank_layout)
    set_bg(s8)
    add_header(s8, "실습 2 · 간단한 게임 만들기", "아이디어만 있어도 OK! '계획 모드'로 만드는 별 받기 게임", "처음부터 완벽한 기획이 없어도 괜찮습니다. AI와 대화하며 계획을 구체화합니다.", GREEN)

    add_card(s8, 0.8, 2.4, 5.7, 4.4, "실습 1 방식 : 한 번에 다 주기", [
        ("시작", "조건을 빈틈없이 모두 적은 긴 프롬프트"),
        ("구체화", "사람이 미리 모든 세부 기획을 정해서 전송"),
        ("적합한 경우", "만들고자 하는 결과물의 구조가 이미 명확할 때"),
        ("특징", "빠르게 한 방에 완성 코드 산출")
    ], badge_num="실습 1", accent_color=CYAN)

    add_card(s8, 6.8, 2.4, 5.7, 4.4, "실습 2 방식 : 계획 모드로 묻고 답하기", [
        ("시작", "'하늘에서 별 받는 게임 만들고 싶어' 한 줄 요청"),
        ("구체화", "AI가 먼저 질문하고, 대화하면서 계획을 확정"),
        ("적합한 경우", "아이디어는 있지만 세부 규칙/조작법을 모를 때"),
        ("특징", "AI가 질문을 던져주고 나는 선택만 하면 완성!")
    ], badge_num="실습 2", accent_color=GREEN)

    # ==========================================
    # SLIDE 9: Practice 2 - Planning Mode Steps
    # ==========================================
    s9 = prs.slides.add_slide(blank_layout)
    set_bg(s9)
    add_header(s9, "실습 2 · STEP 1 & 2", "계획 모드 켜고 두루뭉실하게 시작하기", "AI에게 바로 만들지 말라고 브레이크를 걸고, 나에게 질문하게 만듭니다.", GREEN)

    add_card(s9, 0.8, 2.4, 5.7, 4.4, "Step 1 · 계획 모드 켜기", [
        ("1. 새 채팅 열기", "Codex에서 새 채팅창 생성"),
        ("2. [+] 버튼 클릭", "입력창 왼쪽의 '+' 버튼 클릭"),
        ("3. [계획 모드] 선택", "메뉴 항목 중 '계획 모드(Plan Mode)' 선택"),
        ("효과", "AI가 바로 코드를 짜지 않고 기획 질문부터 시작함")
    ], badge_num="01", accent_color=GREEN)

    add_card(s9, 6.8, 2.4, 5.7, 4.4, "Step 2 · 한두 줄로 아이디어 던지기", [
        ("프롬프트 예시", "\"간단한 게임을 하나 만들고 싶어요.\n[하늘에서 떨어지는 별을 바구니로 받는 게임]이면 좋겠어요.\n바로 만들지 말고, 먼저 저와 함께 계획을 세워주세요.\n정해야 할 것을 하나씩 물어봐 주세요.\""),
        ("핵심 팁", "대괄호 [ ] 속 내용만 내가 원하는 게임 아이디어로 변경!"),
        ("효과", "AI가 '규칙, 조작, 난이도' 등을 친절히 질문하기 시작")
    ], badge_num="02", accent_color=AMBER)

    # ==========================================
    # SLIDE 10: Practice 2 - Step 3 & 4 Planning Elements
    # ==========================================
    s10 = prs.slides.add_slide(blank_layout)
    set_bg(s10)
    add_header(s10, "실습 2 · STEP 3 & 4", "AI와 함께 정하는 게임의 5대 요소", "답변하기 막막하면 '추천해줘'라고 하세요! 최종 확인 후 코드를 요청합니다.", GREEN)

    add_card(s10, 0.8, 2.4, 6.7, 4.4, "정해야 할 5가지 요소 & 예시", [
        ("1. 규칙 (Rules)", "별 받으면 +1점, 폭탄 받으면 목숨 -1 (기본 목숨 3개)"),
        ("2. 조작 (Controls)", "PC는 좌우 방향키 및 마우스 이동, 모바일은 손가락 터치 드래그"),
        ("3. 난이도 (Level)", "10점마다 레벨 상승하며 별이 더 빠르게 떨어짐"),
        ("4. 종료 조건", "목숨 0개 시 게임 오버, 최고 점수 기록, 다시하기 버튼"),
        ("5. 화면 분위기", "화사한 하늘색 배경, 귀여운 이모지 바구니와 별, 한글 UI")
    ], badge_num="03", accent_color=GREEN)

    add_card(s10, 7.8, 2.4, 4.7, 4.4, "Step 4 · 최종 생성 요청", [
        ("표로 정리 요청", "'지금까지 정한 내용을 규칙·조작·난이도·종료조건·화면으로 표로 정리해줘'"),
        ("코드 생성 지시", "'계획대로 index.html 파일 하나에 HTML·CSS·JS 생략 없이 전체 코드를 줘'"),
        ("실행 확인", "ChatGPT 미리보기에서 즉시 실행!")
    ], badge_num="04", accent_color=CYAN)

    # ==========================================
    # SLIDE 11: Practice 2 - Step 5 & 6 Play & Custom
    # ==========================================
    s11 = prs.slides.add_slide(blank_layout)
    set_bg(s11)
    add_header(s11, "실습 2 · STEP 5 & 6", "플레이 검증 & 주석으로 나만의 게임 커스텀", "내가 기획한 대로 동작하는지 테스트하고, 원하는 아이템과 테마로 바꿉니다.", GREEN)

    add_card(s11, 0.8, 2.4, 5.7, 4.4, "Step 5 · 플레이 검증하기", [
        ("미리보기 실행", "코드 상단 [미리보기] 버튼 눌러 게임 시작"),
        ("규칙 점검", "별을 먹을 때 1점씩 오르는가?"),
        ("목숨 점검", "폭탄을 먹었을 때 하트가 줄어드는가?"),
        ("난이도 점검", "10점 넘었을 때 속도가 빨라지는가?"),
        ("오류 발견 시", "'계획에서는 목숨 3개였는데 5개로 나와요. 계획대로 고쳐주세요'처럼 계획 기준으로 지시!")
    ], badge_num="05", accent_color=GREEN)

    add_card(s11, 6.8, 2.4, 5.7, 4.4, "Step 6 · 주석으로 게임 개조하기", [
        ("아이템 변경", "'별 대신 💖 하트, 폭탄 대신 ⚡ 번개가 떨어지게 바꿔줘'"),
        ("테마 변경", "'게임 이름을 [하트 받기]로 바꾸고 배경을 밤하늘로 바꿔줘'"),
        ("연출 추가", "'10점마다 화면 중앙에 [레벨 업!] 문구가 크게 번쩍이게 해줘'"),
        ("점수 추가", "'가끔 황금 별이 떨어지고 먹으면 +5점 주게 해줘'")
    ], badge_num="06", accent_color=AMBER)

    # ==========================================
    # SLIDE 12: Practice 3 Overview - 3D Solar System
    # ==========================================
    s12 = prs.slides.add_slide(blank_layout)
    set_bg(s12)
    add_header(s12, "실습 3 · 3D로 만들어보기", "마우스로 돌려보고 확대하는 3D 태양계 탐험", "공부할 게 많은 3D 프로그래밍도 바이브코딩이라면 말 한마디로 완성됩니다.", AMBER)

    add_card(s12, 0.8, 2.4, 3.7, 4.4, "실습 목표 & 핵심 가치", [
        ("만들 것", "웹 브라우저에서 인터랙티브하게 회전하는 3D 태양계"),
        ("핵심 엔진", "Three.js 3D 그래픽 라이브러리"),
        ("시점 제어", "OrbitControls 카메라 회전 & 줌"),
        ("배경", "암흑 우주 속 2,000개 반짝이는 별"),
        ("가치", "전문 3D 수학 몰라도 바로 구현")
    ], badge_num="3D", accent_color=AMBER)

    add_card(s12, 4.8, 2.4, 7.7, 4.4, "태양계 구성 요소 (디테일 요구조건)", [
        ("1. 중앙 태양", "스스로 빛나는 발광 재질(MeshBasicMaterial) + PointLight 조명"),
        ("2. 8개 행성", "수·금·지·화·목·토·천·해 고유 색상 및 자전, 공전 구현"),
        ("3. 토성 고리", "토성 주변에 기울어진 입체 링(Ring) 배치"),
        ("4. 공전 궤도", "행성들이 지나가는 얇고 투명한 원형 궤도선 표시"),
        ("5. 조작 패널", "우측 상단: 공전 속도 슬라이더(0~3배), 일시정지, 궤도선 토글, 초기화 버튼")
    ], badge_num="ELEMENTS", accent_color=CYAN)

    # ==========================================
    # SLIDE 13: Practice 3 - Interaction & Upgrade
    # ==========================================
    s13 = prs.slides.add_slide(blank_layout)
    set_bg(s13)
    add_header(s13, "실습 3 · STEP 2 & 3", "3D 태양계 조작 & 주석으로 업그레이드", "마우스 인터랙션으로 우주를 탐험하고, 추가 천체를 대화로 확장해봅니다.", AMBER)

    add_card(s13, 0.8, 2.4, 5.7, 4.4, "Step 2 · 3D 마우스 조작법", [
        ("회전 (Rotate)", "마우스 왼쪽 버튼 누른 채 드래그 ➔ 시점 360도 회전"),
        ("확대/축소 (Zoom)", "마우스 휠 스크롤 ➔ 행성 가까이 줌인 / 줌아웃"),
        ("이동 (Pan)", "마우스 오른쪽 버튼 드래그 ➔ 카메라 위치 평행 이동"),
        ("행성 클릭 (Raycaster)", "행성 클릭 시 좌측 하단에 이름과 한 줄 설명 표시!"),
        ("모바일 조작", "한 손가락 회전, 두 손가락 핀치 줌")
    ], badge_num="02", accent_color=AMBER)

    add_card(s13, 6.8, 2.4, 5.7, 4.4, "Step 3 · 주석으로 기능 더하기", [
        ("달(위성) 추가", "'지구 옆에 지구 주위를 공전하는 달(Moon)을 추가해줘'"),
        ("카메라 무빙", "'태양을 클릭하면 카메라가 태양 앞까지 부드럽게 다가가게 해줘'"),
        ("궤도선 색상", "'행성마다 궤도선 색을 행성 색상과 똑같이 맞춰줘'"),
        ("소행성대", "'화성과 목성 사이에 수많은 작은 운석들을 뿌려줘'")
    ], badge_num="03", accent_color=GREEN)

    # ==========================================
    # SLIDE 14: Practice 4 Overview - Air Drawing
    # ==========================================
    s14 = prs.slides.add_slide(blank_layout)
    set_bg(s14)
    add_header(s14, "실습 4 · AI 비전 인터랙션", "손가락으로 허공에 그림 그리기 (허공 그림판)", "구글 MediaPipe AI로 손가락 21개 관절을 실시간 추적하여 허공에 네온사인을 그립니다.", ROSE)

    add_card(s14, 0.8, 2.4, 5.7, 4.4, "MediaPipe AI 비전 기술이란?", [
        ("원리", "웹캠 영상에서 손의 21개 3D 관절 좌표를 실시간 인식"),
        ("정밀 인식", "손가락 끝의 정확한 위치와 손가락 굽힘 상태를 판정"),
        ("경험", "마우스나 펜 없이, 내 손짓만으로 스크린 위에 그림을 그림"),
        ("네온 효과", "검지 끝을 따라 번지는 화려한 네온사인 궤적"),
        ("보안", "영상은 외부 서버로 전송되지 않고 내 브라우저에서만 즉시 처리")
    ], badge_num="AI VISION", accent_color=ROSE)

    add_card(s14, 6.8, 2.4, 5.7, 4.4, "화면 인터페이스 구성", [
        ("거울 반전 웹캠", "거울처럼 내 움직임과 동일하게 반전(좌우 반전)"),
        ("상단 색상 팔레트", "빨·주·노·초·파·보·흰 7가지 네온 컬러 서클"),
        ("하단 상태 표시판", "현재 모드(✏️ 그리는 중 / ✋ 펜 들기 / 🧽 지우는 중)"),
        ("컨트롤 버튼", "카메라 켜기/끄기, 굵게/가늘게, 모두 지우기, 그림 저장"),
        ("PNG 저장", "내가 그린 멋진 그림을 배경과 합쳐 사진으로 다운로드")
    ], badge_num="UI LAYOUT", accent_color=PURPLE)

    # ==========================================
    # SLIDE 15: Practice 4 Gestures (Crucial!)
    # ==========================================
    s15 = prs.slides.add_slide(blank_layout)
    set_bg(s15)
    add_header(s15, "실습 4 · 핵심 손동작", "🖐️ 꼭 기억해야 할 4가지 손짓 제스처", "손가락 모양에 따라 모드가 즉시 바뀝니다! 멀리서도 잘 보이게 손바닥을 보여주세요.", ROSE)

    w4 = 2.7
    h4 = 4.4
    gestures = [
        ("☝️ 검지만 펴기", CYAN, [
            ("모드", "그리기 모드 (Draw)"),
            ("동작", "검지 끝에 찬 동그라미"),
            ("효과", "손가락 움직임을 따라 빛나는 네온 선 생성"),
            ("팁", "다른 손가락은 꼭 접기")
        ]),
        ("✌️ 검지+중지 펴기", GREEN, [
            ("모드", "펜 들기 모드 (Move)"),
            ("동작", "검지 끝에 빈 동그라미"),
            ("효과", "선을 그리지 않고 다음 위치로 이동"),
            ("팁", "선 끊고 싶을 때 중지 펴기")
        ]),
        ("🖐️ 5손가락 펴고 1초", ROSE, [
            ("모드", "전체 지우기 (Clear)"),
            ("동작", "손바닥에 원형 게이지 표시"),
            ("효과", "1초 유지 시 도화지 전체 삭제"),
            ("팁", "새로 그릴 때 한번에 싹!")
        ]),
        ("🎯 색 위에 0.6초 머물기", AMBER, [
            ("모드", "색상 변경 (Color Change)"),
            ("동작", "펜 든 채 색 원 위에 머물기"),
            ("효과", "0.6초 머물면 해당 색으로 전환"),
            ("팁", "마우스 클릭으로도 가능")
        ])
    ]
    for i, (g_title, g_color, g_items) in enumerate(gestures):
        l_pos = 0.8 + i * 2.95
        add_card(s15, l_pos, 2.4, w4, h4, g_title, g_items, badge_num=f"0{i+1}", accent_color=g_color)

    # ==========================================
    # SLIDE 16: Practice 4 Step & Troubleshooting
    # ==========================================
    s16 = prs.slides.add_slide(blank_layout)
    set_bg(s16)
    add_header(s16, "실습 4 · 실행 & 문제 해결", "웹캠 실행 가이드 및 인식률 200% 높이는 팁", "카메라 권한을 허용하고 조명이 밝은 곳에서 실습을 진행하세요.", ROSE)

    add_card(s16, 0.8, 2.4, 5.7, 4.4, "카메라 실행 & 인식 잘 되는 팁", [
        ("1. 카메라 권한 허용", "[카메라 켜기] 누르고 팝업창에서 반드시 [허용] 클릭"),
        ("2. 적정 거리 유지", "웹캠에서 50cm 이상 떨어져 손 전체가 화면에 들어오게"),
        ("3. 손바닥 방향", "손등보다 손바닥이 카메라를 향할 때 인식이 훨씬 정확!"),
        ("4. 조명 환경", "어두운 곳보다 밝은 실내에서 관절 점이 정확히 추적됨"),
        ("5. 그림 저장", "[그림 저장] 누르면 내 컴퓨터에 '허공그림.png' 저장")
    ], badge_num="TIPS", accent_color=GREEN)

    add_card(s16, 6.8, 2.4, 5.7, 4.4, "⚠️ 미리보기에서 카메라가 안 켜질 때", [
        ("원인", "ChatGPT 미리보기 보안 정책상 웹캠 접근이 차단될 수 있음"),
        ("해결법 1", "코드를 복사하여 컴퓨터에 'air-draw.html' 파일로 저장"),
        ("해결법 2", "저장한 air-draw.html 파일을 크롬(Chrome) 브라우저로 열기"),
        ("해결법 3", "크롬 주소창 옆 자물쇠 아이콘 ➔ 카메라 [허용] 확인"),
        ("보안 안심", "웹캠 영상은 어디에도 저장되지 않고 브라우저 안에서만 동작!")
    ], badge_num="FIX", accent_color=ROSE)

    # ==========================================
    # SLIDE 17: Troubleshooting Golden Rule
    # ==========================================
    s17 = prs.slides.add_slide(blank_layout)
    set_bg(s17)
    add_header(s17, "막혔을 때의 문제 해결 공식", "❌ '안 돼요' 금지! AI에게 문제 전달하는 마법의 3단계", "AI에게 무엇이 문제인지 정확히 말해야 엉뚱한 코드를 엎지 않고 그 부분만 고칩니다.", AMBER)

    add_card(s17, 0.8, 2.4, 4.7, 4.4, "❌ 나쁜 질문 vs ⭕ 좋은 질문", [
        ("❌ 나쁜 질문", "\"게임이 안 돼요. 고쳐주세요.\"\n➔ AI는 원인을 모르므로 멀쩡한 코드까지 다 바꿔버립니다."),
        ("⭕ 좋은 질문", "\"1. 내가 한 행동 : 바구니로 별을 받았습니다.\n2. 화면 결과 : 점수가 0에서 안 올라갑니다.\n3. 기대 결과 : 별 받을 때마다 1점씩 올라야 합니다.\n다른 코드는 건드리지 말고 이 점수 문제만 고쳐주세요.\"")
    ], badge_num="COMPARE", accent_color=ROSE)

    add_card(s17, 5.8, 2.4, 6.7, 4.4, "마법의 문제 해결 3대 프롬프트 양식", [
        ("1. 내가 한 행동", "미리보기에서 [게임 시작]을 누르고 마우스로 바구니를 움직였습니다."),
        ("2. 발생한 현상", "별과 부딪혔는데도 상단 점수판 숫자가 0점에 그대로 머뭅니다."),
        ("3. 기대했던 결과", "별을 받을 때마다 점수가 +1점씩 올라가야 정상입니다."),
        ("4. 핵심 지침", "원인을 먼저 분석해주고, 다른 정상적인 기능은 일체 건드리지 마세요!"),
        ("주의 사항", "에러 메시지를 복사해 줄 때 개인정보/API 키가 있다면 가리고 전송")
    ], badge_num="FORMULA", accent_color=CYAN)

    # ==========================================
    # SLIDE 18: Summary & Final Wrap-up
    # ==========================================
    s18 = prs.slides.add_slide(blank_layout)
    set_bg(s18)
    add_header(s18, "바이브코딩의 핵심 정리", "4가지 실습의 공통 원리와 오늘 우리가 얻은 것", "결과물은 달랐지만, 만드는 원리는 모두 똑같았습니다!", CYAN)

    add_card(s18, 0.8, 2.4, 5.7, 4.4, "바이브코딩 3단계 핵심 사이클", [
        ("Step 1. 말로 정확히 설명", "원하는 기능, 디자인, 레이아웃을 프롬프트 공식에 맞춰 전달"),
        ("Step 2. 직접 눈으로 확인", "미리보기와 브라우저에서 조작하며 기대와 다른 부분 찾기"),
        ("Step 3. 대화로 수정 (주석)", "코드를 직접 수정하지 않고, 주석이나 대화로 고쳐나가기"),
        ("사람의 역할", "코딩 문법을 외우는 것이 아니라, 내가 원하는 결과를 정확히 설명하는 기획자!")
    ], badge_num="CYCLE", accent_color=CYAN)

    add_card(s18, 6.8, 2.4, 5.7, 4.4, "오늘 완성한 나만의 4대 포트폴리오", [
        ("1. 오늘굽는빵 웹", "내 컴퓨터에서 열리는 반응형 랜딩페이지 (index.html)"),
        ("2. 별 받기 게임", "주석으로 나만의 아이템과 테마로 개조한 미니게임"),
        ("3. 3D 태양계 탐험", "마우스로 우주를 돌려보는 Three.js 인터랙티브 웹"),
        ("4. 허공 그림판", "손가락으로 허공에 네온 그림을 그린 사진 (허공그림.png)"),
        ("다음 단계", "저장된 내 결과물을 전 세계에 공개하는 배포(Deploy) 배우기!")
    ], badge_num="OUTPUT", accent_color=GREEN)

    output_filename = "바이브코딩_실습_강의슬라이드.pptx"
    prs.save(output_filename)
    print(f"Presentation saved successfully as '{output_filename}' ({len(prs.slides)} slides)!")

if __name__ == "__main__":
    create_presentation()
