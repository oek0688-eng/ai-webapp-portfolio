from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from pptx import Presentation
from pptx.util import Inches as PInches, Pt as PPt
from pptx.dml.color import RGBColor as PRGB
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR

OUT = Path(__file__).parent
NAVY = '15324B'; TEAL = '168C8C'; GOLD = 'F2B84B'; PALE = 'EDF5F4'; INK = '203040'; GRAY = '5D6B78'

sessions = [
    dict(n=1, title='AI와 키오스크, 낯설지 않게 시작하기', goal='생활 속 AI와 일반 디지털 기능의 차이를 알고, 키오스크에서 필요한 메뉴를 골라 주문 과정을 연습한다.',
         key='AI는 데이터를 바탕으로 답이나 추천을 만들어 주는 도구입니다. 키오스크는 디지털 주문 기기이며 모든 키오스크 기능이 AI인 것은 아닙니다.',
         activity='큰 글자·그림 메뉴가 있는 연습 화면에서 메뉴 고르기 → 옵션 확인 → 장바구니 → 결제 직전 확인까지 역할극으로 연습합니다. 결제는 하지 않습니다.',
         safety='화면이 예상과 다르면 뒤로 가기 또는 직원 호출. 실제 주문 전 메뉴·수량·금액을 다시 확인합니다. AI 답변과 키오스크 추천은 참고로 보고 본인이 선택합니다.',
         materials='키오스크 모형/화면 인쇄물, 메뉴 카드, 큰 글씨 단계 카드, 스마트폰 또는 강사용 화면',
         schedule=[('도입',10,'AI 경험 그림카드로 생활 속 사례 찾기'),('기초 이해',20,'AI와 디지털 기기 차이, 잘하는 일과 틀릴 수 있는 점'),('시범',15,'키오스크 한 건을 천천히 시연하며 선택 지점 설명'),('휴식',10,'눈과 손 쉬기'),('실습',45,'2인 1조 주문 역할극, 한 단계씩 바꾸어 연습'),('정리',20,'막힌 지점 나누기, 안전 확인 3가지 말하기')]),
    dict(n=2, title='장소에 도착하면 진동 모드로 바꾸기', goal='스마트폰의 모드 및 루틴 기능을 이해하고, 본인 기기에서 장소 조건과 진동 설정을 구성하거나 대체 방법을 선택한다.',
         key='자동화는 조건이 맞으면 휴대전화가 정해 둔 일을 실행하는 기능입니다. 기종·운영체제·설정에 따라 메뉴 이름과 지원 기능이 다릅니다.',
         activity='강사 화면으로 장소 기반 루틴을 먼저 시연하고, 참여자는 본인 기기에서 장소 선택 → 동작에서 소리/진동 설정 → 저장 → 실행 조건 확인을 따라 합니다. 지원되지 않는 기기는 수동 빠른 설정과 알람을 대안으로 연습합니다.',
         safety='위치 권한은 필요한 범위만 선택하고, 집·병원 등 민감한 장소 정보 공유를 피합니다. 자동 실행이 안 될 수 있으므로 중요한 상황에서는 직접 진동 상태를 확인합니다.',
         materials='Android 스마트폰(선택), 강사용 시연폰, 기종별 메뉴 안내 카드, 위치 권한 설명 그림',
         schedule=[('도입',10,'소리 때문에 곤란했던 경험과 원하는 해결 나누기'),('개념',15,'조건-동작 자동화, 위치 권한을 쉬운 말로 설명'),('시범',20,'강사 기기로 장소 도착 조건과 진동 동작 설정'),('휴식',10,'휴식 및 기기 충전 확인'),('따라 하기',45,'개별 속도로 설정, 짝 도움, 다른 기종은 대안 실습'),('점검',20,'장소 조건·진동 동작·권한·수동 대안 체크')]),
    dict(n=3, title='고속버스 예매, 한 단계씩 안전하게', goal='출발지·도착지·날짜·시간·좌석을 확인하고, 결제 전까지의 예매 흐름을 안전하게 따라 한다. AI를 쓸 때에는 여행 준비 질문을 구체적으로 만들고 개인정보를 빼고 확인한다.',
         key='예매 앱의 화면과 메뉴는 달라질 수 있지만, 여정 선택 → 날짜·시간 확인 → 좌석 선택 → 입력 정보 검토 → 결제 확인이라는 흐름은 비슷합니다. AI가 만든 일정이나 답은 공식 예매 화면에서 확인합니다.',
         activity='연습용 여정 카드로 출발·도착·날짜·시간을 정하고, 강사 시연 뒤 종이 화면 또는 테스트 환경에서 좌석 선택과 최종 확인을 연습합니다. 실제 결제·예약은 진행하지 않습니다.',
         safety='출발지와 도착지를 소리 내어 재확인하고, 날짜·시간·인원·금액을 결제 직전 다시 봅니다. 인증번호·비밀번호·카드번호는 AI 대화창이나 다른 사람에게 보내지 않습니다.',
         materials='스마트폰(선택), 강사 시연 화면, 가상 여정 카드, 예매 흐름 카드, 큰 글씨 확인표',
         schedule=[('관심 열기',10,'여행 준비에서 어려운 순간을 그림으로 고르기'),('목표 확인',5,'오늘은 결제 없이 예매 흐름과 확인 습관을 익힌다고 안내'),('경험 연결',10,'아는 역·터미널·이동 경험으로 출발/도착 개념 연결'),('핵심 개념',15,'여정-날짜-좌석-정보-결제의 흐름, AI 답 확인 원칙'),('강사 시범',15,'가상 여정을 검색하고 각 화면에서 확인할 항목 말하기'),('함께 실습',30,'짝과 역할을 나누어 단계 카드·연습 화면으로 예매 연습'),('나눔·적용',10,'헷갈린 단계와 실생활에서 도움받을 방법 공유'),('성찰·마무리',15,'출발/도착/날짜/시간/금액 확인표로 자기 점검'),('휴식',10,'중간 휴식')]),
    dict(n=4, title='카카오 T로 택시 부르기 연습', goal='출발지와 목적지를 확인하고, 호출 전 요금·차량·탑승 위치를 점검하는 흐름을 연습한다.',
         key='지도 앱의 위치 표시는 출발 위치를 돕지만 정확하지 않을 수 있습니다. 호출 버튼을 누르기 전에 탑승 위치와 목적지를 직접 확인해야 합니다.',
         activity='강사가 연습 화면으로 출발지 핀 이동 → 목적지 입력 → 예상 경로/요금 확인 → 호출 직전 확인까지 시연합니다. 참여자는 가상 상황 카드로 따라 하며 실제 호출은 하지 않습니다.',
         safety='집 주소나 연락처 등은 공개 화면에서 크게 말하지 않습니다. 차량 번호·기사 정보·탑승 위치를 확인하고, 예상과 다르면 호출하지 않고 취소/도움을 요청합니다. 요금·결제 수단은 호출 전 확인합니다.',
         materials='스마트폰(선택), 강사용 시연 화면, 가상 목적지 카드, 호출 전 확인표, 지도 핀 그림',
         schedule=[('도입',10,'택시를 부를 때 가장 걱정되는 점 선택하기'),('흐름 이해',20,'출발 위치·목적지·차량/요금·호출의 순서 보기'),('시범',15,'강사 화면에서 지도 핀과 목적지를 검토'),('휴식',10,'휴식'),('실습',45,'가상 상황별 호출 전 화면 점검 역할극'),('마무리',20,'안전 확인표와 도움 요청 문장 연습')])
]

def set_cell(cell, text, bold=False, color=INK, size=10):
    cell.text = ''
    p=cell.paragraphs[0]; p.paragraph_format.space_after=Pt(2)
    r=p.add_run(str(text)); r.bold=bold; r.font.name='맑은 고딕'; r.font.size=Pt(size); r.font.color.rgb=RGBColor.from_string(color)
    cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER

def style_doc(d, subtitle):
    sec=d.sections[0]; sec.top_margin=Inches(.65); sec.bottom_margin=Inches(.65); sec.left_margin=Inches(.7); sec.right_margin=Inches(.7)
    styles=d.styles
    for nm in ['Normal','Title','Heading 1','Heading 2']:
        styles[nm].font.name='맑은 고딕'
    styles['Normal'].font.size=Pt(10.5); styles['Normal'].font.color.rgb=RGBColor.from_string(INK)
    styles['Title'].font.size=Pt(25); styles['Title'].font.bold=True; styles['Title'].font.color.rgb=RGBColor.from_string(NAVY)
    styles['Heading 1'].font.size=Pt(17); styles['Heading 1'].font.color.rgb=RGBColor.from_string(TEAL)
    styles['Heading 2'].font.size=Pt(13); styles['Heading 2'].font.color.rgb=RGBColor.from_string(NAVY)
    p=d.add_paragraph(); p.style='Title'; p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.add_run('어르신을 위한 AI 기초교육')
    p=d.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; r=p.add_run(subtitle); r.font.size=Pt(15); r.bold=True; r.font.color.rgb=RGBColor.from_string(TEAL)
    p=d.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; r=p.add_run('4차시 · 회당 120분(휴식 포함) · 초보자/스마트폰 사용 경험 다양'); r.font.size=Pt(10); r.font.color.rgb=RGBColor.from_string(GRAY)

def add_table(d, headers, rows, widths=None):
    t=d.add_table(rows=1, cols=len(headers)); t.alignment=WD_TABLE_ALIGNMENT.CENTER; t.style='Table Grid'
    for i,h in enumerate(headers): set_cell(t.rows[0].cells[i],h,True,'FFFFFF',10); t.rows[0].cells[i]._tc.get_or_add_tcPr().append(__import__('docx').oxml.parse_xml(r'<w:shd {} w:fill="15324B"/>'.format(__import__('docx').oxml.ns.nsdecls('w'))))
    for row in rows:
        cells=t.add_row().cells
        for i,x in enumerate(row): set_cell(cells[i],x,False,INK,9.5)
    if widths:
        for row in t.rows:
            for i,w in enumerate(widths): row.cells[i].width=Inches(w)
    d.add_paragraph()
    return t

def build_plan():
    d=Document(); style_doc(d,'수업계획안')
    d.add_heading('1. 교육 개요',1)
    d.add_paragraph('스마트폰과 생활 속 디지털 서비스를 직접 다루며 AI의 기본 원리와 한계를 함께 익힙니다. 참가자 기기와 경험 차이를 고려해 시범, 큰 글씨 순서 카드, 짝 활동, 대체 실습을 병행합니다.')
    add_table(d,['항목','내용'],[
        ('대상','AI·스마트폰 초보 어르신, 8~16명 권장(2인 1조)'),('운영','4차시, 차시당 120분(휴식 10분 포함)'),('접근 원칙','한 번에 한 단계, 화면 확대, 쉬운 말, 반복 시범, 실수해도 되돌아갈 수 있는 연습'),('준비 원칙','앱/기종/계정 차이를 사전에 확인하되 로그인·실결제·실제 호출 없이 연습 가능하게 준비'),('평가','정답 맞히기보다 단계 수행, 확인 습관, 도움 요청 능력 관찰')],[1.3,5.9])
    d.add_heading('2. 전체 학습목표',1)
    for x in ['생활 속 AI와 일반 디지털 기능을 구분하고, AI 답변을 확인해야 하는 이유를 설명한다.','키오스크, 장소 기반 루틴, 고속버스 예매, 카카오 T 호출의 주요 흐름을 안전하게 연습한다.','개인정보·결제·위치 정보를 보호하고, 어려운 단계에서 멈추거나 도움을 요청한다.']:
        d.add_paragraph(x,style='List Bullet')
    d.add_heading('3. 차시별 계획',1)
    for s in sessions:
        d.add_heading(f"{s['n']}차시. {s['title']}",2)
        d.add_paragraph('학습목표: '+s['goal'])
        d.add_paragraph('핵심내용: '+s['key'])
        d.add_paragraph('핵심활동: '+s['activity'])
        d.add_paragraph('안전·접근성: '+s['safety'])
        add_table(d,['시간','활동'],[(f'{t}분 · {a}',b) for a,t,b in s['schedule']])
    d.add_heading('4. 준비물과 평가',1)
    d.add_paragraph('공통 준비물: 강사용 대형 화면, 큰 글자 순서 카드, 가상 상황 카드, 충전기/멀티탭, 필기구, 도움 요청 카드. 개인 스마트폰이 없거나 설정이 다른 경우 종이 화면·짝 활동으로 동등하게 참여합니다.')
    add_table(d,['관찰 항목','도달 기준'],[('흐름 이해','각 활동의 주요 단계를 순서대로 말하거나 카드로 배열한다.'),('안전 확인','실행/결제 전 목적지·시간·금액·위치 등을 다시 확인한다.'),('자기결정','모르는 화면에서 무리하게 진행하지 않고 멈춤/취소/도움 요청을 선택한다.'),('AI 이해','AI의 답이 틀릴 수 있음을 알고 공식 화면이나 신뢰할 수 있는 사람에게 확인한다.')])
    path=OUT/'수업계획안_4차시_개정.docx'; d.save(path); return path

def build_guide():
    d=Document(); style_doc(d,'교수·학습 지도안')
    d.add_heading('지도 원칙',1)
    d.add_paragraph('참여자가 자기 휴대전화와 속도로 연습하도록 안내합니다. 강사는 먼저 전체 화면에서 시범을 보이고, 한 단계씩 말로 설명한 뒤 기다립니다. 대신 조작해 주기 전에 “어떤 버튼을 찾고 계세요?”라고 묻고, 참여자의 선택을 존중합니다.')
    add_table(d,['원칙','구체적 실행'],[('보기 쉽게','글씨 24pt 이상 권장, 화면 확대, 한 슬라이드 한 행동, 배경과 글자 대비'),('기다리기','질문 후 충분히 기다리고, 먼저 끝난 사람은 조용한 짝 도움 역할'),('실수 안전','연습 화면과 가상정보 사용, 결제·호출·개인 위치 저장은 하지 않음'),('선택 보장','개인 기기 대신 인쇄 화면/역할극 선택 가능, 수행 방식으로 평가하지 않음')])
    for s in sessions:
        d.add_page_break(); d.add_heading(f"{s['n']}차시 지도안 | {s['title']}",1)
        d.add_paragraph('목표: '+s['goal'])
        d.add_paragraph('핵심 개념: '+s['key'])
        d.add_paragraph('준비물: '+s['materials'])
        add_table(d,['순서/시간','교수·학습 활동','퍼실리테이션·발문'],[
            (f'{a} · {t}분',b, question_for(s['n'],a)) for a,t,b in s['schedule']])
        d.add_heading('안전과 개별화 지도',2); d.add_paragraph(s['safety'])
        d.add_paragraph('기기 차이 대응: 기능이 보이지 않거나 버전이 다르면 오류로 판단하지 말고 강사 시연을 함께 보거나 대체 카드로 순서를 연습합니다. 필요하면 다음에 가족/통신사/제조사 지원을 받아 설정하도록 안내합니다.')
        d.add_heading('형성평가 체크',2)
        for item in assessment_for(s['n']): d.add_paragraph('□ '+item)
    d.add_heading('강사 공통 안내문',1)
    d.add_paragraph('“오늘은 연습입니다. 실제 결제나 호출은 하지 않습니다. 화면이 다르면 괜찮습니다. 멈추고 손을 들어 알려 주세요. 비밀번호와 인증번호는 누구에게도 보여 주지 않습니다.”')
    path=OUT/'지도안_4차시_개정.docx'; d.save(path); return path

def question_for(n,stage):
    common={'도입':'최근에 이 기능을 써 보셨을 때 편했던 점이나 막힌 점은 무엇이었나요?', '휴식':'손과 눈은 괜찮으신가요? 화면을 더 크게 보거나 잠시 쉬어도 좋습니다.', '마무리':'다음에 혼자 해 볼 한 단계는 무엇이고, 언제 누구에게 도움을 요청할 수 있을까요?'}
    if stage in common:return common[stage]
    qs={1:{'기초 이해':'키오스크가 하는 일과 AI가 도울 수 있는 일을 어떻게 구분할 수 있을까요?','시범':'결제 전에 다시 확인할 것은 무엇인가요?','실습':'지금 화면에서 다음 단계로 가기 전에 어떤 정보를 확인할까요?','정리':'화면이 예상과 다르면 어떤 선택을 할 수 있나요?'},
        2:{'개념':'장소를 조건으로 삼으면 휴대전화는 무엇을 알아야 할까요?','시범':'장소 조건과 진동 동작이 모두 설정되었는지 어디서 확인할까요?','따라 하기':'지금 바꾸는 설정은 어떤 권한을 요구하나요? 꼭 필요한 범위일까요?','점검':'자동으로 바뀌지 않을 때 사용할 수 있는 대안은 무엇인가요?'},
        3:{'관심 열기':'예매할 때 가장 헷갈리는 정보는 출발지, 날짜, 좌석 중 무엇인가요?','목표 확인':'오늘 실제 결제 없이 연습할 범위는 어디까지인가요?','경험 연결':'터미널 이름이 비슷하거나 낯설 때 무엇으로 확인하면 좋을까요?','핵심 개념':'AI가 추천한 시간표를 어디에서 최종 확인해야 할까요?','강사 시범':'이 화면에서 다음으로 넘어가기 전 꼭 읽어야 할 정보는 무엇인가요?','함께 실습':'출발지와 도착지를 서로 바꾸어 읽어 볼까요? 날짜와 인원도 맞나요?','나눔·적용':'혼자 예매할 때 어떤 단계에서 도움을 받아도 괜찮을까요?','성찰·마무리':'결제 전에 확인할 세 가지를 말해 볼까요?'},
        4:{'흐름 이해':'지도 핀이 내가 서 있는 곳과 다를 수 있다면 어떻게 해야 할까요?','시범':'호출하기 전에 목적지와 요금을 어떤 순서로 확인했나요?','실습':'차량이 도착했을 때 어떤 정보를 서로 대조해야 할까요?'}}
    return qs.get(n,{}).get(stage,'지금 단계에서 확인할 점은 무엇인가요?')

def assessment_for(n):
    return {1:['참여자가 주문 단계 카드를 순서대로 배열한다.','메뉴·수량·금액 확인의 필요를 말한다.'],2:['조건(장소)과 동작(진동)을 구분한다.','위치 권한 또는 수동 대안을 이해한다.'],3:['출발지·도착지·날짜·좌석 정보를 점검한다.','결제 전 멈추어 금액과 정보를 확인한다.'],4:['출발 위치 핀과 목적지를 구분한다.','호출 전/탑승 시 확인할 정보를 말한다.']}[n]

def add_text(slide,x,y,w,h,text,size=20,color=INK,bold=False,align=PP_ALIGN.LEFT,fill=None,shape=None):
    if shape:
        sh=slide.shapes.add_shape(shape,PInches(x),PInches(y),PInches(w),PInches(h))
        if fill: sh.fill.solid(); sh.fill.fore_color.rgb=PRGB.from_string(fill)
        sh.line.fill.background()
        tf=sh.text_frame; tf.clear(); tf.margin_left=PInches(.16); tf.margin_right=PInches(.16); tf.margin_top=PInches(.10); tf.margin_bottom=PInches(.08)
    else:
        sh=slide.shapes.add_textbox(PInches(x),PInches(y),PInches(w),PInches(h)); tf=sh.text_frame; tf.clear(); tf.margin_left=PInches(0); tf.margin_top=PInches(0)
    tf.word_wrap=True; p=tf.paragraphs[0]; p.alignment=align
    r=p.add_run(); r.text=text; r.font.name='맑은 고딕'; r.font.size=PPt(size); r.font.bold=bold; r.font.color.rgb=PRGB.from_string(color)
    return sh

def add_footer(slide,num):
    add_text(slide,.55,7.12,11.8,.22,'어르신 AI 기초교육  ·  고속버스 예매 연습  ·  실제 결제 없이 연습합니다',9,GRAY)
    add_text(slide,12.35,7.08,.4,.25,str(num),10,TEAL,True,PP_ALIGN.RIGHT)

def add_header(slide,title,kicker):
    add_text(slide,.55,.35,12.2,.28,kicker.upper(),11,TEAL,True)
    add_text(slide,.55,.7,12.2,.62,title,27,NAVY,True)
    line=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,PInches(.55),PInches(1.42),PInches(12.2),PInches(.04)); line.fill.solid(); line.fill.fore_color.rgb=PRGB.from_string(GOLD); line.line.fill.background()

def add_phone(slide,x,y):
    body=slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,PInches(x),PInches(y),PInches(2.15),PInches(3.45)); body.fill.solid(); body.fill.fore_color.rgb=PRGB.from_string(NAVY); body.line.fill.background()
    screen=slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,PInches(x+.15),PInches(y+.24),PInches(1.85),PInches(2.95)); screen.fill.solid(); screen.fill.fore_color.rgb=PRGB.from_string('FFFFFF'); screen.line.fill.background()
    add_text(slide,x+.34,y+.47,1.5,.35,'예매 확인',15,NAVY,True,PP_ALIGN.CENTER)
    for i,txt in enumerate(['출발  서울','도착  대전','날짜  6월 18일','좌석  12번']):
        add_text(slide,x+.28,y+.96+i*.42,1.6,.28,txt,11,INK,False,PP_ALIGN.LEFT,PALE,MSO_SHAPE.ROUNDED_RECTANGLE)
    add_text(slide,x+.37,y+2.82,1.4,.28,'다시 확인하기',10,TEAL,True,PP_ALIGN.CENTER)
    # decorative chat bubble illustration
    add_text(slide,x+1.28,y-.12,1.2,.62,'확인!',15,'FFFFFF',True,PP_ALIGN.CENTER,TEAL,MSO_SHAPE.ROUNDED_RECTANGLE)

def build_ppt():
    p=Presentation(); p.slide_width=PInches(13.333); p.slide_height=PInches(7.5)
    blank=p.slide_layouts[6]
    # Cover with custom vector illustration
    s=p.slides.add_slide(blank); s.background.fill.solid(); s.background.fill.fore_color.rgb=PRGB.from_string('F7FAFC')
    add_text(s,.75,.8,6.3,.35,'3차시 · 8단계 수업 설계',16,TEAL,True)
    add_text(s,.75,1.45,6.2,1.55,'고속버스 예매,\n한 단계씩 안전하게',32,NAVY,True)
    add_text(s,.8,3.55,5.9,1.15,'여정 정보를 확인하고, AI·디지털 도우미를\n현명하게 활용하는 실습 수업',20,INK)
    add_text(s,.8,5.5,5.9,.55,'120분(휴식 포함) · 초보 어르신 대상 · 결제 없는 연습',13,GRAY)
    add_phone(s,8.35,2.0)
    # decorative people illustration
    for xx,cc in [(7.35,TEAL),(11.05,GOLD)]:
        head=s.shapes.add_shape(MSO_SHAPE.OVAL,PInches(xx),PInches(4.3),PInches(.55),PInches(.55)); head.fill.solid(); head.fill.fore_color.rgb=PRGB.from_string(cc); head.line.fill.background()
        torso=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,PInches(xx-.12),PInches(4.9),PInches(.8),PInches(1.1)); torso.fill.solid(); torso.fill.fore_color.rgb=PRGB.from_string(cc); torso.line.fill.background()
    add_text(s,7.05,6.15,4.8,.4,'서로 확인하고 천천히 연습해요',15,NAVY,True,PP_ALIGN.CENTER)
    add_footer(s,1)
    # objectives
    s=p.slides.add_slide(blank); add_header(s,'오늘 함께 익힐 것','학습 목표')
    cards=[('1','예매 흐름 알기','여정 → 날짜·시간 → 좌석 → 정보 확인 → 결제 전 점검'),('2','화면을 안전하게 읽기','출발지·도착지·인원·금액을 하나씩 확인'),('3','AI를 보조로 쓰기','개인정보 없이 질문하고 공식 예매 화면에서 다시 확인')]
    for i,(n,t,b) in enumerate(cards):
        y=1.85+i*1.55; add_text(s,.8,y,.65,.65,n,23,'FFFFFF',True,PP_ALIGN.CENTER,TEAL,MSO_SHAPE.OVAL); add_text(s,1.75,y,3.0,.45,t,20,NAVY,True); add_text(s,4.7,y,7.3,.65,b,17,INK,False,PP_ALIGN.LEFT,'F1F6F8',MSO_SHAPE.ROUNDED_RECTANGLE)
    add_text(s,.85,6.5,11.6,.4,'오늘은 실제 예약·결제를 하지 않고 가상 정보로만 연습합니다.',17,'9A4D20',True,PP_ALIGN.CENTER,'FFF2DC',MSO_SHAPE.ROUNDED_RECTANGLE); add_footer(s,2)
    # AI and digital helper distinction
    s=p.slides.add_slide(blank); add_header(s,'AI는 도우미, 최종 확인은 내가','안전한 기본')
    add_text(s,.8,1.85,5.4,.7,'AI에게 물어볼 수 있어요',21,TEAL,True,PP_ALIGN.CENTER,PALE,MSO_SHAPE.ROUNDED_RECTANGLE)
    add_text(s,.8,2.75,5.4,1.55,'“버스 여행 전에 준비할 것을\n쉬운 말로 알려 주세요.”',20,NAVY,False,PP_ALIGN.CENTER,'F4F8FB',MSO_SHAPE.ROUNDED_RECTANGLE)
    add_text(s,7.05,1.85,5.4,.7,'공식 예매 화면에서 확인해요',21,NAVY,True,PP_ALIGN.CENTER,'FFF2DC',MSO_SHAPE.ROUNDED_RECTANGLE)
    add_text(s,7.05,2.75,5.4,1.55,'터미널 · 날짜 · 시간 · 좌석\n요금 · 취소/변경 조건',20,INK,False,PP_ALIGN.CENTER,'F4F8FB',MSO_SHAPE.ROUNDED_RECTANGLE)
    add_text(s,5.9,2.8,.8,.7,'→',28,GOLD,True,PP_ALIGN.CENTER)
    add_text(s,1.0,5.15,11.2,1.0,'비밀번호·인증번호·카드번호·개인 주소는 AI 대화창에 입력하지 않습니다.\nAI 답변은 틀릴 수 있으니 중요한 정보는 공식 화면이나 믿을 수 있는 사람에게 확인합니다.',17,'9A4D20',True,PP_ALIGN.CENTER,'FFF2DC',MSO_SHAPE.ROUNDED_RECTANGLE); add_footer(s,3)
    # 8-stage overview
    s=p.slides.add_slide(blank); add_header(s,'오늘의 8단계 수업 흐름','설계 한눈에 보기')
    stages=['관심 열기','목표 확인','경험 연결','핵심 개념','강사 시범','함께 실습','나눔·적용','성찰·마무리']
    for i,label in enumerate(stages):
        col=i%4; row=i//4; x=.75+col*3.15; y=2+row*1.8
        add_text(s,x,y,.6,.6,str(i+1),18,'FFFFFF',True,PP_ALIGN.CENTER,TEAL if i<4 else NAVY,MSO_SHAPE.OVAL)
        add_text(s,x+.75,y,2.2,.75,label,17,NAVY,True,PP_ALIGN.LEFT,'F1F6F8',MSO_SHAPE.ROUNDED_RECTANGLE)
    add_text(s,1.0,6.15,11.2,.55,'8단계 활동 110분 + 중간 휴식 10분 = 총 120분',17,TEAL,True,PP_ALIGN.CENTER); add_footer(s,4)
    # eight detailed slides
    stage_data=[
      ('관심 열기','10분','예매에서 걱정되는 순간을 고른다','버스표 그림 카드(출발지·날짜·좌석·결제)를 펼치고, 각자 가장 헷갈릴 것 같은 카드를 고릅니다. 말하기 대신 손가락으로 가리켜도 됩니다.','선택권 주기 · 경험 환영하기','“표를 살 때 가장 먼저 확인하고 싶은 것은 무엇인가요?”'),
      ('목표 확인','5분','오늘 연습할 범위를 함께 정한다','오늘은 가상 여정으로 흐름을 익히고 결제 전에 멈춥니다. 참여자가 목표 문장을 읽거나 강사와 함께 확인합니다.','목표를 쉬운 말로 바꾸어 말하기 · 걱정 낮추기','“오늘 실제로 하지 않을 일은 무엇인가요?”'),
      ('경험 연결','10분','이미 아는 장소·이동 경험과 연결한다','익숙한 터미널 이름이나 다녀온 곳을 지도 카드에서 찾아 출발/도착의 차이를 짝과 설명합니다.','짝 대화 · 익숙한 경험 활용','“출발하는 곳과 도착하는 곳을 어떻게 구별하면 좋을까요?”'),
      ('핵심 개념','15분','예매 흐름과 AI 답변 확인 원칙을 안다','큰 카드로 여정 → 날짜·시간 → 좌석 → 정보 → 결제 전 점검을 배열합니다. AI에게 준비물 질문은 해도 실제 시간과 요금은 공식 화면에서 확인합니다.','카드 배열 · 쉬운 말로 재진술 · 한 번에 한 개념','“AI가 알려 준 시간과 요금은 어디에서 다시 확인할까요?”'),
      ('강사 시범','15분','강사 시연에서 확인 지점을 찾는다','가상 예매 화면을 천천히 시연합니다. 매 화면마다 멈춰 출발지, 날짜, 인원 등 확인 항목을 큰 글씨 체크표에 표시합니다.','생각 소리 내어 말하기 · 멈춤 시범 · 오류 복구도 보여 주기','“다음 화면으로 가기 전에 여기서 확인해야 하는 것은 무엇인가요?”'),
      ('함께 실습','30분','짝 활동으로 여정과 좌석을 점검한다','한 명은 예매자, 한 명은 확인 파트너 역할을 맡습니다. 가상 여정 카드를 보고 화면 카드에서 조건을 맞춥니다. 15분 뒤 역할을 바꿉니다. 결제 단계에서는 멈춥니다.','짝 코칭 · 작은 단계로 나누기 · 선택형 도움(힌트/시범/직접 해보기)','“출발지와 도착지를 서로 바꾸어 읽어 볼까요? 날짜와 시간은 맞나요?”'),
      ('나눔·적용','10분','배운 확인 습관을 실제 상황에 옮긴다','각 조가 가장 도움이 된 확인 방법 한 가지를 공유합니다. 가족에게 부탁할 때 쓸 문장도 연습합니다: “결제 전에 날짜와 금액만 함께 확인해 주세요.”','라운드 공유 · 강점 피드백 · 실생활 전이','“혼자 하기 어려운 단계에서 어떻게 도움을 요청할 수 있을까요?”'),
      ('성찰·마무리','15분','확인표로 스스로 배움을 점검한다','출발지·도착지·날짜·시간·인원·금액 체크표에 표시하고, 다음에 해 볼 한 단계를 말하거나 적습니다.','자기 점검 · 출구 티켓 · 성취 언어화','“결제 전에 확인할 세 가지를 꼽는다면 무엇인가요?”')]
    for idx,(title,dur,objective,activity,facil,q) in enumerate(stage_data,5):
        s=p.slides.add_slide(blank); add_header(s,f'{idx-4}단계 · {title}',f'8단계 설계  |  {dur}')
        add_text(s,.75,1.7,11.8,.58,'오늘의 초점  ·  '+objective,18,TEAL,True,PP_ALIGN.LEFT,'EAF5F3',MSO_SHAPE.ROUNDED_RECTANGLE)
        add_text(s,.75,2.55,5.75,.42,'활동',15,NAVY,True)
        add_text(s,.75,2.98,5.75,1.42,activity,16,INK,False,PP_ALIGN.LEFT,'F4F7F9',MSO_SHAPE.ROUNDED_RECTANGLE)
        add_text(s,6.8,2.55,5.75,.42,'퍼실리테이션 기법',15,NAVY,True)
        add_text(s,6.8,2.98,5.75,1.42,facil,16,INK,False,PP_ALIGN.LEFT,'F4F7F9',MSO_SHAPE.ROUNDED_RECTANGLE)
        add_text(s,.75,4.8,11.8,.38,'함께 나눌 질문',15,TEAL,True)
        add_text(s,.75,5.2,11.8,.86,'“'+q+'”',21,NAVY,True,PP_ALIGN.CENTER,'FFF2DC',MSO_SHAPE.ROUNDED_RECTANGLE)
        add_footer(s,idx)
    # practical safety and closing
    s=p.slides.add_slide(blank); add_header(s,'결제 전에 멈추고 확인하기','안전 체크')
    checks=['출발 터미널과 도착 터미널','날짜와 출발 시간','인원과 좌석','금액과 변경·취소 조건']
    for i,t in enumerate(checks):
        x=.9+(i%2)*6.0; y=1.9+(i//2)*1.65
        add_text(s,x,y,.75,.75,'✓',25,'FFFFFF',True,PP_ALIGN.CENTER,TEAL,MSO_SHAPE.OVAL)
        add_text(s,x+.95,y,4.8,.8,t,20,NAVY,True,PP_ALIGN.LEFT,'F1F6F8',MSO_SHAPE.ROUNDED_RECTANGLE)
    add_text(s,1.0,5.55,11.3,.75,'잘 모르겠으면 결제하지 않고 멈춰도 됩니다.\n공식 예매 화면·터미널 안내·믿을 수 있는 사람에게 확인하세요.',18,'9A4D20',True,PP_ALIGN.CENTER,'FFF2DC',MSO_SHAPE.ROUNDED_RECTANGLE); add_footer(s,13)
    s=p.slides.add_slide(blank); add_header(s,'오늘 배움 한 장 정리','마무리')
    add_text(s,1.0,1.95,11.3,1.0,'여정 선택  →  날짜·시간  →  좌석  →  정보 확인  →  결제 전 점검',23,NAVY,True,PP_ALIGN.CENTER,'EAF5F3',MSO_SHAPE.ROUNDED_RECTANGLE)
    add_text(s,1.2,3.55,10.9,1.2,'AI는 준비를 돕고, 중요한 예매 정보는 공식 화면에서 확인합니다.\n내 속도로 천천히 해도 괜찮습니다.',21,TEAL,True,PP_ALIGN.CENTER)
    add_text(s,4.35,5.35,4.6,.62,'결제 전 한 번 더 확인',19,'FFFFFF',True,PP_ALIGN.CENTER,TEAL,MSO_SHAPE.ROUNDED_RECTANGLE); add_footer(s,14)
    path=OUT/'3차시_고속버스예매_8단계_지도PPT_개정.pptx'; p.save(path); return path

if __name__=='__main__':
    for file in [build_plan(),build_guide(),build_ppt()]: print(file.name)
