import streamlit as st
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.oxml.ns import qn
import re
import io
from PIL import Image
import base64
import copy
import html
from pathlib import Path

import embed_fonts
import manuscript

HERE = Path(__file__).parent
PAGE_CHARS = 80  # 프롬프터 한 슬라이드에 묶을 글자수(공백 포함). 더 긴 한 문장은 화면에 들어가면 자르지 않는다
PAGE_FONT_SIZE = 44
PAGE_LINE_WIDTH = 671 / PAGE_FONT_SIZE  # 템플릿 글상자의 한 줄 폭(671pt)을 글자 크기로 나눈 값
PAGE_NUMBER_SIZE = 28  # '196 / 196'이 템플릿의 쪽 번호 자리에 한 줄로 들어가는 크기
PAGE_MAX_LINES = 5  # 44pt에서 파란 선을 넘지 않는 줄 수

# 페이지 설정 (색과 글꼴은 .streamlit/config.toml, 나머지 모양은 assets/style.css)
st.set_page_config(
    page_title="강의용 프롬프터 자동 변환 | 비바샘 원격교육연수원",
    page_icon=Image.open(HERE / "assets" / "favicon.png"),
    layout="wide",
)
st.html(f"<style>{(HERE / 'assets' / 'style.css').read_text(encoding='utf-8')}</style>")

def char_width(char):
    """페이퍼로지 7 Bold의 글자 폭(글자 크기를 1로 볼 때). 한글·숫자·영문·문장부호를 어림한다."""
    if '가' <= char <= '힣':
        return 0.88
    if char in " .,·‘’'!()":
        return 0.33 if char != ' ' else 0.22
    return 0.8 if char.isupper() else 0.67


def count_lines(text):
    """프롬프터 슬라이드에서 몇 줄이 되는지 센다. 줄은 띄어쓰기에서만 바뀐다."""
    lines, used = 1, 0
    for word in text.split():
        width = sum(map(char_width, word))
        if used and used + char_width(' ') + width > PAGE_LINE_WIDTH:
            lines, used = lines + 1, width
        else:
            used += width + (char_width(' ') if used else 0)
        while used > PAGE_LINE_WIDTH:  # 한 줄보다 긴 단어
            lines, used = lines + 1, used - PAGE_LINE_WIDTH
    return lines


def split_long_sentence(sentence, max_len):
    """한 슬라이드에 다 들어가지 않는 문장만 나눈다. 쉼표나 '~고, ~며' 뒤에서, 양쪽 길이가 비슷하게 자른다."""
    if len(sentence) <= max_len or count_lines(sentence) <= PAGE_MAX_LINES:
        return [sentence] if sentence else []
    spaces = [m.start() for m in re.finditer(' ', sentence)]
    if not spaces:
        return [sentence[:max_len]] + split_long_sentence(sentence[max_len:], max_len)

    def awkward(cut):
        before = sentence[:cut]
        if re.search(r'[,;:.?!]["\'”’)\]]*$', before):
            penalty = 0
        elif re.search(r'(고|며|면|서|는데|지만|니까|도록)$', before):
            penalty = 0.2
        else:
            penalty = 0.3
        return abs(cut / len(sentence) - 0.5) + penalty

    cut = min(spaces, key=awkward)
    return split_long_sentence(sentence[:cut].strip(), max_len) + split_long_sentence(sentence[cut:].strip(), max_len)


# 따옴표로 끝나도 '“…무엇이니?” 같은'처럼 이어지면 문장이 끝난 것이 아니다.
QUOTE_GOES_ON = r'(?!\s+(?:같은|라[는고]|이라|하[고며는]|처럼|등|정도|및)|\s+(?:와|과|을|를|은|는|이|가)\s)'


def split_text(text, max_len=100):
    """원고를 문장이 잘리지 않게 슬라이드로 나눈다.

    짧은 문장은 공백 포함 max_len자까지 함께 묶는다. max_len보다 긴 문장은 화면에 들어가면 한 장에
    통째로 넣고, 그래도 넘칠 때만 나눈다. 긴 문장은 앞뒤 문장과 섞지 않는다.
    """
    # 줄바꿈이나, 문장부호(닫는 따옴표·괄호 포함) 뒤에 공백이 올 때 나눈다.
    # 띄어쓰기를 빠뜨린 '했습니다.다음'도 나누되, 3.5나 "안녕."이라고 같은 표현은 그대로 둔다.
    marked = re.sub(r'([.?!]+["\'”’)\]]+)(?=\s)' + QUOTE_GOES_ON + r'|([.?!]+)(?=\s|[가-힣])',
                    lambda m: m[0] + '\n', text)
    combined = []
    temp = ''

    for sentence in marked.splitlines():
        sentence = ' '.join(sentence.split())
        if len(sentence) > max_len:
            if temp:
                combined.append(temp)
                temp = ''
            combined += split_long_sentence(sentence, max_len)
        elif not temp:
            temp = sentence
        elif sentence and len(temp) + 1 + len(sentence) <= max_len:
            temp += ' ' + sentence
        elif sentence:
            combined.append(temp)
            temp = sentence

    if temp:
        combined.append(temp)

    return combined

from pptx.enum.text import MSO_AUTO_SIZE  # 함수 위에 import도 꼭!

def write_cover(cover, slides, lesson):
    """표지에 차시를 적고, '75장 정도가 나와야…' 줄을 이 원고의 실제 장수와 예상 시간으로 바꾼다."""
    time = manuscript.format_time(manuscript.seconds_of(''.join(slides)))
    for shape in cover.shapes:
        for frame in manuscript.text_frames(shape):
            for paragraph in frame.paragraphs:
                if re.fullmatch(r'\d+차시', paragraph.text.strip()):
                    text = f"{lesson or 'O'}차시"
                elif '장 정도' in paragraph.text:
                    text = f"이 원고는 표지를 빼고 {len(slides)}장이며, 예상 시간은 약 {time}입니다."
                else:
                    continue
                paragraph.runs[0].text = text
                for run in paragraph.runs[1:]:
                    run.text = ''


def number_shapes(shapes):
    return [s for s in shapes if s.is_placeholder and s.placeholder_format.type == PP_PLACEHOLDER.SLIDE_NUMBER]


def write_page_numbers(prs):
    """대본 슬라이드마다 템플릿의 쪽 번호 자리에 '현재 / 전체'를 적는다. 표지는 세지 않는다."""
    cover, *pages = prs.slides
    for shape in number_shapes(cover.shapes):
        shape._element.getparent().remove(shape._element)
    prs.part._element.set('firstSlideNum', '0')  # 표지가 0쪽이라 대본은 1쪽부터 시작한다.
    for number, slide in enumerate(pages, 1):
        for source in number_shapes(slide.slide_layout.placeholders):
            slide.shapes._spTree.append(copy.deepcopy(source._element))
        for shape in number_shapes(slide.shapes):
            shape._element.nvSpPr.cNvPr.set('id', str(max(s.shape_id for s in slide.shapes) + 1))
            paragraph = shape.text_frame.paragraphs[0]
            # 현재 쪽수는 PowerPoint가 세는 번호라, 슬라이드를 옮기거나 지우면 저절로 바뀐다.
            field = paragraph._p.find(qn('a:fld'))
            field.find(qn('a:t')).text = str(number)
            total = paragraph.add_run()
            total.text = f' / {len(pages)}'
            for rpr in (field.find(qn('a:rPr')), total._r.get_or_add_rPr()):
                rpr.set('sz', str(PAGE_NUMBER_SIZE * 100))
                manuscript.set_typeface(rpr, manuscript.TITLE_FONT)


def create_ppt(slides, lesson=None):
    prs = Presentation("ppt_sample.pptx")  # ppt_sample.pptx 템플릿 사용
    blank_slide_layout = prs.slide_layouts[1]  # 텍스트 상자 포함된 레이아웃

    for slide_text in slides:
        slide = prs.slides.add_slide(blank_slide_layout)

        # 템플릿 안의 기존 텍스트 상자 사용
        textbox = None
        for shape in slide.shapes:
            if shape.has_text_frame:
                textbox = shape
                break

        if not textbox:
            continue

        tf = textbox.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE

        run = tf.paragraphs[0].add_run()
        run.text = slide_text
        # 한국어 표시가 없으면 PowerPoint가 템플릿 설정을 무시하고 단어 중간에서 줄을 바꾼다.
        run._r.get_or_add_rPr().set('lang', 'ko-KR')
        run.font.size = Pt(PAGE_FONT_SIZE)

    write_cover(prs.slides[0], slides, lesson)
    write_page_numbers(prs)
    for slide in prs.slides:
        for shape in slide.shapes:
            for frame in manuscript.text_frames(shape):
                for paragraph in frame.paragraphs:
                    for run in paragraph.runs:
                        manuscript.set_typeface(run._r.get_or_add_rPr(), manuscript.TITLE_FONT)
    embed_fonts.embed(prs, [manuscript.TITLE_FONT])

    ppt_io = io.BytesIO()
    prs.save(ppt_io)
    ppt_io.seek(0)
    return ppt_io

def estimate_time(text):
    return divmod(round(manuscript.seconds_of(text)), 60)

# Streamlit 앱 시작
logo = base64.b64encode((HERE / "assets" / "logo.png").read_bytes()).decode()
beaver = base64.b64encode((HERE / "assets" / "beaver.webp").read_bytes()).decode()
BEAVER_IMG = f'<img src="data:image/webp;base64,{beaver}" alt="">'
st.html(f"""
<div class="site-head"><img src="data:image/png;base64,{logo}" alt="비바샘 원격교육연수원"></div>
<div class="hero">
  <div>
    <h1>강의용 프롬프터<br>자동 변환</h1>
    <p>슬라이드 노트의 대본을 촬영용 PPT로 변환하고, 원고도 함께 점검합니다.</p>
  </div>
  <div class="stage" aria-hidden="true">
    <div class="prompter"><span>안녕하세요, 선생님.</span><span>오늘은 두 가지를</span><span>함께 알아보겠습니다.</span></div>
    <div class="beaver">{BEAVER_IMG}</div>
  </div>
  <ul>
    <li>원고 분량 체크</li><li>오탈자 점검</li><li>프롬프터 변환</li>
  </ul>
</div>
""")

tab_text, tab_manuscript = st.tabs(["텍스트 변환", "원고 PPT 검토·변환"])

with tab_text:
    filename = st.text_input("파일명을 입력해 주세요.", "[강의대본] 과정명_O차시_이름_날짜")
    prompt = st.text_area(f"내용을 작성해 주세요. 한 슬라이드에 {PAGE_CHARS}자까지 들어가고, 더 긴 문장은 되도록 자르지 않습니다. (작성 후, Ctrl+Enter)", "", height=240)

    if prompt:
        slides = split_text(prompt, max_len=PAGE_CHARS)

        if st.button("문장 슬라이드 미리보기"):
            st.subheader("슬라이드 미리보기")
            for i, slide in enumerate(slides):
                st.markdown(f"슬라이드 {i+1}")
                st.code(slide, language='text')

        if st.button("예상 발표시간 확인하기"):
            minutes, seconds = estimate_time(prompt)
            st.success(f"예상 발표시간: 약 {minutes}분 {seconds}초")
            if minutes < 20:
                st.info("차시당 20~25분 분량을 권장드립니다.")

        if st.button("이대로 PPT로 변환하기", type="primary"):
            ppt_file = create_ppt(slides, manuscript.lesson_in_name(filename))
            st.download_button(
                label="다운로드",
              data=ppt_file,
              file_name=f"{filename}.pptx",
             mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
        )
            st.toast('PPT 파일이 성공적으로 생성되었습니다!')

PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
VERDICTS = {manuscript.OK: "적절", manuscript.WARN: "확인 필요", manuscript.MISSING: "찾지 못함", manuscript.INFO: "참고"}


@st.cache_data(show_spinner="원고를 변환하고 있습니다.", max_entries=4)
def convert_manuscript(data, reorder, keep_bold):
    return manuscript.convert(data, reorder, keep_bold)


def plain(text):
    """원고 속 ~, *, [ 같은 글자가 화면에서 서식으로 바뀌지 않게 한다."""
    return re.sub(r'([\\`*_~\[\]$#<>|:])', r'\\\1', text)


def badge(status):
    return f'<span class="badge {status}">{VERDICTS[status]}</span>'


def show_findings(findings):
    st.html(''.join(f'<p class="finding">{badge(f.status)}<span>{html.escape(f.text)}</span></p>' for f in findings))


def choose_reorder(changes, file_id):
    """보기 순서를 바꿀 문항을 고르게 하고, 고른 문항 번호를 돌려준다."""
    st.markdown("**보기 순서 수정안** (짧은 보기부터)")
    st.caption("선택한 문항만 원고 PPT에 반영됩니다. 정답과 해설 속 보기 번호(①②③④)도 함께 바뀝니다.")
    chosen = []
    for change in changes:
        if st.checkbox(plain(change.text), value=True, key=f"order_{file_id}_{change.number}"):
            chosen.append(change.number)
        st.caption("바꾼 뒤: " + " / ".join(f"{mark} {plain(' '.join(text.split()))}" for mark, text in change.options))
    return tuple(chosen)


def show_manuscript(uploaded):
    data = uploaded.getvalue()
    try:
        ms = manuscript.load(data)
    except Exception:
        st.error("PPT를 읽지 못했습니다. 암호가 걸려 있거나 손상된 파일인지 확인해 주세요.")
        return

    name = uploaded.name.rsplit('.', 1)[0]
    typos = manuscript.script_typos(ms)
    st.subheader("검토 결과")
    summary = st.container()
    details = st.container()

    selected = []
    if typos:
        st.subheader("대본 오탈자 수정안")
        st.caption("선택한 항목만 프롬프터 PPT에 반영됩니다. 원고 PPT의 노트는 바뀌지 않습니다.")
        for i, t in enumerate(typos):
            label = (f"{t.slide}번 슬라이드: {plain(t.before) or '(없음)'} → {plain(t.after) or '(삭제)'}"
                     f" · {plain(t.reason)} · …{plain(t.context)}…")
            if st.checkbox(label, value=t.sure, key=f"typo_{uploaded.file_id}_{i}"):
                selected.append(t)
    scripts = manuscript.apply_typos(ms, selected)

    results = manuscript.review(ms, scripts, typos)
    option_changes = manuscript.option_changes(ms)
    reorder = ()
    rank = [manuscript.MISSING, manuscript.WARN, manuscript.OK]
    rows = []
    for title, findings in results:
        worst = next((r for r in rank if any(f.status == r for f in findings)), manuscript.OK)
        rows.append(f'<li>{html.escape(title)}{badge(worst)}</li>')
        with details.expander(f"{title.replace('.', chr(92) + '.', 1)} 자세히", expanded=worst != manuscript.OK):
            show_findings(findings)
            if title == manuscript.QUIZ_TITLE and option_changes:
                reorder = choose_reorder(option_changes, uploaded.file_id)
    summary.html(f'<ul class="results">{"".join(rows)}</ul>')
    with details.expander("참고: 동기부여 · 개념 설명 · 사례"):
        st.caption("표현이 있는지만 확인합니다. 내용이 좋은지는 직접 판단해 주세요.")
        show_findings(manuscript.check_reference(ms))
    with details.expander("슬라이드별 예상 시간"):
        st.dataframe([{
            "슬라이드": s.number,
            "제목": s.title.replace('\n', ' '),
            "글자 수": manuscript.count_chars(scripts.get(s.number, '')),
            "예상(초)": round(manuscript.seconds_of(scripts.get(s.number, ''))),
            "원고 표시(초)": s.declared,
            "낭독 제외": ' '.join(s.excluded),
        } for s in ms.slides], hide_index=True)

    st.subheader("변환 파일")
    left, right = st.columns(2)
    with left:
        st.markdown("**프롬프터 PPT**")
        # 원고의 화면 전환과 맞도록 원고 슬라이드가 바뀌면 프롬프터도 새 장에서 시작한다.
        pages = [page for number in sorted(scripts) for page in split_text(scripts[number], max_len=PAGE_CHARS)]
        lesson = manuscript.find_lesson(ms, name)
        if pages:
            st.caption(f"대본 {len(scripts)}장 → 프롬프터 {len(pages)}장 · 한 슬라이드 {PAGE_CHARS}자 기준, 문장 단위 · 페이퍼로지 Bold(글꼴 포함)")
            st.download_button("프롬프터 PPT 다운로드", create_ppt(pages, lesson), f"[강의대본] {name}.pptx", PPTX_MIME,
                               type="primary")
            if lesson is None:
                st.caption("원고 표지와 파일명에서 차시를 찾지 못해 표지에 'O차시'로 적었습니다.")
        else:
            st.info("슬라이드 노트에 대본이 없어 프롬프터를 만들 수 없습니다.")
    with right:
        st.markdown("**서식을 맞춘 원고 PPT**")
        keep_bold = st.checkbox("본문의 굵은 강조는 Bold로 유지")
        converted, changes, skipped = convert_manuscript(data, reorder, keep_bold)
        st.caption(f"큰 제목 페이퍼로지 Bold, 나머지 Regular · 학습목표·학습내용 {manuscript.GOAL_SIZE}pt · 본문 제목 {manuscript.BODY_TITLE_SIZE}pt · 글꼴 포함")
        for change in changes:
            st.markdown(f"{plain(change)}")
        if skipped:
            st.warning(f"차트 {skipped}개의 글꼴은 바꾸지 못했습니다. PowerPoint에서 직접 바꿔 주세요.")
        st.download_button("원고 PPT 다운로드", converted, f"{name}_서식변환.pptx", PPTX_MIME)
        st.caption("배경 그림 속 글자는 바뀌지 않습니다.")


with tab_manuscript:
    st.write("원고 PPT를 올리면 슬라이드 노트의 대본을 프롬프터로 변환하고, 원고를 규칙으로 검토합니다.")
    uploaded_file = st.file_uploader("원고 PPT(.pptx)를 올려 주세요.", type=["pptx"])
    if uploaded_file:
        waiting = st.empty()
        # 체크박스를 누를 때마다 깜빡이지 않도록 원고를 처음 읽을 때만 보여준다.
        if st.session_state.get("shown_file") != uploaded_file.file_id:
            waiting.html(f'<div class="waiting" role="status">{BEAVER_IMG}<p>원고를 살펴보고 있어요.</p></div>')
        show_manuscript(uploaded_file)
        waiting.empty()
        st.session_state["shown_file"] = uploaded_file.file_id

st.html('<div class="site-foot">문의 <a href="mailto:kimhj11@visang.com">kimhj11@visang.com</a></div>')
