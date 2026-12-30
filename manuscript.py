"""강의 원고 PPT를 읽고, 규칙으로 검토하고, 서식을 맞추는 기능.

화면(app.py)과 분리되어 있어 Streamlit 없이도 쓸 수 있다. 원고는 외부로 보내지 않는다.
"""
import copy
import difflib
import io
import re
from collections import Counter
from dataclasses import dataclass, field

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.util import Pt

import embed_fonts

CHARS_PER_MINUTE = 250
MIN_MINUTES, MAX_MINUTES = 20, 25
QUIZ_COUNT = 5
TITLE_FONT = 'Paperlogy 7 Bold'
BODY_FONT = 'Paperlogy 4 Regular'
GOAL_SIZE, BODY_TITLE_SIZE = 18, 24
QUIZ_TITLE = '4. 평가문항'
MARKS = '①②③④⑤⑥⑦⑧⑨'

OK, WARN, MISSING, INFO = 'ok', 'warn', 'missing', 'info'


@dataclass
class Finding:
    status: str
    text: str


@dataclass
class Slide:
    number: int
    slide: object
    script: str = ''
    excluded: list = field(default_factory=list)
    declared: int | None = None  # 노트 머리글에 적힌 시간(초)
    title_shape: object = None
    title: str = ''


@dataclass
class Quiz:
    number: int  # 슬라이드 번호
    header: str = ''
    stem: str = ''
    options: list = field(default_factory=list)  # [(번호, 내용, 표의 행)]
    is_ox: bool = False
    is_short: bool = False  # 단답형
    answer: str = ''
    answer_cell: object = None
    level: str = ''
    explanation: str = ''
    explanation_cell: object = None


@dataclass
class Manuscript:
    prs: object
    slides: list
    goal_slide: Slide | None = None
    goals: list = field(default_factory=list)  # [(문장, 문단)]
    contents: list = field(default_factory=list)
    dividers: list = field(default_factory=list)  # contents와 같은 순서. 못 찾으면 None
    quizzes: list = field(default_factory=list)

    def section(self, index):
        """학습내용 index번에 속하는 슬라이드(간지 포함)."""
        start = self.dividers[index]
        if start is None:
            return []
        later = [d.number for d in self.dividers if d and d.number > start.number]
        end = min(later) if later else float('inf')
        return [s for s in self.slides if start.number <= s.number < end and (s.script or s is start)]


# ---------- 원고 읽기 ----------

def count_chars(text):
    return len(re.sub(r'\s+', '', text))


def seconds_of(text):
    return count_chars(text) / CHARS_PER_MINUTE * 60


def format_time(seconds):
    seconds = round(seconds)
    return f'{seconds // 60}분 {seconds % 60}초'


def normalize(text):
    return re.sub(r'[\W_]+', '', text)


def iter_shapes(shapes):
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from iter_shapes(shape.shapes)
        else:
            yield shape


def is_table(shape):
    return bool(getattr(shape, 'has_table', False))


def shape_text(shape):
    if is_table(shape):
        cells = (c for r in shape.table.rows for c in r.cells if not c.is_spanned)
        return '\n'.join(c.text_frame.text for c in cells).replace('\v', '\n')
    if shape.has_text_frame:
        return shape.text_frame.text.replace('\v', '\n')
    return ''


def slide_text(slide):
    return '\n'.join(filter(None, (shape_text(s) for s in iter_shapes(slide.shapes))))


def read_note(raw):
    """노트에서 (낭독할 대본, 낭독 제외 문구, 머리글에 적힌 초)를 뽑는다."""
    lines, excluded, declared = [], [], None
    for line in raw.replace('\v', '\n').splitlines():
        line = line.strip()
        if re.match(r'\[\s*촬영\s*대본\s*\]', line):
            clock = re.search(r'(\d+):(\d+)\s*[-–—~]\s*(\d+):(\d+)', line)
            if clock:
                a, b, c, d = map(int, clock.groups())
                declared = max(0, c * 60 + d - a * 60 - b)
                rest = re.sub(r'^\s*\([^)]*\)', '', line[clock.end():])
            else:
                rest = line[line.index(']') + 1:]
            line = rest.strip()
        elif re.match(r'\[[^\]]*(낭독\s*제외|화면\s*안내)[^\]]*\]', line):
            excluded.append(line)
            continue
        if line:
            lines.append(line)
    return '\n'.join(lines), excluded, declared


def max_font_size(shape):
    sizes = [r.font.size.pt for p in shape.text_frame.paragraphs for r in p.runs if r.font.size]
    return max(sizes, default=0)


def find_title(slide, height):
    """본문 슬라이드 맨 위(높이 15% 안쪽)에 있는 제목 글상자."""
    found = [s for s in slide.shapes
             if s.has_text_frame and s.text_frame.text.strip()
             and s.top is not None and s.top < height * 0.15]
    return max(found, key=max_font_size, default=None)


def find_goals(ms):
    """배경 그림의 '학습목표' 글자는 읽을 수 없으므로 '~할 수 있다.' 문장으로 찾는다."""
    for s in ms.slides[1:6]:
        if s.title_shape is not None and '목표' not in s.title:
            continue
        paragraphs = [p for sh in iter_shapes(s.slide.shapes) if sh.has_text_frame
                      for p in sh.text_frame.paragraphs if p.text.strip()]
        goals = [p for p in paragraphs if re.search(r'[가-힣]+다\.?$', p.text.strip())]
        if not any('수 있다' in p.text for p in goals) and len(goals) < 2:
            continue
        used = {id(p._p) for p in goals}
        skip = re.compile(r'[\d\W]*(학습\s*(목표|내용)(\s*및\s*(목표|내용))?)?[\d\W]*')
        contents = [p for p in paragraphs if id(p._p) not in used and not skip.fullmatch(p.text)]
        ms.goal_slide = s
        ms.goals = [(p.text.strip(), p) for p in goals]
        ms.contents = [(p.text.strip(), p) for p in contents]
        return


def similar(a, b):
    a, b = normalize(a), normalize(b)
    return bool(a and b) and difflib.SequenceMatcher(None, a, b).ratio() >= 0.8


def largest_text(slide):
    """가장 큰 글자로 쓴 글상자의 내용(간지 제목)."""
    shapes = [x for x in iter_shapes(slide.shapes) if x.has_text_frame and x.text_frame.text.strip()]
    return re.sub(r'\s+', ' ', max(shapes, key=max_font_size).text_frame.text).strip() if shapes else ''


def find_dividers(ms):
    for content, _ in ms.contents:
        hit = None
        for s in ms.slides[ms.goal_slide.number:]:
            # 간지에는 표가 없고 본문 제목 자리가 비어 있다. '1. 학습내용'으로 시작하면 정리하기다.
            texts = [shape_text(x) for x in iter_shapes(s.slide.shapes) if not is_table(x)]
            if s.title_shape is None and any(
                    similar(t, content) and not re.match(r'\s*\d+\.', t) for t in texts):
                hit = s
                break
        ms.dividers.append(hit)
    # 간지 제목이 학습내용과 다르면 '예상 강의 시간'이 적힌 간지를 순서대로 짝짓는다.
    timed = [s for s in ms.slides[ms.goal_slide.number:]
             if s.title_shape is None and re.search(r'강의\s*시간', slide_text(s.slide))]
    if None in ms.dividers and len(timed) == len(ms.contents):
        ms.dividers = [hit or timed[i] for i, hit in enumerate(ms.dividers)]


def read_quiz(number, table):
    quiz = Quiz(number)
    for row_index, row in enumerate(table.rows):
        cells = [c for c in row.cells if not c.is_spanned]
        texts = [c.text_frame.text.strip() for c in cells]
        if not texts:
            continue
        label = re.sub(r'\s', '', texts[0])
        value = texts[1] if len(texts) > 1 else ''
        if label == '정답':
            quiz.answer = value
            quiz.answer_cell = cells[1] if len(cells) > 1 else None
        elif label == '난이도':
            quiz.level = value
        elif label in ('해설', '해석', '풀이'):
            quiz.explanation = value
            quiz.explanation_cell = cells[1] if len(cells) > 1 else None
        elif len(label) == 1 and label in MARKS and len(texts) > 1:
            quiz.options.append((label, value, row))
        elif re.fullmatch(r'[OoＯ○][,/·]?[XxＸ×]', ''.join(texts).replace(' ', '')):
            quiz.is_ox = True
        elif re.match(r'답[:：]', label):
            quiz.is_short = True
        elif row_index == 0 and not re.match(r'\d+[.)]', label):
            quiz.header = texts[0]
        elif texts[0]:
            quiz.stem = (quiz.stem + '\n' + texts[0]).strip()
    return quiz


def load(data):
    prs = Presentation(io.BytesIO(data))
    ms = Manuscript(prs, [])
    for number, slide in enumerate(prs.slides, 1):
        raw = ''
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
            raw = slide.notes_slide.notes_text_frame.text
        script, excluded, declared = read_note(raw)
        title = find_title(slide, prs.slide_height) if number > 1 else None
        ms.slides.append(Slide(number, slide, script, excluded, declared, title,
                               title.text_frame.text.strip() if title is not None else ''))
        for shape in iter_shapes(slide.shapes):
            if is_table(shape):
                labels = [re.sub(r'\s', '', r.cells[0].text_frame.text) for r in shape.table.rows]
                if '정답' in labels:
                    ms.quizzes.append(read_quiz(number, shape.table))
    find_goals(ms)
    if ms.goal_slide:
        find_dividers(ms)
    return ms


def lesson_in_name(name):
    """'9차시_과정명' 같은 이름에서 차시 번호를 찾는다. 없으면 None."""
    m = re.search(r'(?<!\d)(\d{1,2})\s*차시', name)
    return int(m[1]) if m else None


def find_lesson(ms, filename=''):
    """원고 표지에서 차시를 찾고, 없으면 파일명에서 찾는다.

    대본에는 '지난 8차시에서는'처럼 다른 차시가 나오므로 보지 않는다.
    """
    if ms.slides:
        cover = ms.slides[0].slide
        # 표지 제목은 '09 강의 제목'처럼 차시 번호로 시작한다. '4대 특목고'는 번호가 아니다.
        number = re.match(r'(\d{1,2})(?=\s)', largest_text(cover))
        lesson = lesson_in_name(slide_text(cover)) or (int(number[1]) if number else None)
        if lesson:
            return lesson
    return lesson_in_name(filename)


# ---------- 1. 분량 ----------

def check_length(ms, scripts):
    """scripts: {슬라이드 번호: 대본}"""
    total = sum(seconds_of(t) for t in scripts.values())
    if not any(scripts.values()):
        return [Finding(MISSING, '슬라이드 노트에서 대본을 찾지 못했습니다.')]
    low, high = MIN_MINUTES * 60, MAX_MINUTES * 60
    spoken = f'대본 기준 약 {format_time(total)}'
    if total < low:
        need = round((low - total) / 60 * CHARS_PER_MINUTE)
        out = [Finding(WARN, f'{spoken}로, 권장 분량({MIN_MINUTES}~{MAX_MINUTES}분)보다 '
                             f'{format_time(low - total)} 짧습니다. 공백 제외 약 {need}자를 더하면 맞습니다.')]
    elif total > high:
        cut = round((total - high) / 60 * CHARS_PER_MINUTE)
        out = [Finding(WARN, f'{spoken}로, 권장 분량({MIN_MINUTES}~{MAX_MINUTES}분)보다 '
                             f'{format_time(total - high)} 깁니다. 공백 제외 약 {cut}자를 줄이면 맞습니다.')]
    else:
        out = [Finding(OK, f'{spoken}로, 권장 분량({MIN_MINUTES}~{MAX_MINUTES}분)에 맞습니다.')]

    declared = [s.declared for s in ms.slides if s.declared is not None]
    if declared:
        out.append(Finding(INFO, f'원고에 적힌 시간의 합은 {format_time(sum(declared))}입니다.'))
    for s in ms.slides:
        actual = seconds_of(scripts.get(s.number, ''))
        # 표지·간지는 화면 전환 시간이 있어 짧게 읽히는 것이 자연스러우므로, 넘치는 경우만 알린다.
        if s.declared and actual - s.declared > max(5, s.declared * 0.15):
            out.append(Finding(WARN, f'{s.number}번 슬라이드: 적힌 시간은 {s.declared}초인데 '
                                     f'대본은 약 {round(actual)}초 분량입니다.'))
    for i, divider in enumerate(ms.dividers):
        if divider is None:
            continue
        m = re.search(r'강의\s*시간\D*(?:(\d+)\s*분)?\s*(?:(\d+)\s*초)?', slide_text(divider.slide))
        times = [s.declared for s in ms.section(i) if s.declared is not None]
        if m and any(m.groups()):
            written = int(m[1] or 0) * 60 + int(m[2] or 0)
            actual = sum(seconds_of(scripts.get(s.number, '')) for s in ms.section(i))
            if not times:
                if abs(written - actual) > written * 0.15:
                    out.append(Finding(WARN, f'{divider.number}번 간지에는 {format_time(written)}로 적혀 있지만 '
                                             f'구간 대본은 약 {format_time(actual)} 분량입니다.'))
            elif abs(written - sum(times)) > 5:
                out.append(Finding(WARN, f'{divider.number}번 간지에는 {format_time(written)}로 적혀 있지만 '
                                         f'구간 시간의 합은 {format_time(sum(times))}입니다.'))
    return out


# ---------- 2. 학습목표·학습내용 ----------

VAGUE = re.compile(r'(이해|인식|숙지|파악)(할 수 있다|한다)|알 수 있다|안다\.?$|느낄 수 있다|깨달을 수 있다')
SUFFIX = re.compile(
    r'(으로써|에서는|에게는|으로는|이라고|하는|하고|하기|하여|해서|한다|하면|했던|된다|되는|에서|에게|으로|까지|부터|처럼|보다|이나|라고|'
    r'과|와|을|를|은|는|이|가|의|에|로|도|만|기)$')
STOP = {'있다', '있는', '대한', '위한', '통해', '맞는', '그리고', '학생', '학생이', '방법', '활동', '내용',
        '가지', '하나', '다음', '자기', '대상', '정하', '고르', '알아보', '않은'}


def keywords(text):
    words = set()
    for word in re.findall(r'[가-힣A-Za-z]{2,}', text):
        stem = SUFFIX.sub('', word)
        stem = stem if len(stem) >= 2 else word
        if stem not in STOP and word not in STOP:
            words.add(stem)
    return words


def coverage(text, target):
    """text의 핵심어 가운데 target에 나오는 비율과 나오지 않는 말."""
    words = keywords(text)
    target = normalize(target)
    missing = sorted(w for w in words if w not in target)
    return (1 - len(missing) / len(words) if words else 1.0), missing


def section_text(ms, index):
    return '\n'.join(slide_text(s.slide) + '\n' + s.script for s in ms.section(index)[1:] if s.script)


def check_goals(ms):
    if not ms.goals:
        return [Finding(MISSING, "'~할 수 있다.'로 끝나는 학습목표를 앞쪽 슬라이드에서 찾지 못했습니다.")]
    out = []
    goals, contents = [g for g, _ in ms.goals], [c for c, _ in ms.contents]
    if not contents:
        out.append(Finding(MISSING, '학습내용 목록을 찾지 못했습니다.'))
    elif len(goals) != len(contents):
        out.append(Finding(WARN, f'학습목표는 {len(goals)}개, 학습내용은 {len(contents)}개로 개수가 다릅니다.'))
    else:
        out.append(Finding(OK, f'학습목표와 학습내용이 {len(goals)}개씩 짝을 이룹니다.'))

    for i, goal in enumerate(goals, 1):
        if not re.search(r'수 있다\.?$', goal):
            out.append(Finding(WARN, f"학습목표 {i}: '~할 수 있다.' 형식이 아닙니다. ({goal})"))
        elif VAGUE.search(goal):
            out.append(Finding(WARN, f"학습목표 {i}: '이해한다'처럼 달성 여부를 확인하기 어려운 표현입니다. "
                                     f"'비교한다', '설계한다'처럼 행동으로 바꿔 보세요. ({goal})"))
        else:
            out.append(Finding(OK, f'학습목표 {i}: 행동으로 확인할 수 있는 표현입니다.'))

    for i, content in enumerate(contents, 1):
        divider = ms.dividers[i - 1]
        if divider is None:
            out.append(Finding(MISSING, f'학습내용 {i}: 같은 제목의 간지를 찾지 못했습니다. ({content})'))
            continue
        body = section_text(ms, i - 1)
        ratio, missing = coverage(content, body)
        if ratio < 0.5:
            out.append(Finding(WARN, f"학습내용 {i}: 본문에서 찾지 못한 핵심어가 많습니다. ({', '.join(missing)})"))
        elif not similar(largest_text(divider.slide), content):
            out.append(Finding(WARN, f"학습내용 {i}: {divider.number}번 간지 제목이 학습내용과 다릅니다. "
                                     f"(간지 '{largest_text(divider.slide)}' / 학습내용 '{content}')"))
        else:
            out.append(Finding(OK, f'학습내용 {i}: {divider.number}번 간지와 제목이 일치하고 본문에서 다룹니다.'))
        if i <= len(goals):
            ratio, missing = coverage(goals[i - 1], body)
            if ratio < 0.5:
                out.append(Finding(WARN, f"학습목표 {i}의 핵심어가 학습내용 {i} 본문에 적게 나옵니다. "
                                         f"({', '.join(missing)})"))
    return out


# ---------- 3. 오탈자 ----------

@dataclass
class Typo:
    slide: int
    start: int
    end: int
    before: str
    after: str
    reason: str
    sure: bool
    context: str


# (찾을 표현, 바꿀 표현, 이유, 확실한지)
TYPO_RULES = [(re.compile(p), r, why, sure) for p, r, why, sure in [
    (r'됬', '됐', "'되었'의 준말은 '됐'", True),
    (r'몇\s?일(?=[\s을이간동만도까.,?!]|$)', '며칠', "'며칠'이 맞는 표기", True),
    (r'(?<=[가-힣])께요', '게요', "약속·의지는 '-ㄹ게요'", True),
    (r'되요', '돼요', "'되어요'의 준말은 '돼요'", True),
    (r'되서(?![가-힣])', '돼서', "'되어서'의 준말은 '돼서'", True),
    (r'뵈요', '봬요', "'뵈어요'의 준말은 '봬요'", True),
    (r'않되', '안 되', "부정은 '안'", True),
    (r'않된', '안 된', "부정은 '안'", True),
    (r'(?<![가-힣])않\s(?=[가-힣])', '안 ', "부정은 '안'", True),
    (r'지 안(?=았|는다|습니다|아요)', '지 않', "'-지 않다'", True),
    (r'왠만', '웬만', "'웬만하다'", True),
    (r'왠일', '웬일', "'웬일'", True),
    (r'웬지', '왠지', "'왜인지'의 준말은 '왠지'", True),
    (r'금새(?![가-힣])', '금세', "'금시에'의 준말은 '금세'", True),
    (r'어의없', '어이없', "'어이없다'", True),
    (r'역활', '역할', "'역할'", True),
    (r'희안', '희한', "'희한하다'", True),
    (r'오랫만', '오랜만', "'오랜만'", True),
    (r'일일히', '일일이', "'일일이'", True),
    (r'곰곰히', '곰곰이', "'곰곰이'", True),
    (r'깨끗히', '깨끗이', "'깨끗이'", True),
    (r'틈틈히', '틈틈이', "'틈틈이'", True),
    (r'가까히', '가까이', "'가까이'", True),
    (r'꼼꼼이', '꼼꼼히', "'꼼꼼히'", True),
    (r'통채로', '통째로', "'통째로'", True),
    (r'어떻해', '어떡해', "'어떻게 해'의 준말은 '어떡해'", True),
    (r'들어나(?=[는고며면지다])', '드러나', "'드러나다'", False),
    (r'댓가', '대가', "'대가'", True),
    (r'촛점', '초점', "'초점'", True),
    (r'갯수', '개수', "'개수'", True),
    (r'헛점', '허점', "'허점'", True),
    (r'뒷풀이', '뒤풀이', "'뒤풀이'", True),
    (r'할려고', '하려고', "'하려고'", True),
    (r'(?<![가-힣])구지(?![가-힣])', '굳이', "'굳이'", True),
    (r'짜집기', '짜깁기', "'짜깁기'", True),
    (r'서슴치', '서슴지', "'서슴지'", True),
    (r'익숙치', '익숙지', "'익숙지'", True),
    (r'넉넉치', '넉넉지', "'넉넉지'", True),
    (r'생각컨대', '생각건대', "'생각건대'", True),
    (r'치뤘', '치렀', "'치르다'", True),
    (r'치루(?=[는고며면어었])', '치르', "'치르다'", True),
    (r'잠궈', '잠가', "'잠그다'", True),
    (r'담궈', '담가', "'담그다'", True),
    (r'(?<![가-힣])건내', '건네', "'건네다'", True),
    (r'폭팔', '폭발', "'폭발'", True),
    (r'(?<![가-힣])([가-힣]{2,}) +\1(?![가-힣])', r'\1', '같은 말이 반복됨', False),
    (r'(?<=[가-힣A-Za-z0-9]) +(?=[.,?!](?:\s|$))', '', '문장부호 앞 공백', True),
]]
SCRIPT_RULES = [(re.compile(p, re.M), r, why, sure) for p, r, why, sure in [
    (r'(?<=\S) {2,}(?=\S)', ' ', '공백이 두 번 이상', True),
    (r'(?<=[다요죠])$', '.', '문장 끝에 마침표가 없음', False),
    (r'(?<=까)$', '?', '문장 끝에 물음표가 없음', False),
]]
NOT_PARTICLE = re.compile(r'(가을|마을|노을|고을)$')


def has_final(char):
    return '가' <= char <= '힣' and (ord(char) - 0xAC00) % 28 != 0


def find_typos(number, text, is_script=True):
    """맞춤법 규칙에 걸리는 곳을 찾는다. 겹치는 후보는 앞의 것만 남긴다."""
    found = []

    def add(start, end, after, reason, sure):
        a, b = max(0, start - 14), min(len(text), end + 14)
        found.append(Typo(number, start, end, text[start:end], after, reason, sure,
                          text[a:b].replace('\n', ' ')))

    for pattern, repl, reason, sure in TYPO_RULES + (SCRIPT_RULES if is_script else []):
        for m in pattern.finditer(text):
            # '할께요'만 잡고 '함께요', '선생님께요'는 두도록 ㄹ 받침인지 본다.
            if pattern.pattern.endswith('께요') and (ord(text[m.start() - 1]) - 0xAC00) % 28 != 8:
                continue
            add(m.start(), m.end(), m.expand(repl), reason, sure)
    for m in re.finditer(r'(?<![가-힣])([가-힣]{2,})([을를])(?=\s)', text):
        word, particle = m.groups()
        if NOT_PARTICLE.search(word + particle):
            continue
        right = '을' if has_final(word[-1]) else '를'
        if particle != right:
            add(m.start(2), m.end(2), right, f"'{word}' 뒤에는 '{right}'", True)

    kept, last = [], -1
    for t in sorted(found, key=lambda t: (t.start, -t.end)):
        if t.start >= last:
            kept.append(t)
            last = max(t.end, t.start + 1)
    return kept


def script_typos(ms):
    return [t for s in ms.slides for t in find_typos(s.number, s.script)]


def body_typos(ms):
    """슬라이드 본문은 디자인용 띄어쓰기가 많아 맞춤법만 본다."""
    return [t for s in ms.slides for shape in iter_shapes(s.slide.shapes)
            for t in find_typos(s.number, shape_text(shape), is_script=False)]


def apply_typos(ms, typos):
    """고른 수정안을 반영한 {슬라이드 번호: 대본}."""
    scripts = {s.number: s.script for s in ms.slides if s.script}
    for t in sorted(typos, key=lambda t: (t.slide, t.start), reverse=True):
        text = scripts[t.slide]
        scripts[t.slide] = text[:t.start] + t.after + text[t.end:]
    return scripts


def check_typos(script, body):
    if not script and not body:
        return [Finding(OK, '점검 규칙에 걸린 표현이 없습니다. 목록에 없는 오탈자는 놓칠 수 있습니다.')]
    out = []
    if script:
        out.append(Finding(WARN, f'대본에서 확인할 표현 {len(script)}곳을 찾았습니다.'))
    out += [Finding(WARN, f"{t.slide}번 슬라이드 본문: '{t.before}' → '{t.after or '삭제'}' ({t.reason}) … {t.context}")
            for t in body]
    return out


# ---------- 4. 평가문항 ----------

def is_number_answer(quiz):
    """정답을 '4'나 '4번'처럼 숫자로 쓴 경우."""
    return bool(re.fullmatch(r'[1-9](\s*번)?(\s*,\s*[1-9](\s*번)?)*', quiz.answer))


def answer_marks(quiz):
    if is_number_answer(quiz):
        return [MARKS[int(d) - 1] for d in re.findall(r'\d', quiz.answer)]
    return [c for c in quiz.answer if c in MARKS]


def quiz_problems(quiz):
    problems = []
    if not re.sub(r'^\s*\d+\s*[.)]', '', quiz.stem).strip():
        problems.append('문항 내용이 비어 있음')
    if quiz.is_ox:
        if not re.fullmatch(r'[OoＯ○XxＸ×]', quiz.answer):
            problems.append('정답이 O 또는 X가 아님')
    elif quiz.is_short:
        if not quiz.answer:
            problems.append('정답이 비어 있음')
    elif not quiz.options:
        problems.append('보기를 찾지 못함')
    else:
        marks = [m for m, _, _ in quiz.options]
        texts = [normalize(t) for _, t, _ in quiz.options]
        blank = [m for m, t, _ in quiz.options if not t]
        if blank:
            problems.append(f"보기 {', '.join(blank)}가 비어 있음")
        if len(quiz.options) < 4:
            problems.append(f'보기가 {len(quiz.options)}개뿐임')
        if len({t for t in texts if t}) < len([t for t in texts if t]):
            problems.append('같은 내용의 보기가 있음')
        if len(set(marks)) < len(marks):
            problems.append('보기 번호가 중복됨')
        if not answer_marks(quiz):
            problems.append('정답이 비어 있거나 보기 번호가 아님')
        elif not set(answer_marks(quiz)) <= set(marks):
            problems.append('정답 번호에 해당하는 보기가 없음')
    if not quiz.level:
        problems.append('난이도가 비어 있음')
    if not quiz.explanation:
        problems.append('해설이 비어 있음')
    return problems


def check_quizzes(ms):
    quizzes = ms.quizzes
    if not quizzes:
        return [Finding(MISSING, "'정답' 칸이 있는 평가문항 표를 찾지 못했습니다.")]
    out = []
    complete = [q for q in quizzes if not quiz_problems(q)]
    status = OK if len(quizzes) == QUIZ_COUNT and len(complete) == QUIZ_COUNT else WARN
    out.append(Finding(status, f'문항 {QUIZ_COUNT}개 중 {len(quizzes)}개가 있고, '
                               f'{len(complete)}개가 빠짐없이 작성되어 있습니다.'))
    for i, q in enumerate(quizzes, 1):
        for problem in quiz_problems(q):
            out.append(Finding(WARN, f'{i}번 문항({q.number}번 슬라이드): {problem}'))
        changed, note = plan_options(q)
        if note:
            out.append(Finding(WARN, f'{i}번 문항({q.number}번 슬라이드): {note}'))
        elif changed:
            out.append(Finding(WARN, f'{i}번 문항({q.number}번 슬라이드): 보기를 짧은 순서로 조정하는 것이 '
                                     '좋습니다. 수정 여부를 선택해 주세요.'))
    if any(q.options for q in quizzes) and all(plan_options(q) == (None, '') for q in quizzes):
        out.append(Finding(OK, '객관식 보기가 순서대로 기재되어 있습니다.'))

    levels = Counter(q.level or '미기재' for q in quizzes)
    text = '난이도: ' + ', '.join(f'{k} {v}개' for k, v in levels.items())
    if '상' not in levels:
        out.append(Finding(WARN, text + ". '상' 문항이 없어 쉬울 수 있습니다."))
    else:
        out.append(Finding(INFO, text))
    per_goal = Counter(n for q in quizzes for n in re.findall(r'학습목표\s*(\d+)', q.header))
    for i in range(1, len(ms.goals) + 1):
        if not per_goal[str(i)]:
            out.append(Finding(WARN, f'학습목표 {i}을(를) 평가하는 문항이 표시되어 있지 않습니다.'))
    return out


# '위의 보기 모두', '정답 없음'처럼 마지막에 있어야 하는 보기
FIXED_LAST = re.compile(r'^(위의?|보기)\s.*(모두|없)|^모두 (옳|맞)|^(정답|해당)\s*없음')


def plan_options(quiz):
    """짧은 보기부터 놓는 순서를 정한다. '정답 없음' 같은 보기가 있으면 번호 순서를 지킨다. (새 순서의 index 목록 또는 None, 손으로 볼 이유)"""
    if len(quiz.options) < 2:
        return None, ''
    marks = [m for m, _, _ in quiz.options]
    texts = [t for _, t, _ in quiz.options]
    if len(set(marks)) < len(marks):
        return None, '보기 번호가 중복되어 순서를 자동으로 맞출 수 없습니다. 번호와 정답을 먼저 확인해 주세요.'
    if not all(texts):
        return None, ''  # 빈 보기는 quiz_problems에서 알린다.
    indexes = range(len(marks))
    if not any(FIXED_LAST.search(t) for t in texts):
        new = sorted(indexes, key=lambda i: (len(texts[i]), MARKS.index(marks[i])))
    else:
        new = sorted(indexes, key=lambda i: MARKS.index(marks[i]))
    if new == list(indexes) and marks == list(MARKS[:len(marks)]):
        return None, ''
    if re.search(r'\d\s*번', quiz.explanation):
        return None, "해설에 'O번'처럼 숫자로 쓴 보기 번호가 있어 보기 순서를 자동으로 바꾸지 않았습니다."
    return new, ''


def set_text(text_frame, text):
    """첫 글자의 서식을 유지하면서 글자만 바꾼다."""
    paragraph = text_frame.paragraphs[0]
    if not paragraph.runs:
        paragraph.add_run()
    paragraph.runs[0].text = text
    for run in paragraph.runs[1:]:
        run.text = ''


@dataclass
class OptionChange:
    """보기 순서 수정안 하나."""
    number: int  # 문항 번호(1부터)
    order: list  # 새 순서의 index 목록
    mapping: dict  # 예전 보기 번호 → 새 번호 (str.translate용)
    answer_mapping: dict
    options: list  # 바꾼 뒤의 [(번호, 내용)]
    text: str


def option_changes(ms):
    changes = []
    for i, quiz in enumerate(ms.quizzes, 1):
        order, _ = plan_options(quiz)
        if order is None:
            continue
        mapping = {ord(quiz.options[old][0]): MARKS[new] for new, old in enumerate(order)}
        answer_mapping = mapping
        if is_number_answer(quiz):
            answer_mapping = {ord(str(MARKS.index(chr(a)) + 1)): str(MARKS.index(b) + 1) for a, b in mapping.items()}
        text = f'{i}번 문항({quiz.number}번 슬라이드): 보기 순서 조정'
        if quiz.answer:
            after = quiz.answer.translate(answer_mapping)
            text += f', 정답 {quiz.answer} → {after}' if after != quiz.answer else f', 정답 {after} 그대로'
        changes.append(OptionChange(i, order, mapping, answer_mapping,
                                    [(MARKS[new], quiz.options[old][1]) for new, old in enumerate(order)], text))
    return changes


def reorder_options(ms, numbers=None):
    """고른 문항(numbers가 None이면 전부)의 보기를 정렬하고 번호·정답·해설 속 번호를 함께 바꾼다."""
    applied = []
    for change in option_changes(ms):
        if numbers is not None and change.number not in numbers:
            continue
        quiz = ms.quizzes[change.number - 1]
        rows = [[c for c in row.cells if not c.is_spanned] for _, _, row in quiz.options]
        bodies = [copy.deepcopy(cells[1]._tc.txBody) for cells in rows]
        for position, old in enumerate(change.order):
            tc = rows[position][1]._tc
            tc.replace(tc.txBody, bodies[old])
            set_text(rows[position][0].text_frame, MARKS[position])
        for cell, table in ((quiz.answer_cell, change.answer_mapping), (quiz.explanation_cell, change.mapping)):
            if cell is not None:
                for p in cell.text_frame.paragraphs:
                    for run in p.runs:
                        run.text = run.text.translate(table)
        applied.append(change.text)
    return applied


# ---------- 5. 정리하기 ----------

def find_summary(ms, index):
    """'1. 학습내용' 제목이 있는 정리 슬라이드와, 제목을 뺀 정리 내용."""
    content = ms.contents[index][0]
    start = max((d.number for d in ms.dividers if d), default=ms.goal_slide.number)
    for s in ms.slides[start:]:
        if any(q.number == s.number for q in ms.quizzes):
            continue
        shapes = [x for x in iter_shapes(s.slide.shapes) if shape_text(x).strip()]
        lines = [line.strip() for x in shapes for line in shape_text(x).splitlines() if line.strip()]
        for line in lines:
            if similar(re.sub(r'^\d+\.\s*', '', line), content):
                return s, [x for x in lines if x != line]
    return None, []


def check_summary(ms):
    if not ms.contents:
        return [Finding(MISSING, '학습내용을 찾지 못해 정리하기와 비교할 수 없습니다.')]
    out = []
    bodies = [section_text(ms, i) for i in range(len(ms.contents))]
    for i in range(len(ms.contents)):
        slide, lines = find_summary(ms, i)
        name = f'학습내용 {i + 1}'
        if slide is None:
            out.append(Finding(MISSING, f'{name}과 같은 제목의 정리하기 슬라이드를 찾지 못했습니다.'))
            continue
        if not lines:
            out.append(Finding(WARN, f'{name} 정리({slide.number}번 슬라이드): 제목만 있고 내용이 비어 있습니다.'))
            continue
        if not bodies[i]:
            out.append(Finding(MISSING, f'{name}의 본문 구간을 찾지 못해 정리 내용과 비교하지 못했습니다.'))
            continue
        problems = []
        for line in lines:
            if not keywords(line):
                continue
            own, missing = coverage(line, bodies[i])
            others = [(coverage(line, b)[0], j) for j, b in enumerate(bodies) if j != i and b]
            best, j = max(others, default=(0, 0))
            if best >= 0.8 and best - own >= 0.4:
                problems.append(f"'{line}'은(는) 학습내용 {j + 1}에 더 가깝습니다.")
            elif own < 0.4:
                problems.append(f"'{line}'의 핵심어가 본문에 적게 나옵니다. ({', '.join(missing)})")
        if problems:
            out += [Finding(WARN, f'{name} 정리({slide.number}번 슬라이드): {p}') for p in problems]
        else:
            out.append(Finding(OK, f'{name} 정리({slide.number}번 슬라이드): 제목과 내용이 본문과 맞습니다.'))
    return out


# ---------- 참고: 동기부여·개념 설명·사례 ----------

def check_reference(ms):
    out = []
    first = min((d.number for d in ms.dividers if d), default=4)
    hook = re.compile(r'\?|적이? 있(으|었|나|습)|막막|고민|궁금|어려우|힘드')
    spoken = [s for s in ms.slides if s.script]
    intro = [s for s in spoken if s.number < first] or spoken[:1]
    hits = [s.number for s in intro if hook.search(s.script)]
    out.append(Finding(INFO, f'동기부여: {", ".join(map(str, hits))}번 슬라이드 도입 대본에 질문이나 공감 표현이 있습니다.'
                       if hits else '동기부여: 도입 대본에서 질문이나 공감 표현을 찾지 못했습니다.'))
    dividers = {d.number for d in ms.dividers if d}
    short = [s.number for s in ms.slides
             if s.number > first and s.number not in dividers and 0 < count_chars(s.script) < 100]
    out.append(Finding(INFO, f'개념 설명: 대본이 100자보다 짧은 슬라이드는 {", ".join(map(str, short))}번입니다.'
                       if short else '개념 설명: 대본이 유독 짧은 본문 슬라이드는 없습니다.'))
    case = re.compile(r'예를 들|예컨대|사례|가명|학생 제출물|학생 기록')
    cases = [s.number for s in ms.slides if s.script and case.search(slide_text(s.slide) + s.script)]
    out.append(Finding(INFO, f'사례: {len(cases)}장에서 사례 표현을 찾았습니다. ({", ".join(map(str, cases))}번)'
                       if cases else '사례: 사례를 나타내는 표현을 찾지 못했습니다.'))
    return out


# ---------- 6·7. 폰트와 크기 ----------

AFTER_FONTS = [qn('a:sym'), qn('a:hlinkClick'), qn('a:hlinkMouseOver'), qn('a:rtl'), qn('a:extLst')]


def set_typeface(rpr, typeface):
    latin = rpr.find(qn('a:latin'))
    if latin is not None and re.search(r'wingdings|webdings|symbol', latin.get('typeface', ''), re.I):
        return  # 기호 글꼴을 바꾸면 다른 글자로 보인다.
    for tag in ('a:latin', 'a:ea', 'a:cs'):
        for old in rpr.findall(qn(tag)):
            rpr.remove(old)
    at = next((i for i, child in enumerate(rpr) if child.tag in AFTER_FONTS), len(rpr))
    for offset, tag in enumerate(('a:latin', 'a:ea', 'a:cs')):
        element = rpr.makeelement(qn(tag), {'typeface': typeface})
        rpr.insert(at + offset, element)
    # 굵기는 글꼴 자체로 표현한다. b=1을 남기면 PowerPoint가 한 번 더 굵게 만든다.
    rpr.set('b', '0')


def text_frames(shape):
    if is_table(shape):
        return [c.text_frame for r in shape.table.rows for c in r.cells]
    return [shape.text_frame] if shape.has_text_frame else []


def convert_format(ms, keep_bold=False):
    """큰 제목은 Bold, 나머지는 Regular로 바꾸고 학습목표·내용과 본문 제목 크기를 맞춘다."""
    dividers = {d.number for d in ms.dividers if d}
    skipped = 0
    for s in ms.slides:
        shapes = list(iter_shapes(s.slide.shapes))
        largest = max((max_font_size(x) for x in shapes if x.has_text_frame), default=0)
        for shape in shapes:
            if getattr(shape, 'has_chart', False) and shape.has_chart:
                skipped += 1
            is_title = s.title_shape is not None and shape.shape_id == s.title_shape.shape_id
            for frame in text_frames(shape):
                for paragraph in frame.paragraphs:
                    for run in paragraph.runs:
                        size = run.font.size.pt if run.font.size else 0
                        big = is_title or (s.number == 1 or s.number in dividers) and largest and size == largest
                        bold = big or keep_bold and run.font.bold
                        set_typeface(run._r.get_or_add_rPr(), TITLE_FONT if bold else BODY_FONT)
                        if is_title:
                            run.font.size = Pt(BODY_TITLE_SIZE)
                    for tag in ('a:fld', 'a:br'):
                        for element in paragraph._p.findall(qn(tag)):
                            rpr = element.find(qn('a:rPr'))
                            if rpr is not None:
                                set_typeface(rpr, TITLE_FONT if is_title else BODY_FONT)
    for _, paragraph in ms.goals + ms.contents:
        for run in paragraph.runs:
            run.font.size = Pt(GOAL_SIZE)
    return skipped


def check_fonts(ms):
    """원고의 현재 폰트가 페이퍼로지인지 본다. 크기는 변환할 때 자동으로 맞춘다."""
    fonts = Counter()
    for s in ms.slides:
        for shape in iter_shapes(s.slide.shapes):
            for frame in text_frames(shape):
                for p in frame.paragraphs:
                    for run in p.runs:
                        ea = run._r.find(f"{qn('a:rPr')}/{qn('a:ea')}")
                        name = ea.get('typeface') if ea is not None else run.font.name
                        fonts[name or '테마 기본 글꼴'] += len(run.text.strip())
    fonts = Counter({k: v for k, v in fonts.items() if v})
    others = [name for name, _ in fonts.most_common() if not re.match(r'paperlogy|페이퍼로지', name, re.I)]
    return [Finding(WARN, f"페이퍼로지가 아닌 글꼴이 있습니다: {', '.join(others)}. 변환한 원고에서 바뀝니다.")
            if others else Finding(OK, '모두 페이퍼로지입니다.')]


# ---------- 앱에서 쓰는 함수 ----------

def review(ms, scripts, script_findings):
    return [
        ('1. 원고 분량', check_length(ms, scripts)),
        ('2. 학습목표·학습내용', check_goals(ms)),
        ('3. 오탈자', check_typos(script_findings, body_typos(ms))),
        (QUIZ_TITLE, check_quizzes(ms)),
        ('5. 정리하기', check_summary(ms)),
        ('6. 폰트', check_fonts(ms)),
    ]


def convert(data, reorder=None, keep_bold=False):
    """원고 PPT를 받아 (변환한 PPT, 바뀐 보기 설명, 바꾸지 못한 차트 수)를 돌려준다. 원본은 그대로다.

    reorder: 보기 순서를 바꿀 문항 번호들. None이면 수정안을 모두 반영한다.
    """
    ms = load(data)
    changes = reorder_options(ms, reorder)
    skipped = convert_format(ms, keep_bold)
    embed_fonts.embed(ms.prs, [TITLE_FONT, BODY_FONT])
    out = io.BytesIO()
    ms.prs.save(out)
    return out.getvalue(), changes, skipped
