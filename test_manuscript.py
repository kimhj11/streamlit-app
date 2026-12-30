"""실행: python -m unittest"""
import io
import unittest

from pptx import Presentation
from pptx.util import Inches, Pt

import manuscript as m


def quiz_rows(answer='①', options=('가장 긴 보기 내용입니다', '짧다', '중간 보기', '조금 긴 보기'), marks='①②③④',
              explanation='①은 본문에서 다룬 내용이다.'):
    return [('기말평가 1 · 학습목표 1',), ('1. 알맞은 것은?',), *zip(marks, options),
            ('정답', answer), ('난이도', '상'), ('해설', explanation)]


def build(quizzes=(), notes='', summary='1) 검사 고르기', divider='진로검사 고르기', title='강의 제목'):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.33), Inches(7.5)

    def slide(*boxes, note=''):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        for top, text, size in boxes:
            box = s.shapes.add_textbox(Inches(1), Inches(top), Inches(8), Inches(0.5))
            run = box.text_frame.paragraphs[0].add_run()
            run.text, run.font.size, run.font.bold = text, Pt(size), True
        if note:
            s.notes_slide.notes_text_frame.text = note
        return s

    slide((2, title, 36), (4, '부제', 20))
    slide((2, '진로검사를 비교할 수 있다.', 17), (4, '진로검사 고르기', 17))
    slide((3, divider, 32), (5, '예상 강의 시간: 7분', 14), note='첫 번째 학습내용입니다.')
    slide((0.5, '본문 제목', 28), (3, '강조', 20), note=notes or '진로검사를 고르는 방법입니다.')
    for rows in quizzes:
        table = slide().shapes.add_table(len(rows), 2, 0, Inches(1.5), Inches(8), Inches(4)).table
        for r, row in enumerate(rows):
            for c, text in enumerate(row):
                table.cell(r, c).text = text
            if len(row) == 1:
                table.cell(r, 0).merge(table.cell(r, 1))
    slide((1.5, '1. 진로검사 고르기', 18), (2.5, summary, 17))
    out = io.BytesIO()
    prs.save(out)
    return out.getvalue()


def texts(findings, status):
    return ' / '.join(f.text for f in findings if f.status == status)


class NoteTest(unittest.TestCase):
    def test_header_and_excluded_lines_are_not_script(self):
        script, excluded, declared = m.read_note(
            '[촬영 대본]  16:50–17:30  (40초)\n\n본문입니다.\v다음 줄입니다.\n[화면 안내 · 낭독 제외] 영상 삽입')
        self.assertEqual(script, '본문입니다.\n다음 줄입니다.')
        self.assertEqual(declared, 40)
        self.assertEqual(len(excluded), 1)

    def test_plain_note_and_same_line_script(self):
        self.assertEqual(m.read_note('그냥 대본입니다.'), ('그냥 대본입니다.', [], None))
        self.assertEqual(m.read_note('[촬영 대본] 00:00~00:10 (10초) 안녕하세요.')[0], '안녕하세요.')


class ReviewTest(unittest.TestCase):
    def test_structure(self):
        ms = m.load(build([quiz_rows()]))
        self.assertEqual([g for g, _ in ms.goals], ['진로검사를 비교할 수 있다.'])
        self.assertEqual([c for c, _ in ms.contents], ['진로검사 고르기'])
        self.assertEqual([d.number for d in ms.dividers], [3])
        self.assertEqual(ms.slides[3].title, '본문 제목')
        self.assertEqual(len(ms.quizzes), 1)

    def test_lesson_number(self):
        for title, name, lesson in (('09 영재고 분석', '', 9), ('03 검사 결과', '5차시_원고', 3), ('12차시 강의', '', 12),
                                    ('4대 특목고', '원고_7차시_이름', 7), ('강의 제목', '9차시_2026', 9),
                                    ('2026 진로 교육', '', None), ('강의 제목', '과정명_O차시', None)):
            ms = m.load(build(title=title, notes='지난 8차시에서는 검사를 봤습니다.'))
            self.assertEqual(m.find_lesson(ms, name), lesson, title)

    def test_length_verdicts(self):
        ms = m.load(build())
        for chars, status in ((4000, m.WARN), (5500, m.OK), (7000, m.WARN)):
            self.assertEqual(m.check_length(ms, {4: '가' * chars})[0].status, status)

    def test_quiz_count_and_missing_parts(self):
        full, empty = quiz_rows(), quiz_rows(answer='', explanation='')
        self.assertIn('5개가 빠짐없이', texts(m.check_quizzes(m.load(build([full] * 5))), m.OK))
        out = texts(m.check_quizzes(m.load(build([full] * 3 + [empty]))), m.WARN)
        self.assertIn('4개가 있고, 3개가', out)
        self.assertIn('해설이 비어', out)
        self.assertIn('정답이 비어', out)

    def test_option_order_message(self):
        done = '객관식 보기가 순서대로'
        self.assertNotIn(done, texts(m.check_quizzes(m.load(build([quiz_rows()]))), m.OK))
        ordered = quiz_rows(options=('짧다', '중간 보기', '조금 긴 보기', '가장 긴 보기 내용입니다'))
        self.assertIn(done, texts(m.check_quizzes(m.load(build([ordered]))), m.OK))

    def test_divider_with_different_title(self):
        ms = m.load(build(divider='한눈에 구분하기'))
        self.assertEqual(ms.dividers[0].number, 3)
        self.assertIn('간지 제목이 학습내용과 다릅니다', texts(m.check_goals(ms), m.WARN))
        self.assertIn('구간 대본은', texts(m.check_length(ms, {4: '가나다.'}), m.WARN))

    def test_other_quiz_styles(self):
        number = quiz_rows(answer='4')
        number[-1] = ('해석', '설명입니다.')
        short = [('확인하는 문항(쉽게)',), ('5. 이름을 쓰시오.',), ('답: ______',),
                 ('정답', '출석 면담'), ('난이도', '하'), ('해석', '설명입니다.')]
        for q in m.load(build([number, short])).quizzes:
            self.assertEqual(m.quiz_problems(q), [])
        self.assertIn('정답이 비어 있음', m.quiz_problems(m.load(build([short[:3] + [('정답', '')] + short[4:]])).quizzes[0]))

    def test_summary_mismatch(self):
        ok = m.load(build(notes='검사 고르기를 알아봅니다.'))
        self.assertEqual(m.check_summary(ok)[0].status, m.OK)
        bad = m.load(build(notes='검사 고르기를 알아봅니다.', summary='우주전파 예보관'))
        self.assertEqual(m.check_summary(bad)[0].status, m.WARN)

    def test_empty_presentation_reports_missing(self):
        out = io.BytesIO()
        Presentation().save(out)
        ms = m.load(out.getvalue())
        statuses = [f[0].status for _, f in m.review(ms, {}, [])]
        self.assertEqual(statuses.count(m.MISSING), 4)
        m.check_reference(ms)
        m.convert(out.getvalue())


class TypoTest(unittest.TestCase):
    def fix(self, text):
        for t in reversed(m.find_typos(1, text)):
            text = text[:t.start] + t.after + text[t.end:]
        return text

    def test_fixes(self):
        for wrong, right in (('잘 됬습니다.', '잘 됐습니다.'), ('몇일 뒤에 할께요.', '며칠 뒤에 할게요.'),
                             ('학생를 봅니다.', '학생을 봅니다.'), ('교사을 봅니다.', '교사를 봅니다.'),
                             ('하지 안았습니다.', '하지 않았습니다.'), ('매우 매우 좋습니다', '매우 좋습니다.'),
                             ('두  칸입니다 .', '두 칸입니다.')):
            self.assertEqual(self.fix(wrong), right)

    def test_correct_text_is_untouched(self):
        for text in ('가을을 좋아합니다.', '함께요. 선생님께요.', '하지 않았습니다.', '마을 사람을 만났습니다.',
                     '연구지를 만들려고 합니다.', '3.5점입니다.', '몇 일자리가 있습니다.', '결과를 봅니다.'):
            self.assertEqual(m.find_typos(1, text), [], text)


class ConvertTest(unittest.TestCase):
    def options(self, data):
        q = m.load(data).quizzes[0]
        return [(a, b) for a, b, _ in q.options], q.answer, q.explanation

    def test_length_order_moves_answer_and_explanation(self):
        out, changes, _ = m.convert(build([quiz_rows()]))
        options, answer, explanation = self.options(out)
        self.assertEqual(options, [('①', '짧다'), ('②', '중간 보기'), ('③', '조금 긴 보기'), ('④', '가장 긴 보기 내용입니다')])
        self.assertEqual((answer, explanation[0], len(changes)), ('④', '④', 1))
        self.assertEqual(m.convert(out)[1], [])  # 다시 변환해도 그대로

    def test_number_answer_follows_option(self):
        out, changes, _ = m.convert(build([quiz_rows(answer='1')]))
        options, answer, _ = self.options(out)
        self.assertEqual((answer, options[3][1]), ('4', '가장 긴 보기 내용입니다'))
        self.assertEqual(self.options(m.convert(build([quiz_rows(answer='2번')]))[0])[1], '1번')

    def test_only_chosen_quizzes_are_reordered(self):
        data = build([quiz_rows(), quiz_rows()])
        self.assertEqual([c.number for c in m.option_changes(m.load(data))], [1, 2])
        self.assertEqual(m.convert(data, ())[1], [])
        out, changes, _ = m.convert(data, (2,))
        self.assertEqual(len(changes), 1)
        self.assertEqual([q.answer for q in m.load(out).quizzes], ['①', '④'])
        self.assertEqual(self.options(out), self.options(data))

    def test_number_order_with_fixed_last_option(self):
        rows = quiz_rows('③', options=('가장 긴 보기 내용입니다', '짧다', '중간 보기', '정답 없음'), marks='①③②④')
        options, answer, _ = self.options(m.convert(build([rows]))[0])
        self.assertEqual(options[2], ('③', '짧다'))
        self.assertEqual(answer, '③')

    def test_fixed_last_option(self):
        ordinary = quiz_rows(options=('전국 단위라 거주지와 관계없이 지원한다', '짧다', '중간 보기', '조금 긴 보기'))
        self.assertEqual(len(m.convert(build([ordinary]))[1]), 1)
        last = quiz_rows(options=('가장 긴 보기 내용입니다', '짧다', '중간 보기', '정답 없음'))
        self.assertEqual(m.convert(build([last]))[1], [])

    def test_ambiguous_options_are_left_alone(self):
        for rows in (quiz_rows(marks='①①③④'), quiz_rows(explanation='1번이 맞다.')):
            data = build([rows])
            self.assertEqual(m.convert(data)[1], [])
            self.assertEqual(self.options(m.convert(data)[0]), self.options(data))

    def test_fonts_are_embedded_once(self):
        out = m.convert(m.convert(build())[0])[0]  # 두 번 변환해도 한 벌만 들어간다
        prs = Presentation(io.BytesIO(out))
        names = [f.get('typeface') for f in prs.part._element.iter('{%s}font' % prs.part._element.nsmap['p'])]
        self.assertEqual(names, [m.TITLE_FONT, m.BODY_FONT])
        fonts = [p for p in prs.part.package.iter_parts() if p.partname.endswith('.fntdata')]
        self.assertEqual(len(fonts), 2)
        for part in fonts:  # 머리글에 적힌 크기와 실제 크기가 같은 온전한 데이터인지
            self.assertEqual(int.from_bytes(part.blob[:4], 'little'), len(part.blob))

    def test_fonts_and_sizes(self):
        for keep, emphasis in ((False, m.BODY_FONT), (True, m.TITLE_FONT)):
            prs = Presentation(io.BytesIO(m.convert(build([quiz_rows()]), keep_bold=keep)[0]))
            runs = {r.text: r for s in prs.slides for x in s.shapes if x.has_text_frame
                    for p in x.text_frame.paragraphs for r in p.runs}
            self.assertEqual(runs['강의 제목'].font.name, m.TITLE_FONT)
            self.assertEqual(runs['본문 제목'].font.name, m.TITLE_FONT)
            self.assertEqual(runs['본문 제목'].font.size.pt, 24)
            self.assertEqual(runs['진로검사를 비교할 수 있다.'].font.size.pt, 18)
            self.assertEqual(runs['강조'].font.name, emphasis)
            self.assertFalse(runs['강조'].font.bold)


if __name__ == '__main__':
    unittest.main()
