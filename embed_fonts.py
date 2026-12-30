"""PPT 파일 안에 글꼴을 넣는다. 글꼴이 설치되지 않은 PC의 PowerPoint에서도 쓸 수 있다.

assets/fonts의 .fntdata는 PowerPoint의 '파일에 글꼴 포함(모든 문자)'으로 만든 데이터를 그대로 꺼낸 것이다.
Paperlogy는 SIL Open Font License 1.1(https://scripts.sil.org/OFL)이라 파일에 포함해도 된다.
"""
from pathlib import Path

from pptx.opc.package import Part
from pptx.oxml.ns import qn

FONT_DIR = Path(__file__).parent / 'assets' / 'fonts'
# 글꼴 이름: (데이터 파일, PowerPoint가 넣는 칸). 굵기 700인 글꼴은 bold 칸에 들어간다.
FONTS = {
    'Paperlogy 7 Bold': ('Paperlogy-7Bold.fntdata', 'p:bold'),
    'Paperlogy 4 Regular': ('Paperlogy-4Regular.fntdata', 'p:regular'),
}
FONT_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/font'


def embed(prs, typefaces):
    """prs에 글꼴을 넣는다. 이미 같은 이름으로 들어 있으면 새것으로 바꾼다."""
    root = prs.part._element
    fonts = root.find(qn('p:embeddedFontLst'))
    if fonts is None:
        fonts = root.makeelement(qn('p:embeddedFontLst'), {})
        before = root.find(qn('p:smartTags'))
        (before if before is not None else root.find(qn('p:notesSz'))).addnext(fonts)
    package = prs.part.package
    for typeface in typefaces:
        for old in fonts.findall(qn('p:embeddedFont')):
            if old.find(qn('p:font')).get('typeface') == typeface:
                for data in old.findall('*[@%s]' % qn('r:id')):
                    prs.part.rels.pop(data.get(qn('r:id')))
                fonts.remove(old)
        filename, slot = FONTS[typeface]
        part = Part(package.next_partname('/ppt/fonts/font%d.fntdata'), 'application/x-fontdata', package,
                    (FONT_DIR / filename).read_bytes())
        entry = fonts.makeelement(qn('p:embeddedFont'), {})
        entry.append(entry.makeelement(qn('p:font'), {'typeface': typeface, 'pitchFamily': '2', 'charset': '-127'}))
        entry.append(entry.makeelement(qn(slot), {qn('r:id'): prs.part.relate_to(part, FONT_REL)}))
        fonts.append(entry)
    root.set('embedTrueTypeFonts', '1')
    root.attrib.pop('saveSubsetFonts', None)  # 다시 저장할 때 쓴 글자만 남기면 다른 PC에서 고칠 수 없다.
