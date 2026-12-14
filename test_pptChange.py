"""윤곽선 색 변환 회귀 테스트. 실행: python test_pptChange.py"""
import pathlib, subprocess, sys, tempfile

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.util import Inches, Pt

OLD, NEW, OTHER = '46736E', '203864', 'AB1234'
CASES = [('두께 없음', None, OLD, NEW), ('두께 1pt', Pt(1), OLD, NEW), ('두께 0', 0, OLD, NEW), ('대응표에 없는 색', None, OTHER, OTHER)]

GRAD = '<a:gradFill %s><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst></a:gradFill>' % nsdecls('a')


def line_xml(shape):
    ln = shape._element.spPr.find('{*}ln')
    return None if ln is None else ln.xml


with tempfile.TemporaryDirectory() as d:
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    for i, (name, width, color, _) in enumerate(CASES):
        shape = slide.shapes.add_shape(1, Inches(2 * i), 0, Inches(1), Inches(1))
        shape.name = name
        shape.line.color.rgb = RGBColor.from_string(color)
        if width is not None:
            shape.line.width = width
    # 테마 색과 그라데이션 선, 색 없는 글자는 그대로 둬야 한다
    keep = {n: slide.shapes.add_shape(1, 0, Inches(2), Inches(1), Inches(1)) for n in ('테마 색', '테마 색+밝기', '그라데이션', '선 지정 없음')}
    for name, shape in keep.items():
        shape.name = name
        shape.text_frame.text = '색 없는 글자'
    for name in ('테마 색', '테마 색+밝기'):
        keep[name].line.color.theme_color = MSO_THEME_COLOR.ACCENT_2
    keep['테마 색+밝기'].line.color.brightness = 0.4
    keep['그라데이션'].line._get_or_add_ln().append(parse_xml(GRAD))
    chart = CategoryChartData()  # 차트가 있어도 멈추지 않아야 한다
    chart.categories = ['a']
    chart.add_series('s', (1,))
    slide.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, 0, 0, Inches(1), Inches(1), chart)
    before = {n: line_xml(s) for n, s in keep.items()}
    prs.save(pathlib.Path(d, '1.pptx'))
    subprocess.run([sys.executable, pathlib.Path(__file__).with_name('pptChange.py').resolve()], cwd=d, check=True, capture_output=True)
    shapes = Presentation(pathlib.Path(d, '2.pptx')).slides[0].shapes
    after = {s.name: s for s in shapes}
    changed = [n for n in before if n != '선 지정 없음' and line_xml(after[n]) != before[n]]
    if '<a:noFill/>' not in (line_xml(after['선 지정 없음']) or ''):  # 색을 고르지 않은 선은 일부러 지운다
        changed.append('선 지정 없음')
    changed += [n + ' 글자' for n in before if after[n]._element.findall('.//{*}rPr/{*}solidFill')]
    got = {n: str(after[n].line.color.rgb) for n, *_ in CASES}

bad = {n: got[n] for n, _, _, want in CASES if got[n] != want}
bad.update({n: '기대와 다름' for n in changed})
print('실패:' if bad else '통과:', bad or got)
sys.exit(bool(bad))
