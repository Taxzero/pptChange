"""윤곽선 색 변환 회귀 테스트. 실행: python test_pptChange.py"""
import pathlib, subprocess, sys, tempfile

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

OLD, NEW, OTHER = '46736E', '203864', 'AB1234'
CASES = [('두께 없음', None, OLD, NEW), ('두께 1pt', Pt(1), OLD, NEW), ('두께 0', 0, OLD, NEW), ('대응표에 없는 색', None, OTHER, OTHER)]

with tempfile.TemporaryDirectory() as d:
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    for i, (name, width, color, _) in enumerate(CASES):
        shape = slide.shapes.add_shape(1, Inches(2 * i), 0, Inches(1), Inches(1))
        shape.name = name
        shape.line.color.rgb = RGBColor.from_string(color)
        if width is not None:
            shape.line.width = width
    prs.save(pathlib.Path(d, '1.pptx'))
    subprocess.run([sys.executable, pathlib.Path(__file__).with_name('pptChange.py').resolve()], cwd=d, check=True, capture_output=True)
    shapes = Presentation(pathlib.Path(d, '2.pptx')).slides[0].shapes
    got = {s.name: str(s.line.color.rgb) for s in shapes}

bad = {n: got[n] for n, _, _, want in CASES if got[n] != want}
print('실패:' if bad else '통과:', bad or got)
sys.exit(bool(bad))
