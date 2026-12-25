"""표시 형식을 Python(표)과 JavaScript(그림)가 똑같이 쓰는지 확인한다"""

import json
import shutil
import subprocess

import pytest

import bundle
from number_format import UnsupportedFormat, parse_number_format, show_number

# (값, 형식, 그림에 보이는 글자, 소수를 줄이지 않은 글자)
CASES = [
    (0.0398, '0.00%', '3.98%', '3.98%'),
    (0.0398, '0%', '4%', '3.98%'),
    (0.0285, '0.0%', '2.9%', '2.85%'),
    (1250000, '₩#,##0', '₩1,250,000', '₩1,250,000'),
    (1250000, '[$₩-412]#,##0', '₩1,250,000', '₩1,250,000'),
    (-1250000, '"₩"#,##0', '-₩1,250,000', '-₩1,250,000'),
    (-5.5, '#,##0.0;[Red]\\(#,##0.0\\)', '(5.5)', '(5.5)'),
    (1234567, '#,##0,"천원"', '1,235천원', '1,234.567천원'),
    (0.5, '#.00', '.50', '0.50'),
    (0, '#,###', '', '0'),
    (0, '_-* #,##0_-;\\-* #,##0_-;_-* "-"_-;_-@_-', '-', '-'),
    (1234, 'General"명"', '1234명', '1234명'),
    (7, '000', '007', '007'),
    (1234.567, None, '1,234.567', '1,234.567'),
    (0.0042, 'General', '0.0042', '0.0042'),
    (1.005, '0.00', '1.01', '1.005'),
    (0.1 + 0.2, 'General', '0.3', '0.3'),
    (1234567890123, '#,##0', '1,234,567,890,123', '1,234,567,890,123'),
]


@pytest.mark.parametrize('value, code, shown, exact', CASES)
def test_number_is_written_as_the_deck_shows_it(value, code, shown, exact):
    sections = parse_number_format(code)
    assert (show_number(value, sections, exact=False), show_number(value, sections)) == (shown, exact)


@pytest.mark.parametrize('code', ['yyyy-mm-dd', '[h]:mm', '0.00E+00', '# ?/?', '[>=1000]0;0.0', '000-0000'])
def test_format_that_is_more_than_digits_and_text_is_refused(code):
    with pytest.raises(UnsupportedFormat):
        parse_number_format(code)


@pytest.mark.skipif(shutil.which('node') is None, reason='Node.js is not installed')
def test_the_viewer_writes_the_same_numbers():
    script = (bundle.VIEWER_DIR / 'chart_labels.js').read_text(encoding='utf-8')
    # 함수만 꺼내 쓴다. 숫자 묶음 기호가 컴퓨터의 언어에 따라 달라지지 않게 en-US로 고정한다
    script = script.replace('NumberFormat(undefined', "NumberFormat('en-US'").replace('return (canvas, config', 'globalThis.showNumber = showNumber; return (canvas, config')
    calls = json.dumps([(value, parse_number_format(code)) for value, code, _, _ in CASES])
    run = subprocess.run(['node', '-e', f'{script}\nconsole.log(JSON.stringify({calls}.map(([value, sections]) => [showNumber(value, sections), showNumber(value, sections, true)])))'],
                         capture_output=True, text=True, encoding='utf-8')
    assert run.returncode == 0, run.stderr
    assert json.loads(run.stdout) == [[shown, exact] for _, _, shown, exact in CASES]
