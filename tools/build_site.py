#!/usr/bin/env python3
"""
docs/ 안의 생성물을 다시 만든다: 웹 변환기가 내려받는 converter.zip과 견본 덱의 변환 결과.
scripts/를 고친 뒤 실행한다. tests/test_site.py가 최신 상태인지 검사한다.

사용법: python tools/build_site.py
"""

import io
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = ROOT / 'scripts'
DEMO = ROOT / 'docs' / 'demo'
CONVERTER_ZIP = ROOT / 'docs' / 'converter.zip'
SAMPLE = DEMO / 'sample-deck.pptx'
sys.path.insert(0, str(SCRIPTS))

from convert_pptx_to_html_v2 import EnhancedPPTXToHTMLV2  # noqa: E402

FIXED_DATE = (2026, 1, 1, 0, 0, 0)


def converter_files():
    return sorted([*SCRIPTS.glob('*.py'), *(SCRIPTS / 'viewer').glob('*.*')])


def pack_converter() -> bytes:
    """같은 소스면 언제나 같은 내용이 나오도록 날짜를 고정한다"""
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, 'w') as package:
        for path in converter_files():
            entry = zipfile.ZipInfo(path.relative_to(SCRIPTS).as_posix(), FIXED_DATE)
            entry.compress_type = zipfile.ZIP_DEFLATED
            package.writestr(entry, path.read_bytes())
    return buffer.getvalue()


def convert_sample(target: Path):
    """견본 덱을 변환한다. 보고서와 로그는 사이트에 올리지 않는다."""
    with tempfile.TemporaryDirectory() as work:
        html_path = EnhancedPPTXToHTMLV2(SAMPLE, work).convert()
        if html_path is None:
            raise SystemExit('The sample deck did not convert')
        for path in Path(work).iterdir():
            if path.suffix in ('.html', '.css', '.js'):
                shutil.copyfile(str(path), str(target / path.name))


if __name__ == '__main__':
    CONVERTER_ZIP.write_bytes(pack_converter())
    convert_sample(DEMO)
    print(f'Updated {CONVERTER_ZIP.relative_to(ROOT)} and {DEMO.relative_to(ROOT)}/')
