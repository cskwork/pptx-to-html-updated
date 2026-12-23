"""docs/의 생성물이 scripts/와 같은 버전인지, 페이지의 연결이 끊기지 않았는지 검사한다"""

import re
import zipfile
from pathlib import Path

import build_site

DOCS = Path(__file__).resolve().parent.parent / 'docs'
REBUILD = 'run: python tools/build_site.py'


def test_web_converter_uses_the_current_scripts():
    with zipfile.ZipFile(build_site.CONVERTER_ZIP) as package:
        packed = {name: package.read(name) for name in package.namelist()}
    current = {path.relative_to(build_site.SCRIPTS).as_posix(): path.read_bytes() for path in build_site.converter_files()}
    assert packed == current, REBUILD


def test_sample_page_matches_the_current_converter(tmp_path):
    build_site.convert_sample(tmp_path)
    for path in tmp_path.iterdir():
        assert path.read_bytes() == (build_site.DEMO / path.name).read_bytes(), f'{path.name}: {REBUILD}'


def test_local_links_and_anchors_exist():
    page = (DOCS / 'index.html').read_text(encoding='utf-8')
    ids = set(re.findall(r'\bid="([^"]+)"', page))
    for reference in re.findall(r'(?:href|src)="([^":]+)"', page):
        path, _, anchor = reference.partition('#')
        if path:
            assert (DOCS / path.split('?')[0]).is_file(), reference
        else:
            assert anchor in ids, reference


def test_slides_named_on_the_page_exist():
    page = (DOCS / 'index.html').read_text(encoding='utf-8')
    count = (DOCS / 'demo' / 'sample-deck.html').read_text(encoding='utf-8').count('<section class="slide')
    assert all(1 <= int(number) <= count for number in re.findall(r'data-show-slide="(\d+)"', page))
