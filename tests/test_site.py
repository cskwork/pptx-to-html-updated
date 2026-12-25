"""docs/의 생성물이 scripts/와 같은 버전인지, 페이지의 연결이 끊기지 않았는지 검사한다"""

import json
import re
import shutil
import subprocess
import zipfile
from pathlib import Path
from urllib.parse import unquote

import pytest

import build_site
from browser_entry import convert_for_browser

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


@pytest.mark.skipif(shutil.which('node') is None, reason='Node.js is not installed')
def test_every_text_of_the_page_has_a_korean_version():
    page = (DOCS / 'index.html').read_text(encoding='utf-8')
    source = (DOCS / 'strings.js').read_text(encoding='utf-8').split('/* ---------- 문구 바꾸기')[0].replace('export const', 'const')
    run = subprocess.run(['node', '-e', f'{source}\nconsole.log(JSON.stringify([Object.keys(KOREAN), Object.keys(MESSAGES.en), Object.keys(MESSAGES.ko)]))'],
                         capture_output=True, text=True, encoding='utf-8')
    assert run.returncode == 0, run.stderr
    korean, english_messages, korean_messages = json.loads(run.stdout)
    assert set(korean) == set(re.findall(r'data-t="([^"]+)"', page)) | {'page-title'}
    assert english_messages == korean_messages


def test_sharing_steps_give_a_link_others_can_open():
    """로그인하지 않고 올린 페이지는 비밀번호를 묻고 곧 사라지며, 새 프로젝트는 비공개일 수 있다"""
    page = (DOCS / 'index.html').read_text(encoding='utf-8')
    english = page[page.index('<details class="share">'):page.index('data-t="share-note"')]
    source = (DOCS / 'strings.js').read_text(encoding='utf-8')
    korean = source[source.index("'share-1'"):source.index("'share-note'")]
    for steps, private_window in ((english, 'private window'), (korean, '시크릿 창')):
        order = [steps.index(text) for text in ('app.netlify.com/signup', 'app.netlify.com/drop', 'Make public', private_window)]
        assert order == sorted(order)


def test_downloaded_folder_opens_at_its_own_address(tmp_path):
    deck = tmp_path / '영업 보고.pptx'
    shutil.copyfile(str(build_site.SAMPLE), str(deck))
    summary = json.loads(convert_for_browser(str(deck), str(tmp_path / 'work')))
    assert set(summary['notes']) == {'en', 'ko'}
    with zipfile.ZipFile(tmp_path / 'work' / 'bundle.zip') as bundle:
        index = bundle.read('영업 보고/index.html').decode('utf-8')
        target = re.search(r'url=([^"]+)"', index).group(1)
        assert f'영업 보고/{unquote(target)}' in bundle.namelist()
