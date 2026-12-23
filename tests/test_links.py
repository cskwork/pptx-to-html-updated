import pytest

from links import anchor_attributes, file_url, safe_external_url, slide_jump


@pytest.mark.parametrize('url', ['https://example.com/a?b=1', 'mailto:team@example.com', '#part'])
def test_ordinary_links_are_kept(url):
    assert safe_external_url(url) == url


@pytest.mark.parametrize('url', [
    'javascript:alert(1)', 'JaVaScRiPt:alert(1)', ' java\nscript:alert(1)', 'data:text/html,x', 'file:///etc/passwd',
    'report.docx', '\\\\server\\share\\plan.xlsx', '', None
])
def test_links_that_run_code_or_open_local_files_are_dropped(url):
    assert safe_external_url(url) is None


@pytest.mark.parametrize('jump, expected', [
    ('nextslide', 4), ('previousslide', 2), ('firstslide', 1), ('lastslide', 9), ('endshow', None)
])
def test_slide_jumps(jump, expected):
    assert slide_jump(f'ppaction://hlinkshowjump?jump={jump}', current=3, total=9) == expected


def test_jumps_stop_at_the_ends():
    assert slide_jump('ppaction://hlinkshowjump?jump=nextslide', current=9, total=9) == 9
    assert slide_jump('ppaction://hlinkshowjump?jump=previousslide', current=1, total=9) == 1


def test_external_address_cannot_break_out_of_the_attribute():
    assert '"><script>' not in anchor_attributes({'url': 'https://example.com/"><script>'})


def test_file_names_become_relative_urls():
    assert file_url('분기 #2 50%.css') == '%EB%B6%84%EA%B8%B0%20%232%2050%25.css'
