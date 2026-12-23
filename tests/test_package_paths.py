import pytest

from package_paths import rels_path_for, resolve_target


def test_rels_path_sits_next_to_the_part():
    assert rels_path_for('ppt/slides/slide3.xml') == 'ppt/slides/_rels/slide3.xml.rels'


@pytest.mark.parametrize('target, expected', [
    ('../media/image1.png', 'ppt/media/image1.png'),
    ('/ppt/media/image1.png', 'ppt/media/image1.png'),
    ('chart1.xml', 'ppt/slides/chart1.xml'),
    ('../../../../etc/passwd', 'etc/passwd'),
])
def test_targets_resolve_inside_the_package(target, expected):
    assert resolve_target('ppt/slides/_rels/slide1.xml.rels', target) == expected
