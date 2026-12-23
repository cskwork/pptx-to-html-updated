from xml.etree import ElementTree as ET

import pytest

from text_styles import autofit_scale, level_layers, merge_layers, readable_bullet
from xml_helpers import NS, xml

MASTER = '<a:lvl1pPr algn="ctr"><a:buChar char="•"/><a:defRPr sz="4400" b="1"/></a:lvl1pPr>'


def test_closer_layer_wins_and_the_rest_is_inherited():
    master, slide = xml(MASTER), xml('<a:pPr algn="l"><a:defRPr sz="2000"/></a:pPr>')
    merged = merge_layers('pPr', [master, None, slide])
    run = merged.find('a:defRPr', NS)
    assert (merged.get('algn'), run.get('sz'), run.get('b')) == ('l', '2000', '1')


def test_bullet_kinds_replace_each_other():
    merged = merge_layers('pPr', [xml(MASTER), xml('<a:pPr><a:buNone/></a:pPr>')])
    assert merged.find('a:buChar', NS) is None
    assert merged.find('a:buNone', NS) is not None


def test_merging_does_not_change_the_deck_xml():
    master = xml(MASTER)
    before = ET.tostring(master)
    merge_layers('pPr', [master, xml('<a:pPr><a:defRPr sz="900"/></a:pPr>')])
    assert ET.tostring(master) == before


def test_level_uses_its_own_style_on_top_of_the_default():
    style = xml('<a:lstStyle><a:defPPr algn="l"/><a:lvl1pPr/><a:lvl2pPr marL="10"/></a:lstStyle>')
    assert [layer.get('marL') for layer in level_layers([None, style], 1)] == [None, '10']


@pytest.mark.parametrize('fit, expected', [
    ('', (1.0, 1.0)),
    ('<a:normAutofit fontScale="90000" lnSpcReduction="20000"/>', (0.9, 0.8)),
    ('<a:normAutofit fontScale="62.5%"/>', (0.625, 1.0)),
])
def test_autofit(fit, expected):
    assert autofit_scale(xml(f'<a:bodyPr>{fit}</a:bodyPr>')) == pytest.approx(expected)


def test_symbol_font_bullets_become_readable_characters():
    assert readable_bullet('§', 'Wingdings') == ('▪', None)
    assert readable_bullet('\uf0a7', 'Wingdings') == ('▪', None)
    assert readable_bullet('–', 'Arial') == ('–', 'Arial')
