import pytest

from logger import ConversionLogger
from shape_geometry import ShapeGeometryConverter
from xml_helpers import NS, xml


def geometry(markup, converter=None):
    size = '<a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="1000000"/></a:xfrm>'
    return (converter or ShapeGeometryConverter(NS, ConversionLogger())).extract_custom_geometry(
        xml(f'<p:spPr>{size}{markup}</p:spPr>'))


def preset(name, adjustments=''):
    return geometry(f'<a:prstGeom prst="{name}"><a:avLst>{adjustments}</a:avLst></a:prstGeom>')


def test_adjustment_handles_move_the_arrow_head():
    assert '75.000 0.000' in str(preset('rightArrow'))
    assert '90.000 0.000' in str(preset('rightArrow', '<a:gd name="adj2" fmla="val 20000"/>'))


@pytest.mark.parametrize('name', [
    'leftArrow', 'upArrow', 'downArrow', 'chevron', 'homePlate', 'triangle', 'trapezoid', 'flowChartExtract',
    'flowChartDelay', 'wedgeRoundRectCallout', 'diamond', 'ellipse', 'roundRect', 'star5'
])
def test_common_presets_are_outlines(name):
    assert preset(name) is not None


def test_plain_rectangle_needs_no_svg_and_no_warning():
    converter = ShapeGeometryConverter(NS, ConversionLogger())
    assert geometry('<a:prstGeom prst="rect"/>', converter) is None
    assert converter.logger.stats['warnings'] == []


def test_unknown_preset_is_reported_once():
    converter = ShapeGeometryConverter(NS, ConversionLogger())
    for _ in range(2):
        assert geometry('<a:prstGeom prst="cloud"/>', converter) is None
    assert len(converter.logger.stats['warnings']) == 1


def test_freeform_arc_becomes_an_svg_arc():
    found = geometry('<a:custGeom><a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="100" y="50"/></a:moveTo>'
                     '<a:arcTo wR="50" hR="50" stAng="0" swAng="5400000"/><a:close/></a:path></a:pathLst></a:custGeom>')
    assert ' A' in f" {found}" or 'A ' in str(found)


@pytest.mark.parametrize('value', ['&quot;&gt;&lt;img src=x onerror=alert(1)&gt;', 'f2', 'nan', '1e999'])
def test_outline_accepts_only_numbers(value):
    converter = ShapeGeometryConverter(NS, ConversionLogger())
    found = geometry(f'<a:custGeom><a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="{value}" y="0"/></a:moveTo>'
                     '<a:lnTo><a:pt x="100" y="100"/></a:lnTo></a:path></a:pathLst></a:custGeom>', converter)
    assert found['path'] == ''
    assert len(converter.logger.stats['warnings']) == 1
