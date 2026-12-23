import pytest

from animation_handler import AnimationHandler, animation_css, shadow_css
from logger import ConversionLogger
from xml_helpers import NS, xml


def effect(shape_id, trigger='clickEffect', preset=10, kind='entr', duration=500, subtype=0):
    return (f'<p:cTn presetID="{preset}" presetClass="{kind}" presetSubtype="{subtype}" nodeType="{trigger}">'
            f'<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cTn dur="{duration}"/>'
            f'<p:spTgt spid="{shape_id}"/></p:childTnLst></p:cTn>')


def animations(*effects):
    handler = AnimationHandler(NS, ConversionLogger(), lambda element: '#00000080')
    timing = f'<p:timing><p:cTn dur="indefinite">{"".join(effects)}</p:cTn></p:timing>'
    return handler.extract_slide_animations(xml(f'<p:sld>{timing}</p:sld>'))


def test_clicks_play_one_after_another():
    found = animations(effect(1), effect(2), effect(3, 'withEffect'), effect(4, 'afterEffect'))
    assert [found[str(n)]['delay'] for n in (1, 2, 3, 4)] == [0, 750, 750, 1250]


def test_exit_effects_do_not_hide_the_shape():
    assert animations(effect(1, kind='exit')) == {}


def test_direction_and_effect_name_reach_the_stylesheet():
    css = animation_css(animations(effect(1, preset=22, subtype=8))['1'])
    assert '--anim-name: ppt-wipe' in css
    assert '--anim-clip: 0 100% 0 0' in css


def test_shadow_uses_real_pixel_sizes():
    handler = AnimationHandler(NS, ConversionLogger(), lambda element: '#00000080')
    shadow = handler.apply_shadow_effects(xml(
        '<p:spPr><a:effectLst><a:outerShdw blurRad="95250" dist="38100" dir="5400000"/></a:effectLst></p:spPr>'))
    assert (shadow['x'], shadow['y'], shadow['blur']) == pytest.approx((0, 4, 10))
    assert shadow_css(shadow, follows_outline=False).startswith('box-shadow: ')
    assert shadow_css(shadow, follows_outline=True).startswith('filter: drop-shadow(')
