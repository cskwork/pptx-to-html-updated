"""
출력 묶음: 슬라이드 마크업을 페이지로 조립하고, 필요하면 파일 하나로 합친다.
뷰어의 화면과 동작은 viewer/ 폴더의 CSS와 JS가 전부 맡는다.
"""

import base64
import html
import json
import mimetypes
import re
import shutil
from pathlib import Path
from typing import Dict, List
from urllib.parse import unquote

from links import file_url

VIEWER_DIR = Path(__file__).resolve().parent / 'viewer'
CHART_SCRIPT = 'chart.umd.js'

_ICONS = {
    'prev': '<path d="m15 5-7 7 7 7"/>',
    'next': '<path d="m9 5 7 7-7 7"/>',
    'overview': '<rect x="4" y="4" width="6.5" height="6.5" rx="1"/><rect x="13.5" y="4" width="6.5" height="6.5" rx="1"/>'
                '<rect x="4" y="13.5" width="6.5" height="6.5" rx="1"/><rect x="13.5" y="13.5" width="6.5" height="6.5" rx="1"/>',
    'charts': '<path d="M4 20h16M7 16v-5M12 16V6M17 16v-8"/>',
    'fullscreen': '<path d="M9 4H4v5M15 4h5v5M9 20H4v-5M15 20h5v-5"/>',
}


def _button(name: str, label: str, shortcut: str, extra: str = '') -> str:
    return (f'<button id="{name}" type="button" aria-label="{label}" title="{label} ({shortcut})"{extra}>'
            f'<svg viewBox="0 0 24 24" aria-hidden="true">{_ICONS[name]}</svg></button>')


def build_page(title: str, language: str, slides: List[str], width: float, height: float,
               stylesheet: str, scripts: List[str]) -> str:
    """완성된 HTML 문서"""
    safe_title = html.escape(title)
    slide_markup = '\n'.join(slides)
    script_tags = '\n'.join(f'<script src="{file_url(name)}"></script>' for name in scripts)
    return f'''<!DOCTYPE html>
<html lang="{html.escape(language, quote=True)}">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{safe_title}</title>
<link rel="stylesheet" href="{file_url(stylesheet)}">
</head>
<body>
<main id="presentation" data-slide-count="{len(slides)}">
<div class="stage-wrapper">
<div class="slide-stage" data-width="{width:.2f}" data-height="{height:.2f}">
{slide_markup}
</div>
</div>
</main>
<nav class="controls" aria-label="Slides" lang="en">
<div class="progress-bar" aria-hidden="true"><span id="progress"></span></div>
<span class="deck-title">{safe_title}</span>
<div class="pager">
{_button('prev', 'Previous slide', 'Left arrow')}
<span id="counter" aria-live="polite">1 / {len(slides)}</span>
{_button('next', 'Next slide', 'Right arrow')}
</div>
<div class="tools">
{_button('charts', 'Chart data', 'D', ' hidden')}
{_button('overview', 'All slides', 'O', ' aria-pressed="false"')}
{_button('fullscreen', 'Full screen', 'F')}
</div>
</nav>
{script_tags}
</body>
</html>
'''


def build_index(page: str) -> str:
    """웹에 올린 폴더의 첫 주소에서 덱으로 보내는 쪽"""
    target = file_url(page)
    return (f'<!DOCTYPE html>\n<html>\n<head>\n<meta charset="UTF-8">\n<title>{html.escape(Path(page).stem)}</title>\n'
            f'<meta http-equiv="refresh" content="0; url={target}">\n</head>\n'
            f'<body><a href="{target}">{html.escape(Path(page).stem)}</a></body>\n</html>\n')


def build_stylesheet(width: float, height: float, font_stacks: Dict[str, str], font_faces: List[str]) -> str:
    """덱마다 다른 값(크기, 글꼴)과 공통 뷰어 스타일을 합친다"""
    fonts = ''.join(f'    --font-{slug}: {stack};\n' for slug, stack in sorted(font_stacks.items()))
    deck_rules = (
        f':root {{\n    --slide-width: {width:.2f}px;\n    --slide-height: {height:.2f}px;\n{fonts}}}\n\n'
        f'@page {{ size: {width:.2f}px {height:.2f}px; margin: 0; }}'
    )
    return '\n\n'.join(font_faces + [deck_rules, (VIEWER_DIR / 'viewer.css').read_text(encoding='utf-8')])


def viewer_script() -> str:
    """차트를 그리는 코드와 뷰어를 파일 하나로 잇는다"""
    return '\n'.join((VIEWER_DIR / name).read_text(encoding='utf-8') for name in ('chart_labels.js', 'viewer.js'))


def vendor_chart_script(output_dir: Path) -> str:
    """Chart.js를 결과 폴더에 함께 넣어 인터넷 없이도 차트가 그려지게 한다"""
    shutil.copyfile(str(VIEWER_DIR / CHART_SCRIPT), str(output_dir / CHART_SCRIPT))
    return CHART_SCRIPT


# === 파일 하나로 합치기 ===

def _data_uri(path: Path) -> str:
    mime = mimetypes.guess_type(path.name)[0] or 'application/octet-stream'
    return f'data:{mime};base64,{base64.b64encode(path.read_bytes()).decode("ascii")}'


def build_single_file(html_path: Path) -> str:
    """
    변환 결과를 HTML 하나로 합친다. 여러 슬라이드가 같은 그림을 쓰므로 파일마다 한 번만
    넣고, 태그의 주소는 viewer.js가 열릴 때 연결한다.
    """
    folder = html_path.parent
    page = html_path.read_text(encoding='utf-8')
    embedded: Dict[str, str] = {}
    backgrounds: Dict[str, str] = {}

    def embed_attribute(match):
        attribute, reference = match.groups()
        embedded.setdefault(reference, _data_uri(folder / unquote(reference)))
        return f' data-embed-{attribute}="{reference}"'

    def embed_background(match):
        reference = match.group(1)
        backgrounds.setdefault(reference, f'--embed-{len(backgrounds)}')
        return f'var({backgrounds[reference]})'

    def inline_style(match):
        css = (folder / unquote(html.unescape(match.group(1)))).read_text(encoding='utf-8')
        css = re.sub(r"url\('(fonts/[^']+)'\)", lambda m: f"url('{_data_uri(folder / m.group(1))}')", css)
        variables = ''.join(f"{name}: url('{_data_uri(folder / unquote(ref))}');" for ref, name in backgrounds.items())
        return f'<style>:root {{ {variables} }}\n{css}</style>'

    def inline_script(match):
        source = (folder / unquote(html.unescape(match.group(1)))).read_text(encoding='utf-8')
        return f'<script>{source}</script>'

    page = re.sub(r' (src|href|poster)="(assets/[^"]+)"', embed_attribute, page)
    page = re.sub(r"url\('(assets/[^']+)'\)", embed_background, page)
    page = re.sub(r'<link rel="stylesheet" href="([^"]+)">', inline_style, page)
    data = json.dumps(embedded).replace('<', '\\u003c')
    first_script = page.index('<script src=')
    page = f'{page[:first_script]}<script type="application/json" id="embedded-files">{data}</script>\n{page[first_script:]}'
    return re.sub(r'<script src="([^"]+)"></script>', inline_script, page)


def write_single_file(html_path: Path) -> Path:
    target = html_path.with_suffix('.single.html')
    target.write_text(build_single_file(html_path), encoding='utf-8')
    return target
