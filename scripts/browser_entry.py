"""
브라우저(Pyodide) 진입점: 웹 페이지의 작업자가 호출한다. 명령줄과 같은 변환기를 쓰고,
결과를 미리 보기용 HTML 하나와 내려받기용 ZIP으로 돌려준다.
"""

import json
import shutil
import zipfile
from pathlib import Path
from typing import Callable, Dict, Optional

from bundle import build_index, build_single_file
from convert_pptx_to_html_v2 import EnhancedPPTXToHTMLV2, InputError, check_presentation
from messages import translate

LANGUAGES = ('en', 'ko')


def _in_every_language(message: str, **values) -> Dict[str, str]:
    return {language: translate(message, language, **values) for language in LANGUAGES}


def convert_for_browser(deck_path: str, work_dir: str, skip_hidden: bool = False,
                        on_progress: Optional[Callable[[int, int], None]] = None) -> str:
    """
    덱을 변환해 work_dir에 single.html과 bundle.zip을 쓰고, 화면에 보여 줄 요약을 JSON으로 돌려준다.
    문구는 {"en": ..., "ko": ...}로 담는다. 실패하면 {"error": 사용자에게 보여 줄 이유}.
    """
    deck, work = Path(deck_path), Path(work_dir)
    output = work / 'output'
    shutil.rmtree(str(output), ignore_errors=True)
    try:
        check_presentation(deck)
    except InputError as exc:
        return json.dumps({'error': _in_every_language(str(exc))})

    converter = EnhancedPPTXToHTMLV2(deck, output, skip_hidden=skip_hidden, on_progress=on_progress)
    html_path = converter.convert()
    if html_path is None:
        _, _, message, values = converter.logger.stats['notes'][-1]  # 변환을 멈춘 이유는 마지막에 적힌다
        return json.dumps({'error': _in_every_language(message, **values)})

    (work / 'single.html').write_text(build_single_file(html_path), encoding='utf-8')
    with zipfile.ZipFile(work / 'bundle.zip', 'w', zipfile.ZIP_DEFLATED) as bundle:
        for path in sorted(output.rglob('*')):
            if path.is_file():
                bundle.write(path, Path(deck.stem) / path.relative_to(output))
        # 웹에 올리면 주소만으로 덱이 열리게 한다
        if deck.stem != 'index':
            bundle.writestr(f'{deck.stem}/index.html', build_index(html_path.name))

    summary = converter.logger.get_summary()
    return json.dumps({
        'slides': summary['slides_processed'],
        'charts': summary['charts'],
        'tables': summary['tables'],
        'media': len(list((output / 'assets').glob('*'))),
        'notes': {language: converter.logger.notes(language) for language in LANGUAGES}
    })
