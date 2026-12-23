from xml.etree import ElementTree as ET

NS = {
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
    'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart'
}
_DECLARATIONS = ' '.join(f'xmlns:{prefix}="{uri}"' for prefix, uri in NS.items())


def xml(markup: str) -> ET.Element:
    """a:, p:, c: 접두사를 그대로 쓴 조각 하나를 엘리먼트로 만든다"""
    return ET.fromstring(f'<root {_DECLARATIONS}>{markup}</root>')[0]
