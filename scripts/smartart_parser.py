#!/usr/bin/env python3
"""
SmartArt Text Extraction
생성일: 2025-01-21
설명: 미리 그려진 도형이 없는 SmartArt를 텍스트 목록으로 대체
"""

import html
from typing import Dict, List
from xml.etree import ElementTree as ET

DGM = '{http://schemas.openxmlformats.org/drawingml/2006/diagram}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'


def extract_nodes(data_xml: ET.Element) -> List[str]:
    """데이터 모델에서 사용자가 입력한 노드의 글만 순서대로 뽑는다"""
    nodes = []
    for point in data_xml.iter(f'{DGM}pt'):
        # pres/parTrans/sibTrans는 배치용 노드라 글이 없거나 중복된다
        if point.get('type', 'node') not in ('node', 'asst'):
            continue
        text = ''.join(t.text or '' for t in point.iter(f'{A}t')).strip()
        if text:
            nodes.append(text)
    return nodes


def render_nodes(nodes: List[str], position: Dict, z_index: int) -> str:
    """노드 글을 원래 자리에 목록으로 그린다"""
    items = ''.join(f'<li>{html.escape(node)}</li>' for node in nodes)
    return (
        f'<ul class="ppt-element ppt-outline" style="left: {position["x"]:.2f}px; top: {position["y"]:.2f}px; '
        f'width: {position["width"]:.2f}px; height: {position["height"]:.2f}px; z-index: {z_index}">{items}</ul>'
    )
