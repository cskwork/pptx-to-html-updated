"""OPC(ZIP) 패키지 안의 경로 규칙. 입출력 없이 문자열만 다룬다."""

import posixpath


def rels_path_for(part_path: str) -> str:
    """파트 경로 → 그 파트의 관계 파일 경로"""
    folder, name = posixpath.split(part_path)
    return posixpath.join(folder, '_rels', f'{name}.rels')


def resolve_target(rels_path: str, target: str) -> str:
    """관계 Target을 ZIP 안의 경로로 해석한다.

    Target은 관계를 소유한 파트 기준 상대 경로이거나 '/'로 시작하는 절대 경로다.
    """
    if target.startswith('/'):
        return posixpath.normpath(target).lstrip('/')
    owner_folder = posixpath.dirname(posixpath.dirname(rels_path))
    resolved = posixpath.normpath(posixpath.join(owner_folder, target))
    # 패키지 바깥을 가리키는 '../'는 루트에서 멈춘다
    while resolved.startswith('../'):
        resolved = resolved[3:]
    return resolved
