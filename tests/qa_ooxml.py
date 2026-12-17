#!/usr/bin/env python3
"""RELAY AX STUDIO — OOXML 실물 검증 (ZIP 무결성 + ISO/IEC 29500-4 XSD + OPC).

앱이 브라우저에서 만든 .xlsx / .docx / .pptx 를 그대로 꺼내서
  1) ZIP 무결성(crc) 2) 모든 XML 파트의 XSD 유효성 3) [Content_Types]·rels 정합성
  4) 텍스트상자/문단 필수 요소 5) 스타일 참조 유효성 을 검사한다.

사용: python3 tests/qa_ooxml.py [파일들...]   (없으면 tests/out/docs/* 자동)
종료코드 0 = 위반 0건
"""
import glob
import os
import posixpath
import re
import sys
import zipfile

from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
SCHEMA = os.path.join(HERE, 'ooxml-schema')
ISO = os.path.join(SCHEMA, 'ISO-IEC29500-4_2016')
OPC = os.path.join(SCHEMA, 'ECMA-376-2_2021')
OUT_DOCS = os.path.join(HERE, 'out', 'docs')

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
    's': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
    'ep': 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
    'cp': 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
    'ct': 'http://schemas.openxmlformats.org/package/2006/content-types',
    'pr': 'http://schemas.openxmlformats.org/package/2006/relationships',
    'xdr': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
}

_cache = {}


def schema(path):
    if path not in _cache:
        _cache[path] = etree.XMLSchema(etree.parse(path))
    return _cache[path]


def schema_for(root):
    ns = etree.QName(root).namespace or ''
    if ns == NS['w']:
        return os.path.join(ISO, 'wml.xsd')
    if ns == NS['p']:
        return os.path.join(ISO, 'pml.xsd')
    if ns == NS['a']:
        return os.path.join(ISO, 'dml-main.xsd')
    if ns == NS['c']:
        return os.path.join(ISO, 'dml-chart.xsd')
    if ns == NS['xdr']:
        return os.path.join(ISO, 'dml-spreadsheetDrawing.xsd')
    if ns == NS['s']:
        return os.path.join(ISO, 'sml.xsd')
    if ns == NS['ep']:
        return os.path.join(ISO, 'shared-documentPropertiesExtended.xsd')
    if ns == NS['cp']:
        return os.path.join(OPC, 'opc-coreProperties.xsd')
    if ns == NS['ct']:
        return os.path.join(OPC, 'opc-contentTypes.xsd')
    if ns == NS['pr']:
        return os.path.join(OPC, 'opc-relationships.xsd')
    return None


def resolve(part, target):
    if target.startswith('/'):
        return target.lstrip('/')
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target))


MC_NS = ('http://schemas.openxmlformats.org/markup-compatibility/2006',)
FOREIGN = ('http://schemas.microsoft.com/office/word/2010/wordml',
           'http://schemas.microsoft.com/office/word/2012/wordml',
           'http://schemas.microsoft.com/office/drawing/2014/chartex',
           'http://schemas.microsoft.com/office/drawing/2010/main')


def mc_prepare(root):
    """ISO/IEC 29500-3 (Markup Compatibility) 전처리.
    mc:Ignorable 로 선언된 확장 네임스페이스의 요소·속성을 걷어낸 뒤 스키마를 본다.
    (Word/PowerPoint 가 실제로 여는 방식과 같다)"""
    for el in list(root.iter()):
        for name in list(el.attrib):
            if name.startswith('{http://schemas.openxmlformats.org/markup-compatibility/2006}'):
                del el.attrib[name]
        ns = etree.QName(el).namespace
        if ns in FOREIGN:
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
    return root


def validate(path):
    issues = []
    name = os.path.basename(path)
    if not zipfile.is_zipfile(path):
        return [f'{name}: ZIP 파일이 아닙니다']
    with zipfile.ZipFile(path) as z:
        bad = z.testzip()
        if bad:
            issues.append(f'{name}: ZIP CRC 손상 — {bad}')
        parts = {n: z.read(n) for n in z.namelist() if not n.endswith('/')}

    # --- [Content_Types].xml
    ct = parts.get('[Content_Types].xml')
    if ct is None:
        issues.append(f'{name}: [Content_Types].xml 없음')
        return issues
    try:
        ct_root = etree.fromstring(ct)
    except Exception as e:
        return issues + [f'{name}: [Content_Types].xml 파싱 실패 {e}']
    if not schema(os.path.join(OPC, 'opc-contentTypes.xsd')).validate(ct_root):
        for err in list(schema(os.path.join(OPC, 'opc-contentTypes.xsd')).error_log)[:3]:
            issues.append(f'{name}: [Content_Types] {err.message[:150]}')
    defaults, overrides = set(), set()
    for el in ct_root:
        tag = etree.QName(el).localname
        if tag == 'Default':
            defaults.add((el.get('Extension') or '').lower())
        elif tag == 'Override':
            overrides.add((el.get('PartName') or '').lstrip('/'))
    for part in parts:
        if part == '[Content_Types].xml':
            continue
        ext = part.rsplit('.', 1)[-1].lower() if '.' in part else ''
        if part not in overrides and ext not in defaults:
            issues.append(f'{name}: 형식 미등록 파트 {part}')

    # --- XML 스키마
    for part in sorted(parts):
        if not part.endswith('.xml'):
            continue
        try:
            root = etree.fromstring(parts[part])
        except Exception as e:
            issues.append(f'{name}: {part} XML 파싱 실패 {e}')
            continue
        sch_path = schema_for(root)
        if not sch_path:
            continue
        root = mc_prepare(root)
        sch = schema(sch_path)
        if not sch.validate(root):
            for err in list(sch.error_log)[:3]:
                issues.append(f'{name}: {part} — {err.message[:170]}')

    # --- rels
    for part in sorted(parts):
        if not part.endswith('.rels'):
            continue
        try:
            root = etree.fromstring(parts[part])
        except Exception as e:
            issues.append(f'{name}: {part} 파싱 실패 {e}')
            continue
        if not schema(os.path.join(OPC, 'opc-relationships.xsd')).validate(root):
            issues.append(f'{name}: {part} rels 스키마 위반')
        d, f = posixpath.split(part)
        src = posixpath.join(posixpath.dirname(d), f[:-5]) if d.endswith('_rels') else ''
        ids = [r.get('Id') for r in root]
        for rid in set(ids):
            if ids.count(rid) > 1:
                issues.append(f'{name}: {part} rId 중복 {rid}')
        for rel in root:
            if rel.get('TargetMode') == 'External':
                continue
            target = resolve(src, rel.get('Target') or '')
            if target and target not in parts:
                issues.append(f'{name}: {part} → 없는 파트 {target}')

    # --- 슬라이드/텍스트상자 필수 문단
    for part, data in parts.items():
        if re.match(r'ppt/slides/slide\d+\.xml$', part):
            root = etree.fromstring(data)
            for sp in root.iter('{%s}sp' % NS['p']):
                bodies = sp.findall('{%s}txBody' % NS['p'])
                for body in bodies:
                    if body.findall('{%s}p' % NS['a']) == []:
                        issues.append(f'{name}: {part} 빈 텍스트상자(a:p 없음)')
        if part == 'word/document.xml':
            root = etree.fromstring(data)
            if root.findall('.//{%s}body' % NS['w']) == []:
                issues.append(f'{name}: word/document.xml 에 body 없음')

    # --- xlsx 수식 참조/스타일 인덱스
    if any(p.startswith('xl/worksheets/') for p in parts):
        styles = etree.fromstring(parts['xl/styles.xml'])
        count = int(styles.find('{%s}cellXfs' % NS['s']).get('count'))
        for part, data in parts.items():
            if not part.startswith('xl/worksheets/'):
                continue
            root = etree.fromstring(data)
            for c in root.iter('{%s}c' % NS['s']):
                s = c.get('s')
                if s is not None and int(s) >= count:
                    issues.append(f'{name}: {part} 스타일 인덱스 초과 {s} >= {count}')
    return issues


def main():
    files = sys.argv[1:]
    if not files:
        files = sorted(glob.glob(os.path.join(OUT_DOCS, '*.xlsx')) +
                       glob.glob(os.path.join(OUT_DOCS, '*.docx')) +
                       glob.glob(os.path.join(OUT_DOCS, '*.pptx')))
    if not files:
        print('검증할 파일이 없습니다. 먼저 tests/export_docs.py 를 실행하세요.')
        return 2
    total = 0
    failed = 0
    for f in files:
        issues = validate(f)
        total += 1
        status = 'OK' if not issues else f'위반 {len(issues)}'
        print(f'{os.path.basename(f):42s} {os.path.getsize(f)/1024:8.1f} KB  {status}')
        for i in issues[:8]:
            print('   -', i)
        if issues:
            failed += 1
    print(f'\n검사 {total}개 · 위반 파일 {failed}개')
    return 0 if failed == 0 else 1


if __name__ == '__main__':
    sys.exit(main())
