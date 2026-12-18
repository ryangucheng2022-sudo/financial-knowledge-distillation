#!/usr/bin/env python3
"""Read cell/formula evidence from local transitional OOXML; JSON to stdout only."""
import argparse
import hashlib
import json
import os
from pathlib import Path
import posixpath
import re
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile, BadZipFile

M = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
P = '{http://schemas.openxmlformats.org/package/2006/relationships}'
LIMIT = 64 * 1024 * 1024
BOUNDARY = ('仅静态读取；缓存可能过期、缺失或含错误，不是重算或勾稽结果。'
            '不执行宏、不解析透视缓存/Power Query、不刷新外链；未识别不代表不存在。'
            '共享/数组/数据表公式只记录原始定义，不展开或推断从属格。'
            '不解析业务主键、完整间接血缘、共享字符串内容或其他嵌入对象。')


class NoDTD(ET.TreeBuilder):
    def doctype(self, *args):
        raise ValueError('DTD is unsupported')


def xml(z, name):
    info = z.getinfo(name)
    if info.file_size > LIMIT:
        raise ValueError('XML part exceeds 64 MiB safety limit')
    return ET.fromstring(z.read(info), parser=ET.XMLParser(target=NoDTD()))


def target_path(base, target):
    result = posixpath.normpath(target.lstrip('/') if target.startswith('/') else posixpath.join(base, target))
    if result.startswith('../') or ':' in result or '\\' in result:
        raise ValueError('unsupported part reference')
    return result


def snapshot(path, period):
    path = Path(path)
    if path.suffix.lower() not in {'.xlsx', '.xlsm'}:
        raise ValueError('use a local .xlsx/.xlsm (not XLS/XLSB)')
    if not path.is_file() or not period.strip():
        raise ValueError('regular file and explicit period label required')
    cells = {}
    with path.open('rb') as fh:
        before = os.fstat(fh.fileno())
        h = hashlib.sha256()
        for block in iter(lambda: fh.read(1048576), b''):
            h.update(block)
        with ZipFile(fh, 'r') as z:
            names = z.namelist()
            if len(names) != len(set(names)) or sum(i.file_size for i in z.infolist()) > LIMIT * 8:
                raise ValueError('ambiguous archive or total expanded size exceeds 512 MiB')
            features = {k: any(re.search(pattern, n, re.I) for n in names) for k, pattern in {
                'vba': r'(^|/)vbaProject\.bin$', 'external_links': r'^xl/externalLinks/',
                'pivot': r'^xl/pivot(Tables|Cache)/', 'connections': r'^xl/connections\.xml$',
                'query_tables': r'^xl/queryTables/', 'custom_xml_possible_mashup': r'^customXml/',
                'data_model': r'^xl/model/', 'tables': r'^xl/tables/'}.items()}
            wb = xml(z, 'xl/workbook.xml')
            if wb.tag != M + 'workbook':
                raise ValueError('unsupported spreadsheet namespace')
            rels = {r.attrib['Id']: r for r in xml(z, 'xl/_rels/workbook.xml.rels').findall(P + 'Relationship')}
            sheets = []
            for el in wb.findall(M + 'sheets/' + M + 'sheet'):
                name = el.attrib['name']
                rel = rels[el.attrib[R + 'id']]
                entry = {'sheet': name, 'state': el.get('state', 'visible'), 'type': rel.attrib['Type'].rsplit('/', 1)[-1]}
                sheets.append(entry)
                if rel.get('TargetMode') == 'External' or entry['type'] != 'worksheet':
                    entry['coverage'] = 'unsupported_sheet_no_cell_scan'
                    continue
                root = xml(z, target_path('xl', rel.attrib['Target']))
                if root.tag != M + 'worksheet':
                    raise ValueError('unsupported worksheet namespace')
                entry['merges'] = [m.attrib['ref'] for m in root.findall(M+'mergeCells/'+M+'mergeCell')]
                records = []
                constants = 0
                for c in root.findall(M+'sheetData/'+M+'row/'+M+'c'):
                    addr = c.attrib['r']
                    f, v = c.find(M+'f'), c.find(M+'v')
                    if f is not None:
                        record = {'cell': addr, 'formula': f.text, 'attributes': dict(f.attrib),
                                  'cache': ('missing_or_empty' if v is None or v.text is None else
                                            'error_cached' if c.get('t') == 'e' else 'present_unverified')}
                        records.append(record)
                        cells[name, addr] = ('formula', record)
                    elif (v is not None and v.text is not None) or any(t.text for t in c.findall('.//'+M+'is//'+M+'t')):
                        constants += 1
                        cells[name, addr] = ('literal', None)
                entry.update(coverage='static_stored_cells', formulas=records, literal_count=constants)
            defined = [{'name': n.get('name'), 'scope_sheet_index': n.get('localSheetId'), 'definition': n.text}
                       for n in wb.findall(M+'definedNames/'+M+'definedName')]
        after = os.fstat(fh.fileno())
        if (before.st_mtime_ns, before.st_size) != (after.st_mtime_ns, after.st_size):
            raise ValueError('input changed during read')
    return {'file': path.name, 'period': period, 'sha256': h.hexdigest(), 'sheets': sheets,
            'features': features, 'defined_names': defined, 'boundary': BOUNDARY}, cells


def diff(old, new):
    a, ac = old
    b, bc = new
    common = {s['sheet'] for s in a['sheets'] if s['coverage']=='static_stored_cells'} & {s['sheet'] for s in b['sheets'] if s['coverage']=='static_stored_cells'}
    def summary(s):
        return {k:v for k,v in s.items() if k!='sheets'} | {'sheets':[{k:v for k,v in sh.items() if k!='formulas'} for sh in s['sheets']]}
    changes = []
    for key in sorted({k for d in (ac,bc) for k,v in d.items() if v[0]=='formula' and k[0] in common}):
        lt, lf = ac.get(key, ('blank', None)); rt, rf = bc.get(key, ('blank', None))
        if lt == rt:
            if (lf['formula'], lf['attributes']) == (rf['formula'], rf['attributes']):
                continue
            kind = 'formula_changed'
        elif rt == 'literal':
            kind = 'possible_manual_override'
        elif rt == 'blank':
            kind = 'formula_removed_or_shifted'
        else:
            kind = 'formula_added_or_shifted'
        changes.append({'sheet':key[0], 'cell':key[1], 'kind':kind, 'before_type':lt,'after_type':rt, 'before':lf,'after':rf})
    return {'old':summary(a), 'new':summary(b), 'compared_sheets':sorted(common), 'changes':changes,
            'alignment':'同名工作表、同 A1 坐标；行列位移、改名或标签变化可能误判；同位置不等于同业务键，相同公式不等于相同口径。人工覆盖仅为候选，须复核业务键、调整底稿及责任人。新增/删除/未支持的工作表不做逐格比较；不比较缓存值或常量金额。'}


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parsers = parser.add_subparsers(dest='cmd', required=True)
    s = parsers.add_parser('scan'); s.add_argument('file'); s.add_argument('--period', required=True)
    d = parsers.add_parser('diff'); d.add_argument('old'); d.add_argument('new'); d.add_argument('--old-period', required=True); d.add_argument('--new-period', required=True)
    args = parser.parse_args(argv)
    try:
        data = snapshot(args.file, args.period)[0] if args.cmd=='scan' else diff(snapshot(args.old,args.old_period), snapshot(args.new,args.new_period))
    except (BadZipFile, KeyError, ET.ParseError, OSError, ValueError, RuntimeError, NotImplementedError) as e:
        print('Scan blocked: '+str(e), file=sys.stderr); return 2
    print(json.dumps(data, ensure_ascii=False, indent=2)); return 0


if __name__ == '__main__':
    sys.exit(main())
