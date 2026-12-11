#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""盘点文件及内嵌媒体，保存来源映射；不执行OCR，不自动认定证据有效。

用法：python check_embedded_media.py 材料目录 --out 读取盘点目录 [--suffix docx pptx pdf]
退出码：0表示盘点支持的检查已完成；2表示存在读取失败、扫描错误或待转换格式。
内容识读、主体/授权/时间核验须另行完成，不能把0退出码当作证据已核验。
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import json
import os
import posixpath
import re
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

MEDIA_DIRS = {'.docx': 'word/media', '.pptx': 'ppt/media', '.xlsx': 'xl/media'}
IMAGE_EXTS = {'.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tif', '.tiff', '.emf', '.wmf', '.svg'}
LEGACY = {'.doc', '.xls', '.ppt'}
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'


def file_hash(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open('rb') as stream:
        for block in iter(lambda: stream.read(1 << 20), b''):
            digest.update(block)
    return digest.hexdigest()


def clean_name(name: str, maximum: int = 60) -> str:
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', name).strip(' .')[:maximum] or 'media'


def verification_fields() -> dict:
    return {'reading_status': '未读取', 'evidence_status': '待核验',
            'applicant_entity': '', 'material_entity': '', 'customer': '', 'project': '',
            'authorisation': {'needed': None, 'basis': '', 'evidence': []},
            'document_date': '', 'valid_period': {'start': '', 'end': '', 'basis': ''},
            'operation_period': {'start': '', 'end': '', 'evidence': []},
            'scope': {'domains': [], 'items': [], 'clauses': [], 'basis': ''},
            'container': {'archive_path': '', 'member_path': ''},
            'conversion': {'original_path': '', 'method': '', 'converted_path': '', 'crosscheck_locations': []},
            'review': {'methods': [], 'locations': [], 'basis': '', 'reviewer': '', 'date': ''}}


def relationship_targets(zf, part: str) -> dict:
    folder, name = posixpath.split(part)
    rel_path = posixpath.join(folder, '_rels', name + '.rels')
    if rel_path not in zf.namelist():
        return {}
    root = ET.fromstring(zf.read(rel_path))
    return {r.attrib['Id']: posixpath.normpath(posixpath.join(folder, r.attrib['Target']))
            for r in root if r.attrib.get('TargetMode') != 'External' and r.attrib.get('Id') and r.attrib.get('Target')}


def office_locations(zf, names: list[str]) -> tuple[dict, list]:
    locations = {name: [] for name in names}
    warnings = []
    slide_order = {}
    if 'ppt/presentation.xml' in zf.namelist():
        try:
            targets = relationship_targets(zf, 'ppt/presentation.xml')
            root = ET.fromstring(zf.read('ppt/presentation.xml'))
            ids = [node.attrib.get(R+'id') for node in root.iter() if node.tag.endswith('}sldId')]
            slide_order = {targets[rid]: i for i, rid in enumerate(ids, 1) if rid in targets}
        except ET.ParseError as exc:
            warnings.append('幻灯片顺序无法解析：'+str(exc))
    for part in zf.namelist():
        if not part.endswith('.xml') or not part.startswith(('word/', 'ppt/', 'xl/')) or '/_rels/' in part:
            continue
        try:
            rels = relationship_targets(zf, part)
            if not any(target in locations for target in rels.values()):
                continue
            for index, node in enumerate(ET.fromstring(zf.read(part)).iter(), 1):
                for attr in [R+'embed', R+'link', R+'id']:
                    rid = node.attrib.get(attr)
                    target = rels.get(rid)
                    if target in locations:
                        slide = f'（幻灯片第{slide_order[part]}页）' if part in slide_order else ''
                        locator = f'{part}{slide} / XML节点{index} / 关系{rid}'
                        if locator not in locations[target]:
                            locations[target].append(locator)
        except ET.ParseError as exc:
            warnings.append(part+'关系或位置无法解析：'+str(exc))
    return locations, warnings


def write_media(dest: Path, data: bytes) -> None:
    if dest.exists() and hashlib.sha256(dest.read_bytes()).digest() == hashlib.sha256(data).digest():
        return
    # 同源重复执行先核对内容；损坏的提取副本不能因“存在”而被跳过。
    with tempfile.NamedTemporaryFile(dir=dest.parent, prefix='extract_', delete=False) as stream:
        stream.write(data)
        temporary = Path(stream.name)
    os.replace(temporary, dest)


def inspect_office_detail(path: Path, out_dir: Path | None) -> dict:
    result = {'status': 'ok', 'media': [], 'extracted_dir': None, 'error': '', 'location_warnings': []}
    media_dir = MEDIA_DIRS.get(path.suffix.lower())
    if media_dir is None:
        return dict(result, status='unsupported', error='此格式不支持Office媒体扫描')
    try:
        source_hash = file_hash(path)
        path_hash = hashlib.sha256(str(path.resolve()).casefold().encode('utf-8')).hexdigest()
        result['source_sha256'] = source_hash
        with zipfile.ZipFile(path) as zf:
            names = [n for n in zf.namelist() if n.startswith(media_dir+'/') and not n.endswith('/')]
            if len(names) != len(set(names)):
                raise ValueError('Office包内媒体路径重复，不能唯一定位来源')
            locations, warnings = office_locations(zf, names)
            result['location_warnings'] = warnings
            target = None
            if names and out_dir is not None:
                target = out_dir / (clean_name(path.stem, 16)+'_'+path_hash[:10]+'_'+source_hash[:10])
                target.mkdir(parents=True, exist_ok=True)
                result['extracted_dir'] = str(target)
            for name in names:
                data = zf.read(name)
                dest = None
                if target is not None:
                    member_hash = hashlib.sha256(name.encode('utf-8')).hexdigest()[:10]
                    dest = target / (member_hash+'_'+clean_name(posixpath.basename(name)))
                    write_media(dest, data)
                result['media'].append({'package_member': name,
                    'sha256': hashlib.sha256(data).hexdigest(), 'extracted_path': str(dest) if dest else None,
                    'source_locations': locations[name], 'location_status': '已定位' if locations[name] else '待回查原文位置',
                    'media_role': '待判断关键证据或装饰图', 'reading_status': '未读取',
                    'ocr_status': '未执行', 'visual_review_status': '未核验'})
        if file_hash(path) != source_hash:
            raise ValueError('提取期间原文件发生变化，请重新盘点')
    except Exception as exc:
        result.update(status='error', error=str(exc))
    return result


def inspect_office(path: Path, out_dir: Path | None):
    """兼容既有调用，返回(status, 媒体包内路径, 提取目录或错误说明)。"""
    detail = inspect_office_detail(path, out_dir)
    return detail['status'], [r['package_member'] for r in detail['media']], detail['error'] or detail['extracted_dir']


def inspect_pdf_detail(path: Path) -> dict:
    result = {'status': 'ok', 'pages': [], 'error': ''}
    try:
        import pdfplumber
    except ImportError:
        return dict(result, status='unsupported', error='缺少PDF读取依赖；须使用可用PDF读取工具另行核验')
    try:
        with pdfplumber.open(path) as pdf:
            for index, page in enumerate(pdf.pages, 1):
                content = page.extract_text() or ''
                count = len(page.images)
                result['pages'].append({'page': index, 'text_length': len(content.strip()), 'image_count': count,
                    'visual_review_status': '未核验', 'reading_status': '未读取',
                    'review_hint': ('存在文本及图片，须检查图像层' if content.strip() and count else
                                    '无可提取文本，须渲染识读' if not content.strip() else '文本已盘点，关键落款/签章等仍须核对')})
    except Exception as exc:
        result.update(status='error', error=str(exc))
    return result


def inspect_pdf(path: Path):
    """兼容既有调用；错误说明只在detail.error，不能放入页码数组。"""
    result = inspect_pdf_detail(path)
    return result['status'], [r['page'] for r in result['pages'] if r['image_count']]


def inspect_archive(path: Path) -> dict:
    result = {'status': 'ok', 'members': [], 'error': '', 'note': '仅列目录，未展开或读取成员内容；不得据此评分'}
    if path.suffix.lower() != '.zip':
        return dict(result, status='unsupported', error='此压缩格式待用相应工具展开为副本后检查')
    try:
        with zipfile.ZipFile(path) as zf:
            for entry in zf.infolist():
                if entry.is_dir():
                    continue
                name = entry.filename.replace('\\', '/')
                unsafe = name.startswith('/') or bool(re.match(r'^[A-Za-z]:', name)) or '..' in name.split('/')
                encrypted = bool(entry.flag_bits & 1)
                result['members'].append({'member': entry.filename, 'size': entry.file_size,
                    'reading_status': '未读取', 'needs_path_review': unsafe, 'encrypted': encrypted})
                if unsafe or encrypted:
                    result.update(status='unsupported', error='部分成员需核对路径或解密后再展开，当前未读取')
    except (OSError, zipfile.BadZipFile, EOFError) as exc:
        result.update(status='error', error=str(exc))
    return result


def iter_files(root: Path, suffixes: set[str] | None, out_dir=None, scan_errors=None):
    def on_error(exc):
        if scan_errors is not None:
            scan_errors.append({'path': str(exc.filename), 'error': str(exc)})
    excluded = out_dir.resolve() if out_dir is not None else None
    for folder, dirs, files in os.walk(root, followlinks=False, onerror=on_error):
        dirs[:] = sorted(d for d in dirs if not (excluded and (Path(folder)/d).resolve().is_relative_to(excluded)))
        for name in sorted(files):
            p = Path(folder)/name
            if excluded and p.resolve().is_relative_to(excluded):
                continue
            if not suffixes or p.suffix.lower() in suffixes:
                yield p


def inspect_file(path: Path, root: Path, out_dir: Path | None) -> dict:
    record = {'source_path': str(path.resolve()), 'relative_path': str(path.relative_to(root)),
              'sha256': '', 'format': path.suffix.lower(), 'inspection_status': 'ok', 'inspection_error': '',
              'verification': verification_fields()}
    try:
        record['sha256'] = file_hash(path)
        ext = path.suffix.lower()
        if ext in MEDIA_DIRS:
            detail = inspect_office_detail(path, out_dir)
        elif ext == '.pdf':
            detail = inspect_pdf_detail(path)
        elif ext in {'.zip', '.rar', '.7z'}:
            detail = inspect_archive(path)
        elif ext in LEGACY:
            detail = {'status': 'unsupported', 'error': '旧版格式待转换副本；保留原件、转换关系和校核位置，当前未读取'}
        else:
            detail = {'status': 'ok', 'note': '文件已登记；内容须使用对应工具或视觉读取，盘点不代表已核验'}
        record.update(inspection_status=detail['status'], inspection_error=detail.get('error', ''), inspection=detail)
        if detail['status'] == 'error':
            record['verification']['reading_status'] = '读取失败'
        if file_hash(path) != record['sha256']:
            raise ValueError('盘点期间原文件变化，请重新核查')
    except (OSError, ValueError) as exc:
        record.update(inspection_status='error', inspection_error=str(exc))
        record['verification']['reading_status'] = '读取失败'
    return record


def main() -> int:
    parser = argparse.ArgumentParser(description='盘点内嵌媒体并生成来源与核验登记；不自动判定证据效力')
    parser.add_argument('input', type=Path, help='材料目录，递归扫描')
    parser.add_argument('--out', type=Path, help='提取媒体及CSV/JSON输出目录')
    parser.add_argument('--suffix', nargs='*', default=None, help='选查后缀；不填则登记全部文件')
    args = parser.parse_args()
    if not args.input.is_dir():
        print('[ERROR] 输入目录不存在', file=sys.stderr)
        return 2
    if args.out and (args.out.resolve() == args.input.resolve() or args.input.resolve().is_relative_to(args.out.resolve())):
        print('[ERROR] 输出目录须在材料目录之外或其独立子目录，不能等于或包含材料目录', file=sys.stderr)
        return 2
    try:
        if args.out:
            args.out.mkdir(parents=True, exist_ok=True)
        suffixes = {'.'+s.lower().lstrip('.') for s in args.suffix} if args.suffix else None
        scan_errors = []
        # 先固定输入清单，且排除输出目录，防止把自身提取产物再次当成证据。
        files = list(iter_files(args.input, suffixes, args.out, scan_errors))
        records = [inspect_file(p, args.input, args.out) for p in files]
        incomplete = bool(scan_errors) or any(r['inspection_status'] != 'ok' for r in records)
        payload = {'schema_version': 1, 'input_root': str(args.input.resolve()),
                   'suffix_filter': sorted(suffixes) if suffixes else None,
                   'inspection_complete': not incomplete, 'content_verification_complete': False,
                   'note': '媒体提取及技术盘点不等于内容已读取或证据已核验；请完成verification字段并保留出处',
                   'scan_errors': scan_errors, 'records': records}
        for r in records:
            print(f"[{r['inspection_status']}] {r['relative_path']}")
            if r['inspection_error']:
                print('    '+r['inspection_error'])
        if args.out:
            (args.out/'evidence_register.json').write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding='utf-8')
            with (args.out/'media_check_report.csv').open('w', encoding='utf-8-sig', newline='') as stream:
                writer = csv.writer(stream)
                writer.writerow(['文件路径', '盘点状态', '媒体数', '媒体清单', '提取目录', '含图片PDF页码', '错误说明', '内容读取状态', '证据核验状态', '原文件SHA256'])
                for r in records:
                    d = r.get('inspection', {})
                    writer.writerow([r['source_path'], r['inspection_status'], len(d.get('media', [])),
                        ';'.join(m['package_member'] for m in d.get('media', [])), d.get('extracted_dir', ''),
                        ','.join(str(p['page']) for p in d.get('pages', []) if p['image_count']),
                        r['inspection_error'], r['verification']['reading_status'], r['verification']['evidence_status'], r['sha256']])
            print(f'[OK] 已保存来源与核验登记：{args.out / "evidence_register.json"}')
        for error in scan_errors:
            print('[ERROR] '+error['path']+' '+error['error'], file=sys.stderr)
        print(f'[DONE] 登记{len(records)}个文件；内容核验尚待完成')
        return 2 if incomplete else 0
    except (OSError, ValueError) as exc:
        print('[ERROR] '+str(exc), file=sys.stderr)
        return 2


if __name__ == '__main__':
    sys.exit(main())
