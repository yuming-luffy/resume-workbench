#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""docx 往返工具：从 docx 只读提取带行号文本；再把采纳清单写回 docx（保留原版式）。

子命令：
  extract : 提取 docx 全部段落文本（含表格内段落），按文档顺序编号。
            与简历工作台的行号体系一致（split('\\n') 的整行下标）。
  apply   : 读取「采纳清单 JSON」（工作台「导出采纳清单」产生），把每条
            {line, after} 写回原 docx 的对应段落，输出新文件，不动原文件。

写回策略：保留段落属性（pPr）与首个文字 run 的字体样式；清空该段其余
文字 run。段内原有的制表符/图片等布局元素保留在段尾，不影响新文字。
纯标准库实现。
"""
import argparse
import copy as copymod
import json
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from io import BytesIO

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'


def iter_paragraphs(root):
    return list(root.iter(W + 'p'))


def paragraph_text(p):
    return ''.join(t.text or '' for t in p.iter(W + 't'))


def read_document(path):
    """返回 (zip字节, root, 命名空间列表)。"""
    with open(path, 'rb') as fh:
        blob = fh.read()
    with zipfile.ZipFile(BytesIO(blob)) as zin:
        xml_bytes = zin.read('word/document.xml')
    # 收集原文件用到的命名空间前缀，序列化时保持一致
    namespaces = []
    for event, (prefix, uri) in ET.iterparse(BytesIO(xml_bytes), events=('start-ns',)):
        namespaces.append((prefix, uri))
    root = ET.fromstring(xml_bytes)
    return blob, root, namespaces


def extract_lines(path):
    _, root, _ = read_document(path)
    return [paragraph_text(p) for p in iter_paragraphs(root)]


DATE_ATOM = (r'(?:19|20)\d{2}\s*[.\-/\u5e74]\s*\d{1,2}'
              r'(?:\s*[-\u2013\u2014~\u81f3]\s*(?:\u81f3\u4eca|(?:19|20)\d{2}\s*[.\-/\u5e74]\s*\d{1,2}))?')
DATE_TAIL_RE = re.compile(r'^(.{2,}?)\s*(' + DATE_ATOM + r')\s*$')


def set_paragraph_text(p, text):
    """把段落文字整体替换为 text，保留段落属性与首个文字 run 的字体样式。

    若原段落含制表符且新文字尾部是时间段（如“项目名 2025.9-2025.12"），
    重建为 [标题 run][tab]][时间 run]，保留右对齐时间版式；否则单 run 写入。
    """
    runs = p.findall(W + 'r')
    has_tab = len([r for r in runs if r.find(W + 'tab') is not None]) > 0
    base_rpr = None
    for r in runs:
        t = r.find(W + 't')
        if t is not None and (t.text or '').strip() and base_rpr is None:
            base_rpr = r.find(W + 'rPr')
    for r in runs:
        p.remove(r)

    def mk(text2, with_tab=False):
        r = ET.SubElement(p, W + 'r')
        if base_rpr is not None:
            r.append(copymod.deepcopy(base_rpr))
        if with_tab:
            ET.SubElement(r, W + 'tab')
            t = ET.SubElement(r, W + 't')
        else:
            t = ET.SubElement(r, W + 't')
        t.text = text2
        t.set(XML_SPACE, 'preserve')

    if has_tab:
        m = DATE_TAIL_RE.match(text.strip())
        if m and len(m.group(1).strip()) >= 2:
            mk(m.group(1).rstrip())
            rtab = ET.SubElement(p, W + 'r')
            if base_rpr is not None:
                rtab.append(copymod.deepcopy(base_rpr))
            ET.SubElement(rtab, W + 'tab')
            mk(m.group(2).strip())
            return 'head+tab+time'
    mk(text)
    return 'run'


def write_document(src_path, root, namespaces, out_path):
    for prefix, uri in namespaces:
        try:
            ET.register_namespace(prefix, uri)
        except ValueError:
            pass
    body = ET.tostring(root, encoding='UTF-8', xml_declaration=True)
    buf = BytesIO()
    with zipfile.ZipFile(BytesIO(open(src_path, 'rb').read())) as zin, \
            zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename == 'word/document.xml':
                zout.writestr(item, body)
            else:
                zout.writestr(item, zin.read(item.filename))
    with open(out_path, 'wb') as fh:
        fh.write(buf.getvalue())


def cmd_extract(args):
    lines = extract_lines(args.docx)
    if args.out:
        with open(args.out, 'w', encoding='utf-8') as fh:
            fh.write('\n'.join(lines))
    for i, line in enumerate(lines):
        print('%-4d|%s' % (i, line if line.strip() else '(空行)'))
    print('total=%d' % len(lines), file=sys.stderr)


def apply_adoption(docx_path, manifest, out_path, force=False):
    """按清单把 applied 修改写回 docx。支持 replace/delete/insert/move。

    行号漂移防护：replace/delete/move 在段落原文与清单 before 不一致时，
    默认跳过并报告（force=True 才按行号强行写入）。
    新增段落始终插入在 sectPr 之前，保证 OOXML body 顺序合法。
    """
    if not isinstance(manifest.get('applied'), list):
        raise SystemExit('ERROR 清单缺少 applied 数组（请用工作台「导出采纳清单」生成）')
    original_lines = extract_lines(docx_path)
    _, root, namespaces = read_document(docx_path)
    body = root.find(W + 'body')
    paragraphs = iter_paragraphs(root)   # 原始顺序引用，增删后仍可定位
    sect_pr = body.find(W + 'sectPr')
    parents = {}
    for parent_el in root.iter():
        for child_el in parent_el:
            if child_el.tag == W + 'p':
                parents[id(child_el)] = parent_el
    last_inserted = {}   # id(锚点元素) -> 最近一次插到其后的元素；保证同锚点多次插入与工作台同为 FIFO 顺序

    def insert_after_elem(anchor_elem, new_p):
        """在锚点元素当前位置之后插入；锚点无效时插到 sectPr 之前。"""
        parent = parents.get(id(anchor_elem))
        if parent is not None:
            try:
                parent.insert(list(parent).index(anchor_elem) + 1, new_p)
                parents[id(new_p)] = parent
                return
            except ValueError:
                pass
        body.insert(len(body) - (1 if sect_pr in list(body) else 0), new_p)
        parents[id(new_p)] = body

    report, skipped = [], []
    applied_count = 0
    applied_list = []
    for change in manifest['applied']:
        action = change.get('action') or 'replace'
        line, to = change.get('line'), change.get('to')
        after = change.get('after', '')
        if line is None and action == 'replace':
            action, line = 'insert', len(paragraphs) - 1   # 向后兼容：追加文末
        if not isinstance(line, int) or isinstance(line, bool) or not 0 <= line < len(paragraphs):
            skipped.append('line=%s 超出段落范围(0-%d)：%s' % (line, len(paragraphs) - 1, action))
            continue
        elem = paragraphs[line]
        if action in ('replace', 'delete', 'move') and not force:
            if paragraph_text(elem).strip() != (change.get('before') or '').strip():
                skipped.append('line=%d 原文已变化（行号漂移），已跳过防改错：%s' % (line, original_lines[line][:24]))
                continue
        if action == 'replace':
            set_paragraph_text(elem, after)
            report.append('line %d 替换：%s -> %s' % (line, original_lines[line][:20], after[:20]))
        elif action == 'delete':
            parents.get(id(elem), body).remove(elem)
            for k, v in list(last_inserted.items()):
                if v is elem or k == id(elem):
                    del last_inserted[k]
            report.append('line %d 删除：%s' % (line, original_lines[line][:24]))
        elif action == 'insert':
            new_p = ET.Element(W + 'p')
            set_paragraph_text(new_p, after)
            prev = last_inserted.get(id(elem))
            if prev is not None:
                insert_after_elem(prev, new_p)
            else:
                insert_after_elem(elem, new_p)
            last_inserted[id(elem)] = new_p
            report.append('after line %d 插入：%s' % (line, after[:24]))
        elif action == 'move':
            if not isinstance(to, int) or isinstance(to, bool) or not 0 <= to < len(paragraphs) or to == line:
                skipped.append('move line=%s to=%s 目标无效' % (line, to))
                continue
            anchor = paragraphs[to]
            for k, v in list(last_inserted.items()):
                if v is elem or k == id(elem):
                    del last_inserted[k]
            parents.get(id(elem), body).remove(elem)
            prev = last_inserted.get(id(anchor))
            if prev is not None:
                insert_after_elem(prev, elem)
            else:
                insert_after_elem(anchor, elem)
            last_inserted[id(anchor)] = elem
            report.append('line %d 移动到 line %d 之后' % (line, to))
        else:
            skipped.append('未知 action=%s' % action)
            continue
        applied_count += 1
        applied_list.append(change)

    # 保证 sectPr 是 body 最后一个子元素（OOXML 要求）
    children = list(body)
    if sect_pr is not None and children and children[-1] is not sect_pr:
        body.remove(sect_pr)
        body.append(sect_pr)

    write_document(docx_path, root, namespaces, out_path)
    # 回读验证（只核对实际应用过的条目；按整行文本命中，不依赖行号）
    after_lines = extract_lines(out_path)
    after_set = {l.strip() for l in after_lines}
    for change in applied_list:
        action = change.get('action') or 'replace'
        if change.get('line') is None and action == 'replace':
            action = 'insert'
        if action in ('replace', 'insert'):
            expected = (change.get('after') or '').strip()
        elif action == 'move':
            expected = (change.get('before') or '').strip()
        else:
            continue
        if expected and expected not in after_set:
            raise SystemExit('ERROR 验证失败：%s 后缺少预期文本：%s' % (action, expected[:30]))
    return applied_count, report, skipped, len(original_lines)


def cmd_apply(args):
    with open(args.manifest, encoding='utf-8-sig') as fh:
        manifest = json.load(fh)
    count, report, skipped, total = apply_adoption(args.docx, manifest, args.out, force=args.force)
    print('OK 已写回 %d 条修改到 %s（原文件未动，源文档共 %d 段）' % (count, args.out, total))
    for item in report:
        print(' - ' + item)
    if skipped:
        print('已跳过 %d 条（行号漂移/无效）：' % len(skipped))
        for item in skipped:
            print(' ! ' + item)
        print('确认无误后可加 --force 按行号强行写入（不推荐）。')


def main():
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    sys.stderr.reconfigure(encoding='utf-8', errors='replace')
    parser = argparse.ArgumentParser(description='docx 往返工具（提取 / 采纳清单回写）')
    sub = parser.add_subparsers(dest='command', required=True)

    p_ex = sub.add_parser('extract', help='提取 docx 段落文本（带行号）')
    p_ex.add_argument('docx', help='docx 文件路径')
    p_ex.add_argument('--out', default=None, help='提取文本另存路径（默认只打印）')
    p_ex.set_defaults(func=cmd_extract)

    p_ap = sub.add_parser('apply', help='把采纳清单 JSON 写回原 docx，输出新文件')
    p_ap.add_argument('docx', help='原 docx 路径')
    p_ap.add_argument('manifest', help='采纳清单 JSON 路径（工作台导出）')
    p_ap.add_argument('-o', '--out', required=True, help='输出新 docx 路径')
    p_ap.add_argument('--force', action='store_true', help='行号漂移时仍按行号强行写入（默认跳过防止改错）')
    p_ap.set_defaults(func=cmd_apply)

    args = parser.parse_args()
    args.func(args)


if __name__ == '__main__':
    main()
