#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""简历排版生成器：从结构化简历 JSON 生成成品 .docx，三种预设风格。

用法：
  python build_docx_resume.py <简历spec.json> -o <输出.docx> [--style classic|modern|minimal]

风格规范见 references/layout-styles.md。纯标准库生成 OOXML，零依赖；
正文样式全部内联到 run/paragraph 层，Word / WPS 均可打开。

简历 spec JSON 格式：
{
  "style": "classic",                    # 可被 --style 覆盖
  "name": "张三",                         # 必填（正式简历用途；脱敏场景用占位符）
  "tagline": "求职意向：AI 应用开发（实习）",
  "contact": ["138...", "x@qq.com", "男 · 21 岁"],   # 若干项，用 | 连接
  "sections": [
    {"title": "项目经历", "col": "main",  # col main|side；modern 双栏生效，其余忽略
     "entries": [
       {"head": "项目名", "time": "2025.9-2025.12", "role": "负责人",
        "blocks": [{"label": "核心贡献", "lines": ["...", "..."]}]}
     ]},
    {"title": "荣誉证书", "col": "side", "lines": ["...", "..."]}
  ]
}
"""
import argparse
import json
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from xml.sax.saxutils import escape

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
A4_W, A4_H = 11906, 16838
MARGIN = 1134                      # 2cm
CONTENT_W = A4_W - 2 * MARGIN      # 9638 twips
FONT = ('<w:rFonts w:ascii="Microsoft YaHei" w:hAnsi="Microsoft YaHei"'
        ' w:eastAsia="微软雅黑" w:cs="Microsoft YaHei"/>')

STYLES = {
    'classic': dict(
        name_sz=52, name_color='17365D', name_jc='center',
        tagline_sz=21, tagline_color='5A6B7D',
        contact_sz=20, contact_color='44546A',
        rule_color='1F4E79', rule_sz=18, rule_after=140,
        sec_sz=26, sec_color='1F4E79', sec_border='C9D9EA', sec_border_sz=6,
        sec_before=170, sec_after=80,
        head_sz=23, head_color='243B53', time_sz=20, time_color='6B7A89',
        role_sz=20, role_color='5A6B7D', label_sz=21, label_color='334155',
        line_sz=21, line_color='26323E', line_spacing=276, jc_body='left',
    ),
    'modern': dict(
        name_sz=44, name_color='1E3A8A', name_jc='left',
        tagline_sz=20, tagline_color='3B5BA5',
        contact_sz=19, contact_color='475467',
        rule_color='BFDBFE', rule_sz=10, rule_after=80,
        sec_sz=24, sec_color='2563EB', sec_border='D6E4FF', sec_border_sz=6,
        sec_before=120, sec_after=60,
        side_title_sz=22, side_line_sz=19, side_color='334155',
        side_bg='EFF6FF',
        head_sz=22, head_color='172B4D', time_sz=19, time_color='64748B',
        role_sz=19, role_color='64748B', label_sz=20, label_color='1E3A8A',
        line_sz=20, line_color='344054', line_spacing=264, jc_body='left',
    ),
    'minimal': dict(
        name_sz=44, name_color='111827', name_jc='left',
        tagline_sz=20, tagline_color='4B5563',
        contact_sz=18, contact_color='4B5563',
        rule_color='374151', rule_sz=10, rule_after=100,
        sec_sz=23, sec_color='111827', sec_border='E5E7EB', sec_border_sz=4,
        sec_before=140, sec_after=50,
        head_sz=21, head_color='111827', time_sz=19, time_color='6B7280',
        role_sz=19, role_color='4B5563', label_sz=20, label_color='1F2937',
        line_sz=20, line_color='1F2937', line_spacing=252, jc_body='both',
    ),
}
SIDE_W = 2900
MAIN_W = CONTENT_W - SIDE_W
SIDE_PAD = 170


def clean(text):
    return re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', str(text))


def run(text, sz=21, bold=False, color=None):
    parts = [FONT]
    if bold:
        parts.append('<w:b/>')
    if color:
        parts.append('<w:color w:val="%s"/>' % color)
    parts.append('<w:sz w:val="%d"/><w:szCs w:val="%d"/>' % (sz, sz))
    return ('<w:r><w:rPr>%s</w:rPr><w:t xml:space="preserve">%s</w:t></w:r>'
            % (''.join(parts), escape(clean(text))))


def tab_run(text, sz, color=None):
    """右对齐时间段用：先 tab 再文字。"""
    parts = [FONT]
    if color:
        parts.append('<w:color w:val="%s"/>' % color)
    parts.append('<w:sz w:val="%d"/><w:szCs w:val="%d"/>' % (sz, sz))
    return ('<w:r><w:rPr>%s</w:rPr><w:tab/><w:t xml:space="preserve">%s</w:t></w:r>'
            % (''.join(parts), escape(clean(text))))


def para(runs='', jc='left', before=0, after=60, line=None, bottom=None,
         shd=None, tab_right=None, keep_next=False):
    """bottom: (边框粗细 sz, 颜色 hex)"""
    ppr = []
    if keep_next:
        ppr.append('<w:keepNext/>')
    spacing = '<w:spacing w:before="%d" w:after="%d"' % (before, after)
    if line:
        spacing += ' w:line="%d" w:lineRule="auto"' % line
    spacing += '/>'
    ppr.append(spacing)
    if tab_right:
        ppr.append('<w:tabs><w:tab w:val="right" w:pos="%d"/></w:tabs>' % tab_right)
    if bottom:
        ppr.append('<w:pBdr><w:bottom w:val="single" w:sz="%d" w:space="4" w:color="%s"/></w:pBdr>'
                   % bottom)
    if shd:
        ppr.append('<w:shd w:val="clear" w:fill="%s"/>' % shd)
    ppr.append('<w:jc w:val="%s"/>' % jc)
    return '<w:p><w:pPr>%s</w:pPr>%s</w:p>' % (''.join(ppr), runs)


def render_section(sec, S, width, side=False):
    parts = [para(run(sec['title'], S['sec_sz'], bold=True, color=S['sec_color']),
                  before=S['sec_before'], after=S['sec_after'], keep_next=True,
                  bottom=(S['sec_border_sz'], S['sec_border']) if not side else None)]
    if side:
        for line in sec.get('lines', []):
            parts.append(para(run(line, S['side_line_sz'], color=S['side_color']),
                              after=40, line=264, jc='left'))
        parts.append(para(after=50))
    elif sec.get('entries'):
        for entry in sec['entries']:
            parts.append(render_entry(entry, S, width))
    else:
        for line in sec.get('lines', []):
            parts.append(para(run(line, S['line_sz'], color=S['line_color']),
                              after=40, line=S['line_spacing'], jc=S['jc_body']))
    return ''.join(parts)


def render_entry(entry, S, width):
    head_runs = run(entry['head'], S['head_sz'], bold=True, color=S['head_color'])
    if entry.get('time'):
        head_runs += tab_run(entry['time'], S['time_sz'], S['time_color'])
    parts = [para(head_runs, tab_right=width, after=20, keep_next=True)]
    if entry.get('role'):
        parts.append(para(run(entry['role'], S['role_sz'], color=S['role_color']),
                          after=50, keep_next=True))
    for block in entry.get('blocks', []):
        if block.get('label'):
            parts.append(para(run(block['label'], S['label_sz'], bold=True, color=S['label_color']),
                              before=30, after=20, keep_next=True))
        for line in block.get('lines', []):
            parts.append(para(run(line, S['line_sz'], color=S['line_color']),
                              after=30, line=S['line_spacing'], jc=S['jc_body']))
    parts.append(para(after=40))
    return ''.join(parts)


def centered_header(spec, S):
    parts = [para(run(spec['name'], S['name_sz'], bold=True, color=S['name_color']),
                  jc=S['name_jc'], after=30, keep_next=True)]
    if spec.get('tagline'):
        parts.append(para(run(spec['tagline'], S['tagline_sz'], color=S['tagline_color']),
                          jc=S['name_jc'], after=40, keep_next=True))
    if spec.get('contact'):
        parts.append(para(run('   |   '.join(spec['contact']), S['contact_sz'],
                              color=S['contact_color']), jc=S['name_jc'], after=60, keep_next=True))
    parts.append(para(bottom=(S['rule_sz'], S['rule_color']), after=S['rule_after']))
    return ''.join(parts)


def minimal_header(spec, S):
    head_runs = run(spec['name'], S['name_sz'], bold=True, color=S['name_color'])
    if spec.get('contact'):
        head_runs += tab_run('  |  '.join(spec['contact']), S['contact_sz'], S['contact_color'])
    parts = [para(head_runs, tab_right=CONTENT_W, after=30, keep_next=True)]
    if spec.get('tagline'):
        parts.append(para(run(spec['tagline'], S['tagline_sz'], color=S['tagline_color']),
                          after=40, keep_next=True))
    parts.append(para(bottom=(S['rule_sz'], S['rule_color']), after=S['rule_after']))
    return ''.join(parts)


def cell_content(cell_xml, width, bg=None, pad=None):
    tcpr = ['<w:tcW w:w="%d" w:type="dxa"/>' % width, '<w:vAlign w:val="top"/>']
    if bg:
        tcpr.append('<w:shd w:val="clear" w:fill="%s"/>' % bg)
    if pad:
        tcpr.append('<w:tcMar>%s</w:tcMar>' % ''.join(
            '<w:%s w:w="%d" w:type="dxa"/>' % (side, val) for side, val in pad.items()))
    return '<w:tc><w:tcPr>%s</w:tcPr>%s</w:tc>' % (''.join(tcpr), cell_xml)


NO_BORDER = ('<w:tblBorders>%s</w:tblBorders>' % ''.join(
    '<w:%s w:val="none" w:sz="0" w:space="0" w:color="auto"/>' % s
    for s in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')))


def two_col(spec, S):
    side_secs = [s for s in spec['sections'] if s.get('col') == 'side']
    main_secs = [s for s in spec['sections'] if s.get('col') != 'side']
    side = ''.join(render_section(s, S, SIDE_W - SIDE_PAD * 2, side=True) for s in side_secs)
    main = ''.join(render_section(s, S, MAIN_W - 260) for s in main_secs)
    return ('<w:tbl><w:tblPr><w:tblW w:w="%d" w:type="dxa"/>'
            '<w:tblLayout w:type="fixed"/>%s</w:tblPr>'
            '<w:tblGrid><w:gridCol w:w="%d"/><w:gridCol w:w="%d"/></w:tblGrid>'
            '<w:tr>%s%s</w:tr></w:tbl>'
            % (CONTENT_W, NO_BORDER, SIDE_W, MAIN_W,
               cell_content(side, SIDE_W, bg=S['side_bg'],
                            pad=dict(left=SIDE_PAD, right=SIDE_PAD, top=200, bottom=200)),
               cell_content(main, MAIN_W,
                            pad=dict(left=260, right=0, top=200, bottom=100))))


def sectpr():
    return ('<w:sectPr><w:pgSz w:w="%d" w:h="%d"/>'
            '<w:pgMar w:top="%d" w:right="%d" w:bottom="%d" w:left="%d"'
            ' w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
            % (A4_W, A4_H, MARGIN, MARGIN, MARGIN, MARGIN))


def build_xml(spec):
    style = spec['style']
    S = STYLES[style]
    if style == 'modern':
        body = centered_header(spec, S) + two_col(spec, S)
    elif style == 'minimal':
        body = minimal_header(spec, S) + ''.join(
            render_section(s, S, CONTENT_W) for s in spec['sections'])
    else:
        body = centered_header(spec, S) + ''.join(
            render_section(s, S, CONTENT_W) for s in spec['sections'])
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:w="%s"><w:body>%s%s</w:body></w:document>'
            % (W_NS, body, sectpr()))


CONTENT_TYPES = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                 '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                 '<Default Extension="xml" ContentType="application/xml"/>'
                 '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                 '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
                 '</Types>')
RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '</Relationships>')
DOC_RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            '</Relationships>')
STYLES_XML = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
              '<w:styles xmlns:w="%s"><w:docDefaults><w:rPrDefault><w:rPr>%s'
              '<w:sz w:val="21"/><w:szCs w:val="21"/><w:color w:val="26323E"/></w:rPr>'
              '</w:rPrDefault><w:pPrDefault><w:pPr>'
              '<w:spacing w:after="60" w:line="276" w:lineRule="auto"/>'
              '</w:pPr></w:pPrDefault></w:docDefaults></w:styles>' % (W_NS, FONT))


def validate_spec(spec):
    for key in ('name', 'sections'):
        if key not in spec:
            raise SystemExit('ERROR spec 缺少 %s 字段' % key)
    if not isinstance(spec['name'], str) or not spec['name'].strip():
        raise SystemExit('ERROR name 必须是非空字符串')
    if not isinstance(spec['sections'], list):
        raise SystemExit('ERROR sections 必须是数组')
    for i, sec in enumerate(spec['sections']):
        if not isinstance(sec, dict) or not isinstance(sec.get('title'), str):
            raise SystemExit('ERROR sections[%d] 缺少 title' % i)
        if not sec.get('entries') and not sec.get('lines'):
            raise SystemExit('ERROR sections[%d] 缺少 entries 或 lines' % i)
        if not isinstance(sec.get('entries') or [], list):
            raise SystemExit('ERROR sections[%d].entries 必须是数组' % i)
        for j, entry in enumerate(sec.get('entries') or []):
            if not isinstance(entry, dict) or not isinstance(entry.get('head'), str) or not entry['head'].strip():
                raise SystemExit('ERROR sections[%d].entries[%d] 缺少 head（项目名）' % (i, j))
            for block in entry.get('blocks', []):
                if not isinstance(block, dict) or not isinstance(block.get('lines', []), list):
                    raise SystemExit('ERROR sections[%d].entries[%d] 的 blocks 结构无效' % (i, j))


def estimate_pages(spec):
    """粗估成品页数（估算口径：字号×栏宽换算每行字数，非真实排版引擎）。
    用于把“超过一页”提醒出来，不做硬约束。modern 双栏按左右栏各自宽度
    分别估算、取较高者，避免双栏简历超页告警失准。"""
    S = STYLES[spec.get('style', 'classic')]
    usable_w = 9638                    # twips
    usable_h = 16838 - 2 * 1134        # 14570 twips

    def para_h(text, sz, spacing, before=0, after=60, width=usable_w):
        char_tw = max(sz * 10, 1)     # 全角字宽≈字号(pt)*20 twips，sz 为半点
        per_line = max(int(width / char_tw), 8)
        lines = max(1, -(-len(text) // per_line))
        return lines * max(spacing or 276, 240) + before + after

    def header_h():
        h = para_h(spec['name'], S['name_sz'], 276) if spec.get('name') else 0
        for text in (spec.get('tagline'), ' | '.join(spec.get('contact') or [])):
            if text:
                h += para_h(text, S['tagline_sz'], 276)
        return h + 40 + S['rule_after']

    def entries_h(entries, width):
        h = 0
        for entry in entries:
            head_len = len(entry.get('head', '')) + len(entry.get('time', '')) + 4
            h += para_h('n' * head_len, S['head_sz'], 276, after=20, width=width)
            if entry.get('role'):
                h += para_h(entry['role'], S['role_sz'], 276, after=50, width=width)
            for block in entry.get('blocks', []):
                if block.get('label'):
                    h += para_h(block['label'], S['label_sz'], 276, before=30, after=20, width=width)
                for line in block.get('lines', []):
                    h += para_h(line, S['line_sz'], S['line_spacing'], after=30, width=width)
            h += 40
        return h

    def lines_h(lines_list, width, sz, spacing):
        return sum(para_h(line, sz, spacing, after=40, width=width) for line in lines_list)

    def title_h(title, width, side=False):
        sz = S.get('side_title_sz', S['sec_sz']) if side else S['sec_sz']
        return para_h(title, sz, 276, before=S['sec_before'], after=S['sec_after'], width=width)

    if spec.get('style') == 'modern':
        side_secs = [s for s in spec['sections'] if s.get('col') == 'side']
        main_secs = [s for s in spec['sections'] if s.get('col') != 'side']
        side_w = SIDE_W - 2 * SIDE_PAD
        main_w = MAIN_W - 260
        side_h = sum(title_h(s['title'], side_w, side=True)
                     + lines_h(s.get('lines', []), side_w, S.get('side_line_sz', S['line_sz']), 264)
                     for s in side_secs) + 100
        main_h = sum(title_h(s['title'], main_w)
                     + entries_h(s.get('entries', []), main_w)
                     + lines_h(s.get('lines', []), main_w, S['line_sz'], S['line_spacing'])
                     for s in main_secs)
        total = header_h() + max(side_h, main_h) + 400   # 400≈双栏单元格上下 padding
    else:
        total = header_h()
        for sec in spec['sections']:
            total += title_h(sec['title'], usable_w)
            total += entries_h(sec.get('entries', []), usable_w)
            total += lines_h(sec.get('lines', []), usable_w, S['line_sz'], S['line_spacing'])
    return total / usable_h


def build_print_html(spec):
    """生成打印 HTML（浏览器 Ctrl+P → 另存为 PDF），与 docx 同一套式 token。"""
    S = STYLES[spec.get('style', 'classic')]
    pt = lambda half_points: '%.1fpt' % (half_points / 2)
    def entry_html(entry):
        role = ('<div class="role">%s</div>' % escape(entry['role'])) if entry.get('role') else ''
        blocks = ''
        for b in entry.get('blocks', []):
            if b.get('label'):
                blocks += '<div class="label">%s</div>' % escape(b['label'])
            for l in b.get('lines', []):
                blocks += '<div class="ln">%s</div>' % escape(l)
        time = ('<span class="time">%s</span>' % escape(entry['time'])) if entry.get('time') else ''
        return ('<div class="entry"><div class="eh"><span class="head">%s</span>%s</div>%s%s</div>'
                % (escape(entry['head']), time, role, blocks))
    def sec_html(sec):
        body = ''.join(entry_html(e) for e in sec.get('entries', [])) or \
            ''.join('<div class="ln">%s</div>' % escape(l) for l in sec.get('lines', []))
        return '<div class="sec"><div class="st">%s</div>%s</div>' % (escape(sec['title']), body)

    def sections_html():
        """modern 有侧栏章节时输出 .row/.side/.main 双栏结构（与 docx 版式一致）。"""
        if style == 'modern':
            side_secs = [s for s in spec['sections'] if s.get('col') == 'side']
            main_secs = [s for s in spec['sections'] if s.get('col') != 'side']
            if side_secs:
                return ('<div class="row"><div class="side">%s</div><div class="main">%s</div></div>'
                        % (''.join(sec_html(s) for s in side_secs),
                           ''.join(sec_html(s) for s in main_secs)))
            return ''.join(sec_html(s) for s in main_secs)
        return ''.join(sec_html(s) for s in spec['sections'])
    center = S['name_jc'] == 'center'
    style = spec.get('style', 'classic')
    html = '''<!DOCTYPE html><html lang="zh-CN"><head><meta charset="UTF-8"><title>简历</title>
<style>
@page{margin:16mm 15mm}
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:"Microsoft YaHei","Segoe UI",sans-serif;color:#26323E;font-size:%(line)s;line-height:1.5;-webkit-print-color-adjust:exact;print-color-adjust:exact}
.wrap{max-width:186mm;margin:0 auto;padding:12mm 0;background:#fff;text-align:%(jc)s}
.name{font-size:%(name)s;font-weight:700;color:#%(namec)s}
.tag{font-size:%(tag)s;color:#%(tagc)s;margin-top:2pt}
.ct{font-size:%(con)s;color:#%(conc)s;margin:3pt 0 4pt}
.rule{border:none;border-top:2.2pt solid #%(rulec)s;margin:2pt 0 10pt}
.st{font-size:%(sec)s;font-weight:700;color:#%(secc)s;border-bottom:1pt solid #%(secbd)s;border-bottom-width:1.4pt;padding-bottom:2pt;margin:11pt 0 5pt}
.eh{display:flex;justify-content:space-between;align-items:baseline;gap:8pt}
.head{font-size:%(head)s;font-weight:700;color:#%(headc)s}
.time{font-size:%(time)s;color:#%(timec)s}
.role{font-size:%(role)s;color:#%(rolec)s;margin-top:1pt}
.label{font-size:%(label)s;font-weight:700;color:#%(labelc)s;margin-top:4pt}
.ln{margin:2.2pt 0;text-align:%(ljc)s}
%(cols)s
</style></head><body><div class="wrap">%(header)s%(sections)s</div></body></html>''' % {
        'line': pt(S['line_sz']), 'jc': 'center' if center else 'left',
        'name': pt(S['name_sz']), 'namec': S['name_color'],
        'tag': pt(S['tagline_sz']), 'tagc': S['tagline_color'],
        'con': pt(S['contact_sz']), 'conc': S['contact_color'],
        'rulec': S['rule_color'], 'sec': pt(S['sec_sz']), 'secc': S['sec_color'],
        'secbd': S['sec_border'], 'head': pt(S['head_sz']), 'headc': S['head_color'],
        'time': pt(S['time_sz']), 'timec': S['time_color'],
        'role': pt(S['role_sz']), 'rolec': S['role_color'],
        'label': pt(S['label_sz']), 'labelc': S['label_color'],
        'ljc': S['jc_body'],
        'cols': ('.row{display:flex;gap:10pt;align-items:flex-start}.side{width:33%%;background:#%s;padding:6pt;border-radius:5pt}.side .st{border-bottom:none}.main{flex:1}' % S['side_bg']) if style == 'modern' else '',
        'header': ('<div class="name">%s</div>' % escape(spec['name']))
                  + ('<div class="tag">%s</div>' % escape(spec['tagline']) if spec.get('tagline') else '')
                  + ('<div class="ct">%s</div>' % escape('   |   '.join(spec.get('contact') or [])) if spec.get('contact') else '')
                  + '<div class="rule"></div>',
        'sections': sections_html(),
    }
    return html


def write_docx(xml, out_path):
    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', CONTENT_TYPES)
        z.writestr('_rels/.rels', RELS)
        z.writestr('word/_rels/document.xml.rels', DOC_RELS)
        z.writestr('word/styles.xml', STYLES_XML)
        z.writestr('word/document.xml', xml)


def verify(out_path, spec):
    """生成后自检：zip 完整、XML 可解析、关键文本命中。返回段落数。"""
    with zipfile.ZipFile(out_path) as z:
        if z.testzip() is not None:
            raise SystemExit('ERROR 生成自检失败：zip 校验不完整')
        xml_bytes = z.read('word/document.xml')
    root = ET.fromstring(xml_bytes)
    W = '{%s}' % W_NS
    paragraphs = [''.join(t.text or '' for t in p.iter(W + 't'))
                  for p in root.iter(W + 'p')]
    text = '\n'.join(paragraphs)
    checks = [spec['name'].strip()]
    for sec in spec['sections']:
        checks.append(sec['title'])
        for entry in sec.get('entries', []):
            checks.append(entry['head'])
    missing = [c for c in checks if c not in text]
    if missing:
        raise SystemExit('ERROR 生成自检失败：正文缺少 %r' % missing)
    return len(paragraphs)


def main():
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    parser = argparse.ArgumentParser(description='简历排版生成器（3 风格）')
    parser.add_argument('spec', help='简历 spec JSON 路径')
    parser.add_argument('-o', '--out', required=True, help='输出 .docx 路径')
    parser.add_argument('--style', choices=list(STYLES), default=None,
                        help='覆盖 spec 内的风格')
    parser.add_argument('--html', default=None, metavar='OUT_HTML',
                        help='同时输出打印 HTML（浏览器打开 Ctrl+P 可存为一致版式的 PDF）')
    args = parser.parse_args()

    with open(args.spec, encoding='utf-8-sig') as fh:
        spec = json.load(fh)
    if args.style:
        spec['style'] = args.style
    validate_spec(spec)
    if spec.get('style') not in STYLES:
        raise SystemExit('ERROR 未知风格 %r（可选 %s）' % (spec.get('style'), '/'.join(STYLES)))
    write_docx(build_xml(spec), args.out)
    paragraphs = verify(args.out, spec)
    pages = estimate_pages(spec)
    page_note = '约 %.1f 页' % pages
    if pages > 1.0:
        page_note += ' ⚠ 超过一页（估算），建议削减或换 minimal 风格'
    if args.html:
        with open(args.html, 'w', encoding='utf-8') as fh:
            fh.write(build_print_html(spec))
        print('OK %s（%s 风格，%d 段，%.1f KB，%s）' % (args.out, spec['style'], paragraphs,
              len(open(args.out, 'rb').read()) / 1024, page_note))
        print('OK 打印版：%s（浏览器打开 Ctrl+P → 另存为 PDF）' % args.html)
    else:
        print('OK %s（%s 风格，%d 段，%.1f KB，%s）' % (args.out, spec['style'], paragraphs,
              len(open(args.out, 'rb').read()) / 1024, page_note))


if __name__ == '__main__':
    main()
