#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""resume-workbench 包内自检：校验器 / 生成器 / 回写 / 工作台样式一致性。

用法：python selftest.py   （无参数，全部用临时目录，不污染包目录）
依赖：纯标准库。任何一项失败即非零退出。
"""
import importlib.util
import json
import os
import re
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W = '{%s}' % W_NS

sys.stdout.reconfigure(encoding='utf-8', errors='replace')
passed, failed = 0, []


def check(name, cond, detail=''):
    global passed
    if cond:
        passed += 1
        print('  PASS %s' % name)
    else:
        failed.append(name)
        print('  FAIL %s  %s' % (name, detail))


def load(name):
    spec = importlib.util.spec_from_file_location(name.replace('.py', ''), os.path.join(HERE, name))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


vr = load('validate_review.py')
dt = load('docx_tools.py')
bd = load('build_docx_resume.py')

# ============================================================
print('== 1. 隐私正则（防误伤 + 不漏杀）==')
red = vr.without_private('邮箱：zhangsan@qq.com\n绩点：3.8/4.0\n我做了Vue项目\n微信：wxid_abc\n电话 023-62481234')
check('整行隐私隐藏(邮箱)', red.split('\n')[0] == vr.REMOVED)
check('绩点带冒号隐藏', red.split('\n')[1] == vr.REMOVED)
check('正常行保留', red.split('\n')[2] == '我做了Vue项目')
check('微信带冒号隐藏', vr.REMOVED in red.split('\n')[3])
red2 = vr.without_private('接入微信登录，服务500+同学\n负责微信公众号运营\n绩点 3.6/4.0\n熟悉 GPA 计算方式\n接入了手机号绑定功能')
check('微信登录不误伤', '微信登录' in red2.split('\n')[0])
check('微信公众号不误伤', '微信公众号' in red2.split('\n')[1])
check('绩点空格+数字仍隐藏', vr.REMOVED in red2.split('\n')[2])
check('GPA 一词不误伤', 'GPA 计算方式' in red2.split('\n')[3])
check('手机号绑定不误伤', '手机号绑定' in red2.split('\n')[4])
red3 = vr.without_private('主修课程：C语言程序设计(95)、现代信息网络(93)\n本学期主修课程：数据结构(94)、算法(91)\n专业成绩：年级前10%')
check('主修课程整行隐藏', red3.split('\n')[0] == vr.REMOVED)
check('主修课程行内隐藏', vr.REMOVED in red3.split('\n')[1] and '数据结构' not in red3.split('\n')[1])
check('专业成绩排名保留', '年级前10%' in red3.split('\n')[2])

# ============================================================
print('== 2. 校验器：契约与防火墙 ==')
RESUME = '\n'.join([
    '张三 | 某大学计算机 大三', '电话：13800138000', '项目经历',
    '校园二手交易平台 · 前端负责人（2025.03-2025.09）',
    '使用Vue开发商品发布功能，服务500+用户',
    '微信小程序版本同步上线',
])
JD = '\n'.join(['1. 熟悉Vue框架开发', '2. 有Web项目上线经验', '3. 加分：开源贡献'])


def base_pkg(**kw):
    pkg = {'mode': 'revise', 'skills': ['light_edit'], 'content': RESUME, 'jd': JD,
           'role': '前端实习生', 'supplement': '', 'sources': {}, 'interview_score': None,
           'model_output': {'requirements': [], 'changes': [], 'questions': []}}
    pkg.update(kw)
    return pkg


def run(changes, **kw):
    p = base_pkg(**kw)
    p['model_output'] = {'requirements': [], 'changes': changes, 'questions': []}
    return vr.validate_package(p, p['model_output'])


r, d = run([{'action': 'replace', 'line': 4, 'priority': 'must', 'after': '使用Vue开发商品发布与聊天功能，服务500+用户',
             'reason': '补齐功能',
             'evidence': [{'source': 'resume', 'quote': '使用Vue开发商品发布功能，服务500+用户'}]}])
check('replace 通过', len(r['changes']) == 1 and r['changes'][0]['priority'] == 'must')
r, d2 = run([{'action': 'replace', 'line': 5, 'after': '夸大：服务50000+用户', 'reason': 'x',
              'evidence': [{'source': 'resume', 'quote': '微信小程序版本同步上线'}]}])
check('量化无据拦截(replace)', len(d2) == 1 and '量化' in d2[0]['why'])
r, d3 = run([{'action': 'delete', 'line': 5, 'reason': '删除无法核实的宣传行',
              'evidence': [{'source': 'resume', 'quote': '微信小程序版本同步上线'}]}])
check('delete 通过', len(r['changes']) == 1 and r['changes'][0]['action'] == 'delete')
r, d4 = run([{'action': 'insert', 'line': 3, 'after': 'GitHub 开源项目 star 1200', 'reason': '补充',
              'evidence': [{'source': 'supplement', 'quote': 'GitHub star 1200'}]},
             {'action': 'insert', 'line': 3, 'after': '虚构：star 9999', 'reason': 'x',
              'evidence': [{'source': 'supplement', 'quote': 'GitHub star 1200'}]},
             {'action': 'insert', 'line': 1, 'after': '插在隐私行后', 'reason': 'x',
              'evidence': [{'source': 'resume', 'quote': '项目经历'}]}],
            supplement='GitHub star 1200')
check('insert 合法通过', sum(1 for c in r['changes'] if c['action'] == 'insert' and c['line'] == 3) == 1)
check('insert 无据拦截', any('量化' in x['why'] for x in d4))
check('insert 隐私行锚点拦截', any('锚点' in x['why'] for x in d4))
r, d5 = run([{'action': 'move', 'line': 4, 'to': 2, 'reason': '相关项目前移', 'after': '',
              'evidence': [{'source': 'resume', 'quote': '校园二手交易平台 · 前端负责人（2025.03-2025.09）'}]}])
check('move 通过(带 to)', len(r['changes']) == 1 and r['changes'][0]['to'] == 2)
_, d6 = run([{'action': 'move', 'line': 4, 'reason': '缺 to', 'after': '',
              'evidence': [{'source': 'resume', 'quote': '校园二手交易平台 · 前端负责人（2025.03-2025.09）'}]}])
check('move 缺 to 拦截', any('起止行' in x['why'] for x in d6))
_, d7 = run([{'action': 'replace', 'line': 4, 'after': '甲', 'reason': 'x',
              'evidence': [{'source': 'resume', 'quote': '使用Vue开发商品发布功能'}]},
             {'action': 'delete', 'line': 4, 'reason': 'x',
              'evidence': [{'source': 'resume', 'quote': '使用Vue开发商品发布功能'}]}])
check('同行双动作拦截', len(d7) == 1 and '多个动作' in d7[0]['why'])
r9, d9 = run([{'action': 'replace', 'line': 4, 'after': '使用Vue开发商品发布与聊天功能，服务500+用户',
               'reason': '补齐功能',
               'evidence': [{'source': 'resume', 'quote': '使用Vue开发商品发布功能，服务500+用户'}]}],
             skills=['experience'])
check('未启用light_edit建议显式拦截', len(r9['changes']) == 0 and len(d9) == 1 and 'light_edit' in d9[0]['why'])
# 结构级错误
try:
    vr.validate_package(base_pkg(), {'requirements': [], 'changes': [
        {'action': 'hack', 'line': 4, 'after': 'x', 'reason': 'x',
         'evidence': [{'source': 'resume', 'quote': '项目经历'}]}], 'questions': []})
    check('非法 action 拒绝', False)
except vr.Invalid:
    check('非法 action 拒绝', True)

# ============================================================
print('== 3. 生成器：结构 / 一页估算 / HTML / spec 校验 ==')
SPEC = {
    'style': 'classic', 'name': '张三', 'tagline': '求职意向：前端实习生',
    'contact': ['13800138000', 'zhangsan@qq.com'],
    'sections': [
        {'title': '项目经历', 'col': 'main', 'entries': [
            {'head': '校园二手交易平台', 'time': '2025.03-2025.09', 'role': '前端负责人',
             'blocks': [{'label': '核心贡献', 'lines': ['使用Vue开发商品发布功能，服务500+用户']}]},
        ]},
        {'title': '相关技能', 'col': 'side', 'lines': ['Vue / 微信小程序 / H3C']},
    ],
}
tmpdir = tempfile.mkdtemp(prefix='rw_selftest_')
for style in ('classic', 'modern', 'minimal'):
    out = os.path.join(tmpdir, 'gen_%s.docx' % style)
    spec = dict(SPEC, style=style)
    bd.write_docx(bd.build_xml(spec), out)
    n = bd.verify(out, spec)
    check('%s 生成+验证(%d段)' % (style, n), n > 4)
    with zipfile.ZipFile(out) as z:
        root = ET.fromstring(z.read('word/document.xml'))
        check('%s zip/XML 合法' % style, z.testzip() is None)
        if style == 'modern':
            check('modern 双栏表格', len(root.findall('.//' + W + 'tc')) == 2)
        else:
            check('%s 无表格' % style, len(root.findall('.//' + W + 'tbl')) == 0)
pages = bd.estimate_pages(dict(SPEC, style='classic'))
check('一页估算合理(单条目≈≤1页)', 0.1 <= pages <= 1.0, '%.2f' % pages)
big = dict(SPEC, style='classic', sections=SPEC['sections'] * 6)
check('一页估算能报超页(×6)', bd.estimate_pages(big) > 1.0)
pages_modern = bd.estimate_pages(dict(SPEC, style='modern'))
check('双栏一页估算合理', 0.1 <= pages_modern <= 1.0, '%.2f' % pages_modern)
big_modern = dict(SPEC, style='modern',
                  sections=[dict(SPEC['sections'][0], entries=SPEC['sections'][0]['entries'] * 12),
                            SPEC['sections'][1]])
check('双栏超页可报', bd.estimate_pages(big_modern) > 1.0)
html_out = os.path.join(tmpdir, 'print.html')
with open(html_out, 'w', encoding='utf-8') as fh:
    fh.write(bd.build_print_html(dict(SPEC, style='modern')))
html = open(html_out, encoding='utf-8').read()
check('打印版含姓名/章节/时间', '张三' in html and '项目经历' in html and '2025.03' in html and 'EFF6FF' in html)
row_pos = html.find('<div class="row">')
side_pos = html.find('<div class="side">')
main_pos = html.find('<div class="main">')
check('打印版双栏结构(修复验证)', row_pos > -1 and 0 < side_pos < main_pos and row_pos < side_pos)
check('双栏章节归位', html.find('相关技能', side_pos) > -1 and html.find('相关技能', side_pos) < html.find('项目经历', main_pos))
bad = json.loads(json.dumps(SPEC))
bad['sections'][0]['entries'][0].pop('head')
try:
    bd.validate_spec(bad)
    check('缺 head 拒绝', False)
except SystemExit:
    check('缺 head 拒绝', True)

# ============================================================
print('== 4. docx 回写：tab 保留 / 漂移阻断 / delete/insert/move ==')
src = os.path.join(tmpdir, 'src.docx')
bd.write_docx(bd.build_xml(dict(SPEC, style='classic')), src)
lines = dt.extract_lines(src)
head_line = next(i for i, l in enumerate(lines) if '校园二手交易平台' in l)
new_head = '校园二手平台（改）2025.03-2025.09'
manifest = {'applied': [
    {'action': 'replace', 'line': head_line, 'before': lines[head_line], 'after': new_head},
]}
out = os.path.join(tmpdir, 'out1.docx')
count, report, skipped, total = dt.apply_adoption(src, manifest, out)
check('replace 回写计数', count == 1 and not skipped)
with zipfile.ZipFile(out) as z:
    root = ET.fromstring(z.read('word/document.xml'))
    paras = list(root.iter(W + 'p'))
    target = next(p for p in paras if '校园二手平台（改）' in ''.join(t.text or '' for t in p.iter(W + 't')))
    run_tabs = sum(1 for r in target.findall(W + 'r') for _ in r.findall(W + 'tab'))
    texts = [t.text or '' for t in target.iter(W + 't')]
    check('tab 右对齐时间保留', run_tabs == 1 and texts == ['校园二手平台（改）', '2025.03-2025.09'],
          str(texts))
    body = root.find(W + 'body')
    children = list(body)
    check('sectPr 仍在最后', children[-1].tag == W + 'sectPr')
# 漂移阻断
drift_manifest = {'applied': [
    {'action': 'replace', 'line': head_line, 'before': '已经被用户改过的原文', 'after': '不应写入'},
]}
out2 = os.path.join(tmpdir, 'out2.docx')
count2, _, skipped2, _ = dt.apply_adoption(src, drift_manifest, out2)
check('漂移默认阻断', count2 == 0 and len(skipped2) == 1 and '漂移' in skipped2[0])
out2b = os.path.join(tmpdir, 'out2f.docx')
count2f, _, skipped2f, _ = dt.apply_adoption(src, drift_manifest, out2b, force=True)
check('--force 才强写', count2f == 1 and not skipped2f)
# delete / insert / move
skill_line = next(i for i, l in enumerate(lines) if 'Vue / 微信小程序' in l)
sec_line = next(i for i, l in enumerate(lines) if l == '相关技能')
manifest3 = {'applied': [
    {'action': 'insert', 'line': head_line, 'before': '', 'after': '插入的说明行'},
    {'action': 'delete', 'line': skill_line, 'before': lines[skill_line], 'after': ''},
    {'action': 'move', 'line': sec_line, 'to': head_line, 'before': lines[sec_line], 'after': ''},
]}
out3 = os.path.join(tmpdir, 'out3.docx')
count3, report3, skipped3, _ = dt.apply_adoption(src, manifest3, out3)
check('delete/insert/move 全应用', count3 == 3 and not skipped3, str(skipped3))
new_lines = dt.extract_lines(out3)
pos = lambda frag: next((i for i, l in enumerate(new_lines) if frag in l), -1)
check('插入行就位(锚点后)', '插入的说明行' in new_lines and pos('插入的说明行') < pos('使用Vue开发'))
check('技能行已删除', 'Vue / 微信小程序' not in new_lines)
check('相关技能已移动', '相关技能' in new_lines and (pos('相关技能') < pos('核心贡献') or pos('核心贡献') == -1))
with zipfile.ZipFile(out3) as z:
    root3 = ET.fromstring(z.read('word/document.xml'))
    check('sectPr 顺序仍合法', list(root3.find(W + 'body'))[-1].tag == W + 'sectPr')
# 同锚点多行块移动：docx 回写与工作台语义对齐（FIFO）
t_anchor = next(i for i, l in enumerate(lines) if l.startswith('求职意向'))
sec_line2 = next(i for i, l in enumerate(lines) if l == '相关技能')
skill_line2 = next(i for i, l in enumerate(lines) if 'Vue / 微信小程序' in l)
manifest4 = {'applied': [
    {'action': 'move', 'line': sec_line2, 'to': t_anchor, 'before': lines[sec_line2], 'after': ''},
    {'action': 'move', 'line': skill_line2, 'to': t_anchor, 'before': lines[skill_line2], 'after': ''},
]}
out4 = os.path.join(tmpdir, 'out4.docx')
count4, _, skipped4, _ = dt.apply_adoption(src, manifest4, out4)
new_lines4 = dt.extract_lines(out4)
t_pos4 = next(i for i, l in enumerate(new_lines4) if l.startswith('求职意向'))
check('同锚点多行移动FIFO(与工作台一致)', count4 == 2 and not skipped4
      and new_lines4[t_pos4 + 1] == '相关技能' and new_lines4[t_pos4 + 2] == 'Vue / 微信小程序 / H3C',
      str(new_lines4[:t_pos4 + 4]))
manifest5 = {'applied': [{'action': 'replace', 'line': True, 'before': lines[1], 'after': '不应写入'}]}
out5 = os.path.join(tmpdir, 'out5.docx')
count5, _, skipped5, _ = dt.apply_adoption(src, manifest5, out5)
check('bool行号拒绝', count5 == 0 and len(skipped5) == 1)

# ============================================================
print('== 5. 工作台/Python 样式 token 一致性 ==')
html_src = open(os.path.join(HERE, '..', 'assets', 'workbench.html'), encoding='utf-8').read()
KEY_MAP = [('name_sz', 'nameSz'), ('tagline_sz', 'tagSz'), ('contact_sz', 'conSz'),
           ('sec_sz', 'secSz'), ('head_sz', 'headSz'), ('time_sz', 'timeSz'),
           ('role_sz', 'roleSz'), ('label_sz', 'labelSz'), ('line_sz', 'lineSz')]
for style in ('classic', 'modern', 'minimal'):
    block = re.search(r'%s:\{(.*?)\}' % style, html_src, re.S)
    if not block:
        check('%s JS 样式块存在' % style, False)
        continue
    block = block.group(1)
    mismatches = []
    for py_key, js_key in KEY_MAP:
        m = re.search(r'%s:(\d+)' % js_key, block)
        if not m or int(m.group(1)) != bd.STYLES[style][py_key]:
            mismatches.append('%s(%s=%s JS %s)' % (py_key, bd.STYLES[style][py_key],
                                                   js_key, m.group(1) if m else '缺失'))
    check('%s 样式 token 一致' % style, not mismatches, '; '.join(mismatches))
mism_color = bd.STYLES['modern']['side_bg'] not in html_src
check('modern sideBg 颜色一致', not mism_color)

print()
print('总计: %d 通过, %d 失败' % (passed, len(failed)))
if failed:
    print('失败项: %s' % '; '.join(failed))
    sys.exit(1)
print('ALL SELFTEST PASSED')
