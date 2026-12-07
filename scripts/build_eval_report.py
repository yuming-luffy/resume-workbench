#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""评估报告生成器 v2：把 REPORT JSON 注入 assets/eval-report.html，产出单文件报告。

用法：
    python build_eval_report.py <report.json> [-o <输出.html>] [--template <模板>] [--overwrite]

REPORT 字段（全部必填，除标注可空）：
    role        目标岗位，如 "Python 开发"
    date        评估日期 YYYY-MM-DD
    basis       适用基准说明，如 "在校生实习 / 校招技术岗简历"
    total       总分 0-100，必须等于 dims 之和
    grade       档位文字，如 "C+ 档"
    stats[4]    核心数字卡：{value, suffix, label, tone(warn|ok|bad|"")}
    dims[>=4]   维度：{name, score, max, paragraphs[](可含 <strong> 等行内标签), cite[](可空)}
    dimNote     柱状图下的说明
    verdict     一句话结论（可含行内标签）
    verdict2    好消息段落（可空）
    profile[[]] 画像表：[[字段, 内容], ...]
    jdCap       JD 表标题
    jd[]        {req, status(ok|weak|no), note}
    jdNote      对标表下的说明（可空）
    expect      {score, items[{label,delta}], note}
    issueCap    问题表标题
    issues[]    {id, pri(must|sugg|opt), loc, problem, fix}
    examples[]  {title, before, after, effect}（before/after 可含行内标签）
    actions[]   {when, text}
    gaps[]      待补充信息（可空，空则整块隐藏）
    sources[]   测评依据
    endNote / endNote2  尾页说明

校验（不过则退出码 2，不生成文件）：
    - 总分 == 各维度之和；每维 score<=max
    - stats 恰好 4 项；issues/examples/actions 字段齐全；枚举值合法
    - expect.score >= total

生成后自检（不过则退出码 3）：无 {{ 残留、无外链、必需挂载点齐全
"""
import argparse
import io
import json
import os
import re
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_TPL = os.path.join(HERE, '..', 'assets', 'eval-report.html')

REQUIRED_IDS = ['coverLine', 'coverMeta', 'stats', 'dimChart', 'dimLabels', 'dimNote',
                'verdict', 'verdict2', 'profile', 'jdCap', 'jdBody', 'jdNote', 'dimDetail',
                'expChart', 'expLabels', 'expNote', 'issueCap', 'issueBody', 'examples',
                'actions', 'gapCard', 'gaps', 'sources', 'endNote', 'endNote2']
START = '/*__REPORT_DATA_START__*/'
END = '/*__REPORT_DATA_END__*/'


def fail(code, msg):
    print('ERROR: ' + msg, file=sys.stderr)
    sys.exit(code)


def validate(r):
    for k in ('role', 'date', 'basis', 'grade', 'dimNote', 'verdict', 'jdCap',
              'issueCap', 'endNote'):
        if not str(r.get(k) or '').strip():
            fail(2, '缺少必填字段: %s' % k)

    try:
        total = int(r.get('total'))
    except (TypeError, ValueError):
        fail(2, 'total 必须是整数')
    if not 0 <= total <= 100:
        fail(2, 'total 需在 0-100 之间，当前 %s' % total)

    dims = r.get('dims') or []
    if len(dims) < 4:
        fail(2, 'dims 至少 4 项，当前 %d' % len(dims))
    s = 0
    for d in dims:
        if not str(d.get('name') or '').strip() or not d.get('paragraphs'):
            fail(2, '维度「%s」缺少 name 或 paragraphs' % d.get('name', '?'))
        try:
            sc, mx = int(d['score']), int(d['max'])
        except (KeyError, TypeError, ValueError):
            fail(2, 'dims 每项需含整数 score / max')
        if sc < 0 or mx <= 0 or sc > mx:
            fail(2, '维度「%s」分值越界: %s/%s' % (d.get('name', '?'), sc, mx))
        s += sc
    if s != total:
        fail(2, '维度合计 %d ≠ 总分 %d，报告会自相矛盾' % (s, total))

    stats = r.get('stats') or []
    if len(stats) != 4:
        fail(2, 'stats 必须恰好 4 项，当前 %d' % len(stats))
    for st in stats:
        if st.get('tone') not in ('', 'warn', 'ok', 'bad', None):
            fail(2, 'stats.tone 非法: %s' % st.get('tone'))

    for j in r.get('jd') or []:
        if j.get('status') not in ('ok', 'weak', 'no'):
            fail(2, 'jd 状态非法: %s（只能是 ok/weak/no）' % j.get('status'))
    if not r.get('jd'):
        fail(2, 'jd 至少 1 项')

    pr = r.get('profile') or []
    if not pr or any(not (isinstance(x, list) and len(x) == 2) for x in pr):
        fail(2, 'profile 需为 [[字段, 内容], ...] 且非空')

    for it in r.get('issues') or []:
        if it.get('pri') not in ('must', 'sugg', 'opt'):
            fail(2, 'issue %s 的 pri 非法: %s' % (it.get('id'), it.get('pri')))
        for f in ('id', 'loc', 'problem', 'fix'):
            if not str(it.get(f) or '').strip():
                fail(2, 'issue %s 缺少字段 %s' % (it.get('id', '?'), f))
    if not r.get('issues'):
        fail(2, 'issues 不能为空')

    for ex in r.get('examples') or []:
        for f in ('title', 'before', 'after'):
            if not str(ex.get(f) or '').strip():
                fail(2, '示例「%s」缺少 %s' % (ex.get('title', '?'), f))

    for a in r.get('actions') or []:
        if not str(a.get('when') or '').strip() or not str(a.get('text') or '').strip():
            fail(2, 'actions 每项需含 when / text')
    if not r.get('actions'):
        fail(2, 'actions 不能为空')

    exp = r.get('expect') or {}
    try:
        fs = int(exp.get('score'))
    except (TypeError, ValueError):
        fail(2, 'expect.score 必须是整数')
    if fs < total:
        fail(2, 'expect.score(%d) 不应低于当前总分(%d)' % (fs, total))
    if fs > 100:
        fail(2, 'expect.score 不能超过 100')

    if not r.get('sources'):
        fail(2, 'sources 至少 1 条')


def build(json_path, out_path, tpl_path, overwrite):
    r = json.load(io.open(json_path, encoding='utf-8'))
    validate(r)

    html = io.open(tpl_path, encoding='utf-8').read()
    i, j = html.find(START), html.find(END)
    if i < 0 or j < 0 or j < i:
        fail(2, '模板缺少 __REPORT_DATA_START__/END__ 标记')

    # 安全注入：< 转义后仍是合法 JS 字符串（\u003c === "<"），可防 </script> 截断
    payload = json.dumps(r, ensure_ascii=False, indent=2).replace('<', '\\u003c')
    block = START + '\nconst REPORT = ' + payload + ';\n' + END
    html = html[:i] + block + html[j + len(END):]

    if not overwrite and os.path.exists(out_path):
        stem, ext = os.path.splitext(out_path)
        out_path = '%s-%s%s' % (stem, time.strftime('%H%M'), ext)
        print('NOTE: 目标已存在，改写为 %s' % os.path.basename(out_path))

    d = os.path.dirname(os.path.abspath(out_path))
    if d and not os.path.isdir(d):
        os.makedirs(d)
    io.open(out_path, 'w', encoding='utf-8', newline='\n').write(html)

    out = io.open(out_path, encoding='utf-8').read()
    problems = []
    if '{{' in out:
        problems.append('存在 {{ 占位符残留')
    if re.search(r'https?://', out):
        problems.append('存在外部链接引用')
    for eid in REQUIRED_IDS:
        if 'id="%s"' % eid not in out:
            problems.append('缺少挂载点 #%s' % eid)
    if problems:
        print('ERROR: 输出自检失败: ' + '; '.join(problems), file=sys.stderr)
        sys.exit(3)

    print('OK %s  (%d bytes, %d 维, %d 项问题, %d 组示例, %d 条行动)' % (
        out_path, os.path.getsize(out_path), len(r['dims']), len(r['issues']),
        len(r.get('examples') or []), len(r['actions'])))
    return out_path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('report_json')
    ap.add_argument('-o', '--out', default='')
    ap.add_argument('--template', default=DEFAULT_TPL)
    ap.add_argument('--overwrite', action='store_true')
    a = ap.parse_args()
    if not os.path.isfile(a.report_json):
        fail(2, '找不到 report json: %s' % a.report_json)
    if not a.out:
        r = json.load(io.open(a.report_json, encoding='utf-8'))
        safe = re.sub(r'[\\/:*?"<>|]', '-', str(r.get('role', '简历')))
        a.out = '简历评估报告-%s-%s.html' % (safe, str(r.get('date') or time.strftime('%Y-%m-%d'))[:10])
    build(a.report_json, a.out, a.template, a.overwrite)


if __name__ == '__main__':
    main()