#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""简历评审校验器（证据防火墙 + 隐私脱敏）。

子命令：
  validate : 校验一份评审包 JSON（模型产出的修改建议必须逐条有原文证据，
             量化成果必须能在证据中找到，行号必须真实存在，联系方式自动脱敏）。
  redact   : 对任意文本做隐私脱敏（手机号/邮箱/身份证/住址/绩点/成绩单等）。

变化建议支持四种动作（action，缺省 replace）：
  replace  line 命中行替换；line=null 表示追加到文末（向后兼容）
  delete   line 命中行删除
  insert   line 为插入锚点（在该行之后插入 after）
  move     line 起始行，to 目标行（移到该行之后）
另支持 priority 分级：must（必改）/ suggested（建议，缺省）/ optional（可选）。

纯标准库实现，无第三方依赖。输出文件均为 UTF-8。
"""
import argparse
import json
import re
import sys
from unicodedata import normalize

REMOVED = '[已隐藏]'
SCORE_FIELDS = ('relevance', 'structure', 'evidence', 'clarity')

PRIVATE_LINE = re.compile(
    r'^\s*(?:(?:手机|电话|邮箱|电子邮件|联系方式|身份证|住址|通讯地址|微信|QQ|学号|姓名|联系人|联系地址|'
    r'主修课程|专业课程|核心课程|课程成绩|课程名称|成绩单|平均分|平均绩点|绩点|加权平均分|学分|'
    r'e-?mail|address|telephone|phone|mobile|contact|name|student\s*id|gpa|transcript|grades?)\s*[:：]|'
    r'(?:\+?\d[\d\s()\-]{6,}\d)\s*$)', re.I
)
# 隐私内容分三类匹配，避免“微信登录/GPA 提升”这类正文词被误伤：
# 1) 无需冒号的强特征：邮箱 / 手机号 / 座机 / 身份证 / URL / API key / 国际电话格式
CONTACT_STRONG = (
    r'[\w.+-]+\s*@\s*[\w.-]+\.[a-z]{2,}'
    r'|(?<!\w)(?:\+?86[\s.-]?)?1[3-9](?:[\s.-]?\d){9}(?!\w)'
    r'|(?<!\d)(?:\(?0\d{2,3}\)?[\s-]?\d{7,8}|\d{17}[0-9Xx])(?!\d)'
    r'|(?:https?://|www\.)[^\s，。；;|]+'
    r'|(?<!\w)(?:sk-[\w.-]{12,}|eyJ[\w.-]{20,})'
    r'|(?<!\w)\+?\d{1,3}[-. ]?\(\d{2,4}\)[-. ]?\d{3,4}[-. ]?\d{3,4}(?!\w)'
    r'|(?<!\w)\d{3}[-. ]\d{3}[-. ]\d{4}(?!\w)'
)
# 2) 标签键值：必须出现冒号才视为联系方式（“微信：abc”隐藏，“微信登录”保留）
CONTACT_KV = (
    r'(?:微信|WeChat|QQ|住址|通讯地址|身份证号|学号|姓名|联系人|联系地址|主修课程|专业课程|核心课程|课程成绩|课程名称|成绩单'
    r'|平均分|学分|GPA|transcript|student\s*id)\s*[:：]\s*[^，。；;\n]+'
)
# 3) 绩点/成绩数值：冒号或“空格+数字”两种写法都算（“绩点 3.8/4.0”仍是隐私）
CONTACT_SCORE = (
    r'(?:平均绩点|加权平均分|平均分|绩点|GPA)\s*(?:[:：]\s*|\s+)[\d.]+(?:\s*/\s*[\d.]+)?'
)
CONTACT = re.compile('%s|%s|%s' % (CONTACT_STRONG, CONTACT_KV, CONTACT_SCORE), re.I)
ACCOMPLISHMENT = re.compile(
    r'\d+(?:[.,]\d+)?(?:\s*(?:[%％]|倍|万元|元|人|用户|次|项|条|秒|毫秒|小时|天|年|月))?'
    r'|负责全盘|独立主导|带领团队|全栈开发|国家级|省级|一等奖|二等奖|三等奖|'
    r'已上线|成功上线|正式上线|拿到录用|获得录用|熟练掌握|精通|商业化|生产环境'
)

VALID_SKILLS = ('experience', 'jd_check', 'light_edit')
VALID_MODES = ('generate', 'revise')
VALID_KINDS = ('required', 'other', 'uncertain')
VALID_ACTIONS = ('replace', 'delete', 'insert', 'move')
VALID_PRIORITY = ('must', 'suggested', 'optional')
PRACTICE_PREFIX = '练习：'


class Invalid(Exception):
    """输入文件结构或前置条件不满足，属可修复错误。"""


def without_private(value):
    return '\n'.join(
        REMOVED if PRIVATE_LINE.search(normalize('NFKC', line)) else CONTACT.sub(REMOVED, normalize('NFKC', line))
        for line in value.split('\n')
    )


def numbered_lines(text):
    """与原系统一致：编号为整行 split 的下标，空行不出现在编号表里。"""
    return {str(index): line for index, line in enumerate(text.split('\n')) if line.strip()}


def clean(text):
    return text.replace('\r\n', '\n').replace('\r', '\n').strip()


def _need(cond, message):
    if not cond:
        raise Invalid(message)


def _check_str(value, name, maxlen, minlen=0):
    _need(isinstance(value, str) and minlen <= len(value.strip()) <= maxlen,
          '%s 必须是 %d-%d 个字符的字符串' % (name, minlen, maxlen))
    return value


def _is_index(value):
    return isinstance(value, int) and not isinstance(value, bool) and value >= 0


def validate_structure(raw):
    """替代 pydantic：对模型输出做同强度的结构校验（含 action/to/priority）。"""
    _need(isinstance(raw, dict), 'model_output 必须是 JSON 对象')
    out = {}
    items = raw.get('requirements', [])
    _need(isinstance(items, list) and len(items) <= 180, 'requirements 必须是不超过 180 项的数组')
    out['requirements'] = items
    items = raw.get('changes', [])
    _need(isinstance(items, list) and len(items) <= 24, 'changes 必须是不超过 24 项的数组')
    out['changes'] = items
    items = raw.get('questions', [])
    _need(isinstance(items, list) and len(items) <= 6, 'questions 必须是不超过 6 项的数组')
    out['questions'] = items
    for item in out['requirements']:
        _need(isinstance(item, dict), 'requirement 必须是对象')
        _need(_is_index(item.get('line')), 'requirement.line 必须是非负整数')
        _need(item.get('kind') in VALID_KINDS, 'requirement.kind 取值无效')
        _check_str(item.get('quote', ''), 'requirement.quote', 180)
    for item in out['changes']:
        _need(isinstance(item, dict), 'change 必须是对象')
        action = item.get('action', 'replace')
        _need(action in VALID_ACTIONS, 'change.action 取值无效（%s）' % '/'.join(VALID_ACTIONS))
        item['action'] = action
        line = item.get('line')
        _need(line is None or _is_index(line), 'change.line 必须是非负整数或 null')
        _need(item.get('to') is None or _is_index(item.get('to')), 'change.to 必须是非负整数或省略')
        _need(item.get('priority', 'suggested') in VALID_PRIORITY,
               'change.priority 取值无效（must/suggested/optional）')
        item['priority'] = item.get('priority', 'suggested')
        if action in ('delete', 'move'):
            _check_str(item.get('after', ''), 'change.after', 360)      # 这两类不动文字，after 可为空/省略
        else:
            _check_str(item.get('after'), 'change.after', 360, 1)
        item['after'] = item.get('after', '') if action in ('delete', 'move') else item['after']
        _check_str(item.get('reason'), 'change.reason', 220, 1)
        refs = item.get('evidence')
        _need(isinstance(refs, list) and 1 <= len(refs) <= 4, 'change.evidence 必须是 1-4 项')
        for ref in refs:
            _need(isinstance(ref, dict), 'evidence 条目必须是对象')
            _check_str(ref.get('source'), 'evidence.source', 50, 1)
            _check_str(ref.get('quote'), 'evidence.quote', 180, 2)
    for item in out['questions']:
        _check_str(item, 'question', 200, 1)
    return out


def load_package(path):
    with open(path, encoding='utf-8-sig') as handle:
        data = json.load(handle)
    _need(isinstance(data, dict), '评审包必须是 JSON 对象')
    mode = data.get('mode')
    _need(mode in VALID_MODES, 'mode 必须是 generate 或 revise')
    skills = data.get('skills')
    _need(isinstance(skills, list) and 1 <= len(skills) <= 3
          and all(name in VALID_SKILLS for name in skills), 'skills 取值无效')
    _need(len(set(skills)) == len(skills), '技能选择重复')
    content, jd = clean(data.get('content', '')), clean(data.get('jd', ''))
    if mode == 'revise':
        _need(bool(content), '修订模式需要先填写或导入原简历')
    if mode == 'generate':
        _need(not content and 'experience' in skills, '生成模式需要空白简历并启用经历整理')
    sources = data.get('sources') or {}
    _need(isinstance(sources, dict) and len(sources) <= 12, 'sources 必须是不超过 12 项的对象')
    for key, value in sources.items():
        _need(isinstance(value, dict) and isinstance(value.get('text'), str)
              and value.get('kind') in ('material', 'practice', 'feedback'),
              '素材 %s 需要含 kind(material/practice/feedback) 与 text' % key)
    data.update(mode=mode, skills=skills, content=content, jd=jd, sources=sources,
                supplement=clean(data.get('supplement', '')))
    score = data.get('interview_score')
    _need(score is None or (isinstance(score, (int, float)) and not isinstance(score, bool)
          and 0 <= score <= 100), 'interview_score 必须是 0-100 或 null')
    return data


def _verify_evidence(item, evidence, dropped):
    """证据逐条校验，返回 refs；未命中则记 dropped 并返回 None。"""
    refs = []
    for ref in item['evidence']:
        if ref['source'] not in evidence:
            dropped.append({'kind': 'change', 'why': '证据来源 %s 不存在' % ref['source'], 'item': item})
            return None
        ref_quote = normalize('NFKC', ref['quote'])
        if REMOVED in ref_quote or ref_quote not in evidence[ref['source']]:
            dropped.append({'kind': 'change', 'why': '证据引用未命中素材原文', 'item': item})
            return None
        refs.append({'source': ref['source'], 'quote': ref_quote})
    return refs


def validate_package(package, raw_output):
    """核心防火墙：按 action 分派校验。返回 (result, dropped)。"""
    mode, skills = package['mode'], package['skills']
    content, jd = package['content'], package['jd']
    resume, jd_redacted = without_private(content), without_private(jd)
    resume_lines, jd_lines = numbered_lines(resume), numbered_lines(jd_redacted)
    _need(len(jd_lines) <= 180, '岗位 JD 最多支持 180 行')
    score = package.get('interview_score')
    evidence = {'resume': resume, 'supplement': without_private(package.get('supplement', ''))}
    practice_texts = {}
    for source_id, item in package['sources'].items():
        text = without_private(item['text'])
        if item['kind'] == 'feedback':
            continue
        evidence[source_id] = text
        if item['kind'] == 'practice':
            practice_texts[source_id] = text
    structured = validate_structure(raw_output)
    dropped = []

    if not any(value.replace(REMOVED, '').strip() for value in evidence.values()):
        return ({'keep_original': False, 'interview_score': score, 'requirements': [],
                 'changes': [], 'questions': ['请补充一段项目、竞赛或实践经历，包括你负责的工作和实际成果。']}, dropped)

    # JD 硬性要求核对
    requirements = []
    for item in structured['requirements']:
        if str(item['line']) not in jd_lines:
            dropped.append({'kind': 'requirement', 'why': '行号不在 JD 编号表内', 'item': item})
            continue
        supported = item['kind'] == 'required' and bool(item['quote']) and any(
            item['quote'] in line and REMOVED not in line for line in resume_lines.values())
        requirements.append({
            'line': item['line'], 'text': jd_lines[str(item['line'])], 'kind': item['kind'],
            'evidence': item['quote'] if supported else '',
        })
    hard = [item for item in requirements if item['kind'] == 'required']
    keep = (mode == 'revise' and 'jd_check' in skills and score is not None and score >= 80
            and bool(hard) and len(requirements) == len(jd_lines)
            and {str(item['line']) for item in requirements} == set(jd_lines)
            and all(item['kind'] != 'uncertain' for item in requirements)
            and all(item['evidence'] for item in hard))

    changes = []
    original = content.split('\n')
    seen = set()
    if not keep and (mode == 'generate' or 'light_edit' in skills):
        for item in structured['changes']:
            action, line, after = item['action'], item['line'], item['after']
            # ---- 行号合法性（按动作分派）----
            if action == 'insert':
                if line is None or str(line) not in resume_lines or REMOVED in resume_lines[str(line)]:
                    dropped.append({'kind': 'change', 'why': '插入锚点无效（行不存在或为隐私行）', 'item': item})
                    continue
            elif action == 'move':
                to = item.get('to')
                if (line is None or str(line) not in resume_lines
                        or REMOVED in resume_lines[str(line)]
                        or to is None or str(to) not in resume_lines or to == line):
                    dropped.append({'kind': 'change', 'why': '移动的起止行无效或相同', 'item': item})
                    continue
            elif action == 'delete':
                if line is None or str(line) not in resume_lines or REMOVED in resume_lines[str(line)]:
                    dropped.append({'kind': 'change', 'why': '删除目标行无效或为隐私行', 'item': item})
                    continue
            else:  # replace
                if line is not None and (
                        mode == 'generate' or line in seen
                        or str(line) not in resume_lines
                        or REMOVED in resume_lines[str(line)]
                        or after == original[line].strip()):
                    dropped.append({'kind': 'change', 'why': '行号无效、重复或修改后无变化', 'item': item})
                    continue
            # 每个物理行最多一个动作
            if action in ('replace', 'delete', 'move') and line is not None:
                if line in seen:
                    dropped.append({'kind': 'change', 'why': '同一行出现多个动作', 'item': item})
                    continue
            # ---- 新增文字的隐私/单行约束（delete/move 不新增文字）----
            if action in ('replace', 'insert') and ('\n' in after or '\r' in after
                                                     or REMOVED in without_private(after)):
                dropped.append({'kind': 'change', 'why': 'after 必须单行且不含隐私内容', 'item': item})
                continue
            # ---- 证据防火墙 ----
            refs = _verify_evidence(item, evidence, dropped)
            if refs is None:
                continue
            # ---- practice 素材防扩大化（仅作用于新增文字）----
            if action in ('replace', 'insert') and all(ref['source'] in practice_texts for ref in refs) and not any(
                    normalize('NFKC', after) == normalize('NFKC', PRACTICE_PREFIX) + practice_texts[ref['source']]
                    for ref in refs):
                dropped.append({'kind': 'change', 'why': '练习素材只能写为「%s+练习名称原文」，不得扩大为项目成果' % PRACTICE_PREFIX, 'item': item})
                continue
            # ---- 量化/程度词必须有出处（仅新增文字）----
            if action in ('replace', 'insert'):
                supported_claims = ' '.join(ref['quote'] for ref in refs)
                if any(claim not in supported_claims for claim in ACCOMPLISHMENT.findall(normalize('NFKC', after))):
                    dropped.append({'kind': 'change', 'why': '量化成果或程度词在证据中找不到', 'item': item})
                    continue
            if action in ('replace', 'delete', 'move') and line is not None:
                seen.add(line)
            change = {
                'action': action, 'priority': item['priority'],
                'line': line,
                'before': original[line] if line is not None else '',
                'after': after if action in ('replace', 'insert') else '',
                'reason': without_private(item['reason']),
                'evidence': refs,
            }
            if action == 'move':
                change['to'] = item['to']
            changes.append(change)
    elif (mode == 'revise' and 'light_edit' not in skills and not keep
          and structured['changes']):
        for item in structured['changes']:
            dropped.append({'kind': 'change',
                            'why': '修订模式未启用 light_edit，修改建议未生效（如需改文字，skills 需加入 light_edit）',
                            'item': item})
    questions = [without_private(question) for question in structured['questions']]
    return ({'keep_original': keep, 'interview_score': score, 'requirements': requirements,
             'changes': changes, 'questions': questions}, dropped)


def _write_json(path, data):
    with open(path, 'w', encoding='utf-8') as handle:
        json.dump(data, handle, ensure_ascii=False, indent=2)


def main():
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    parser = argparse.ArgumentParser(description='简历评审校验器（证据防火墙 + 隐私脱敏）')
    sub = parser.add_subparsers(dest='command', required=True)

    p_validate = sub.add_parser('validate', help='校验评审包 JSON')
    p_validate.add_argument('package', help='评审包文件路径：含 mode/skills/content/jd/sources/model_output')
    p_validate.add_argument('--out', default=None, help='校验结果输出 JSON 路径（默认校验结果.json）')

    p_redact = sub.add_parser('redact', help='对文本文件做隐私脱敏')
    p_redact.add_argument('input', help='输入文本文件路径')
    p_redact.add_argument('--out', default=None, help='脱敏结果输出路径（默认 <输入名>.脱敏.txt）')
    args = parser.parse_args()

    if args.command == 'redact':
        with open(args.input, encoding='utf-8-sig') as handle:
            text = handle.read()
        output = args.out or re.sub(r'(\.[^.]+)?$', '', args.input) + '.脱敏.txt'
        with open(output, 'w', encoding='utf-8') as handle:
            handle.write(without_private(text))
        print('OK 已脱敏输出：%s' % output)
        return

    try:
        package = load_package(args.package)
        result, dropped = validate_package(package, package.get('model_output'))
    except Invalid as error:
        print('ERROR %s' % error)
        sys.exit(2)
    except (json.JSONDecodeError, OSError) as error:
        print('ERROR 读取或解析失败：%s' % error)
        sys.exit(2)
    if not isinstance(package.get('model_output'), dict):
        print('ERROR 评审包缺少 model_output 对象')
        sys.exit(2)

    out_path = args.out or '校验结果.json'
    payload = {**result, 'dropped': dropped}
    payload.setdefault('role', package.get('role', ''))
    payload['resume'] = package['content']
    payload['jd'] = package['jd']
    payload['mode'], payload['skills'] = package['mode'], package['skills']
    payload['sources'] = {key: {'kind': value['kind'], 'label': value.get('label', key)}
                          for key, value in package['sources'].items()}
    _write_json(out_path, payload)
    actions = {}
    for change in result['changes']:
        actions[change['action']] = actions.get(change['action'], 0) + 1
    print('OK 校验完成：%d 条建议通过（%s），%d 条被证据防火墙拦截，%d 个 JD 要求，%d 个追问。'
          % (len(result['changes']), '、'.join('%s %d' % (k, v) for k, v in actions.items()) or '无',
             len(dropped), len(result['requirements']), len(result['questions'])))
    if dropped:
        print('被拦截明细：')
        for item in dropped:
            print(' - [%s] %s' % (item['kind'], item['why']))
    print('结果已写入：%s' % out_path)


if __name__ == '__main__':
    main()
