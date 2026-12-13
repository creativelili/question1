# -*- coding: utf-8 -*-
"""Parse two docx question banks into a JSON questions file."""
import sys, io, json, re, docx, collections

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

SRC = [
    ("康复", r"F:\04chen\现代康复治疗技术题库.docx"),
    ("思政", r"F:\04chen\2026-2027学年第一学期《习近平新时代中国特色社会主义思想概论》题库.docx"),
]

RE_ANSWER = re.compile(r'^答\s*案\s*[：:;；]\s*(.*)$')
RE_SECTION = re.compile(r'^(一|二|三|四|五|六|七)\s*[、.．]\s*(.*)$')
RE_OPTION_LINE = re.compile(r'^([A-E])\s*(?:[.．、,，：:]\s*|(?=[非]?\s*[\u4e00-\u9fa5“「（(]))\s*(.*)$')
RE_CHAPTER = re.compile(r'^(导论|第[一二三四五六七八九十]+章|结束语|总结|结语)\s*$')
RE_INTRO = re.compile(r'^(20\d\d|《.*复习题)')
INTRO_SKIP = re.compile(r'^(2026-2027|《习近平新时代中国特色社会主义思想概论》复习题)')


def clean(s):
    s = s.replace('\u00a0', ' ').strip()
    s = re.sub(r'\s+', ' ', s)
    return s


def split_inline_options(text):
    """'A.xxx B.yyy C.zzz' -> [('A','xxx'),...] ; returns None if not inline."""
    marks = list(re.finditer(r'(?:^|(?<=\s))([A-E])\s*[.．、]\s*', text))
    if len(marks) < 2:
        return None
    out = []
    for i, m in enumerate(marks):
        start = m.end()
        end = marks[i + 1].start() if i + 1 < len(marks) else len(text)
        out.append((m.group(1), clean(text[start:end])))
    return out


def parse_file(name, path):
    d = docx.Document(path)
    raw = []
    for p in d.paragraphs:
        # paragraphs may contain soft line breaks -> split them
        for piece in re.split(r'[\r\n\v]+', p.text):
            raw.append(piece)
    lines = [clean(l) for l in raw]
    lines = [l for l in lines if l]
    questions = []
    chapter = ""
    qtype = ""
    i = 0
    n = len(lines)
    while i < n:
        line = lines[i]
        if INTRO_SKIP.match(line):
            i += 1
            continue
        if RE_CHAPTER.match(line):
            chapter = line
            i += 1
            continue
        m = RE_SECTION.match(line)
        if m:
            qtype = m.group(2)
            i += 1
            continue
        if RE_ANSWER.match(line):
            # orphan answer: try to attach to last question if missing
            if questions and 'answer' not in questions[-1]:
                questions[-1]['answer'] = clean(RE_ANSWER.match(line).group(1))
            else:
                print("  !! orphan answer:", line[:60])
            i += 1
            continue
        # question start: numbered or unnumbered
        mnum = re.match(r'^(\d+)\s*[.．、]\s*(.*)$', line)
        if mnum:
            stem = mnum.group(2)
        else:
            stem = line
            if not qtype.startswith('判断') and i + 1 < n and RE_OPTION_LINE.match(lines[i + 1]) and not re.match(r'^\d+\s*[.．]', lines[i + 1]):
                pass
        q = {'type': qtype, 'chapter': chapter, 'stem': stem, 'options': [], 'answer': None}
        i += 1
        # collect option lines
        opts = []
        while i < n:
            l = lines[i]
            if RE_ANSWER.match(l) or RE_SECTION.match(l) or RE_CHAPTER.match(l) or re.match(r'^\d+\s*[.．、]', l):
                break
            inline = split_inline_options(l)
            if inline:
                opts.extend(inline)
                i += 1
                continue
            mo = RE_OPTION_LINE.match(l)
            if mo and q['options'] == [] and not opts:
                opts.append((mo.group(1), clean(mo.group(2))))
                i += 1
                continue
            if mo and opts:
                opts.append((mo.group(1), clean(mo.group(2))))
                i += 1
                continue
            break
        # answer
        ans = None
        if i < n:
            ma = RE_ANSWER.match(lines[i])
            if ma:
                ans = clean(ma.group(1))
                i += 1
        q['options'] = opts
        q['answer'] = ans
        questions.append(q)
    return questions


def normalize(qs, bank):
    out = []
    bad = []
    for k, q in enumerate(qs):
        stem = clean(q['stem'])
        ans = q['answer'] or ''
        opts = q['options']
        typ = q['type']
        if typ.startswith('判断') or (not opts and re.match(r'^(正确|错误|对|错|√|×|T|F|是|否)', ans)):
            t = typ if typ.startswith('判断') else '判断题'
            a = ans
            if a in ('对', '√', 'T', '是', '正确的'):
                a = '正确'
            elif a in ('错', '×', 'F', '否', '错误的'):
                a = '错误'
            if a not in ('正确', '错误'):
                bad.append((k, 'judge-answer', stem, ans))
                continue
            out.append({'t': 'T', 'q': stem, 'a': a, 'c': q['chapter']})
            continue
        # choice
        if not opts:
            bad.append((k, 'no-options', stem, ans))
            continue
        letters = [o[0] for o in opts]
        # dedupe & fill missing letters
        seen = set()
        fixed = []
        for L, txt in opts:
            if L in seen:
                continue
            seen.add(L)
            fixed.append([L, txt])
        expected = list('ABCDE'[:len(fixed)])
        if letters != expected:
            bad.append((k, 'letter-gap', stem[:60], ''.join(letters)))
        ans_letters = sorted(set(re.findall(r'[A-E]', ans)))
        if not ans_letters:
            bad.append((k, 'no-answer', stem, ans))
            continue
        if any(a not in expected for a in ans_letters):
            bad.append((k, 'answer-out-of-range', stem[:60], ans))
            continue
        is_multi = len(ans_letters) > 1 or '多选' in typ or '不定' in typ
        t = 'M' if is_multi else 'S'
        if t == 'S' and len(ans_letters) != 1:
            t = 'M'
        out.append({
            't': t,
            'q': stem,
            'o': [o[1] for o in fixed],
            'a': ''.join(ans_letters),
            'c': q['chapter'],
        })
    return out, bad


allq = {}
for bank, path in SRC:
    print("=" * 70)
    print("BANK:", bank)
    qs = parse_file(bank, path)
    print("parsed:", len(qs))
    types = collections.Counter(q['type'] for q in qs)
    print("types:", dict(types))
    norm, bad = normalize(qs, bank)
    print("normalized:", len(norm), "sizes:", collections.Counter(q['t'] for q in norm))
    print("BAD:", len(bad))
    for b in bad[:40]:
        print("   ", b)
    allq[bank] = norm

with open('questions.json', 'w', encoding='utf-8') as f:
    json.dump(allq, f, ensure_ascii=False, indent=1)
print("written")