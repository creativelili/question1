# -*- coding: utf-8 -*-
"""把 questions.json 内联进 app.html，生成可直接托管的单文件网页 index.html"""
import json, sys, io, os
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

BASE = os.path.dirname(os.path.abspath(__file__))
data = json.load(open(os.path.join(BASE, 'questions.json'), encoding='utf-8'))
# 给每题加稳定 id（题库名#下标），错题本跨轮靠它定位题目
for bank, qs in data.items():
    for i, q in enumerate(qs):
        q['id'] = f'{bank}#{i}'
tpl = open(os.path.join(BASE, 'app.html'), encoding='utf-8').read()

payload = json.dumps(data, ensure_ascii=False, separators=(',', ':'))
# 防止题库文本里出现 </script> 提前闭合
payload = payload.replace('</', '<\\/')
assert '__QUESTION_DATA__' in tpl
out = tpl.replace('__QUESTION_DATA__', payload)

dst = os.path.join(BASE, 'index.html')
with open(dst, 'w', encoding='utf-8', newline='\n') as f:
    f.write(out)

total = sum(len(v) for v in data.values())
print('banks:', {k: len(v) for k, v in data.items()}, 'total:', total)
print('index.html bytes:', os.path.getsize(dst))