# -*- coding: utf-8 -*-
import sys; sys.stdout.reconfigure(encoding='utf-8')
import json, os

DATA_FILE = os.path.join(os.path.dirname(__file__), 'uploads', 'data.json')
OUTPUT = os.path.join(os.path.dirname(__file__), 'dashboard.html')

with open(DATA_FILE, 'r', encoding='utf-8') as f:
    raw = json.load(f)
dates_data = raw['dates_data']

with open(os.path.join(os.path.dirname(__file__), 'dashboard_template.html'), 'r', encoding='utf-8') as f:
    html = f.read()

html = html.replace('__DATA_PLACEHOLDER__', json.dumps(dates_data, ensure_ascii=False))

with open(OUTPUT, 'w', encoding='utf-8') as f:
    f.write(html)

print('已生成:', OUTPUT)
print('大小:', os.path.getsize(OUTPUT), 'bytes')
print('双击打开即可查看')
