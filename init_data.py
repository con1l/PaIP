# -*- coding: utf-8 -*-
import sys; sys.stdout.reconfigure(encoding='utf-8')
import json, os, xlrd

def to_num(v):
    try: return float(v)
    except: return 0.0

def parse_xls(path):
    wb = xlrd.open_workbook(path, encoding_override='utf-8')
    sh = wb.sheet_by_name('第一页')
    date_str = str(sh.cell_value(1, 0)).split('-')[0].strip()
    stores = {}
    for r in range(3, sh.nrows):
        name = str(sh.cell_value(r, 0)).strip()
        if not name or name == '汇总':
            continue
        stores[name] = {
            '总支付': to_num(sh.cell_value(r, 1)),
            '抖音验券': to_num(sh.cell_value(r, 2)),
            '抖音笔数': to_num(sh.cell_value(r, 3)),
            '采购': to_num(sh.cell_value(r, 4)),
            '微信支付': to_num(sh.cell_value(r, 5)),
            '微信笔数': to_num(sh.cell_value(r, 6)),
            '支付宝': to_num(sh.cell_value(r, 7)),
            '支付宝笔数': to_num(sh.cell_value(r, 8)),
            '现金': to_num(sh.cell_value(r, 9)),
            '现金笔数': to_num(sh.cell_value(r, 10)),
            '京东外卖': to_num(sh.cell_value(r, 11)),
            '京东笔数': to_num(sh.cell_value(r, 12)),
            '美团外卖': to_num(sh.cell_value(r, 13)),
            '美团笔数': to_num(sh.cell_value(r, 14)),
            '淘宝闪购': to_num(sh.cell_value(r, 15)),
            '淘宝笔数': to_num(sh.cell_value(r, 16)),
            '美团验券': to_num(sh.cell_value(r, 17)),
            '美团验券笔数': to_num(sh.cell_value(r, 18)),
            '抖音外卖': to_num(sh.cell_value(r, 19)),
            '抖音外卖笔数': to_num(sh.cell_value(r, 20)),
        }
    return date_str, stores

DATA_FILE = os.path.join(os.path.dirname(__file__), 'uploads', 'data.json')
os.makedirs(os.path.dirname(DATA_FILE), exist_ok=True)

files = [
    r'D:\wechat\xwechat_files\wxid_wfii8dpai77522_5504\msg\file\2026-06\payTypeTotal (64).xls',
    r'D:\wechat\xwechat_files\wxid_wfii8dpai77522_5504\msg\file\2026-06\payTypeTotal (65).xls',
]

dates_data = {}
store_order = []
for f in files:
    dt, stores = parse_xls(f)
    dates_data[dt] = stores
    for n in stores:
        if n not in store_order:
            store_order.append(n)

with open(DATA_FILE, 'w', encoding='utf-8') as fp:
    json.dump({'dates_data': dates_data, 'store_order': store_order}, fp, ensure_ascii=False, indent=2)

print('数据已写入:', DATA_FILE)
print('日期:', sorted(dates_data.keys()))
print('门店数:', len(store_order))
