# -*- coding: utf-8 -*-
"""
饭团姐姐门店数据看板
pip install flask xlrd
运行: python app.py
打开: http://127.0.0.1:5000
"""

from flask import Flask, request, render_template, jsonify, send_from_directory
import os, json, xlrd
from datetime import datetime

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

DATA_FILE = os.path.join(app.config['UPLOAD_FOLDER'], 'data.json')

# ──────────────────────────────────────────────
# 数据解析
# ──────────────────────────────────────────────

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

def load_all_data():
    if not os.path.exists(DATA_FILE):
        return {}, []
    with open(DATA_FILE, 'r', encoding='utf-8') as f:
        raw = json.load(f)
        if isinstance(raw, dict) and 'dates_data' in raw:
            return raw['dates_data'], raw.get('store_order', [])
        return raw, []

def save_all_data(dates_data, store_order):
    with open(DATA_FILE, 'w', encoding='utf-8') as f:
        json.dump({'dates_data': dates_data, 'store_order': store_order}, f, ensure_ascii=False, indent=2)

# ──────────────────────────────────────────────
# 路由
# ──────────────────────────────────────────────

@app.route('/')
def index():
    dates_data, store_order = load_all_data()
    dates_list = sorted(dates_data.keys())
    
    # 每日汇总
    daily_summary = []
    for dt in dates_list:
        d = dates_data[dt]
        row = {'date': dt, 'store_count': len(d)}
        for ch in ['总支付','抖音验券','采购','微信支付','支付宝','京东外卖','美团外卖','淘宝闪购','美团验券','抖音外卖']:
            row[ch] = round(sum(s.get(ch, 0) for s in d.values()), 2)
        daily_summary.append(row)

    # 门店排行（按总支付金额）
    store_totals = {}
    for dt in dates_list:
        for name, sd in dates_data[dt].items():
            store_totals[name] = store_totals.get(name, 0) + sd.get('总支付', 0)
    top_stores = sorted(store_totals.items(), key=lambda x: x[1], reverse=True)[:20]

    # 渠道汇总（所有日期合计）
    channels = ['抖音验券','微信支付','支付宝','现金','京东外卖','美团外卖','淘宝闪购','美团验券','抖音外卖','总支付']
    channel_totals = {ch: round(sum(s.get(ch, 0) for d in dates_data.values() for s in d.values()), 2) for ch in channels}

    return render_template('index.html',
        dates_list=dates_list,
        daily_summary=daily_summary,
        top_stores=top_stores,
        store_count=len(store_order),
        channel_totals=channel_totals,
        channels=channels
    )

@app.route('/store/<path:store_name>')
def store_detail(store_name):
    from urllib.parse import unquote
    store_name = unquote(store_name)
    dates_data, store_order = load_all_data()
    dates_list = sorted(dates_data.keys())
    
    if store_name not in dates_data.get(dates_list[0], {}):
        # 尝试模糊匹配
        matches = [n for n in store_order if store_name in n]
        if matches:
            store_name = matches[0]
        else:
            return f"门店未找到: {store_name}", 404

    # 该门店各日期各渠道数据
    store_trend = {}
    for dt in dates_list:
        sd = dates_data[dt].get(store_name, {})
        store_trend[dt] = {
            '总支付': round(sd.get('总支付', 0), 2),
            '抖音验券': round(sd.get('抖音验券', 0), 2),
            '采购': round(sd.get('采购', 0), 2),
            '微信支付': round(sd.get('微信支付', 0), 2),
            '支付宝': round(sd.get('支付宝', 0), 2),
            '京东外卖': round(sd.get('京东外卖', 0), 2),
            '美团外卖': round(sd.get('美团外卖', 0), 2),
            '淘宝闪购': round(sd.get('淘宝闪购', 0), 2),
            '美团验券': round(sd.get('美团验券', 0), 2),
            '抖音外卖': round(sd.get('抖音外卖', 0), 2),
        }

    # 计算两日变化
    channels = ['总支付','抖音验券','采购','微信支付','支付宝','京东外卖','美团外卖','淘宝闪购','美团验券','抖音外卖']
    changes = {}
    if len(dates_list) >= 2:
        d1, d2 = dates_list[0], dates_list[1]
        for ch in channels:
            v1 = store_trend.get(d1, {}).get(ch, 0)
            v2 = store_trend.get(d2, {}).get(ch, 0)
            if v1 > 0:
                changes[ch] = round((v2 - v1) / v1 * 100, 1)
            else:
                changes[ch] = None

    return render_template('store.html',
        store_name=store_name,
        dates_list=dates_list,
        store_trend=store_trend,
        changes=changes,
        channels=channels
    )

@app.route('/upload', methods=['POST'])
def upload():
    if 'file' not in request.files:
        return jsonify({'error': '没有文件'}), 400
    
    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': '没有选择文件'}), 400
    
    if not file.filename.endswith('.xls') and not file.filename.endswith('.xlsx'):
        return jsonify({'error': '只支持.xls/.xlsx文件'}), 400

    path = os.path.join(app.config['UPLOAD_FOLDER'], file.filename)
    file.save(path)

    try:
        date_str, stores = parse_xls(path)
    except Exception as e:
        return jsonify({'error': f'解析失败: {str(e)}'}), 400

    # 加载现有数据
    dates_data, store_order = load_all_data()
    
    # 追加/覆盖该日期数据
    dates_data[date_str] = stores
    
    # 更新门店顺序（新增门店放后面）
    for name in stores:
        if name not in store_order:
            store_order.append(name)
    
    save_all_data(dates_data, store_order)

    return jsonify({
        'ok': True,
        'date': date_str,
        'store_count': len(stores),
        'total_amount': round(sum(s.get('总支付', 0) for s in stores.values()), 2)
    })

@app.route('/stores')
def stores_list():
    dates_data, store_order = load_all_data()
    dates_list = sorted(dates_data.keys())
    
    # 每个门店的汇总数据
    result = []
    for name in store_order:
        totals = {}
        for ch in ['总支付','抖音验券','采购','微信支付','支付宝','京东外卖','美团外卖','淘宝闪购','美团验券','抖音外卖']:
            totals[ch] = round(sum(dates_data.get(dt, {}).get(name, {}).get(ch, 0) for dt in dates_list), 2)
        result.append({'name': name, 'totals': totals})
    
    # 按总支付排序
    result.sort(key=lambda x: x['totals']['总支付'], reverse=True)
    return jsonify(result)

if __name__ == '__main__':
    print('='*50)
    print('饭团姐姐门店数据看板')
    print('打开: http://127.0.0.1:5000')
    print('='*50)
    app.run(host='127.0.0.1', port=5000, debug=True)
