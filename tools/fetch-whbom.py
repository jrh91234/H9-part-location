#!/usr/bin/env python3
"""ดึง BOM จาก WHSYS (Google Apps Script) มาเก็บเป็น js/whbom.json ให้หน้าเบิกโหลดเร็ว
WHSYS ตอบ getBOM ช้ามาก (~1 นาที / ~800KB) — มือถือรอไม่ไหว จึงทำสำเนาไว้ในแอปแทน
รูปแบบเดียวกับ WHB ใน js/app.js: { ver, at, models: { รุ่น: [[level, comp, desc, qty, unit], ...] } }
ใช้: python3 tools/fetch-whbom.py [--if-changed]
"""
import json, re, sys, time, urllib.request

API = 'https://script.google.com/macros/s/AKfycby923XbLtP0TxMmKNG1JyhmtZeMNNALNCCJLXWr1GI70NYH0h7AI27c7yP2-L3h9Ne_zQ/exec'
OUT = 'js/whbom.json'

def get(action, timeout):
    with urllib.request.urlopen(API + '?action=' + action + '&t=' + str(int(time.time())), timeout=timeout) as r:
        return json.loads(r.read().decode('utf-8'))

def level(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return round((v % 1) * 10) if v % 1 else int(v)
    m = re.search(r'(\d+)\s*$', str(v or ''))
    return int(m.group(1)) if m else None

def wkey(s):
    return re.sub(r'[^A-Z0-9]', '', str(s or '').upper())

def main():
    ver = get('checkVersion', 60).get('lastUpdated') or 0
    if '--if-changed' in sys.argv:
        try:
            old = json.load(open(OUT, encoding='utf-8'))
            if old.get('ver') == ver:
                print('ไม่มีการเปลี่ยนแปลง (ver %s)' % ver); return
        except Exception:
            pass
    data = get('getBOM', 300).get('data') or {}
    models = {}
    for name, rows in data.items():
        if not rows or 'level' not in str(rows[0][0] if rows[0] else '').lower():
            continue  # ข้ามชีทสารบัญ / ไม่ใช่ BOM
        out = []
        for r in rows[1:]:
            r = list(r) + [''] * 6
            lv, comp = level(r[0]), str(r[2] if r[2] is not None else '').strip()
            if not comp or lv is None or wkey(comp) == wkey(name):
                continue
            try:
                q = float(r[4])
            except (TypeError, ValueError):
                q = 0
            out.append([lv, comp, str(r[3] if r[3] is not None else '').strip(), int(q) if q == int(q) else q, str(r[5] if r[5] is not None else '').strip()])
        if out:
            models[name] = out
    if len(models) < 10:
        sys.exit('BOM ที่ได้มีน้อยผิดปกติ (%d รุ่น) — ไม่เขียนทับ' % len(models))
    json.dump({'ver': ver, 'at': int(time.time() * 1000), 'models': models}, open(OUT, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
    print('เขียน %s: %d รุ่น (ver %s)' % (OUT, len(models), ver))

if __name__ == '__main__':
    main()
