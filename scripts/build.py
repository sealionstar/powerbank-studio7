#!/usr/bin/env python3
"""
Power Bank Studio7 — build data.json จากไฟล์ยอดขายรายวันทั้งบริษัท

วิธีใช้:
  1) วางไฟล์ Excel ยอดขาย (.xlsx) ไว้ในโฟลเดอร์ data/sales/  (วางหลายไฟล์ได้ ระบบรวมให้ และตัดแถวซ้ำด้วย Doc No + Serial + Product)
  2) รัน:  python3 scripts/build.py
  3) ได้ไฟล์ data.json สำหรับหน้าเว็บ index.html

หลักการนับ (ตรงกับ Sealions Dashboard):
  - ฐาน iPhone      = Category (Name) = "iPhone" และราคาขายตามบิลต่อแถว >= 5,000 บาท (ไม่รวมเคส/ฟิล์ม/สาย/หัวชาร์จ)
  - Power Bank      = Category (Name) หรือ Sub Category มีคำว่า "power bank"/"powerbank"
                      หรือชื่อสินค้ามีคำว่า "powerbank"/"แบตสำรอง"
  - ยอดเงิน Power Bank = ราคาขายตามบิล
  - %ATT Power Bank = ชิ้น Power Bank ÷ เครื่อง iPhone × 100  (เป้า 10%)
"""
import csv, glob, json, os, re, sys, datetime
from collections import defaultdict

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SALES_DIR = os.environ.get('SALES_DIR') or os.path.join(ROOT, 'data', 'sales')
ZONING = os.path.join(ROOT, 'data', 'zoning.csv')
OUT = os.path.join(ROOT, 'data.json')
CONFIG = os.path.join(ROOT, 'config.json')

CFG = {"title": "Power Bank Studio7", "month": "2026-12", "targetAtt": 10, "targetAmount": 6000000, "minIphonePrice": 5000, "incentiveAm": 1500}
if os.path.exists(CONFIG):
    CFG.update(json.load(open(CONFIG, encoding='utf-8')))


def norm(s):
    return re.sub(r'\s+', ' ', str(s if s is not None else '')).strip()


def low(s):
    return norm(s).lower()


def num(v):
    if v is None or v == '':
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(',', '').strip())
    except ValueError:
        return 0.0


def parse_date(v):
    """รองรับ datetime / 'ส. 05/12/2569 16:16:37' / '05/12/2026' / '2026-12-05'"""
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    s = norm(v)
    m = re.search(r'(\d{1,2})/(\d{1,2})/(\d{4})', s)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if y > 2400:
            y -= 543
        try:
            return datetime.date(y, mo, d)
        except ValueError:
            return None
    m = re.search(r'(\d{4})-(\d{1,2})-(\d{1,2})', s)
    if m:
        y = int(m.group(1));
        y = y - 543 if y > 2400 else y
        return datetime.date(y, int(m.group(2)), int(m.group(3)))
    return None


def branch_id(v):
    s = re.sub(r'[^\d]', '', str(v if v is not None else ''))
    return s.lstrip('0') or s


def load_zoning():
    z = {}
    with open(ZONING, encoding='utf-8-sig') as f:
        for r in csv.DictReader(f):
            bid = branch_id(r.get('ID'))
            if not bid:
                continue
            name = norm(r.get('Name'))
            short = re.sub(r'^ID\d+\s*:\s*', '', name)
            short = re.sub(r'^Studio\s?7\s*-?\s*', '', short).strip(' -')
            z[bid] = {"id": bid, "name": short or name, "rm": norm(r.get('RM')) or '-', "am": norm(r.get('AM')) or '-', "ch": norm(r.get('Channel'))}
    return z


HEAD_ALIASES = {
    'code': ['Product (Code)', 'Product Code', 'Product'],
    'name': ['Product (Name)', 'Name', 'ชื่อสินค้า'],
    'qty': ['Number', 'Qty', 'จำนวน'],
    'amt': ['ราคาขายตามบิล', 'Total', 'Amount', 'ยอดขาย'],
    'cat': ['Category (Name)', 'Category'],
    'sub': ['Sub Category', 'Sup Category'],
    'brand': ['Brand'],
    'model': ['Model'],
    'bid': ['Branch (ID)', 'Branch'],
    'bname': ['Branch (Name)', 'Branch Name'],
    'docno': ['Doc No', 'Doc Ref'],
    'serial': ['Serial'],
    'date': ['Doc Date', 'Date', 'วันที่'],
}


def header_map(h):
    k = [low(x).replace(' ', '') for x in h]
    out = {}
    for key, names in HEAD_ALIASES.items():
        for n in names:
            nn = low(n).replace(' ', '')
            if nn in k:
                out[key] = k.index(nn)
                break
    return out


def rows_from_file(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == '.csv':
        with open(path, encoding='utf-8-sig') as f:
            yield from csv.reader(f)
        return
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    for ws in wb.worksheets:   # 🆕 2026-12-19: อ่านทุกชีต (ไฟล์แบบใหม่แยกชีต PB / IP) — แต่ละชีตมีหัวตารางของตัวเอง
        yield None             # สัญญาณขึ้นชีตใหม่ → อ่านหัวตารางใหม่
        yield from ws.iter_rows(values_only=True)


def model_key(model, name):
    """รุ่น = คอลัมน์ Model · ถ้าว่าง ใช้รหัสในวงเล็บของชื่อสินค้า เช่น (EP-P203) · ไม่มีก็ใช้ชื่อสินค้า"""
    m = norm(model)
    if m and re.match(r'^[\d,.\s]+mah$', m, re.I):   # Model เป็นแค่ความจุ (เช่น Energizer "10,000 mAh") → ใช้รหัสรุ่นในชื่อสินค้า เช่น QM10002PQ
        c = re.search(r'\b([A-Z]{1,4}\d{3,}[A-Z0-9]*)\b', name or '')
        if c:
            return c.group(1)
    if m and m.lower() not in ('null', 'none'):
        return m.upper()
    for c in re.findall(r'\(([A-Za-z0-9][A-Za-z0-9\-]{2,})\)', name or ''):
        if c.upper() != 'CCC':
            return c.upper()
    return norm(name)


def model_desc(name):
    """คำอธิบายสั้นจากชื่อสินค้า: ความจุ · กำลังไฟ · จุดเด่น"""
    n = name or ''
    out = []
    cap = re.search(r'(\d{1,2}[,.]?\d{3})\s*mAh', n, re.I)
    if cap:
        out.append(f"{int(re.sub(r'[,.]', '', cap.group(1))):,} mAh")
    ws = [float(x) for x in re.findall(r'(\d+(?:\.\d+)?)\s*W\b', n)]
    if ws:
        out.append(f"{max(ws):g}W")
    lo = n.lower()
    if 'magnetic' in lo or 'magsafe' in lo:
        out.append('Magnetic')
    elif 'wireless' in lo:
        out.append('Wireless')
    if 'built-in' in lo or 'build-in' in lo or 'built in' in lo:
        out.append('มีสายในตัว')
    return ' · '.join(out)


def is_powerbank(cat, sub, name):
    return ('power bank' in cat or 'powerbank' in cat or 'power bank' in sub or 'powerbank' in sub
            or 'powerbank' in name or 'แบตสำรอง' in name)


def is_iphone_device(cat, sub, name, amt, minp):
    if cat != 'iphone' or amt < minp:
        return False
    bad = ('case', 'film', 'cable', 'adapter', 'power')
    return not any(b in cat or b in sub for b in bad)


def main():
    zoning = load_zoning()
    files = sorted(glob.glob(os.path.join(SALES_DIR, '*.xlsx')) + glob.glob(os.path.join(SALES_DIR, '*.csv')))
    files = [f for f in files if not os.path.basename(f).startswith('~$')]
    if not files:
        print('ยังไม่มีไฟล์ยอดขายใน data/sales/ — ข้ามการ build'); return
    y, m = map(int, CFG['month'].split('-'))
    minp = float(CFG.get('minIphonePrice', 5000))

    # ถ้าวันเดียวกันอยู่หลายไฟล์ → ใช้ข้อมูลจากไฟล์ที่ชื่อเรียงทีหลังสุด (ไฟล์ใหม่ทับไฟล์เก่าทั้งวัน ไม่นับซ้ำ)
    per_file = []   # [(file, {date: {"day": {bid: {...}}, "models": {...}}})]
    unknown = {}
    maxd = None
    nrows = 0
    for path in files:
        hm = None
        fd = {}
        last_ip = last_pb = None   # วันล่าสุดที่มียอด iPhone / Power Bank ในไฟล์นี้
        for r in rows_from_file(path):
            if r is None:
                hm = None
                continue
            if hm is None:
                if not r or all(c is None or str(c).strip() == '' for c in r):
                    continue
                hm = header_map(r)
                if 'bid' not in hm or 'qty' not in hm or 'date' not in hm:
                    hm = {'skip': True}   # ชีตที่ไม่ใช่ตารางยอดขาย → ข้ามทั้งชีต
                continue
            if hm.get('skip'):
                continue
            g = lambda k: r[hm[k]] if k in hm and hm[k] < len(r) else None
            d = parse_date(g('date'))
            if not d or d.year != y or d.month != m:
                continue
            ds = d.isoformat()
            slot = fd.setdefault(ds, {"day": defaultdict(lambda: {"ip": 0, "pb": 0, "amt": 0.0}), "models": defaultdict(lambda: {"q": 0, "amt": 0.0, "brand": ""}), "n": 0})
            slot["n"] += 1
            bid = branch_id(g('bid'))
            cat, sub, name = low(g('cat')), low(g('sub')), low(g('name'))
            qty, amt = num(g('qty')), num(g('amt'))
            if bid not in zoning:   # 🆕 2026-12-19: สาขาที่ไม่อยู่ใน zoning.csv (เช่นร้าน BB ไม่ใช่ Studio7) → ไม่นับ
                unknown[bid] = norm(g('bname'))
                continue
            if is_iphone_device(cat, sub, name, amt, minp):
                slot["day"][bid]["ip"] += qty
                last_ip = ds if last_ip is None or ds > last_ip else last_ip
            if is_powerbank(cat, sub, name):
                last_pb = ds if last_pb is None or ds > last_pb else last_pb
                slot["day"][bid]["pb"] += qty
                slot["day"][bid]["amt"] += amt
                mk = model_key(g('model'), norm(g('name')))
                if not slot["models"][mk].get("desc"):
                    slot["models"][mk]["desc"] = model_desc(norm(g('name')))
                slot["models"][mk]["q"] += qty
                slot["models"][mk]["amt"] += amt
                slot["models"][mk]["brand"] = norm(g('brand'))
            if maxd is None or d > maxd:
                maxd = d
        # 🆕 2026-12-19: ชีต PB กับ IP ดึงมาไม่พร้อมกัน → ตัดวันท้ายที่มียอดแค่ฝั่งเดียว (เช่น IP มีถึง 19 แต่ PB ถึง 18 → ใช้ถึง 18)
        if last_ip and last_pb:
            cut = min(last_ip, last_pb)
            for ds in [k for k in fd if k > cut]:
                print(f'  ตัดวันที่ {ds} (ยอด iPhone/Power Bank ยังไม่ครบทั้งสองชีต)')
                del fd[ds]
        per_file.append((path, fd))
        print(f'  {os.path.basename(path)}: ' + (', '.join(sorted(fd)) if fd else 'ไม่มีวันที่ของเดือนนี้'))

    chosen = {}
    for path, fd in per_file:
        for ds, slot in fd.items():
            chosen[ds] = slot
    maxd = datetime.date.fromisoformat(max(chosen)) if chosen else None
    day = {}
    models = defaultdict(lambda: {"q": 0, "amt": 0.0, "brand": ""})
    models_daily = []   # [date, model, brand, qty, amount] — ใช้รวมยอดสะสมตอนอัปโหลดจากหน้าเว็บ
    for ds, slot in chosen.items():
        nrows += slot["n"]
        for bid, v in slot["day"].items():
            day[(bid, ds)] = v
        for mk, v in slot["models"].items():
            models[mk]["q"] += v["q"]; models[mk]["amt"] += v["amt"]; models[mk]["brand"] = v["brand"]
            models_daily.append([ds, mk, v["brand"], int(v["q"]), round(v["amt"], 2), v.get("desc", "")])

    branches = dict(zoning)

    rows = [[bid, ds, int(v["ip"]), int(v["pb"]), round(v["amt"], 2)] for (bid, ds), v in sorted(day.items()) if v["ip"] or v["pb"] or v["amt"]]
    top = sorted(({"model": k, "brand": v["brand"], "q": int(v["q"]), "amt": round(v["amt"], 2)} for k, v in models.items()), key=lambda x: (-x["amt"], -x["q"]))[:30]
    out = {
        "config": CFG,
        "updatedAt": datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=7))).strftime('%Y-%m-%d %H:%M'),
        "dataThrough": maxd.isoformat() if maxd else None,
        "sourceFiles": [os.path.basename(f) for f in files],
        "rowCount": nrows,
        "branches": list(branches.values()),
        "daily": rows,                      # [branchId, date, iPhoneUnits, powerBankUnits, powerBankAmount]
        "topModels": top,
        "modelsDaily": sorted(models_daily),
    }
    with open(OUT, 'w', encoding='utf-8') as f:
        json.dump(out, f, ensure_ascii=False, separators=(',', ':'))
    tip = sum(x[2] for x in rows); tpb = sum(x[3] for x in rows); tamt = sum(x[4] for x in rows)
    print(f'OK  rows={nrows}  iPhone={tip}  PowerBank={tpb}  amount={tamt:,.0f}  ATT={(tpb / tip * 100 if tip else 0):.1f}%  dataThrough={out["dataThrough"]}')
    if unknown:
        print('ไม่นับ (ไม่อยู่ใน zoning.csv):', ', '.join(sorted(unknown)))


if __name__ == '__main__':
    main()
