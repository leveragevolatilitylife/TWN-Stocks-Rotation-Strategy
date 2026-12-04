#!/usr/bin/env python3
"""00635U / 00682U / 00865B 每日 OHLC -> data/00635u_ohlc.csv、00682u_ohlc.csv、00865b_ohlc.csv（00865B 為櫃買掛牌，改抓 TPEx）
（給網站「ETF 60MA 與 BIAS」面板的 K 棒，以及 Hybrid III 的 60MA 防禦判斷使用；與 data/latest.xlsx 彼此獨立）

  python3 scripts/ohlc_etf.py update                    只抓本月與上月（每天排程用）
  python3 scripts/ohlc_etf.py backfill [--start YYYY-MM] [--stock 00635U]   逐月補歷史（每檔約數分鐘）

沿用 ohlc_0050.py 的 TWSE 抓取／拆股調整函式。價格為 TWSE 原始價（未還原息值）。CSV 欄位：date,open,high,low,close
"""
import argparse, csv, datetime as dt, json, sys, time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import ohlc_0050 as o  # noqa: E402

DATA = Path(__file__).resolve().parent.parent / 'data'
STOCKS = {'00635U': '2014-04', '00682U': '2017-06', '00865B': '2019-11'}   # 代號 -> 預設回補起始月（約上市月份）


def path(stock):
    return DATA / f'{stock.lower()}_ohlc.csv'


def read_csv(stock):
    rows = {}
    if path(stock).exists():
        with open(path(stock), newline='', encoding='utf-8') as fh:
            for r in csv.DictReader(fh):
                rows[dt.date.fromisoformat(r['date'])] = (float(r['open']), float(r['high']), float(r['low']), float(r['close']))
    return rows


def write_csv(stock, rows):
    with open(path(stock), 'w', newline='', encoding='utf-8') as fh:
        w = csv.writer(fh)
        w.writerow(['date', 'open', 'high', 'low', 'close'])
        for d in sorted(rows):
            w.writerow([d.isoformat()] + [f'{v:.4f}'.rstrip('0').rstrip('.') for v in rows[d]])


TPEX = {'00865B'}   # 櫃買（TPEx）掛牌：TWSE 查不到，改用櫃買中心日成交資訊


def fetch_tpex_month(stock, y, m):
    """櫃買中心個股日成交資訊（新舊兩種端點都試）；欄位順序：日期、股數、金額、開、高、低、收、漲跌、筆數"""
    last = None
    for url in (f'https://www.tpex.org.tw/www/zh-tw/afterTrading/tradingStock?code={stock}&date={y}/{m:02d}/01&response=json',
                f'https://www.tpex.org.tw/web/stock/aftertrading/daily_trading_info/st43_result.php?l=zh-tw&d={y-1911}/{m:02d}&stkno={stock}'):
        try:
            txt = o.http(url)
            try:
                j = json.loads(txt)
            except ValueError:
                o.log(f'{stock} TPEx non-JSON from {url.split("?")[0].rsplit("/", 1)[-1]}: {txt[:160]!r}')
                raise
            data = (j['tables'][0]['data'] if j.get('tables') else j.get('aaData')) or []
            out = []
            for r in data:
                ds = str(r[0]).strip()
                if '/' not in ds:
                    continue
                yy, mm, dd = (int(x) for x in ds.split('/'))
                yy = yy + 1911 if yy < 1911 else yy
                op, h, l, c = (o.fnum(r[i]) for i in (3, 4, 5, 6))
                if None not in (op, h, l, c):
                    out.append((dt.date(yy, mm, dd), op, h, l, c))
            if out:
                return out
            last = 'empty'
            o.log(f'{stock} TPEx empty from {url.split("?")[0].rsplit("/", 1)[-1]}: {txt[:300]!r}')
        except Exception as e:  # noqa: BLE001
            last = e
    o.log(f'{stock} {y}-{m:02d}: TPEx failed ({last}); trying Yahoo')
    return [r for r in yahoo_bars(stock) if (r[0].year, r[0].month) == (y, m)]


_yb = {}


def yahoo_bars(stock):
    """備援：Yahoo {code}.TWO 日 K（全期間一次抓，快取）。"""
    if stock not in _yb:
        _yb[stock] = []
        for host, suf in (('query1', 'TWO'), ('query2', 'TWO'), ('query1', 'TW'), ('query2', 'TW')):
            try:
                j = json.loads(o.http(f'https://{host}.finance.yahoo.com/v8/finance/chart/{stock}.{suf}?range=max&interval=1d', tries=2))
                res = j['chart']['result'][0]; q = res['indicators']['quote'][0]
                for ts, op, h, l, c in zip(res['timestamp'], q['open'], q['high'], q['low'], q['close']):
                    if None not in (op, h, l, c):
                        _yb[stock].append((dt.datetime.fromtimestamp(ts, dt.timezone(dt.timedelta(hours=8))).date(), round(op, 2), round(h, 2), round(l, 2), round(c, 2)))
                break
            except Exception as e:  # noqa: BLE001
                o.log(f'{stock} Yahoo failed: {e}')
        o.log(f'{stock} Yahoo bars: {len(_yb[stock])}')
    return _yb[stock]


def fetch_month(stock, y, m):
    if stock in TPEX:      # 先試 TWSE（00865B 實際在 TWSE 有資料時），沒有再退到櫃買／Yahoo
        url = f'https://www.twse.com.tw/exchangeReport/STOCK_DAY?response=json&date={y}{m:02d}01&stockNo={stock}'
        got = o.parse_month(json.loads(o.http(url)))
        return got or fetch_tpex_month(stock, y, m)
    url = f'https://www.twse.com.tw/exchangeReport/STOCK_DAY?response=json&date={y}{m:02d}01&stockNo={stock}'
    return o.parse_month(json.loads(o.http(url)))


def run(stock, start, end):
    rows = read_csv(stock)
    changed = 0
    for y, m in o.months(start, end):
        got = fetch_month(stock, y, m)
        o.log(f'{stock} {y}-{m:02d}: {len(got)} days')
        for d, op, h, l, c in got:
            if rows.get(d) != (op, h, l, c):
                changed += 1
            rows[d] = (op, h, l, c)
        time.sleep(3.5)
    if not rows:
        raise SystemExit(f'{stock}: no data')
    rows = o.adjust_splits(rows)
    write_csv(stock, rows)
    o.log(f'{stock}: {len(rows)} rows, {changed} changed, last {max(rows)}')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('mode', choices=['backfill', 'update'])
    ap.add_argument('--start', default=None)
    ap.add_argument('--stock', default=None, choices=list(STOCKS))
    a = ap.parse_args()
    today = dt.datetime.now(dt.timezone(dt.timedelta(hours=8))).date()
    ok = True
    for stock in ([a.stock] if a.stock else STOCKS):
        try:
            if a.mode == 'backfill':
                sy, sm = (int(x) for x in (a.start or STOCKS[stock]).split('-'))
                run(stock, (sy, sm), (today.year, today.month))
            else:
                prev = (today.year, today.month - 1) if today.month > 1 else (today.year - 1, 12)
                run(stock, prev, (today.year, today.month))
        except (SystemExit, Exception) as e:  # noqa: BLE001
            o.log(f'{stock} failed: {e}')
            ok = False
    sys.exit(0 if ok else 1)


if __name__ == '__main__':
    main()
