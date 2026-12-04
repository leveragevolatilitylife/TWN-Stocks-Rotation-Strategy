"""USD/TWD 日收盤（Yahoo TWD=X）→ data/usdtwd.csv（date,close）。
   檔案不存在或 `backfill`：抓 range=max 全部歷史；`update`：只抓近 1 個月並合併。
   日期＝Yahoo 日 K 的 UTC 日期（外匯 24 小時，等同該日紐約收盤前後的報價）。失敗時不動既有檔案。"""
import csv, datetime as dt, json, os, sys, time, urllib.request

PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'data', 'usdtwd.csv')
UA = 'Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 Chrome/124 Safari/537.36'


def fetch(rng):
    last = None
    for host in ('query1', 'query2'):
        for i in range(3):
            try:
                req = urllib.request.Request(f'https://{host}.finance.yahoo.com/v8/finance/chart/TWD=X?range={rng}&interval=1d', headers={'User-Agent': UA})
                j = json.loads(urllib.request.urlopen(req, timeout=45).read().decode())
                res = j['chart']['result'][0]
                out = {}
                for ts, c in zip(res['timestamp'], res['indicators']['quote'][0]['close']):
                    if c and 20 < c < 60:   # 合理範圍檢查（USD/TWD）
                        out[dt.datetime.fromtimestamp(ts, dt.timezone.utc).date().isoformat()] = round(float(c), 4)
                if out:
                    return out
            except Exception as e:  # noqa: BLE001
                last = e; time.sleep(3 * (i + 1))
    raise RuntimeError(f'Yahoo TWD=X failed: {last}')


def load():
    if not os.path.exists(PATH):
        return {}
    with open(PATH, encoding='utf-8') as f:
        return {r[0]: float(r[1]) for r in list(csv.reader(f))[1:] if len(r) > 1}


def main(mode='update'):
    old = load()
    new = fetch('max' if (mode == 'backfill' or not old) else '1mo')
    merged = {**old, **new}
    if merged == old:
        print('no change'); return
    with open(PATH, 'w', encoding='utf-8', newline='') as f:
        w = csv.writer(f); w.writerow(['date', 'close'])
        for d in sorted(merged):
            w.writerow([d, merged[d]])
    print(f'usdtwd.csv: {len(old)} -> {len(merged)} rows, last {max(merged)} = {merged[max(merged)]}')


if __name__ == '__main__':
    main(sys.argv[1] if len(sys.argv) > 1 else 'update')
