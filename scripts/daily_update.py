#!/usr/bin/env python3
"""Daily updater for data/latest.xlsx (sheet 'VIX期貨數據') -- runs in GitHub Actions.

  python3 scripts/daily_update.py close  [--today YYYY-MM-DD] [--file data/latest.xlsx]
      08:35 Taipei: insert row 5 for the previous US trading day (VIX futures M1-M7 settlement, K,
      Cboe VIX9D/VIX/VIX3M/VIX6M/VIX1Y closes, 0050 previous close), then recalculate with LibreOffice.
  python3 scripts/daily_update.py open   [--today YYYY-MM-DD] [--file data/latest.xlsx]
      09:05 Taipei: write the 0050 open price (BA5) of today, then recalculate.

Exit codes: 0 = updated, 10 = nothing to do (weekend / holiday / already done), 1 = failure (nothing written).
Only the target workbook is modified.
"""
import urllib.parse, argparse, csv, datetime as dt, io, json, os, re, shutil, subprocess, sys, tempfile, time
import urllib.request, urllib.error
from zoneinfo import ZoneInfo
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).resolve().parent))
import daily_row  # noqa: E402
import etf_cols  # noqa: E402
import openpyxl  # noqa: E402

UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0 Safari/537.36'
TPE = dt.timezone(dt.timedelta(hours=8))
# US Eastern time with automatic daylight-saving handling (EDT = UTC-4 in summer, EST = UTC-5 in winter).
# Never hard-code a UTC offset for US market times: the same Taipei clock time is one hour earlier in New York
# once US DST ends (e.g. 08:35 Taipei = 20:35 EDT but only 19:35 EST).
ET = ZoneInfo('America/New_York')
# Cboe publishes the final VIX-family closes and VX settlements after the 16:15 ET index close; do not trust
# anything fetched before this ET time on the trading day A.
US_FINAL_AFTER = dt.time(17, 0)
TW_LIMIT = 0.105   # TWSE ±10% daily limit + slack: larger gaps than this are bad data, smaller ones can be a real crash
SKIP = 10
CLOSED = 11


class Skip(Exception):
    pass


class Closed(Exception):
    """the Taiwan market did not open today although the calendar said it would (typhoon day etc.)"""


class Fail(Exception):
    pass


def log(*a):
    print(*a, flush=True)


def http(url, tries=3, timeout=45, nocache=False):
    last = None
    for i in range(tries):
        try:
            hdr = {'User-Agent': UA, 'Accept-Language': 'en-US,en;q=0.9'}
            if nocache:
                hdr.update({'Cache-Control': 'no-cache', 'Pragma': 'no-cache'})
            req = urllib.request.Request(url, headers=hdr)
            with urllib.request.urlopen(req, timeout=timeout) as r:
                if nocache:
                    log('GET', url.split('?')[0].rsplit('/', 1)[-1], 'Last-Modified:', r.headers.get('Last-Modified'), 'Age:', r.headers.get('Age'), 'X-Cache:', r.headers.get('X-Cache') or r.headers.get('CF-Cache-Status'))
                return r.read().decode('utf-8-sig', 'replace')
        except Exception as e:  # noqa: BLE001
            last = e
            time.sleep(3 * (i + 1))
    raise Fail(f'fetch failed {url}: {last}')


def r3(x):
    return float(Decimal(str(x)).quantize(Decimal('0.001'), rounding=ROUND_HALF_UP))


# ---------------------------------------------------------------- calendars
def tw_day_kind(today):
    """'weekend' | 'holiday' (scheduled TWSE closure on a weekday) | 'open'"""
    if today.weekday() >= 5:
        return 'weekend'
    try:
        data = json.loads(http('https://openapi.twse.com.tw/v1/holidaySchedule/holidaySchedule'))
    except Exception as e:  # noqa: BLE001
        log('WARN holiday schedule unavailable:', e)
        return 'open'
    roc = f'{today.year - 1911}{today.month:02d}{today.day:02d}'
    for it in data:
        if str(it.get('Date')) == roc:
            desc = (it.get('Description') or '') + (it.get('Name') or '')
            if '開始交易' in desc or '最後交易' in desc:
                continue
            log('TW holiday:', it)
            return 'holiday'
    return 'open'


def tw_closed(today):
    """True if the Taiwan stock market is closed on `today` (weekend or scheduled holiday)."""
    return tw_day_kind(today) != 'open'


def row_day(today):
    """The Taiwan trading day whose row is built by a run on `today`.
    Saturday: the run already prepares Monday's row (A = Friday's US session), so the dashboard has Friday's
    data over the weekend; Monday only has to fill in the 0050 open."""
    return today + dt.timedelta(days=2) if today.weekday() == 5 else today


def prev_weekday(d):
    d -= dt.timedelta(days=1)
    while d.weekday() >= 5:
        d -= dt.timedelta(days=1)
    return d


def us_data_ready(A, now=None):
    """(ready, ready_at_ET): has the US session of day A been final long enough for Cboe's data to be trusted?
    Uses real New York time, so it moves by an hour automatically when US DST starts / ends."""
    now = now or dt.datetime.now(dt.timezone.utc)
    ready_at = dt.datetime.combine(A, US_FINAL_AFTER, ET)
    return now >= ready_at, ready_at


def nyse_holiday(d):
    """NYSE full-day closures by rule (used to tell a real US holiday from a late/missing Cboe file)."""
    y = d.year

    def nth(month, weekday, n):
        first = dt.date(y, month, 1)
        day = first + dt.timedelta(days=(weekday - first.weekday()) % 7 + 7 * (n - 1))
        return day

    def last(month, weekday):
        nxt = dt.date(y + (month == 12), month % 12 + 1, 1)
        day = nxt - dt.timedelta(days=1)
        return day - dt.timedelta(days=(day.weekday() - weekday) % 7)

    def observed(day):
        if day.weekday() == 5:
            return day - dt.timedelta(days=1)
        if day.weekday() == 6:
            return day + dt.timedelta(days=1)
        return day

    a, b, c = y % 19, y // 100, y % 100
    dd = (19 * a + b - b // 4 - ((b - (b + 8) // 25 + 1) // 3) + 15) % 30
    e = (32 + 2 * (b % 4) + 2 * (c // 4) - dd - c % 4) % 7
    m = (a + 11 * dd + 22 * e) // 451
    month, day = divmod(dd + e - 7 * m + 114, 31)
    easter = dt.date(y, month, day + 1)
    hs = {nth(1, 0, 3), nth(2, 0, 3), easter - dt.timedelta(days=2), last(5, 0), observed(dt.date(y, 6, 19)),
          observed(dt.date(y, 7, 4)), nth(9, 0, 1), nth(11, 3, 4), observed(dt.date(y, 12, 25))}
    ny = dt.date(y, 1, 1)
    if ny.weekday() != 5:
        hs.add(observed(ny))
    if d == dt.date(y, 12, 31) and dt.date(y + 1, 1, 1).weekday() == 5:
        pass
    return d in hs


# ---------------------------------------------------------------- data sources
def cboe_settlement(d, tries=3, timeout=45):
    txt = http(f'https://www.cboe.com/us/futures/market_statistics/settlement/csv?dt={d.isoformat()}', tries=tries, timeout=timeout)
    rows = list(csv.DictReader(io.StringIO(txt)))
    out = []
    for r in rows:
        if r.get('Product') != 'VX' or not re.fullmatch(r'VX/[A-Z]\d', r['Symbol']):
            continue
        out.append((dt.date.fromisoformat(r['Expiration Date']), Decimal(r['Price'])))
    return sorted(out)


def futures_for(A):
    """-> (M1..M7 settlement list (3dp), M1 expiry, is_us_holiday)"""
    hol = False
    d = A
    if nyse_holiday(A):
        # 美股休市日 Cboe 沒有結算檔，請求常常不是回空檔而是一直 timeout（2026-11-26 感恩節 daily-update 因此失敗）。
        # 休市日只試一次、短 timeout；讀不到就當作沒有檔案，改用前一個交易日的結算價。
        try:
            rows = cboe_settlement(d, tries=1, timeout=20)
        except Fail as e:
            log(f'{A} is a NYSE holiday and the Cboe request failed ({e}); treating as no settlement file')
            rows = []
    else:
        rows = cboe_settlement(d)
    tries = 0
    if not rows:
        if not nyse_holiday(A):
            raise Fail(f'Cboe settlement file for {A} is empty but {A} is not a NYSE holiday (file not published yet?)')
    elif nyse_holiday(A):
        raise Fail(f'{A} is a NYSE holiday but Cboe returned settlement data; check manually')
    while not rows:
        hol = True
        d -= dt.timedelta(days=1)
        rows = cboe_settlement(d)
        tries += 1
        if tries > 6:
            raise Fail('no Cboe settlement data within 6 days before A')
    if hol:
        log(f'A={A} has no settlement file -> US holiday; using settlement of {d}')
    m = [(e, p) for e, p in rows if e > A][:7]
    if len(m) < 7:
        raise Fail(f'only {len(m)} monthly contracts after {A}')
    return [r3(p) for _, p in m], m[0][0], hol


def cboe_index_close(sym, A):
    # 加時間戳參數避開 CDN 快取：快取住舊版 CSV 時，會一直讀到少一天的資料
    txt = http(f'https://cdn.cboe.com/api/global/us_indices/daily_prices/{sym}_History.csv?_={int(time.time())}', nocache=True)
    best = None
    for r in csv.DictReader(io.StringIO(txt)):
        d = dt.datetime.strptime(r['DATE'], '%m/%d/%Y').date()
        if d <= A and (best is None or d > best[0]):
            best = (d, float(r['CLOSE']))
    if best is None:
        raise Fail(f'{sym}: no history row')
    if best[0] < A and not nyse_holiday(A):   # 美股休市日本來就沒有當天收盤，直接用前一個交易日（不可套用 Yahoo 備援，否則可能混入不同日期的值）
        # Cboe's *_History.csv is published with a delay (VIX itself can lag the other indices by hours).
        # Fall back to the delayed-quote JSON, which holds the final close once the market is closed.
        q = cboe_final_quote(sym, A)
        if q is not None:
            log(f'{sym}: history CSV lags (latest {best[0]}), using final quote close {q} for {A}')
            return (A, q)
        # Cboe 的報價 JSON 也讀不到時（GitHub 主機常被擋 403），改用 Yahoo 的指數日線收盤價作備援
        y = yahoo_index_close(sym, A, best[1])
        if y is not None:
            log(f'WARN {sym}: history CSV lags (latest {best[0]}); using Yahoo close {y} for {A} (not the Cboe file)')
            return (A, y)
    return best


YAHOO_INDEX = {'VIX': '^VIX', 'VIX9D': '^VIX9D', 'VIX3M': '^VIX3M', 'VIX6M': '^VIX6M'}


def yahoo_index_close(sym, A, last_close):
    """Yahoo daily close of index `sym` for US trading day A, or None. Sanity-checked against the last Cboe close."""
    ysym = YAHOO_INDEX.get(sym)
    if not ysym:
        return None
    try:
        j = json.loads(http(f'https://query1.finance.yahoo.com/v8/finance/chart/{urllib.parse.quote(ysym)}?range=10d&interval=1d', tries=2))
        res = j['chart']['result'][0]
        closes = {}
        for ts, c in zip(res['timestamp'], res['indicators']['quote'][0]['close']):
            if c is not None:
                closes[dt.datetime.fromtimestamp(ts, dt.timezone.utc).astimezone(ET).date()] = float(c)
        c = closes.get(A)
        if c is None:
            log(f'WARN yahoo {ysym}: no bar for {A}')
            return None
        # 單日變動超過 60% 或超出合理範圍就不採用（避免拿到殘缺資料）
        if not (5 <= c <= 200) or abs(c / last_close - 1) > 0.6:
            log(f'WARN yahoo {ysym} {A} close {c} looks implausible vs last Cboe close {last_close}; ignored')
            return None
        return round(c, 2)
    except Exception as e:  # noqa: BLE001
        log(f'WARN yahoo {ysym} fallback unavailable: {e}')
        return None


def cboe_final_quote(sym, A):
    """final close of index `sym` for trading day A from Cboe's delayed-quote JSON, or None if not final/not A."""
    try:
        j = json.loads(http(f'https://cdn.cboe.com/api/global/delayed_quotes/quotes/_{sym}.json', tries=2))
        d = j['data']
        ltt = dt.datetime.fromisoformat(str(d['last_trade_time']))
        close, cur = float(d['close']), float(d['current_price'])
    except Exception as e:  # noqa: BLE001
        log(f'WARN {sym} quote fallback unavailable: {e}')
        return None
    # Cboe stamps last_trade_time in New York local time (no offset in the string)
    ltt = ltt.astimezone(ET) if ltt.tzinfo else ltt.replace(tzinfo=ET)
    if ltt.date() != A or ltt.time() < dt.time(16, 0) or abs(close - cur) > 1e-9 or close <= 0:
        log(f'WARN {sym} quote is not the final close of {A}: last_trade_time={ltt} close={close} current={cur}')
        return None
    return close


def twse_month(d):
    j = json.loads(http(f'https://www.twse.com.tw/exchangeReport/STOCK_DAY?response=json&date={d.year}{d.month:02d}01&stockNo=0050'))
    out = {}
    if j.get('stat') != 'OK':
        return out
    for row in j['data']:
        y, m, dd = row[0].split('/')
        day = dt.date(int(y) + 1911, int(m), int(dd))
        out[day] = {'open': float(row[3].replace(',', '')), 'close': float(row[6].replace(',', ''))}
    return out


def yahoo_0050():
    j = json.loads(http('https://query1.finance.yahoo.com/v8/finance/chart/0050.TW?range=1mo&interval=1d'))
    res = j['chart']['result'][0]
    q = res['indicators']['quote'][0]
    out = {}
    for ts, o, c in zip(res['timestamp'], q['open'], q['close']):
        day = dt.datetime.fromtimestamp(ts, TPE).date()
        out[day] = {'open': o, 'close': c}
    return out


def prev_close_0050(today):
    tw = {}
    tw.update(twse_month(today.replace(day=1) - dt.timedelta(days=1)))
    tw.update(twse_month(today))
    days = sorted(d for d in tw if d < today)
    if not days:
        raise Fail('TWSE: no trading day before today')
    d = days[-1]
    c = tw[d]['close']
    try:
        y = yahoo_0050().get(d)
        if y and y['close'] is not None and abs(y['close'] - c) > 0.011:
            # TWSE is the official close; Yahoo's daily bar is sometimes a few ticks off (e.g. 2026-11-06: TWSE 92.5,
            # Yahoo 92.3, confirmed 92.5 elsewhere). Only a large gap suggests a broken TWSE response.
            if abs(y['close'] / c - 1) > 0.01:
                raise Fail(f'0050 close mismatch on {d}: TWSE {c} vs Yahoo {y["close"]}')
            log(f'WARN 0050 close differs on {d}: TWSE {c} vs Yahoo {y["close"]}; using TWSE')
    except Fail:
        raise
    except Exception as e:  # noqa: BLE001
        log('WARN yahoo cross-check skipped:', e)
    log(f'0050 previous close {c} on {d}')
    return c, d


OPEN_DEADLINE = dt.time(9, 30)


def open_price_0050(today, wait_s=900, live=True):
    """TWSE (official, published after the close) if it already has `today`; otherwise Yahoo (live).
    Returns None when the market evidently did not open today: no price from either source after 09:30 Taipei,
    while both sources answered normally (live=True only; replays with --today raise Fail instead)."""
    deadline = time.time() + wait_s
    while True:
        tw = None
        tw_ok = ya_ok = True
        try:
            tw = twse_month(today).get(today)
        except Exception as e:  # noqa: BLE001
            tw_ok = False
            log('WARN twse:', e)
        ya = None
        try:
            ya = yahoo_0050().get(today)
        except Exception as e:  # noqa: BLE001
            ya_ok = False
            log('WARN yahoo:', e)
        yo = round(float(ya['open']), 2) if ya and ya.get('open') else None
        if tw:
            if yo is not None and abs(tw['open'] - yo) > 0.011:
                log(f'WARN 0050 open differs: TWSE {tw["open"]} vs Yahoo {yo}; using TWSE')
            return tw['open']
        if yo is not None:
            return yo
        now = dt.datetime.now(TPE)
        if live and now.date() == today and now.time() >= OPEN_DEADLINE:
            if tw_ok and ya_ok:
                log(f'no 0050 price for {today} from TWSE or Yahoo at {now:%H:%M} -> market did not open today')
                return None
            raise Fail('0050 price sources unavailable; cannot tell whether the market opened')
        if time.time() > deadline:
            raise Fail(f'no 0050 open price for {today} after waiting')
        log('open price not available yet, retry in 60s')
        time.sleep(60)


# ---------------------------------------------------------------- workbook helpers
def load_row5(path):
    ws = openpyxl.load_workbook(path, read_only=False).active
    return ws


def recalc(path, timeout=900):
    """Recalculate every formula with LibreOffice and store the file in place."""
    path = str(Path(path).resolve())
    with tempfile.TemporaryDirectory(prefix='lo-profile-') as pd:
        url = Path(pd).as_uri()
        subprocess.run(['soffice', '--headless', '--terminate_after_init', f'-env:UserInstallation={url}'],
                       capture_output=True, timeout=120, env={**os.environ, 'SAL_USE_VCLPLUGIN': 'svp'})
        macro_dir = Path(pd) / 'user' / 'basic' / 'Standard'
        if not macro_dir.exists():
            raise Fail('LibreOffice profile not created')
        (macro_dir / 'Module1.xba').write_text(
            '<?xml version="1.0" encoding="UTF-8"?>\n'
            '<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">\n'
            '<script:module xmlns:script="http://openoffice.org/2000/script" script:name="Module1" script:language="StarBasic">\n'
            'Sub RecalculateAndSave()\n  ThisComponent.calculateAll()\n  ThisComponent.store()\n  ThisComponent.close(True)\nEnd Sub\n'
            '</script:module>')
        before = os.stat(path)
        r = subprocess.run(['soffice', '--headless', '--norestore', f'-env:UserInstallation={url}',
                            'vnd.sun.star.script:Standard.Module1.RecalculateAndSave?language=Basic&location=application', path],
                           capture_output=True, text=True, timeout=timeout, env={**os.environ, 'SAL_USE_VCLPLUGIN': 'svp'})
        if r.returncode != 0:
            raise Fail(f'soffice failed: {r.stderr[:300]}')
        after = os.stat(path)
        if (after.st_mtime_ns, after.st_size) == (before.st_mtime_ns, before.st_size):
            raise Fail('LibreOffice did not rewrite the file')


ERRS = ('#VALUE!', '#DIV/0!', '#REF!', '#NAME?', '#NULL!', '#NUM!', '#N/A')


def check_recalculated(path, expect):
    """no formula errors above row 60 (the 4 known errors sit at the very bottom); row 5 outputs present."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    bad = []
    total = 0
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value in ERRS:
                total += 1
                if c.row <= 60:
                    bad.append(c.coordinate)
    if bad:
        raise Fail(f'formula errors near the top: {bad[:10]}')
    if total > 6:
        raise Fail(f'unexpected number of formula errors: {total}')
    for k, v in expect.items():
        got = ws[k].value
        if isinstance(v, dt.date):
            got = got.date() if isinstance(got, dt.datetime) else got
            ok = got == v
        elif isinstance(v, float):
            ok = got is not None and abs(float(got) - v) < 1e-6
        else:
            ok = got == v
        if not ok:
            raise Fail(f'verify {k}: expected {v}, got {got}')
    if ws['AK5'].value in (None, ''):
        raise Fail('AK5 (strategy signal) is empty after recalculation')
    log(f'recalc ok: {total} known bottom errors; signals AK5={ws["AK5"].value} AM5={ws["AM5"].value} '
        f'AO5={ws["AO5"].value} AQ5={ws["AQ5"].value} AS5={ws["AS5"].value}')
    return ws


# ---------------------------------------------------------------- modes
def etf_opens(today):
    """00635U / 00682U 今日開盤價（Yahoo，與 0050 開盤同一時間點取得）；取不到的略過，之後由 14:40 的 K 棒排程補上"""
    out = {'date': today.isoformat()}
    for sym in ('00635U', '00682U', '00865B'):
        try:
            j = json.loads(http(f'https://query1.finance.yahoo.com/v8/finance/chart/{sym}.{"TWO" if sym == "00865B" else "TW"}?range=5d&interval=1d', tries=2))
            res = j['chart']['result'][0]
            q = res['indicators']['quote'][0]
            for ts, o in zip(res['timestamp'], q['open']):
                if dt.datetime.fromtimestamp(ts, TPE).date() == today and o:
                    out[sym] = round(float(o), 2)
            log(f'{sym} open (Yahoo):', out.get(sym))
        except Exception as e:  # noqa: BLE001
            log(f'WARN {sym} open unavailable:', e)
    return out


def etf_sync(path, opens=None):
    """FED / PCE / 00635U / 00682U 欄位（BQ:BZ）：盡力而為，失敗只記警告，不影響主流程"""
    try:
        etf_cols.sync(path, opens=opens)
    except Exception as e:  # noqa: BLE001
        log('WARN etf_cols sync skipped:', e)


def mode_close(a, today):
    today = row_day(today)
    kind = tw_day_kind(today)
    if kind == 'weekend':
        raise Skip('weekend')
    A = prev_weekday(today)
    tw_row = kind == 'holiday'      # Taiwan closed, but the US session of A may have happened -> "TW-closed row"
    if tw_row and nyse_holiday(A):
        raise Skip(f'both markets closed (Taiwan holiday {today}, NYSE holiday {A}): no row')
    ws = load_row5(a.file)
    a5, az5 = ws['A5'].value.date(), ws['AZ5'].value.date()
    if a5 >= A or az5 >= today:
        raise Skip(f'already done (A5={a5}, AZ5={az5})')
    ok, ready_at = us_data_ready(A, taipei_now(a.today).astimezone(dt.timezone.utc))
    if not ok:
        raise Skip(f'US data for {A} not final yet (ready after {ready_at:%Y-%m-%d %H:%M %Z}); a later run will pick it up')
    old = {c: ws[f'{c}5'].value for c in list('BCDEFGH') + list('MNOPQ') + ['BB']}
    fut, m1exp, hol = futures_for(A)
    if tw_row and hol:
        raise Skip(f'both markets closed (Taiwan holiday {today}, no US session on {A}): no row')
    if tw_row:
        log(f'Taiwan market closed on {today}: adding a TW-closed row (BA stays empty) for US session {A}')
    K = (m1exp - A).days - 1
    idx = {}
    for sym, col in zip(['VIX9D', 'VIX', 'VIX3M', 'VIX6M', 'VIX1Y'], 'MNOPQ'):
        d, v = cboe_index_close(sym, A)
        if not hol and d != A:
            # Cboe 的歷史檔通常在美股收盤後數小時才補上當天；收盤後 15 小時內還沒有 → 視為「尚未發布」，
            # 這次略過、讓下一次排程再試（不寄失敗通知）；超過仍沒有才算真的異常。
            now_utc = taipei_now(a.today).astimezone(dt.timezone.utc)
            if now_utc < ready_at.astimezone(dt.timezone.utc) + dt.timedelta(hours=15):
                raise Skip(f'{sym} history not published yet for {A} (latest {d}); a later run will pick it up')
            raise Fail(f'{sym} history has no row for {A} (latest {d})')
        idx[col] = v
    bb, bbday = prev_close_0050(today)
    vals = dict(zip('BCDEFGH', fut))
    vals.update(idx)
    vals['K'] = K
    vals['BB'] = bb
    if tw_row:
        vals['BA'] = bb             # Taiwan closed: the 0050 "open" is filled with the previous close
    # sanity
    for k, v in vals.items():
        if not isinstance(v, (int, float)) or v < 0:
            raise Fail(f'bad value {k}={v}')
    for c in 'MNOPQ':
        if not 5 <= vals[c] <= 200:   # VIX peaked at 89.5 (2008); short-dated indices (VIX9D) can be even higher
            raise Fail(f'{c}={vals[c]} out of range')
    # Futures may legitimately jump a lot in a volatility spike (e.g. VIX +70% in one session), so the allowed
    # day-over-day move scales with the move of the VIX index itself: max(25%, 1.5 x |VIX move|), never above 100%.
    vix_move = abs(vals['N'] / float(old['N']) - 1) if old.get('N') else 0.0
    fut_limit = min(1.0, max(0.25, 1.5 * vix_move))
    for c in 'BCDEFGH':
        o = old[c]
        if o and abs(vals[c] / float(o) - 1) > fut_limit:
            raise Fail(f'{c}: {vals[c]} deviates >{fut_limit:.0%} from previous {o} (VIX moved {vix_move:.0%})')
    # TWSE daily price limit is 10%, so only a move beyond that (plus a little slack) can be bad data
    if old['BB'] and abs(bb / float(old['BB']) - 1) > TW_LIMIT:
        raise Fail(f'BB {bb} deviates >{TW_LIMIT:.1%} from previous {old["BB"]}')
    if not 0 <= K <= 45:
        raise Fail(f'K={K} out of range')
    log(f'A={A} az={today} holiday={hol} K={K} {vals}')
    tmp = str(Path(a.file).with_suffix('.new.xlsx'))
    sets = [f'{k}={vals[k]}' for k in vals]
    daily_row.cmd_insert(SimpleNamespace(src=a.file, dst=tmp, a=A.isoformat(), az=today.isoformat(), holiday=hol, set=sets))
    etf_sync(tmp)
    recalc(tmp)
    expect = {'A5': A, 'AZ5': today, 'BB5': bb, 'K5': float(K)}
    expect.update({f'{k}5': float(v) for k, v in vals.items() if k not in ('K', 'BB')})
    check_recalculated(tmp, expect)
    if not a.dry_run:
        os.replace(tmp, a.file)
    else:
        log('dry-run: result kept at', tmp)
    return f'inserted {A}/{today}'


def mode_open(a, today):
    if tw_closed(today):
        raise Skip('Taiwan market closed today')
    ws = load_row5(a.file)
    if ws['AZ5'].value.date() != today:
        # 收盤列是等 Cboe 歷史檔補上美股當天資料後才產生的；美股收盤後 15 小時內還沒有，開盤步驟也先略過，等下次排程
        A = prev_weekday(today)
        _, ready_at = us_data_ready(A)
        if dt.datetime.now(dt.timezone.utc) < ready_at.astimezone(dt.timezone.utc) + dt.timedelta(hours=15):
            raise Skip(f'today\'s row not created yet (US data for {A} still pending); open step will run later')
        raise Fail(f'AZ5={ws["AZ5"].value} is not today; the close step has not produced today\'s row')
    if ws['BA5'].value not in (None, ''):
        raise Skip('BA5 already filled')
    bb = float(ws['BB5'].value)
    o = open_price_0050(today, a.wait, live=not a.today)
    if o is None:
        if nyse_holiday(ws['A5'].value.date()):
            raise Closed(f'{today}: no trading data after {OPEN_DEADLINE:%H:%M} and no US session on {ws["A5"].value.date()}')
        # unscheduled Taiwan closure (typhoon ...) but the US session happened: keep the row, open = previous close
        o = bb
        log(f'{today}: Taiwan market did not open; BA filled with the previous close {bb}')
    if not o > 0 or abs(o / bb - 1) > TW_LIMIT:
        raise Fail(f'open {o} deviates >{TW_LIMIT:.1%} from previous close {bb}')
    tmp = str(Path(a.file).with_suffix('.new.xlsx'))
    daily_row.cmd_set(SimpleNamespace(src=a.file, dst=tmp, expect_az=today.isoformat(), set=[f'BA={o}']))
    etf_sync(tmp, etf_opens(today))
    recalc(tmp)
    check_recalculated(tmp, {'AZ5': today, 'BA5': o})
    if not a.dry_run:
        os.replace(tmp, a.file)
    else:
        log('dry-run: result kept at', tmp)
    return f'open {o}'


def taipei_now(today_override):
    return dt.datetime.now(TPE) if not today_override else dt.datetime.combine(
        dt.date.fromisoformat(today_override), dt.time(23, 59), TPE)


def mode_plan(a, today):
    """Cheap check (no market-data download): is there anything to do right now? prints NEED=true/false."""
    need = False
    real_today = today
    today = row_day(today)
    kind = tw_day_kind(today)
    if kind != 'weekend':
        ws = load_row5(a.file)
        a5, az5, ba5 = ws['A5'].value.date(), ws['AZ5'].value.date(), ws['BA5'].value
        A = prev_weekday(today)
        need_close = not (a5 >= A or az5 >= today) and not (kind == 'holiday' and nyse_holiday(A))
        if need_close and not us_data_ready(A, taipei_now(a.today).astimezone(dt.timezone.utc))[0]:
            log(f'plan: US data for {A} not final yet (New York time)')
            need_close = False
        late = taipei_now(a.today).time() >= dt.time(9, 0)
        need_open = real_today == today and kind == 'open' and late and (need_close or (az5 == today and ba5 in (None, '')))
        need = need_close or need_open
        if not need and taipei_now(a.today).time() >= AUDIT_FROM and az5 == today and ba5 not in (None, ''):
            try:
                t = twse_month(today).get(today)
                if t and abs(float(ba5) - t['open']) > 0.011:
                    need = True
                    log(f'plan: audit needed (BA5={ba5}, TWSE open={t["open"]})')
            except Exception as e:  # noqa: BLE001
                log('WARN plan audit check failed:', e)
        log(f'plan: kind={kind} A5={a5} AZ5={az5} BA5={ba5} need_close={need_close} need_open={need_open}')
    print('NEED=' + ('true' if need else 'false'))
    return 'plan'


AUDIT_FROM = dt.time(14, 30)


def audit_open(a, today):
    """After the close: compare BA5 (morning, Yahoo) with the official TWSE open; correct it if they differ."""
    if taipei_now(a.today).time() < AUDIT_FROM or tw_closed(today):
        raise Skip('audit not due')
    ws = load_row5(a.file)
    if ws['AZ5'].value.date() != today or ws['BA5'].value in (None, ''):
        raise Skip('no open price to audit')
    t = twse_month(today).get(today)
    if not t:
        raise Skip('TWSE has no data for today yet')
    cur = float(ws['BA5'].value)
    if abs(cur - t['open']) <= 0.011:
        raise Skip(f'BA5 {cur} matches TWSE open')
    log(f'AUDIT: BA5 {cur} != TWSE open {t["open"]}, correcting')
    tmp = str(Path(a.file).with_suffix('.new.xlsx'))
    daily_row.cmd_set(SimpleNamespace(src=a.file, dst=tmp, expect_az=today.isoformat(), set=[f'BA={t["open"]}']))
    recalc(tmp)
    check_recalculated(tmp, {'AZ5': today, 'BA5': t['open']})
    if not a.dry_run:
        os.replace(tmp, a.file)
    return f'corrected open {cur} -> {t["open"]}'


def git(*args, check=True):
    r = subprocess.run(['git', *args], capture_output=True, text=True)
    if check and r.returncode != 0:
        raise Fail(f'git {" ".join(args)} failed: {r.stderr.strip()[:300]}')
    return r.stdout.strip()


def top_row(path_or_bytes):
    import io as _io
    src = _io.BytesIO(path_or_bytes) if isinstance(path_or_bytes, bytes) else path_or_bytes
    ws = openpyxl.load_workbook(src, read_only=True).active
    return ws['A5'].value.date(), ws['AZ5'].value.date(), ws['BA5'].value


def undo_today_row(a, today):
    """The market is closed today: take the row for `today` out again.
    1) discard what this run changed in the working copy;
    2) if an earlier run already committed today's row (and nobody but the bot did), revert that commit."""
    path = a.file
    try:
        subprocess.run(['git', 'checkout', '--', path], check=True, capture_output=True)
    except Exception as e:  # noqa: BLE001
        log('WARN could not restore working copy:', e)
    try:
        _, az5, ba5 = top_row(path)
    except Exception as e:  # noqa: BLE001
        log('WARN cannot read top row:', e)
        return
    if az5 != today or ba5 not in (None, ''):
        log('no row for today in the repo file; nothing to revert')
        return
    sha = git('log', '-1', '--format=%H', '--', path)
    author = git('log', '-1', '--format=%an', '--', path)
    if author != 'github-actions':
        log(f'WARN today\'s row was added by {author} (commit {sha[:7]}); not reverting automatically')
        return
    try:
        raw = subprocess.run(['git', 'show', f'{sha}~1:{path}'], capture_output=True, check=True).stdout
        _, paz, _ = top_row(raw)
    except Exception as e:  # noqa: BLE001
        log('WARN cannot inspect parent version:', e)
        return
    if paz >= today:
        log('parent version already has today\'s row; not reverting')
        return
    git('config', 'user.name', 'github-actions')
    git('config', 'user.email', 'actions@github.com')
    git('revert', '--no-edit', sha)
    log(f'reverted commit {sha[:7]} (row {today} removed because the market was closed)')


def mode_auto(a, today):
    """Do whatever is pending: close step first, then (from 09:00 Taipei) the open-price step."""
    done = []
    try:
        done.append(mode_close(a, today))
    except Skip as e:
        log('close step skipped:', e)
    if taipei_now(a.today).time() >= dt.time(9, 0):
        try:
            done.append(mode_open(a, today))
        except Skip as e:
            log('open step skipped:', e)
        except Closed as e:
            log('MARKET CLOSED TODAY:', e)
            undo_today_row(a, today)
            raise
    else:
        log('before 09:00 Taipei: open step not due yet')
    try:
        done.append(audit_open(a, today))
    except Skip as e:
        log('audit skipped:', e)
    if not done:
        raise Skip('nothing to do')
    return '; '.join(done)


def mode_selftest(a, today):
    """Fetch everything for A=prev weekday of `today` and print it (no workbook is written)."""
    A = prev_weekday(today)
    fut, m1, hol = futures_for(A)
    log('futures', fut, 'M1 expiry', m1, 'holiday', hol, 'K', (m1 - A).days - 1)
    for sym in ['VIX9D', 'VIX', 'VIX3M', 'VIX6M', 'VIX1Y']:
        log(sym, cboe_index_close(sym, A))
    log('prev close', prev_close_0050(today))
    ys = yahoo_0050()
    log('yahoo last bars', [(str(k), v) for k, v in sorted(ys.items())[-4:]])
    log('twse last rows', sorted(twse_month(today).items())[-3:])
    log('open', open_price_0050(today, 0))
    log('tw_closed', tw_closed(today))
    for d in (dt.date(2026, 1, 1), dt.date(2026, 4, 3), dt.date(2026, 7, 3), dt.date(2026, 11, 26), dt.date(2026, 12, 25), dt.date(2026, 10, 16)):
        log('nyse_holiday', d, nyse_holiday(d))
    return 'selftest'


def main():
    p = argparse.ArgumentParser()
    p.add_argument('mode', choices=['close', 'open', 'auto', 'plan', 'selftest'])
    p.add_argument('--file', default='data/latest.xlsx')
    p.add_argument('--today')
    p.add_argument('--dry-run', action='store_true')
    p.add_argument('--wait', type=int, default=900, help='seconds to wait for the 0050 open price')
    a = p.parse_args()
    today = dt.date.fromisoformat(a.today) if a.today else dt.datetime.now(TPE).date()
    try:
        msg = {'close': mode_close, 'open': mode_open, 'auto': mode_auto, 'plan': mode_plan, 'selftest': mode_selftest}[a.mode](a, today)
        log('DONE:', msg)
        return 0
    except Skip as e:
        log('SKIP:', e)
        return SKIP
    except Closed as e:
        log('CLOSED:', e)
        return CLOSED
    except Fail as e:
        log('FAIL:', e)
        return 1


if __name__ == '__main__':
    sys.exit(main())
