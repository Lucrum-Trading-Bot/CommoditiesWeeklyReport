"""Official market and statistical feeds, validated analyst inputs, local cache and numerical history.

Every automatic observation keeps its actual observation date, publication date and instrument identity.
Missing observations stay missing. The EarningsAPI key is never written to a log, cache file or exception message.
"""
import csv
import io
import json
import math
import re
import time as clock
from datetime import date, datetime, time, timedelta
from pathlib import Path
from tempfile import TemporaryDirectory

import pandas as pd

from calculations import *

ROOT = Path(__file__).resolve().parent
USER_AGENT = {'User-Agent': 'Mozilla/5.0 (compatible; LucrumResearch/1.0)'}

# ---------------------------------------------------------------- workbooks
# One workbook per owner; every block has a fixed position, title, header row and ID order.
SCHEMAS = {
    'storage': ['key', 'indicator', 'latest_pct', 'gas_day', 'previous_pct', 'previous_gas_day', 'source'],
    'production': ['key', 'indicator', 'latest_tbd', 'reference_month', 'previous_tbd', 'previous_month', 'publication_date', 'source'],
    'events': ['date', 'time', 'type', 'event', 'previous', 'consensus', 'unit', 'source'],
    'text': ['key', 'text', 'observation_date', 'source'],
}
FILES = {
    '01_prices_curves.xlsx': {'text': ['development_prices']},
    '02_supply_demand_positioning.xlsx': {'storage': ['eu_gas_storage'], 'production': ['opec_plus'],
                                          'text': ['development_supply_positioning']},
    '03_events_developments_risks.xlsx': {'events': [None] * EVENT_SLOTS, 'text': ['development_events', 'catalyst', 'risk']},
}
SHEETS = ('Inputs', 'Research notes')
SECTION_TITLES = {'storage': 'EU gas storage (GIE AGSI+)', 'production': 'OPEC+ crude production (OPEC MOMR)',
                  'events': 'Additional upcoming events', 'text': 'Bulletin text'}
LABELS = {'key': 'ID (keep)', 'indicator': 'Indicator', 'latest_pct': 'Latest (% full)', 'gas_day': 'Gas day (date)',
          'previous_pct': 'Previous (% full)', 'previous_gas_day': 'Previous gas day (date)', 'source': 'Source URL',
          'latest_tbd': 'Latest (tb/d)', 'reference_month': 'Reference month', 'previous_tbd': 'Previous month (tb/d)',
          'previous_month': 'Previous reference month', 'publication_date': 'MOMR publication date',
          'date': 'Event date', 'time': 'Time (Amsterdam)', 'type': 'Event type', 'event': 'Release/event',
          'previous': 'Previous', 'consensus': 'Consensus', 'unit': 'Unit',
          'text': 'Text (max. 110 characters)', 'observation_date': 'Observation date'}
INDICATOR_LABELS = {'eu_gas_storage': 'EU aggregate storage, % of capacity filled',
                    'opec_plus': 'DoC crude oil production, secondary sources (total DoC)'}
RESEARCH_HEADERS = ('Topic', 'What to check', 'Your explanation', 'Source URL(s)')
RESEARCH_TOPICS = {
    '01_prices_curves.xlsx': (
        ('Energy markets', 'What drove crude oil and natural gas prices this week?'),
        ('Metals markets', 'What drove precious and industrial metal prices this week?'),
        ('Agricultural markets', 'What drove wheat, corn and soybean prices this week?'),
        ('Futures curves', 'How have futures curves and calendar spreads changed, and what do these changes indicate about '
                           'physical-market conditions?')),
    '02_supply_demand_positioning.xlsx': (
        ('Energy balances', 'What changed in energy inventories, gas storage and OPEC+ production, and why does it matter?'),
        ('Industrial metals', 'What changed in copper and aluminium inventories, and what does this indicate about supply and demand?'),
        ('Agricultural balances', 'How have global wheat, corn and soybean supply-and-demand balances changed?'),
        ('Futures positioning', 'How has managed-money positioning changed across the covered commodities, and what does it '
                                'indicate about market sentiment?')),
    '03_events_developments_risks.xlsx': (
        ('Economic releases', 'Which upcoming economic releases matter most for commodity markets, and why?'),
        ('Commodity-specific releases', 'Which upcoming inventory, production, agricultural or positioning releases matter most?'),
        ('Developments & catalyst', 'What are the most important recent developments and upcoming commodity-market catalyst?'),
        ('Risks', 'What supply, demand, geopolitical or policy risks could materially change the market outlook?')),
}
DEVELOPMENT_SOURCES = {'development_prices': 'Prices & curves', 'development_supply_positioning': 'Supply, demand & positioning',
                       'development_events': 'Events & risks'}


def blocks(name):
    """(section, keys, title row) for each block; the header row follows the title, entries follow the header."""
    row = 5
    for section, keys in FILES[name].items():
        yield section, keys, row
        row += len(keys) + 3


def header_labels(section):
    return [LABELS[f] for f in SCHEMAS[section]]


def read_inputs(folder, warn):
    """Read every block of the three submissions; a workbook with the wrong layout is rejected as a whole."""
    from openpyxl import load_workbook
    result = {section: [] for section in SCHEMAS}
    accepted = []
    for name in FILES:
        path = Path(folder) / name
        if not path.is_file():
            warn(f'{name}: submission missing'); continue
        try:
            wb = load_workbook(path, read_only=True, data_only=True)
            pending = {}
            try:
                if tuple(wb.sheetnames) != SHEETS:
                    raise ValueError(f'sheets must be exactly {", ".join(SHEETS)}')
                sh = wb['Inputs']
                for section, keys, row in blocks(name):
                    width = len(SCHEMAS[section])
                    rows = [tuple(r) + (None,) * (width - len(r)) for r in
                            sh.iter_rows(min_row=row, max_row=row + 1 + len(keys), max_col=width, values_only=True)]
                    rows += [(None,) * width] * (len(keys) + 2 - len(rows))
                    if rows[0][0] != SECTION_TITLES[section] or list(rows[1]) != header_labels(section):
                        raise ValueError(f'unexpected {section} title or headers')
                    entries = [dict(zip(SCHEMAS[section], r)) for r in rows[2:]]
                    if 'key' in SCHEMAS[section]:
                        if [e.get('key') for e in entries] != keys:
                            raise ValueError(f'unexpected {section} IDs or order')
                    else:
                        entries = [e for e in entries if any(_text(v) for v in e.values())]
                    pending[section] = entries
            finally:
                wb.close()
            for section, entries in pending.items():
                result[section].extend(entries)
            accepted.append(name)
        except Exception as e:
            warn(f'{name}: submission rejected ({e})')
    result['accepted'] = accepted
    return result


# ---------------------------------------------------------------- validation helpers
def _text(v):
    if v is None or (isinstance(v, float) and v != v):
        return ''
    if isinstance(v, datetime):
        return v.date().isoformat() if v.time() == datetime.min.time() else v.isoformat()
    if isinstance(v, date):
        return v.isoformat()
    return str(v).strip()


def source(v):
    return isinstance(v, str) and v.strip().startswith(('https://', 'http://')) and len(v.strip()) > 12


def bounded_text(v, limit):
    v = ' '.join(_text(v).split())
    return v if len(v) <= limit else ''


def month_text(v):
    """A reference month as YYYY-MM (Excel dates are accepted)."""
    if isinstance(v, (datetime, date)):
        return ym(v)
    t = _text(v)
    return t if re.fullmatch(r'20\d{2}-(0[1-9]|1[0-2])', t) else ''


def keyed(rows, allowed, warn):
    result, duplicates = {}, set()
    for r in rows:
        k = r.get('key')
        if k not in allowed:
            warn(f'Unknown input key: {k}'); continue
        if k in result:
            duplicates.add(k); warn(f'Duplicate key: {k}; ignored')
        result[k] = r
    return {k: r for k, r in result.items() if k not in duplicates}


def same_number(a, b, tol=1e-9):
    return a is not None and b is not None and abs(a - b) <= tol * max(1.0, abs(a), abs(b))


# ---------------------------------------------------------------- cache and network
def atomic_write(path, content):
    """Replace a cache or output entry only after a complete write."""
    path = Path(path); path.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=path.parent) as tmp:
        staged = Path(tmp) / path.name
        staged.write_bytes(content if isinstance(content, bytes) else content.encode('utf-8'))
        staged.replace(path)


def fresh(path, max_age=86400):
    try:
        return 0 <= clock.time() - Path(path).stat().st_mtime <= max_age
    except (OSError, TypeError):
        return False


def http_get(url, params=None, timeout=30, headers=USER_AGENT):
    import requests
    try:
        return requests.get(url, params=params, timeout=timeout, headers=headers, allow_redirects=False)
    except requests.RequestException:
        raise RuntimeError('network request failed') from None


def cached_download(url, path, offline=False, refresh=False, max_age=86400, params=None, validate=None):
    """Bytes of a public file, reused for max_age seconds; offline runs use any cached copy.
    A failed download falls back to the cached copy (the caller is told through the returned flag)."""
    path = Path(path)
    if path.exists() and (offline or (not refresh and fresh(path, max_age))):
        return path.read_bytes(), True
    if offline:
        raise RuntimeError('not cached')
    try:
        r = http_get(url, params)
        if r.status_code != 200:
            raise RuntimeError(f'HTTP {r.status_code}')
        if validate:
            validate(r.content)
        atomic_write(path, r.content)
        return r.content, False
    except Exception:
        if path.exists():
            return path.read_bytes(), True
        raise


class Feeds:
    """Run options and per-run memo for the automatic feeds."""

    def __init__(self, cache, warn, refresh=False, offline=False, now=None):
        self.cache, self.warn, self.refresh, self.offline = Path(cache), warn, refresh, offline
        self.now = now or datetime.now(TZ)
        self.memo = {}


# ---------------------------------------------------------------- contract settlement store
def _store_path(feeds, key, month):
    return feeds.cache / 'settlements' / key / f'{month}.json'


def load_store(path):
    try:
        obj = json.loads(Path(path).read_text())
        prices = {date.fromisoformat(d): float(v) for d, v in obj.get('prices', {}).items() if num(v) is not None and float(v) > 0}
        return {'identity': obj.get('identity'), 'prices': prices, 'complete_through': day(obj.get('complete_through'))}
    except (OSError, ValueError, TypeError, AttributeError):
        return {'identity': None, 'prices': {}, 'complete_through': None}


def merge_store(path, identity, new, complete_through, warn):
    """Add new settlements; a settlement already stored is never replaced (the first retrieved vintage is kept)."""
    store = load_store(path)
    prices = dict(store['prices'])
    for d, v in new.items():
        if d in prices and not same_number(prices[d], v, 1e-7):
            warn(f'{identity} {d}: provider now reports {v} instead of the stored {prices[d]}; stored settlement kept')
            continue
        prices[d] = v
    through = max([x for x in (store['complete_through'], complete_through) if x], default=None)
    atomic_write(path, json.dumps({'identity': identity, 'complete_through': through.isoformat() if through else None,
                                   'prices': {d.isoformat(): v for d, v in sorted(prices.items())}}))
    return {'identity': identity, 'prices': prices, 'complete_through': through}


def _yahoo_history(symbol, start, end):
    import yfinance as yf
    frame = yf.Ticker(symbol).history(start=start.isoformat(), end=(end + timedelta(days=1)).isoformat(), auto_adjust=False)
    if frame is None or frame.empty:
        return {}
    return {i.date(): yahoo_price(v) for i, v in frame['Close'].items() if num(v) is not None and float(v) > 0}


def yahoo_price(v):
    """Yahoo stores prices as single-precision floats (about 7 significant digits): six significant digits recover the
    published settlement of every contract used here (ticks: 0.01 USD/bbl, 0.001 USD/MMBtu, 0.1 USD/oz, 0.005 USD/oz,
    0.0005 USD/lb, 0.25 US¢/bu)."""
    v = float(v)
    return round(v, max(0, 5 - math.floor(math.log10(abs(v)))))


ICE_PRODUCTS = {'brent': {'productId': 254, 'hubId': 403, 'spec': 219, 'name': 'Brent Crude Futures'},
                'ttf': {'productId': 4331, 'hubId': 7979, 'spec': 27996665, 'name': 'Dutch TTF Natural Gas Futures'}}
ICE_BASE = 'https://www.ice.com'
MONTH_ABBR = ('Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec')


def ice_strip_month(strip):
    """'Feb27' -> '2027-02'; quarters, seasons and other strips -> None."""
    m = re.fullmatch(r'([A-Z][a-z]{2})(\d{2})', str(strip).strip().strip('="'))
    if not m or m[1] not in MONTH_ABBR:
        return None
    return f'20{m[2]}-{MONTH_ABBR.index(m[1]) + 1:02d}'


def ice_expiry_parse(text):
    """{delivery month: last trading day} from ICE's published expiry calendar CSV."""
    out = {}
    for row in csv.DictReader(io.StringIO(text.lstrip('\ufeff'))):
        month = ice_strip_month(row.get('CONTRACT SYMBOL', ''))
        ltd = row.get('LTD', '').strip()
        if month and ltd:
            out[month] = datetime.strptime(ltd, '%m/%d/%Y').date()
    if not out:
        raise ValueError('empty ICE expiry calendar')
    return out


def ice_expiries(feeds, product):
    """Last trading days, merged with every calendar retrieved before (expired contracts keep their dates)."""
    key = ('ice_expiry', product)
    if key in feeds.memo:
        return feeds.memo[key]
    path = feeds.cache / 'ice' / f'{product}_expiry.json'
    try:
        stored = {k: date.fromisoformat(v) for k, v in json.loads(path.read_text()).items()}
    except (OSError, ValueError, AttributeError):
        stored = {}
    if not feeds.offline and (feeds.refresh or not fresh(path)):
        try:
            r = http_get(f'{ICE_BASE}/api/productguide/spec/{ICE_PRODUCTS[product]["spec"]}/expiry/csv')
            if r.status_code != 200:
                raise RuntimeError(f'HTTP {r.status_code}')
            stored.update(ice_expiry_parse(r.text))
            atomic_write(path, json.dumps({k: v.isoformat() for k, v in sorted(stored.items())}))
        except Exception as e:
            feeds.warn(f'ICE {product} expiry calendar unavailable ({e}); using stored dates and the documented rule')
    feeds.memo[key] = stored
    return stored


def ice_markets(feeds, product):
    """{delivery month: ICE market id} for listed monthly contracts, merged with ids stored earlier."""
    key = ('ice_markets', product)
    if key in feeds.memo:
        return feeds.memo[key]
    path = feeds.cache / 'ice' / f'{product}_markets.json'
    try:
        stored = json.loads(path.read_text())
    except (OSError, ValueError):
        stored = {}
    if not feeds.offline:
        try:
            p = ICE_PRODUCTS[product]
            r = http_get(f'{ICE_BASE}/marketdata/api/productguide/charting/contract-data', {'productId': p['productId'], 'hubId': p['hubId']})
            if r.status_code != 200:
                raise RuntimeError(f'HTTP {r.status_code}')
            for row in r.json():
                month = ice_strip_month(row.get('marketStrip'))
                if month and isinstance(row.get('marketId'), int):
                    stored[month] = row['marketId']
            atomic_write(path, json.dumps(dict(sorted(stored.items()))))
        except Exception as e:
            feeds.warn(f'ICE {product} contract list unavailable ({e}); stored settlements only')
    feeds.memo[key] = stored
    return stored


def ice_history_parse(payload):
    out = {}
    for stamp, value in payload.get('bars', []):
        d = datetime.strptime(stamp, '%a %b %d %H:%M:%S %Y').date()
        v = num(value)
        if v is not None and v > 0:
            out[d] = v
    return out


SGX_BASE = 'https://api.sgx.com/derivatives/v1.0'


def sgx_contracts(feeds):
    """{delivery month: last trading date} of SGX FEF iron ore futures, merged with stored dates."""
    if 'sgx' in feeds.memo:
        return feeds.memo['sgx']
    path = feeds.cache / 'sgx' / 'FEF_contracts.json'
    try:
        stored = {k: date.fromisoformat(v) for k, v in json.loads(path.read_text()).items()}
    except (OSError, ValueError, AttributeError):
        stored = {}
    if not feeds.offline and (feeds.refresh or not fresh(path)):
        try:
            r = http_get(f'{SGX_BASE}/contract-code/FEF', {'order': 'asc', 'orderby': 'delivery-month', 'category': 'futures', 'session': '-1'})
            if r.status_code != 200:
                raise RuntimeError(f'HTTP {r.status_code}')
            for row in r.json()['data']:
                if re.fullmatch(r'FEF[FGHJKMNQUVXZ]\d{2}', row.get('symbol', '')) and 'Iron Ore' in row.get('contract-name', ''):
                    stored[row['delivery-month']] = date.fromisoformat(row['last-trading-date'])
            atomic_write(path, json.dumps({k: v.isoformat() for k, v in sorted(stored.items())}))
        except Exception as e:
            feeds.warn(f'SGX iron ore contract list unavailable ({e}); using stored dates and the documented rule')
    feeds.memo['sgx'] = stored
    return stored


def sgx_history_parse(payload, symbol):
    """Daily settlement prices by trading date (base-date); SGX reports holidays as 0, which are skipped."""
    out = {}
    for row in payload.get('data') or []:
        if row.get('symbol') != symbol:
            continue
        v = num(row.get('daily-settlement-price-abs'))
        d = datetime.strptime(str(row.get('base-date')), '%Y%m%d').date()
        if v is not None and v > 0:
            out[d] = v
    return out


def roll_dates(feeds, key, first, last):
    """{delivery month: first date the contract is no longer the nearby}, for months first..last."""
    meta = PRICES[key]; months = [add_months(first, k) for k in range(month_index(last) - month_index(first) + 1)]
    if meta['source'] == 'cme':
        return {m: cme_roll_date(meta['root'], m) for m in months}
    if meta['source'] == 'ice':
        known = ice_expiries(feeds, meta['product'])
        out = {}
        for m in months:
            out[m] = known.get(m) or ice_rule_expiry(meta['product'], m)
        return out
    known = sgx_contracts(feeds)
    return {m: known.get(m) or last_business_day('XSES', m) for m in months}


def ice_rule_expiry(product, month):
    """Documented ICE rule, used only for contracts that expired before their published date was stored:
    Brent: last business day of the second month preceding delivery; TTF: two business days before the delivery month."""
    if product == 'brent':
        return last_business_day('XLON', add_months(month, -2))
    return business_days_before('XLON', date(int(month[:4]), int(month[5:7]), 1), 2)


def contract_settlements(feeds, key, month, start, end):
    """Settlements of one contract (stored vintage first), refreshed from the exchange feed when needed."""
    memo = ('settle', key, month)
    if memo in feeds.memo:
        return feeds.memo[memo]
    meta = PRICES[key]; identity = contract_code(key, month); path = _store_path(feeds, key, month)
    store = load_store(path)
    needs = feeds.refresh or store['complete_through'] is None or store['complete_through'] < end or not any(d <= start + timedelta(days=6) for d in store['prices'])
    if needs and not feeds.offline:
        try:
            if meta['source'] == 'cme':
                new = _yahoo_history(yahoo_symbol(meta['root'], month), start - timedelta(days=10), end)
            elif meta['source'] == 'ice':
                market = ice_markets(feeds, meta['product']).get(month)
                if market is None:
                    raise RuntimeError('contract not listed by ICE (expired before it was stored)')
                r = http_get(f'{ICE_BASE}/marketdata/api/productguide/charting/data/historical', {'marketId': market, 'historicalSpan': 2})
                if r.status_code != 200:
                    raise RuntimeError(f'HTTP {r.status_code}')
                new = ice_history_parse(r.json())
            else:
                symbol = 'FEF' + identity[3:]
                r = http_get(f'{SGX_BASE}/history/symbol/{symbol}', {'days': '1y', 'category': 'futures'})
                if r.status_code != 200:
                    raise RuntimeError(f'HTTP {r.status_code}')
                new = sgx_history_parse(r.json(), symbol)
            low, high = meta['bounds']
            bad = {d: v for d, v in new.items() if not low <= v <= high}
            if bad:
                raise ValueError(f'prices outside the plausible {meta["unit"]} range (scale check): {sorted(bad.items())[:2]}')
            new = {d: v for d, v in new.items() if d <= end}
            store = merge_store(path, identity, new, min(end, feeds.now.date() - timedelta(days=1)), feeds.warn)
        except Exception as e:
            feeds.warn(f'{meta["label"]} {identity}: settlements unavailable ({type(e).__name__}: {e}); '
                       + ('using stored settlements' if store['prices'] else 'point left blank'))
    feeds.memo[memo] = store['prices']
    return store['prices']


def nearby_observation(feeds, key, target, rolls, start, end, max_lag=5):
    """(date, delivery month, price) of the M1 settlement on or before target (at most max_lag days earlier)."""
    root = PRICES[key].get('root')
    for lag in range(max_lag + 1):
        d = target - timedelta(days=lag)
        m = nearby_month(d, rolls, root)
        if m is None:
            continue
        p = contract_settlements(feeds, key, m, start, end).get(d)
        if p is not None:
            return d, m, p
    return None, None, None


# ---------------------------------------------------------------- LME (official prices and stocks, via Westmetall)
WESTMETALL = 'https://www.westmetall.com/en/markdaten.php'
LME_FIELDS = {'copper': ('LME_Cu_cash', 'LME Copper'), 'aluminium': ('LME_Al_cash', 'LME Aluminium')}


def westmetall_parse(html, metal):
    """{date: (cash, 3-month, stock)} from the Westmetall LME table; columns identified by their published names."""
    from io import StringIO
    prefix = LME_FIELDS[metal][1]
    tables = pd.read_html(StringIO(html))
    out = {}
    for t in tables:
        cols = {c: str(c).strip() for c in t.columns}
        want = {'date': 'date', f'{prefix} Cash-Settlement': 'cash', f'{prefix} 3-month': 'three_month', f'{prefix} stock': 'stock'}
        if set(want) - set(cols.values()):
            continue
        t = t.rename(columns={c: want[n] for c, n in cols.items() if n in want})
        for r in t.to_dict('records'):
            try:
                d = datetime.strptime(str(r['date']).strip(), '%d. %B %Y').date()
            except ValueError:
                continue
            out[d] = (num(r['cash']), num(r['three_month']), num(r['stock']))
    if not out:
        raise ValueError(f'{prefix} table not found')
    return out


def lme_series(feeds, metal, years):
    key = ('lme', metal, tuple(years))
    if key in feeds.memo:
        return feeds.memo[key]
    out = {}
    for y in years:
        path = feeds.cache / 'lme' / f'{metal}_{y}.html'
        age = 3 * 3600 if y == feeds.now.year else 30 * 86400
        try:
            raw, from_cache = cached_download(WESTMETALL, path, feeds.offline, feeds.refresh, age,
                                              {'action': 'table', 'field': LME_FIELDS[metal][0], 'year': y},
                                              lambda b: westmetall_parse(b.decode('utf-8', 'replace'), metal))
            out.update(westmetall_parse(raw.decode('utf-8', 'replace'), metal))
        except Exception as e:
            feeds.warn(f'LME {metal} {y}: official prices and stocks unavailable ({e})')
    feeds.memo[key] = out
    return out


def lme_stock_publication(d):
    """LME warehouse stocks for business day d are published at 09:00 London on the next London business day."""
    return business_days('XLON', d + timedelta(days=1), d + timedelta(days=10))[0]


# ---------------------------------------------------------------- prices and curves
def price_rows(feeds, c, history):
    """Latest, one-week and one-month observations for the twelve benchmarks; futures use the M1 contract of each date."""
    dates = reference_dates(c); anchor = dates['anchor']
    targets = {'latest': anchor, 'prior': dates['prior'], 'month': dates['month_ago']}
    start = dates['month_ago'] - timedelta(days=10)
    rows, curve_inputs = {}, {}
    for key, meta in PRICES.items():
        obs = {}
        if meta['source'] == 'lme':
            series = {d: v[1] for d, v in lme_series(feeds, 'aluminium', sorted({start.year, anchor.year})).items() if v[1]}
            for name, t in targets.items():
                d, v = on_or_before(series, t)
                if v is not None and not meta['bounds'][0] <= v <= meta['bounds'][1]:
                    feeds.warn(f'{meta["label"]}: {v} outside the plausible {meta["unit"]} range; omitted'); d, v = None, None
                obs[name] = (d, 'LME 3M', v)
        else:
            rolls = roll_dates(feeds, key, ym(start - timedelta(days=31)), add_months(ym(anchor), 15))
            curve_inputs[key] = rolls
            for name, t in targets.items():
                obs[name] = nearby_observation(feeds, key, t, rolls, start, anchor)
        hist = history.get(('price', key))
        if hist and obs['prior'][0] == hist['as_of'] and obs['prior'][1] == hist['reference']:
            if obs['prior'][2] is not None and not same_number(obs['prior'][2], hist['value'], 1e-7):
                feeds.warn(f'DISAGREEMENT {meta["label"]} {hist["as_of"]}: provider={obs["prior"][2]}; recorded={hist["value"]}; recorded vintage used')
            obs['prior'] = (hist['as_of'], hist['reference'], hist['value'])
        elif hist and obs['prior'][2] is None and hist['as_of'] and 0 <= (targets['prior'] - hist['as_of']).days <= 5:
            obs['prior'] = (hist['as_of'], hist['reference'], hist['value'])
        latest = obs['latest']
        if latest[2] is None:
            feeds.warn(f'{meta["label"]}: no eligible settlement on or before {anchor}')
        elif latest[0] != anchor:
            feeds.warn(f'{meta["label"]}: latest observation {latest[0]} (Wednesday {anchor}); exchange holiday or publication gap')
        row = {'label': meta['label'], 'unit': meta['unit'], 'date': latest[0], 'contract': latest[1], 'price': latest[2]}
        for name, out in (('prior', '1w'), ('month', '1m')):
            d, m, v = obs[name]
            roll = bool(latest[1] and m and latest[1] != m and meta['source'] != 'lme')
            row[f'{out}_date'], row[f'{out}_contract'], row[f'{out}_price'] = d, m, v
            row[f'{out}_pct'] = pct_change(latest[2], v)
            row[f'{out}_roll'] = roll and row[f'{out}_pct'] is not None
            if latest[2] is not None and v is None:
                feeds.warn(f'{meta["label"]}: no {out.upper()} comparison settlement near {targets[name]}; change left blank')
            if row[f'{out}_roll']:
                feeds.warn(f'ROLL {meta["label"]} {out.upper()}: {contract_code(key, latest[1])} on {latest[0]} vs '
                           f'{contract_code(key, m)} on {d}; nearby change, not a same-contract return')
        rows[key] = row
    return rows, curve_inputs


def curve_rows(feeds, c, prices, rolls):
    """M1/M3/M6/M12 settlements on the latest and previous-week observation dates, the M1 − M6 spread and its change."""
    dates = reference_dates(c); start = dates['month_ago'] - timedelta(days=10); out = {}
    for key in CURVES:
        row = prices[key]; result = {}
        for name, d in (('latest', row['date']), ('previous', row['1w_date'])):
            points = {label: {'month': None, 'price': None} for label, _ in MATURITIES}
            m1 = nearby_month(d, rolls[key], PRICES[key].get('root')) if d else None
            for label, month in curve_months(m1).items():
                if month is None:
                    continue
                price = contract_settlements(feeds, key, month, start, dates['anchor']).get(d)
                if price is None:
                    feeds.warn(f'{PRICES[key]["label"]} curve {label} ({contract_code(key, month)}) on {d}: no settlement; point left blank')
                points[label] = {'month': month, 'price': price}
            result[name] = {'date': d, 'points': points, 'spread': calendar_spread(points['M1']['price'], points['M6']['price'])}
        result['change'] = difference(result['latest']['spread'], result['previous']['spread'])
        result['shape'] = curve_shape(result['latest']['spread'])
        result['roll'] = (result['latest']['points']['M1']['month'] != result['previous']['points']['M1']['month']
                          and result['change'] is not None)
        if result['roll']:
            feeds.warn(f'ROLL {CURVE_LABELS[key]} M1 − M6: latest uses {result["latest"]["points"]["M1"]["month"]}/'
                       f'{result["latest"]["points"]["M6"]["month"]}, previous week '
                       f'{result["previous"]["points"]["M1"]["month"]}/{result["previous"]["points"]["M6"]["month"]}; '
                       'spread change compares different contract pairs')
        out[key] = result
    return out


# ---------------------------------------------------------------- EIA weekly inventories
EIA_SERIES = {'us_crude': ('pet', 'WCESTUS1', 'Thousand Barrels', 1e-3),
              'us_gasoline': ('pet', 'WGTSTUS1', 'Thousand Barrels', 1e-3),
              'us_distillate': ('pet', 'WDISTUS1', 'Thousand Barrels', 1e-3),
              'us_gas_storage': ('ng', 'NW2_EPG0_SWO_R48_BCF', 'Billion Cubic Feet', 1.0)}
EIA_SCHEDULES = {'pet': 'https://www.eia.gov/petroleum/supply/weekly/schedule.php', 'ng': 'https://ir.eia.gov/ngs/schedule.html'}


def eia_parse(content, series, unit):
    """{week-ending date: value} with the source key and unit checked against the published header."""
    sheet = pd.read_excel(io.BytesIO(content), sheet_name='Data 1', header=None, engine='xlrd')
    if str(sheet.iat[1, 1]).strip() != series or unit not in str(sheet.iat[2, 1]):
        raise ValueError(f'unexpected EIA series or unit for {series}')
    out = {}
    for d, v in zip(sheet.iloc[3:, 0], sheet.iloc[3:, 1]):
        d, v = day(d), num(v)
        if d is not None and v is not None:
            out[d] = v
    if not out:
        raise ValueError('empty EIA series')
    return out


def eia_alternate_dates(html, kind):
    """Holiday release dates from EIA's published schedule: petroleum {week ending: release}, gas [release dates]."""
    from io import StringIO
    tables = pd.read_html(StringIO(html))
    out = {} if kind == 'pet' else []
    for t in tables:
        cols = [str(x) for x in t.columns]
        if 'Alternate release date' not in cols:
            continue
        for r in t.to_dict('records'):
            when = re.sub(r'\s*-\s*\(Updated\)', '', str(r['Alternate release date'])).strip()
            hour = 12 if '12:00' in str(r.get('Release time', '')) else 10
            minute = 0 if hour == 12 else 30
            try:
                rel = datetime.strptime(when, '%B %d, %Y').replace(hour=hour, minute=minute, tzinfo=ET)
            except ValueError:
                continue
            if kind == 'pet':
                try:
                    out[datetime.strptime(str(r['Data for the week ending']).strip(), '%B %d, %Y').date()] = rel
                except ValueError:
                    continue
            else:
                out.append(rel)
    return out


def eia_release(week_end, kind, alternates):
    """Release time of the week's report: default Wednesday (petroleum) or Thursday (gas) 10:30 ET, or EIA's alternate date."""
    default = datetime.combine(week_end + timedelta(days=5 if kind == 'pet' else 6), datetime.min.time()).replace(hour=10, minute=30, tzinfo=ET)
    if alternates is None:   # schedule unavailable: assume a one-day delay in any week with a US holiday (never earlier)
        monday = default.date() - timedelta(days=default.weekday())
        open_days = set(business_days(CME_CALENDAR, monday, default.date()))
        holiday = any(monday + timedelta(days=i) not in open_days for i in range(default.weekday() + 1))
        return default + timedelta(days=1) if holiday else default
    if kind == 'pet':
        return alternates.get(week_end, default)
    near = [a for a in alternates if abs((a.date() - default.date()).days) <= 3]
    return near[0] if near else default


def eia_rows(feeds, c, history):
    result = {}
    schedules = {}
    for kind, url in EIA_SCHEDULES.items():
        try:
            raw, _ = cached_download(url, feeds.cache / 'eia' / f'schedule_{kind}.html', feeds.offline, feeds.refresh)
            schedules[kind] = eia_alternate_dates(raw.decode('utf-8', 'replace'), kind)
        except Exception as e:
            schedules[kind] = None
            feeds.warn(f'EIA {kind} release schedule unavailable ({e}); holiday weeks are treated as delayed')
    for key, (area, series, unit, scale) in EIA_SERIES.items():
        try:
            raw, _ = cached_download(f'https://www.eia.gov/dnav/{area}/hist_xls/{series}w.xls', feeds.cache / 'eia' / f'{series}.xls',
                                     feeds.offline, feeds.refresh, 6 * 3600, validate=lambda b, s=series, u=unit: eia_parse(b, s, u))
            data = {d: v * scale for d, v in eia_parse(raw, series, unit).items()}
        except Exception as e:
            feeds.warn(f'{PHYSICAL[key]["label"]}: EIA data unavailable ({e})'); continue
        eligible = [d for d in data if c.date() - timedelta(days=60) <= d and eia_release(d, area, schedules[area]) <= c]
        if not eligible:
            feeds.warn(f'{PHYSICAL[key]["label"]}: no EIA week released before the cut-off'); continue
        latest = max(eligible); prev = latest - timedelta(days=7)
        release = eia_release(latest, area, schedules[area])
        previous = data.get(prev)
        hist = history.get(('physical', key))
        if hist and hist['as_of'] == prev and previous is not None and not same_number(previous, hist['value'], 1e-7):
            feeds.warn(f'DISAGREEMENT {PHYSICAL[key]["label"]} week ending {prev}: EIA now {previous:.3f}; recorded {hist["value"]:.3f}; recorded vintage used')
            previous = hist['value']
        if previous is None:
            feeds.warn(f'{PHYSICAL[key]["label"]}: preceding week {prev} missing; change left blank')
        result[key] = {'value': data[latest], 'as_of': latest, 'previous': previous, 'previous_as_of': prev if previous is not None else None,
                       'change': difference(data[latest], previous), 'published': release.date(), 'period': f'w/e {latest:%d %b}',
                       'reference': '', 'source': f'EIA {series}'}
    return result


# ---------------------------------------------------------------- LME warehouse stocks
def lme_stock_rows(feeds, c):
    anchor = reference_dates(c)['anchor']; out = {}
    for metal, key in (('copper', 'lme_copper'), ('aluminium', 'lme_aluminium')):
        series = {d: v[2] for d, v in lme_series(feeds, metal, sorted({anchor.year - (anchor.month == 1), anchor.year})).items() if v[2] is not None}
        eligible = sorted(d for d in series if lme_stock_publication(d) <= anchor)
        if not eligible:
            feeds.warn(f'{PHYSICAL[key]["label"]}: no LME stocks report published before the cut-off'); continue
        latest = eligible[-1]
        prev_day = business_days('XLON', latest - timedelta(days=10), latest - timedelta(days=1))[-1]
        previous = series.get(prev_day)
        if previous is None:
            feeds.warn(f'{PHYSICAL[key]["label"]}: no stocks for the preceding LME business day {prev_day}; change left blank')
        out[key] = {'value': series[latest], 'as_of': latest, 'previous': previous, 'previous_as_of': prev_day if previous is not None else None,
                    'change': difference(series[latest], previous), 'published': lme_stock_publication(latest),
                    'period': f'{latest:%d %b}', 'reference': '', 'source': 'LME stocks (Westmetall)'}
    return out


# ---------------------------------------------------------------- USDA WASDE stocks-to-use
WASDE_URL = 'https://www.usda.gov/oce/commodity/wasde/wasde{:%m%y}.{}'
WASDE_TABLES = {'wheat_stu': 'World Wheat Supply and Use', 'corn_stu': 'World Corn Supply and Use',
                'soybean_stu': 'World Soybean Supply and Use'}


def wasde_world(xml_bytes, title):
    """{marketing year: {month column: {'ending': x, 'domestic': y}}} for the World row of one WASDE commodity table."""
    import xml.etree.ElementTree as XML
    root = XML.fromstring(xml_bytes)
    out = {}
    for sr in root:
        rep = sr[0] if len(sr) else sr
        t = re.sub(r'\s+', ' ', rep.attrib.get('sub_report_title', '')).strip()
        if not (t == f'{title} 1/' or t.startswith(f'{title} 1/ (Cont')):
            continue
        for matrix in rep:
            header = next((v for k, v in matrix.attrib.items() if k.startswith('region_header')), None)
            if header is None:
                continue
            for region in matrix.iter():
                name = next((v for k, v in region.attrib.items() if k.startswith('region') and not k.startswith('region_header')), None)
                if name is None or re.sub(r'\s+', ' ', name).strip() not in ('World 3/', 'World 2/', 'World'):
                    continue

                def walk(e, month=''):
                    m = next((v for k, v in e.attrib.items() if k.startswith('forecast_month')), None)
                    month = m if m is not None else month
                    a = next((v for k, v in e.attrib.items() if k.startswith('attribute')), None)
                    if a is not None:
                        label = re.sub(r'\s+', ' ', a).strip()
                        field = 'ending' if label == 'Ending Stocks' else 'domestic' if label.startswith('Domestic Total') else None
                        values = [num(v) for c in e.iter('Cell') for k, v in c.attrib.items() if k.startswith('cell_value')]
                        if field and len(values) == 1 and values[0] is not None:
                            out.setdefault(header.strip(), {}).setdefault(month, {})[field] = values[0]
                        return
                    for ch in e:
                        walk(ch, month)
                walk(region)
                break
    return out


def wasde_release_date(pdf_bytes):
    from pypdf import PdfReader
    text = PdfReader(io.BytesIO(pdf_bytes)).pages[0].extract_text() or ''
    m = re.search(r'Approved by the World Agricultural Outlook Board\s+([A-Z][a-z]+ \d{1,2}, \d{4})', text)
    if not m:
        raise ValueError('WASDE approval date not found')
    return datetime.strptime(m[1], '%B %d, %Y').date()


def wasde_publication(feeds, month_start):
    """Parsed World tables and release date of one monthly WASDE, or None if not (yet) published."""
    key = ('wasde', month_start)
    if key in feeds.memo:
        return feeds.memo[key]
    path = feeds.cache / 'wasde' / f'{month_start:%Y-%m}.json'
    result = None
    try:
        result = json.loads(path.read_text())
    except (OSError, ValueError):
        if not feeds.offline:
            try:
                r = http_get(WASDE_URL.format(month_start, 'xml'), timeout=60)
                if r.status_code == 200 and r.content.lstrip(b'\xef\xbb\xbf \r\n\t').startswith(b'<?xml'):
                    p = http_get(WASDE_URL.format(month_start, 'pdf'), timeout=60)
                    if p.status_code != 200 or not p.content.startswith(b'%PDF'):
                        raise RuntimeError(f'PDF HTTP {p.status_code}')
                    result = {'release_date': wasde_release_date(p.content).isoformat(),
                              'tables': {k: wasde_world(r.content, title) for k, title in WASDE_TABLES.items()}}
                    if not all(result['tables'].values()):
                        raise ValueError('World table missing')
                    atomic_write(path, json.dumps(result))
            except Exception as e:
                feeds.warn(f'WASDE {month_start:%B %Y}: unavailable ({e})')
    feeds.memo[key] = result
    return result


def _projection_year(table):
    years = [y for y in table if y.endswith('Proj.')]
    return max(years) if years else None


def wasde_rows(feeds, c, history):
    anchor = reference_dates(c)['anchor']; out = {}
    pubs = []
    for k in range(0, 3):
        m = (pd.Timestamp(anchor).replace(day=1) - pd.DateOffset(months=k)).date()
        p = wasde_publication(feeds, m)
        if p and date.fromisoformat(p['release_date']) <= anchor:
            pubs.append((m, p))
    if not pubs:
        feeds.warn('WASDE: no publication released before the cut-off'); return out
    (m0, latest) = pubs[0]
    prev_month = (pd.Timestamp(m0) - pd.DateOffset(months=1)).date()
    previous = next((p for m, p in pubs if m == prev_month), None) or wasde_publication(feeds, prev_month)
    col = MONTH_ABBR[m0.month - 1]; prev_col = MONTH_ABBR[prev_month.month - 1]
    for key in WASDE_TABLES:
        table = latest['tables'][key]; year = _projection_year(table)
        cur = (table.get(year) or {}).get(col, {})
        value = stocks_to_use(cur.get('ending'), cur.get('domestic'))
        if value is None:
            feeds.warn(f'{PHYSICAL[key]["label"]}: World ending stocks or domestic use missing in the {m0:%B %Y} WASDE'); continue
        prev_value = None; my = year.replace(' Proj.', '')
        if previous:
            ptable = previous['tables'][key]
            pyear = next((y for y in ptable if y.replace(' Proj.', '').replace(' Est.', '') == my), None)
            pcur = (ptable.get(pyear) or {}).get(prev_col, {})
            prev_value = stocks_to_use(pcur.get('ending'), pcur.get('domestic'))
            inline = (table.get(year) or {}).get(prev_col, {})
            if prev_value is not None and inline and not (same_number(inline.get('ending'), pcur.get('ending'), 1e-9)
                                                          and same_number(inline.get('domestic'), pcur.get('domestic'), 1e-9)):
                feeds.warn(f'{PHYSICAL[key]["label"]}: {m0:%B} WASDE restates the {prev_col} estimate; the {prev_col} publication is used')
        if prev_value is None:
            feeds.warn(f'{PHYSICAL[key]["label"]}: no {my} estimate in the {prev_month:%B %Y} WASDE; change left blank')
        out[key] = {'value': value, 'as_of': date.fromisoformat(latest['release_date']), 'previous': prev_value,
                    'previous_as_of': date.fromisoformat(previous['release_date']) if previous and prev_value is not None else None,
                    'change': difference(value, prev_value), 'published': date.fromisoformat(latest['release_date']),
                    'period': f'{my} · {col} WASDE', 'reference': my, 'source': f'USDA WASDE {m0:%Y-%m}',
                    'ending': cur.get('ending'), 'domestic': cur.get('domestic')}
    return out


# ---------------------------------------------------------------- manual physical indicators
def manual_physical(inputs, c, history, warn):
    """EU gas storage (GIE AGSI+) and OPEC+ crude production (OPEC MOMR), validated against cut-off and definitions."""
    anchor = reference_dates(c)['anchor']; out = {}
    rows = keyed(inputs.get('storage', []), {'eu_gas_storage'}, warn)
    r = rows.get('eu_gas_storage', {})
    if any(_text(r.get(f)) for f in ('latest_pct', 'gas_day', 'previous_pct', 'previous_gas_day')):
        v, d, pv, pd_ = num(r.get('latest_pct')), day(r.get('gas_day')), num(r.get('previous_pct')), day(r.get('previous_gas_day'))
        # AGSI+ publishes gas day D at 18:00 CET on D+1: the Tuesday gas day is the latest available on Wednesday.
        if not (v is not None and 0 <= v <= 100 and d and anchor - timedelta(days=7) <= d <= anchor - timedelta(days=1) and source(r.get('source'))):
            warn('EU gas storage: needs % full (0–100), a gas day from '
                 f'{anchor - timedelta(days=7)} to {anchor - timedelta(days=1)} and a source URL; omitted')
        else:
            if pv is not None and not (0 <= pv <= 100 and pd_ == d - timedelta(days=1)):
                warn(f'EU gas storage: previous value must be the preceding gas day {d - timedelta(days=1)} (0–100 % full); change omitted')
                pv = None
            hist = history.get(('physical', 'eu_gas_storage'))
            if hist and hist['as_of'] == d and not same_number(hist['value'], v, 1e-9):
                warn(f'DISAGREEMENT EU gas storage {d}: entered {v}; recorded {hist["value"]}; using entered value')
            out['eu_gas_storage'] = {'value': v, 'as_of': d, 'previous': pv, 'previous_as_of': d - timedelta(days=1) if pv is not None else None,
                                     'change': difference(v, pv), 'published': d + timedelta(days=1), 'period': f'{d:%d %b}',
                                     'reference': '', 'source': 'GIE AGSI+ (manual)'}
    rows = keyed(inputs.get('production', []), {'opec_plus'}, warn)
    r = rows.get('opec_plus', {})
    if any(_text(r.get(f)) for f in ('latest_tbd', 'reference_month', 'previous_tbd', 'previous_month', 'publication_date')):
        v, month, pv, pmonth, pub = num(r.get('latest_tbd')), month_text(r.get('reference_month')), num(r.get('previous_tbd')), \
            month_text(r.get('previous_month')), day(r.get('publication_date'))
        ok = (v is not None and 20000 <= v <= 60000 and month and pub and pub <= anchor and source(r.get('source'))
              and date(int(month[:4]), int(month[5:7]), 1) < pub.replace(day=1) and (anchor - pub).days <= 45)
        if not ok:
            warn('OPEC+ crude output: needs total DoC production in tb/d (20,000–60,000), a reference month (YYYY-MM) before the '
                 f'publication month, a MOMR publication date from {anchor - timedelta(days=45)} to {anchor} and a source URL; omitted')
        else:
            if pv is not None and not (20000 <= pv <= 60000 and pmonth == add_months(month, -1)):
                warn(f'OPEC+ crude output: previous value must be {add_months(month, -1)} from the same MOMR table (tb/d); change omitted')
                pv = None
            out['opec_plus'] = {'value': v / 1000, 'as_of': pub, 'previous': None if pv is None else pv / 1000,
                                'previous_as_of': pub if pv is not None else None,
                                'change': difference(v / 1000, None if pv is None else pv / 1000), 'published': pub,
                                'period': pd.Timestamp(month + '-01').strftime('%b %Y'), 'reference': month, 'source': 'OPEC MOMR (manual)'}
    return out


# ---------------------------------------------------------------- CFTC managed money
CFTC_URL = 'https://publicreporting.cftc.gov/resource/72hh-3qpy.json'   # Disaggregated - Futures Only
CFTC_SCHEDULE = 'https://www.cftc.gov/MarketReports/CommitmentsofTraders/ReleaseSchedule/index.htm'


def cftc_schedule(html):
    """Scheduled release dates per year from the CFTC release-schedule page."""
    from io import StringIO
    text = re.sub(r'<[^>]+>', ' ', html)
    years = [int(y) for y in re.findall(r'(20\d{2}) Release Schedule', text)]
    out = set()
    for year, t in zip(years, pd.read_html(StringIO(html))):
        for r in t.to_dict('records'):
            try:
                month = datetime.strptime(str(r['Month']).strip(), '%B').month
            except (ValueError, KeyError):
                continue
            for k, v in r.items():
                if k == 'Month':
                    continue
                m = re.match(r'\s*(\d{1,2})', str(v).replace('.0', ''))
                if m and str(v) != 'nan':
                    out.add(date(year, month, int(m[1])))
    return out


def cftc_release(obs, schedule):
    """15:30 ET release of the report for Tuesday obs: the scheduled date when published, otherwise the Friday."""
    scheduled = sorted(d for d in schedule if obs < d <= obs + timedelta(days=10)) if schedule else []
    d = scheduled[0] if scheduled else obs + timedelta(days=3)
    return datetime.combine(d, datetime.min.time()).replace(hour=15, minute=30, tzinfo=ET)


def cftc_parse(rows):
    """{code: {observation date: (long, short)}}; futures-only records with the expected market name only."""
    out = {}
    names = {v['code']: v['market'] for v in POSITIONING.values()}
    for r in rows:
        code = r.get('cftc_contract_market_code'); d = day(r.get('report_date_as_yyyy_mm_dd'))
        if code not in names or d is None:
            continue
        if r.get('market_and_exchange_names', '').strip() != names[code] or not str(r.get('id', '')).endswith('F'):
            raise ValueError(f'unexpected CFTC market identity for {code}: {r.get("market_and_exchange_names")}')
        long, short = num(r.get('m_money_positions_long_all')), num(r.get('m_money_positions_short_all'))
        if long is None or short is None:
            continue
        if d in out.setdefault(code, {}) and out[code][d] != (long, short):
            raise ValueError(f'conflicting CFTC records for {code} {d}')
        out[code][d] = (long, short)
    return out


def positioning_rows(feeds, c, history):
    anchor = reference_dates(c)['anchor']; out = {}
    try:
        raw, _ = cached_download(CFTC_SCHEDULE, feeds.cache / 'cftc' / 'schedule.html', feeds.offline, feeds.refresh, 7 * 86400)
        schedule = cftc_schedule(raw.decode('utf-8', 'replace'))
    except Exception as e:
        schedule = set(); feeds.warn(f'CFTC release schedule unavailable ({e}); Friday releases assumed')
    since = (anchor - timedelta(days=70)).isoformat()
    params = {'$select': 'id,report_date_as_yyyy_mm_dd,cftc_contract_market_code,market_and_exchange_names,'
                         'm_money_positions_long_all,m_money_positions_short_all',
              '$where': "cftc_contract_market_code in(" + ','.join(f"'{v['code']}'" for v in POSITIONING.values())
                        + f") AND report_date_as_yyyy_mm_dd >= '{since}T00:00:00'",
              '$order': 'report_date_as_yyyy_mm_dd DESC', '$limit': 500}
    path = feeds.cache / 'cftc' / f'{anchor}.json'
    try:
        raw, _ = cached_download(CFTC_URL, path, feeds.offline, feeds.refresh, 6 * 3600, params,
                                 validate=lambda b: cftc_parse(json.loads(b)))
        data = cftc_parse(json.loads(raw))
    except Exception as e:
        feeds.warn(f'CFTC Commitments of Traders unavailable ({e})'); return out
    for key, meta in POSITIONING.items():
        series = data.get(meta['code'], {})
        eligible = [d for d in series if cftc_release(d, schedule) <= c]
        if not eligible:
            feeds.warn(f'CFTC {meta["label"]}: no report published before the cut-off'); continue
        latest = max(eligible); prev = latest - timedelta(days=7)
        net = net_position(*series[latest]); prev_net = net_position(*series[prev]) if prev in series else None
        hist = history.get(('positioning', key))
        if hist and hist['as_of'] == prev and prev_net is not None and not same_number(prev_net, hist['value'], 1e-9):
            feeds.warn(f'DISAGREEMENT CFTC {meta["label"]} {prev}: CFTC now {prev_net:,.0f}; recorded {hist["value"]:,.0f}; recorded vintage used')
            prev_net = hist['value']
        if prev_net is None:
            feeds.warn(f'CFTC {meta["label"]}: no report for the preceding week {prev}; weekly change left blank')
        out[key] = {'net': net, 'as_of': latest, 'long': series[latest][0], 'short': series[latest][1], 'previous': prev_net,
                    'previous_as_of': prev if prev_net is not None else None, 'change': difference(net, prev_net),
                    'published': cftc_release(latest, schedule).date()}
    return out


# ---------------------------------------------------------------- calendar
EARNINGS_API_BASE = 'https://api.earningsapi.com'
CALENDAR_COUNTRIES = ('US', 'CN')
# (display name, name terms, scale) in priority order. Scales follow each series' published definition:
# EIA petroleum stock changes are published in thousand barrels (suffix K) and shown in mb; Lower 48 gas storage
# changes are published in cubic feet and shown in Bcf; payroll changes are published in persons and shown in K.
FAMILIES = [
    ('Fed rate decision', ('fomc rate decision', 'fed interest rate decision', 'fomc interest rate', 'federal funds rate decision',
                           'interest rate decision'), None),
    ('EIA crude oil inventories (weekly change)', ('commercial crude oil stocks excluding spr weekly change',), 'eia_crude'),
    ('EIA natural gas storage (weekly change)', ('lower 48 working gas storage weekly net change',), 'eia_gas'),
    ('USDA WASDE report', ('wasde report',), None),
    ('US CPI (YoY)', ('cpi-u all items yoy',), None),
    ('US nonfarm payrolls', ('total nonfarm payroll', 'nonfarm payrolls'), 'persons'),
    ('US GDP', ('gross domestic product', 'real gdp'), None),
    ('US ISM manufacturing PMI', ('ism manufacturing pmi',), None),
    ('China imports (YoY, USD)', ('china customs goods imports yoy usd',), None),
    ('China CPI (YoY)', ('china cpi yoy', 'china consumer price index yoy'), None),
    ('China industrial production (YoY)', ('china industrial production yoy', 'china industrial output yoy'), None),
    ('China manufacturing PMI', ('china official manufacturing pmi', 'nbs manufacturing pmi', 'china manufacturing pmi',
                                 'china general manufacturing pmi'), None),
    ('China GDP (YoY)', ('china gdp yoy', 'china real gdp yoy'), None),
    ('CFTC Commitments of Traders', ('commitments of traders',), None),
]
EXCLUDED_TERMS = ('cushing', 'four-week', 'price index', 'productivity', 'private', 'adp', 'core', ' mom')
COMMODITY_FAMILIES = {1, 2, 3, 13}
FAMILY_LABELS = {label.casefold(): i for i, (label, _, _) in enumerate(FAMILIES)}


def family(name):
    low = ' ' + name.lower()
    if any(w in low for w in EXCLUDED_TERMS):
        return None
    found = next((i for i, (_, terms, _) in enumerate(FAMILIES) if any(t in low for t in terms)), None)
    return found if found is not None else FAMILY_LABELS.get(name.strip().casefold())


def parse_calendar_number(v):
    """Value and its displayed unit; the scale is preserved and never guessed from the event title."""
    if v is None:
        return None, ''
    m = re.fullmatch(r'\s*([+-]?(?:\d+(?:\.\d+)?|\.\d+))\s*(%|K|M|B|T|bp|pp)?\s*', str(v).replace(',', ''))
    return (num(m[1]), m[2] or '') if m else (None, '')


def scale_calendar_value(value, unit, rule):
    """Apply a family's documented scale; values in any other scale are rejected rather than guessed."""
    if value is None:
        return None, ''
    if rule == 'eia_crude':
        return (value / 1000, 'mb') if unit == 'K' else (None, '')
    if rule == 'eia_gas':
        return (value / 1e9, 'Bcf') if unit == '' else (None, '')
    if rule == 'persons':
        return (value / 1000, 'K') if unit == '' else (value, 'K') if unit == 'K' else (None, '')
    return (value, unit) if unit else (None, '')


def validate_calendar(d, payload):
    if not isinstance(payload, list) or any(not isinstance(r, dict) or r.get('date') != d or not isinstance(r.get('eventName'), str) for r in payload):
        raise ValueError('Invalid economic calendar rows')


def calendar_payload(feeds, d, country, api_key):
    """One country's economic calendar for one date: reused for 24 hours; no retries (free quota)."""
    path = feeds.cache / 'economic' / f'{country}_{d}.json'
    if path.exists() and (feeds.offline or (not feeds.refresh and fresh(path))):
        try:
            payload = json.loads(path.read_text(encoding='utf-8')); validate_calendar(d, payload); return payload, False
        except (OSError, ValueError):
            pass
    if feeds.offline or not api_key:
        raise RuntimeError('not cached' if feeds.offline else 'EARNINGS_API_KEY is missing')
    r = http_get(f'{EARNINGS_API_BASE}/v2/calendar/economic', {'date': d, 'country': country, 'apikey': api_key})
    if r.status_code != 200:
        raise RuntimeError(f'EarningsAPI HTTP {r.status_code}')   # never raise_for_status(): the URL holds the key
    try:
        payload = r.json(); validate_calendar(d, payload)
    except (ValueError, TypeError):
        raise ValueError('Invalid EarningsAPI response') from None
    payload = [{f: row.get(f) for f in ('country', 'eventName', 'date', 'time', 'actual', 'consensus', 'previous')} for row in payload]
    atomic_write(path, json.dumps(payload, ensure_ascii=False))
    return payload, True


def calendar_events(feeds, c, api_key):
    """Commodity-relevant releases from the economic calendar; US Eastern times converted to Amsterdam time."""
    dates = reference_dates(c); start, end = dates['events_start'], dates['events_end']
    rows, failed, stopped = [], [], False
    for country in CALENDAR_COUNTRIES:
        for offset in range(-1, 7):   # the previous US evening may already be Friday in Amsterdam
            d = (start + timedelta(days=offset)).isoformat()
            if stopped and not (feeds.cache / 'economic' / f'{country}_{d}.json').exists():
                failed.append(f'{country} {d}'); continue
            try:
                payload, _ = calendar_payload(feeds, d, country, api_key)
            except (RuntimeError, ValueError, OSError) as e:
                failed.append(f'{country} {d}')
                if any(x in str(e) for x in ('401', '403', '429', 'missing', 'network', 'not cached')):
                    stopped = True
                continue
            for item in payload:
                name = bounded_text(item.get('eventName'), 120); f = family(name) if name else None
                if f is None:
                    continue
                local_date, local_time = date.fromisoformat(d), ''
                if item.get('time'):
                    try:
                        when = datetime.strptime(f'{d} {item["time"]}', '%Y-%m-%d %H:%M').replace(tzinfo=ET).astimezone(TZ)
                        local_date, local_time = when.date(), when.strftime('%H:%M')
                    except ValueError:
                        pass
                if not start <= local_date <= end:
                    continue
                rule = FAMILIES[f][2]
                prev, pu = parse_calendar_number(item.get('previous')); cons, cu = parse_calendar_number(item.get('consensus'))
                prev, pu = scale_calendar_value(prev, pu, rule); cons, cu = scale_calendar_value(cons, cu, rule)
                if prev is not None and cons is not None and pu != cu:
                    prev = cons = None   # never mix scales
                unit = cu or pu if (prev is not None or cons is not None) else ''
                rows.append(dict(date=local_date, time=local_time, name=FAMILIES[f][0], type='Commodity release' if f in COMMODITY_FAMILIES else 'Economic',
                                 unit=unit, previous=prev, consensus=cons, rank=f))
    if failed:
        feeds.warn('Economic calendar incomplete for ' + ', '.join(failed[:4]) + ('…' if len(failed) > 4 else '')
                   + '; official EIA and CFTC schedules used where available')
    return rows


def official_events(feeds, c, physical, schedule_only=False):
    """Date/time-only fallback from EIA and CFTC schedules. The previous EIA change is the latest published weekly change
    (a verified observation); consensus is never invented."""
    dates = reference_dates(c); start, end = dates['events_start'], dates['events_end']; out = []
    for kind, name, key in (('pet', FAMILIES[1][0], 'us_crude'), ('ng', FAMILIES[2][0], 'us_gas_storage')):
        try:
            raw, _ = cached_download(EIA_SCHEDULES[kind], feeds.cache / 'eia' / f'schedule_{kind}.html', feeds.offline, feeds.refresh)
            alternates = eia_alternate_dates(raw.decode('utf-8', 'replace'), kind)
        except Exception:
            continue
        latest = physical.get(key, {})
        for k in range(-1, 3):
            week_end = (latest.get('as_of') or start - timedelta(days=12)) + timedelta(days=7 * k)
            if latest.get('as_of') and week_end <= latest['as_of']:
                continue
            when = eia_release(week_end, kind, alternates).astimezone(TZ)
            if start <= when.date() <= end:
                prev = latest.get('change') if latest.get('as_of') == week_end - timedelta(days=7) else None
                out.append(dict(date=when.date(), time=when.strftime('%H:%M'), name=name, type='Commodity release',
                                unit=PHYSICAL[key]['unit'] if prev is not None else '', previous=prev, consensus=None, rank=family(name)))
    try:
        raw, _ = cached_download(CFTC_SCHEDULE, feeds.cache / 'cftc' / 'schedule.html', feeds.offline, feeds.refresh, 7 * 86400)
        for d in sorted(cftc_schedule(raw.decode('utf-8', 'replace'))):
            when = datetime.combine(d, datetime.min.time()).replace(hour=15, minute=30, tzinfo=ET).astimezone(TZ)
            if start <= when.date() <= end:
                out.append(dict(date=when.date(), time=when.strftime('%H:%M'), name=FAMILIES[13][0], type='Commodity release',
                                unit='', previous=None, consensus=None, rank=13))
    except Exception as e:
        feeds.warn(f'CFTC release schedule unavailable ({e})')
    return out


# Policy-rate decisions carry expected CHANGES in pp (GME convention).
BANK_NAMES = {'fed': ('fed', 'fomc', 'federal reserve'), 'ecb': ('ecb', 'european central bank'), 'boe': ('boe', 'bank of england'),
              'boj': ('boj', 'bank of japan'), 'pboc': ('pboc', "people's bank of china"), 'snb': ('snb', 'swiss national bank')}
_BANK = '|'.join(re.escape(n) for names in BANK_NAMES.values() for n in sorted(names, key=len, reverse=True))
RATE_DECISION = re.compile(rf"\s*(?:u\.s\.\s+)?(?:(?P<bank>{_BANK})\s+)?(?:(?:interest|policy)[- ]rate|federal funds rate|bank rate|rate)[- ](?:decision|change)\s*(?:\([^)]*\))?\s*", re.I)


def rate_bank(name):
    m = RATE_DECISION.fullmatch(name or '')
    if not m:
        return None
    word = (m['bank'] or 'fed').lower()
    return next(bank for bank, names in BANK_NAMES.items() if word in names)


def fed_midpoint(anchor, cache, warn, refresh=False, offline=False, use_cache=True):
    """Fed target-range midpoint from FRED (DFEDTARL/DFEDTARU) on the Wednesday reference date."""
    path = Path(cache or '.') / 'fred' / f'{anchor}_fed.json'
    if use_cache and not refresh and path.exists():
        try:
            v = num(json.loads(path.read_text()).get(anchor.isoformat()))
            if v is not None:
                return v
        except (OSError, ValueError, AttributeError):
            pass
    if offline:
        return None
    try:
        bounds = []
        for code in ('DFEDTARL', 'DFEDTARU'):
            r = http_get('https://fred.stlouisfed.org/graph/fredgraph.csv', {'id': code, 'cosd': (anchor - timedelta(days=14)).isoformat(),
                                                                            'coed': anchor.isoformat()}, 20, headers=None)
            if r.status_code != 200:
                raise RuntimeError(f'HTTP {r.status_code}')
            rows = {day(x.get('observation_date') or x.get('DATE')): num(x.get(code)) for x in csv.DictReader(io.StringIO(r.text.lstrip('\ufeff')))}
            if rows.get(anchor) is None:
                raise ValueError(f'no {code} observation for {anchor}')
            bounds.append(rows[anchor])
        if bounds[0] > bounds[1]:
            raise ValueError('inverted target range')
        mid = sum(bounds) / 2
        if use_cache:
            atomic_write(path, json.dumps({anchor.isoformat(): mid}))
        return mid
    except Exception as e:
        warn(f'Fed target range unavailable ({e}); Fed decision levels cannot be converted to rate changes')
        return None


def normalize_rate_decision(e, fed_rate, warn, manual=False):
    """Rate decisions carry the previous and expected CHANGE in pp. bp are converted; levels (unit %) are converted only
    for the Fed when the level before the decision equals the verified current target (midpoint or a range bound)."""
    bank = rate_bank(e['name'])
    if not bank:
        return e
    e = dict(e); unit, prev, cons = e['unit'], e['previous'], e['consensus']
    if unit == 'pp':
        return e
    if unit == 'bp':
        e.update(previous=None if prev is None else prev / 100, consensus=None if cons is None else cons / 100, unit='pp'); return e
    e.update(unit='pp', previous=None, consensus=None)
    if prev is None and cons is None:
        return e
    ok = bank == 'fed' and unit == '%' and fed_rate is not None and prev is not None and cons is not None \
        and any(abs(prev - (fed_rate + k)) < 1e-6 for k in (-.125, 0, .125))
    if ok:
        e['consensus'] = round(cons - prev, 6)
    else:
        warn(f'{e["name"]}: policy-rate levels could not be verified against the current rate; rate changes left blank')
    if manual:
        warn(f'{e["name"]}: rate decisions must be entered as rate changes in pp; absolute levels were converted or cleared')
    return e


NUMERIC_UNITS = ('%', 'pp', 'bp', 'mb', 'mb/d', 'kb/d', 'Bcf', 't', 'kt', 'Mt', 'K', 'M', 'B', 'index', 'USD', 'EUR')


def manual_events(rows, c, warn):
    """Additional events (first five valid rows), validated by event type.
    Economic and Commodity release: Amsterdam HH:MM; previous and consensus of the same measure, with a unit.
    Other: non-numerical catalyst; previous, consensus and unit blank."""
    dates = reference_dates(c); start, end = dates['events_start'], dates['events_end']
    out, seen = [], set()
    for r in rows:
        d = day(r.get('date')); name = bounded_text(r.get('event'), 64)
        label = name or _text(r.get('event'))
        if not (d and start <= d <= end and name and source(r.get('source'))):
            warn(f'Invalid or out-of-window event (Friday {start} to Thursday {end}; name and source required): {label}')
            continue
        kind = next((x for x in EVENT_TYPES if x.casefold() == _text(r.get('type')).casefold()), None)
        if kind is None:
            warn(f'{name}: event type must be {", ".join(EVENT_TYPES)}; row omitted'); continue
        if kind == 'Other' and rate_bank(name):
            warn(f'{name}: policy-rate decisions use event type Economic; row omitted'); continue
        raw_time = r.get('time')
        t = raw_time.strftime('%H:%M') if hasattr(raw_time, 'strftime') else re.sub(r'\s+(CET|CEST)$', '', _text(raw_time).upper())
        if t and not re.fullmatch(r'(?:[01]\d|2[0-3]):[0-5]\d', t):
            warn(f'{name}: time must be HH:MM (Amsterdam); left blank'); t = ''
        prev, cons, unit = num(r.get('previous')), num(r.get('consensus')), bounded_text(r.get('unit'), 12)
        if kind == 'Other':
            if any(_text(r.get(f)) for f in ('previous', 'consensus', 'unit')):
                warn(f'{name}: Other events carry no previous, consensus or unit; values ignored')
            prev = cons = None; unit = ''
        else:
            for f, v in (('previous', prev), ('consensus', cons)):
                if _text(r.get(f)) and v is None:
                    warn(f'{name}: {f} must be a plain number; omitted')
            if (prev is not None or cons is not None) and unit not in NUMERIC_UNITS:
                warn(f'{name}: previous/consensus need one unit of the same measure ({", ".join(NUMERIC_UNITS)}); omitted')
                prev = cons = None; unit = ''
            if prev is None and cons is None and not rate_bank(name):
                unit = ''
        event = dict(date=d, time=t, name=name, type=kind, unit=unit, previous=prev, consensus=cons, rank=None)
        identity = (event_identity(event), d)
        if identity in seen:
            warn(f'Duplicate event {name}; first valid row retained'); continue
        seen.add(identity)
        out.append(event)
    if len(out) > EVENT_SLOTS:
        warn('More than five additional events; the first five valid rows take priority')
    return out[:EVENT_SLOTS]


def event_identity(e):
    """What is announced: the policy-rate decision, the release family, otherwise the event name."""
    name = e['name'].strip()
    if rate_bank(name):
        return ('rate decision', rate_bank(name))
    f = family(name)
    if f == 0:
        return ('rate decision', 'fed')
    if f is not None:
        return ('family', f)
    return (e['type'], name.casefold())


def _time_key(t):
    return t if re.fullmatch(r'\d\d:\d\d', t or '') else '99:99'


def automatic_events(automatic, warn):
    """One record per release and date; contradictory records of the same release are omitted."""
    groups = {}
    for a in automatic:
        groups.setdefault((event_identity(a), a['date']), []).append(a)
    out = []
    for rows in groups.values():
        first = rows[0]
        numeric = [x for x in rows if x['previous'] is not None or x['consensus'] is not None]
        if any(x != numeric[0] for x in numeric):
            warn(f'{first["name"]}: conflicting automatic event records; omitted'); continue
        out.append(numeric[0] if numeric else first)
    return out


def merge_events(manual, automatic, warn):
    """Valid additional events have publication priority. A row repeating a collected release is matched by identity and
    date: the collected record is authoritative and the row may only complete its blank fields in the same unit. The
    remaining slots take automatic releases by priority; the five events are published in chronological order."""
    collected = automatic_events(automatic, warn)
    chosen, used = [], set()
    for m in manual:
        same = [a for a in collected if event_identity(a) == event_identity(m)]
        match = next((a for a in same if a['date'] == m['date']), None)
        if match is None:
            if same and m['type'] != 'Other':
                warn(f'Additional event {m["name"]} {m["date"]}: collected automatically on '
                     + ', '.join(sorted({str(a['date']) for a in same})) + '; row ignored (no cross-date merge)')
            else:
                chosen.append(dict(m))
            continue
        used.add(id(match)); merged = dict(match)
        for field in ('time', 'previous', 'consensus'):
            if m[field] in (None, ''):
                continue
            other_unit = field != 'time' and merged['unit'] and merged['unit'] != m['unit']
            if merged[field] in (None, '') and not other_unit:
                merged[field] = m[field]
                if field != 'time':
                    merged['unit'] = m['unit']
            elif other_unit or merged[field] != m[field]:
                warn(f'DISAGREEMENT {m["name"]} {m["date"]} {field}: entered={m[field]} {m["unit"] if field != "time" else ""}'.rstrip()
                     + f'; automatic={merged[field]}; keeping the automatic record')
        chosen.append(merged)
    rest = sorted((a for a in collected if id(a) not in used), key=lambda r: (r['rank'], r['date'], _time_key(r['time']), r['name']))
    picked = rest[:max(0, EVENT_SLOTS - len(chosen))]
    return sorted(chosen + picked, key=lambda r: (r['date'], _time_key(r['time']), r['name']))


# ---------------------------------------------------------------- text
def text_inputs(rows, c, warn):
    """Development candidates (ranked by the operator in main.py), catalyst and risk."""
    dates = reference_dates(c); text, candidates = {}, []
    for r in keyed(rows, set(DEVELOPMENT_SOURCES) | {'catalyst', 'risk'}, warn).values():
        k = r['key']; value = bounded_text(r.get('text'), TEXT_LIMIT); d = day(r.get('observation_date'))
        if not (value and d and c.date() - timedelta(days=7) <= d <= dates['anchor'] and source(r.get('source'))):
            if _text(r.get('text')):
                warn(f'{k}: needs text of at most {TEXT_LIMIT} characters, an observation date from {c.date() - timedelta(days=7)} '
                     f'to {dates["anchor"]} and a source URL; omitted')
            continue
        if k in ('catalyst', 'risk'):
            text[k] = value
        else:
            candidates.append({'key': k, 'region': DEVELOPMENT_SOURCES[k], 'text': value})
    return text, candidates


def apply_selection(data, selected):
    """Place the operator's chosen candidates in publication order as development_1..3."""
    for i, r in enumerate(selected[:3], 1):
        data['text'][f'development_{i}'] = r['text']
    return data


# ---------------------------------------------------------------- history (numerical results only)
HISTORY_FIELDS = ['edition_date', 'market_date', 'section', 'item', 'metric', 'value', 'unit', 'as_of', 'comparison_date', 'reference_period']


def read_history(path):
    path = Path(path)
    if not path.exists():
        return []
    with path.open(newline='', encoding='utf-8-sig') as f:
        r = csv.DictReader(f)
        if r.fieldnames != HISTORY_FIELDS:
            raise ValueError(f'Unexpected history schema in {path}; back up and inspect the CSV')
        return list(r)


def previous_history(rows, c):
    """Last week's recorded latest observations: {(section, item): {'as_of', 'value', 'reference'}}."""
    wanted = (c.date() - timedelta(days=7)).isoformat(); out = {}
    for r in rows:
        if r['edition_date'] == wanted and r['metric'] == 'latest' and num(r['value']) is not None:
            out[(r['section'], r['item'])] = {'as_of': day(r['as_of']), 'value': num(r['value']), 'reference': r['reference_period'] or None}
    return out


def history_rows(c, data):
    """Unrounded numbers with dates, units and contract months or marketing years; no text or URLs."""
    edition = c.date().isoformat(); market = reference_dates(c)['anchor'].isoformat(); rows = []

    def iso(v):
        d = day(v)
        return d.isoformat() if d else ''

    def add(section, item, metric, value, unit, as_of='', comparison='', period=''):
        n = num(value)
        rows.append(dict(zip(HISTORY_FIELDS, (edition, market, section, item, metric, repr(float(n)) if n is not None else '',
                                              unit, iso(as_of), iso(comparison), period or ''))))
    for key, r in data['prices'].items():
        add('price', key, 'latest', r['price'], r['unit'], r['date'], period=r['contract'] if r['contract'] != 'LME 3M' else '')
        for p in ('1w', '1m'):
            add('price', key, f'{p}_comparison', r[f'{p}_price'], r['unit'], r[f'{p}_date'],
                period=r[f'{p}_contract'] if r[f'{p}_contract'] != 'LME 3M' else '')
            add('price', key, f'change_{p}', r[f'{p}_pct'], '%', r['date'], r[f'{p}_date'])
    for key, r in data['curves'].items():
        unit = PRICES[key]['unit']
        for name in ('latest', 'previous'):
            for label, point in r[name]['points'].items():
                add('curve', key, f'{name}_{label}', point['price'], unit, r[name]['date'], period=point['month'] or '')
            add('curve', key, f'{name}_spread_m1_m6', r[name]['spread'], unit, r[name]['date'])
        add('curve', key, 'change_spread_1w', r['change'], unit, r['latest']['date'], r['previous']['date'])
    for key, r in data['physical'].items():
        unit = PHYSICAL[key]['unit']; change_unit = PHYSICAL[key].get('change_unit', unit)
        add('physical', key, 'latest', r['value'], unit, r['as_of'], period=r.get('reference', ''))
        add('physical', key, 'previous', r['previous'], unit, r['previous_as_of'], period=r.get('reference', ''))
        add('physical', key, 'change', r['change'], change_unit, r['as_of'], r['previous_as_of'])
    for key, r in data['positioning'].items():
        add('positioning', key, 'latest', r['net'], 'contracts', r['as_of'])
        add('positioning', key, 'long', r['long'], 'contracts', r['as_of'])
        add('positioning', key, 'short', r['short'], 'contracts', r['as_of'])
        add('positioning', key, 'change_1w', r['change'], 'contracts', r['as_of'], r['previous_as_of'])
    for e in data.get('events', []):
        for metric in ('previous', 'consensus'):
            if e.get(metric) is not None:
                add('calendar', e['name'], metric, e[metric], e['unit'] or 'value', comparison=e['date'])
    return rows


def update_history(path, c, data):
    """Replace this edition only; older editions are kept exactly as recorded."""
    path = Path(path); edition = c.date().isoformat()
    old = [r for r in read_history(path) if r['edition_date'] != edition]
    combined = sorted(old + history_rows(c, data), key=lambda r: (r['edition_date'], r['section'], r['item'], r['metric']))
    buffer = io.StringIO()
    writer = csv.DictWriter(buffer, fieldnames=HISTORY_FIELDS, lineterminator='\r\n'); writer.writeheader(); writer.writerows(combined)
    atomic_write(path, buffer.getvalue().encode('utf-8-sig'))
    return path


# ---------------------------------------------------------------- collection
def collect(c, folder, cache, history_path, refresh=False, offline=False, warn=None, api_key='', now=None):
    """Everything the report needs for the edition with cut-off c. Offline runs use cached data only."""
    warnings = []
    warn = warn or warnings.append
    feeds = Feeds(cache, warn, refresh, offline, now)
    inputs = read_inputs(folder, warn)
    try:
        rows = [r for r in read_history(history_path) if r['edition_date'] < c.date().isoformat()]
    except (OSError, ValueError) as e:
        warn(f'History unavailable ({e})'); rows = []
    history = previous_history(rows, c)
    prices, rolls = price_rows(feeds, c, history)
    curves = curve_rows(feeds, c, prices, rolls)
    physical = {}
    physical.update(eia_rows(feeds, c, history))
    physical.update(lme_stock_rows(feeds, c))
    physical.update(wasde_rows(feeds, c, history))
    physical.update(manual_physical(inputs, c, history, warn))
    for key in PHYSICAL:
        if key not in physical:
            warn(f'{PHYSICAL[key]["label"]}: no valid observation; row left blank')
    positioning = positioning_rows(feeds, c, history)
    if not api_key and not offline:
        warn('EARNINGS_API_KEY missing; the automatic calendar is limited to cached responses and official schedules')
    automatic = calendar_events(feeds, c, api_key)
    if not any(a['rank'] in (1, 2) for a in automatic):
        automatic += official_events(feeds, c, physical)
    elif not any(a['rank'] == 13 for a in automatic):
        automatic += [e for e in official_events(feeds, c, physical) if e['rank'] == 13]
    manual = manual_events(inputs['events'], c, warn)
    anchor = reference_dates(c)['anchor']
    fed = fed_midpoint(anchor, cache, warn, refresh, offline) if any(rate_bank(e['name']) == 'fed' for e in manual + automatic) else None
    manual = [normalize_rate_decision(e, fed, warn, True) for e in manual]
    automatic = [normalize_rate_decision(e, fed, warn) for e in automatic]
    events = merge_events(manual, automatic, warn)
    text, candidates = text_inputs(inputs['text'], c, warn)
    return {'prices': prices, 'curves': curves, 'physical': physical, 'positioning': positioning, 'events': events,
            'text': text, 'candidates': candidates, 'accepted': inputs['accepted'], 'warnings': warnings}


# ---------------------------------------------------------------- live feed verification
# Independently published checkpoints (not production fallback values): press-reported exchange settlements, CME's own
# published month-end gold settlements, an LME daily report as republished by AlCircle, and official statistics.
CHECKPOINTS = {
    'ice_brent': [(date(2026, 12, 3), '2027-02', 92.94), (date(2026, 12, 4), '2027-02', 91.63)],
    'yahoo': [('CL=F', date(2026, 12, 4), 83.15), ('CL=F', date(2026, 12, 3), 84.36), ('ZS=F', date(2026, 12, 1), 1271.0),
              ('GC=F', date(2025, 12, 31), 4341.1), ('GC=F', date(2026, 1, 30), 4745.1)],
    'lme_aluminium': (date(2026, 11, 19), 2845.0, 224425.0, date(2026, 11, 18), 226150.0),
    'eia': (date(2026, 11, 27), {'us_crude': 422.194, 'us_gas_storage': 3834.0}),
    'wasde': (date(2026, 11, 1), {'wheat_stu': (280.82, 829.55), 'corn_stu': (281.94, 1317.92), 'soybean_stu': (123.50, 442.80)}),
    'cftc': ('067651', date(2026, 12, 1), 143915.0, 131953.0),
}


def verify_feeds(c, api_key='', say=print):
    """Live, uncached checks of identity, definition, unit, values, dates and cut-off compliance. Writes nothing."""
    passed, failed = [], []
    with TemporaryDirectory() as tmp:
        notes = []
        feeds = Feeds(Path(tmp), notes.append, refresh=True)
        anchor = reference_dates(c)['anchor']

        def ice():
            settled = {}
            for d, month, expected in CHECKPOINTS['ice_brent']:
                market = ice_markets(feeds, 'brent').get(month)
                if market is None:
                    raise ValueError(f'{month} no longer listed; checkpoint cannot be re-read')
                p = settled.setdefault(month, ice_history_parse(http_get(f'{ICE_BASE}/marketdata/api/productguide/charting/data/historical',
                                                                         {'marketId': market, 'historicalSpan': 2}).json()))
                if abs(p.get(d, 0) - expected) > 1e-9:
                    raise ValueError(f'Brent {month} {d} = {p.get(d)}, published settlement {expected}')
            exp = ice_expiries(feeds, 'brent'); ttf = ice_expiries(feeds, 'ttf')
            mismatch = [m for m, v in list(exp.items())[:12] if ice_rule_expiry('brent', m) != v]
            mismatch += [m for m, v in list(ttf.items())[:12] if ice_rule_expiry('ttf', m) != v]
            m1 = nearby_month(anchor, exp); t1 = nearby_month(anchor, ttf)
            b = contract_settlements(feeds, 'brent', m1, anchor - timedelta(days=10), anchor)
            t = contract_settlements(feeds, 'ttf', t1, anchor - timedelta(days=10), anchor)
            return (f'Brent checkpoints ok; M1 {m1} {anchor} = {b.get(anchor)}; TTF M1 {t1} {anchor} = {t.get(anchor)}; '
                    + ('fallback expiry rule matches the published calendars' if not mismatch else
                       f'published expiry calendars used; the fallback rule differs for {", ".join(mismatch)}'))

        def yahoo():
            import yfinance as yf
            for symbol, d, expected in CHECKPOINTS['yahoo']:
                frame = yf.Ticker(symbol).history(start=(d - timedelta(days=3)).isoformat(), end=(d + timedelta(days=1)).isoformat(), auto_adjust=False)
                got = {i.date(): yahoo_price(v) for i, v in frame['Close'].items()}.get(d)
                if got is None or abs(got - expected) > 1e-6:
                    raise ValueError(f'{symbol} {d} = {got}, published settlement {expected}')
            checks = []
            for key, root in (('wti', 'CL'), ('henry_hub', 'NG')):
                m = nearby_month(anchor, {add_months(ym(anchor), k): cme_roll_date(root, add_months(ym(anchor), k)) for k in range(-1, 3)})
                info = yf.Ticker(yahoo_symbol(root, m)).get_info()
                if day(info.get('expireIsoDate')) != cme_last_trading_day(root, m):
                    raise ValueError(f'{yahoo_symbol(root, m)} expiry {info.get("expireIsoDate")} vs rule {cme_last_trading_day(root, m)}')
                checks.append(f'{yahoo_symbol(root, m)} expiry {cme_last_trading_day(root, m)}')
            return f'{len(CHECKPOINTS["yahoo"])} CME settlements match; ' + '; '.join(checks) + ' (rule = exchange)'

        def sgx():
            months = sgx_contracts(feeds)
            m1 = nearby_month(anchor, months)
            s = contract_settlements(feeds, 'iron_ore', m1, anchor - timedelta(days=10), anchor)
            if anchor not in s:
                raise ValueError(f'no SGX settlement for {contract_code("iron_ore", m1)} on {anchor}')
            return f'{contract_code("iron_ore", m1)} {anchor} settlement {s[anchor]} USD/dmt (exchange-published settlement; no independent checkpoint)'

        def lme():
            d, three_month, stock, prev_day, prev_stock = CHECKPOINTS['lme_aluminium']
            s = lme_series(feeds, 'aluminium', [d.year])
            if s.get(d, (None,) * 3)[1] != three_month or s[d][2] != stock or s.get(prev_day, (None,) * 3)[2] != prev_stock:
                raise ValueError(f'aluminium {d}: {s.get(d)}; {prev_day}: {s.get(prev_day)}')
            cu = lme_series(feeds, 'copper', [anchor.year]); al = lme_series(feeds, 'aluminium', [anchor.year])
            return (f'aluminium official 3M {three_month:,.0f} and total stocks {stock:,.0f} t on {d} match the LME report; '
                    f'{anchor}: Al 3M {al.get(anchor, (None,) * 3)[1]}, Cu stocks {cu.get(anchor, (None,) * 3)[2]}')

        def eia():
            week, expected = CHECKPOINTS['eia']
            got = eia_rows(feeds, datetime.combine(week + timedelta(days=13), time(2), TZ), {})
            for key, v in expected.items():
                if key not in got or got[key]['as_of'] != week or abs(got[key]['value'] - v) > 1e-6:
                    raise ValueError(f'{key} week {week}: {got.get(key)}')
            now = eia_rows(feeds, c, {})
            return 'week ending ' + str(week) + ' matches WPSR/WNGSR; ' + '; '.join(f'{k} {v["as_of"]} = {v["value"]:,.3f}' for k, v in now.items())

        def wasde():
            month, expected = CHECKPOINTS['wasde']
            p = wasde_publication(feeds, month)
            for key, (ending, domestic) in expected.items():
                t = p['tables'][key]; y = _projection_year(t); v = t[y]['Nov']
                if (v['ending'], v['domestic']) != (ending, domestic):
                    raise ValueError(f'{key}: {v}')
            got = wasde_rows(feeds, c, {})
            return f'November 2026 World tables match; ' + '; '.join(f'{k} {v["period"]} {v["value"]:.2f}%' for k, v in got.items())

        def cftc():
            code, d, long, short = CHECKPOINTS['cftc']
            got = positioning_rows(feeds, datetime.combine(d + timedelta(days=9), time(2), TZ), {})
            if got.get('wti', {}).get('as_of') != d or (got['wti']['long'], got['wti']['short']) != (long, short):
                raise ValueError(f'WTI {d}: {got.get("wti")}')
            now = positioning_rows(feeds, c, {})
            return f'WTI {d} checkpoint ok; ' + '; '.join(f'{k} {v["as_of"]} net {v["net"]:,.0f}' for k, v in now.items())

        def calendar():
            if not api_key:
                raise ValueError('EARNINGS_API_KEY missing')
            rows = calendar_events(feeds, c, api_key)
            return f'{len(rows)} commodity-relevant events: ' + ', '.join(sorted({r["name"] for r in rows}))[:300]
        for name, fn in (('ICE Brent and Endex TTF', ice), ('CME via Yahoo Finance (NYMEX, COMEX, CBOT)', yahoo),
                         ('SGX iron ore', sgx), ('LME official prices and stocks (Westmetall)', lme), ('EIA weekly inventories', eia),
                         ('USDA WASDE', wasde), ('CFTC disaggregated futures only', cftc), ('EarningsAPI economic calendar', calendar)):
            try:
                say(f'PASS {name}: {fn()}'); passed.append(name)
            except Exception as e:
                say(f'FAIL {name}: {type(e).__name__}: {e}'); failed.append(name)
        for n in notes:
            say('  note: ' + n)
    say(f'{len(passed)}/{len(passed) + len(failed)} feeds passed live verification. A failing feed relies on stored settlements, '
        'cache or recorded history; missing values appear as dashes.')
    return passed, failed
