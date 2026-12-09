"""Reporting dates, benchmark definitions, contract calendars and financial calculations. No network, files or Word."""
from datetime import date, datetime, time, timedelta
from functools import lru_cache
from zoneinfo import ZoneInfo
import math

import pandas as pd

TZ = ZoneInfo('Europe/Amsterdam')
ET = ZoneInfo('America/New_York')
LONDON = ZoneInfo('Europe/London')

# ---------------------------------------------------------------- report content (bulletin order)
# Price table: exact benchmark, quote unit, source and the contract family used for the nearby (M1) price.
# Grains are quoted in US cents per bushel, copper in US dollars per pound, gold and silver per troy ounce.
PRICES = {
    'brent': {'label': 'Brent crude', 'unit': 'USD/bbl', 'source': 'ice', 'product': 'brent',
              'instrument': 'ICE Brent crude oil futures (ICE Futures Europe)', 'bounds': (5, 400), 'places': 2},
    'wti': {'label': 'WTI crude', 'unit': 'USD/bbl', 'source': 'cme', 'root': 'CL',
            'instrument': 'NYMEX WTI light sweet crude oil futures (CL)', 'bounds': (5, 400), 'places': 2},
    'henry_hub': {'label': 'Henry Hub gas', 'unit': 'USD/MMBtu', 'source': 'cme', 'root': 'NG',
                  'instrument': 'NYMEX Henry Hub natural gas futures (NG)', 'bounds': (0.3, 50), 'places': 3},
    'ttf': {'label': 'Dutch TTF gas', 'unit': 'EUR/MWh', 'source': 'ice', 'product': 'ttf',
            'instrument': 'ICE Endex Dutch TTF natural gas futures (TFM)', 'bounds': (2, 500), 'places': 2},
    'gold': {'label': 'Gold', 'unit': 'USD/oz', 'source': 'cme', 'root': 'GC',
             'instrument': 'COMEX gold futures (GC), USD per troy ounce', 'bounds': (300, 30000), 'places': 1},
    'silver': {'label': 'Silver', 'unit': 'USD/oz', 'source': 'cme', 'root': 'SI',
               'instrument': 'COMEX silver futures (SI), USD per troy ounce', 'bounds': (3, 1000), 'places': 2},
    'copper': {'label': 'Copper (COMEX)', 'unit': 'USD/lb', 'source': 'cme', 'root': 'HG',
               'instrument': 'COMEX high-grade copper futures (HG), USD per pound', 'bounds': (0.5, 50), 'places': 3},
    'aluminium': {'label': 'Aluminium (LME)', 'unit': 'USD/t', 'source': 'lme',
                  'instrument': 'LME primary aluminium official 3-month price (seller)', 'bounds': (500, 15000), 'places': 0},
    'iron_ore': {'label': 'Iron ore (62% Fe)', 'unit': 'USD/dmt', 'source': 'sgx', 'product': 'FEF',
                 'instrument': 'SGX 62% Fe iron ore CFR China futures (FEF), USD per dry metric tonne', 'bounds': (15, 500), 'places': 2},
    'wheat': {'label': 'Wheat (CBOT)', 'unit': 'US¢/bu', 'source': 'cme', 'root': 'ZW',
              'instrument': 'CBOT soft red winter wheat futures (ZW), US cents per bushel', 'bounds': (150, 3000), 'places': 2},
    'corn': {'label': 'Corn (CBOT)', 'unit': 'US¢/bu', 'source': 'cme', 'root': 'ZC',
             'instrument': 'CBOT corn futures (ZC), US cents per bushel', 'bounds': (100, 2500), 'places': 2},
    'soybeans': {'label': 'Soybeans (CBOT)', 'unit': 'US¢/bu', 'source': 'cme', 'root': 'ZS',
                 'instrument': 'CBOT soybean futures (ZS), US cents per bushel', 'bounds': (300, 3500), 'places': 2},
}
CURVES = ('brent', 'gold', 'copper')
MATURITIES = (('M1', 0), ('M3', 2), ('M6', 5), ('M12', 11))   # calendar months after the M1 delivery month
CURVE_LABELS = {'brent': 'Brent', 'gold': 'Gold', 'copper': 'Copper'}

PHYSICAL = {
    'us_crude': {'label': 'US commercial crude inventories (mb)', 'unit': 'mb', 'frequency': 'weekly', 'places': 1},
    'us_gasoline': {'label': 'US gasoline inventories (mb)', 'unit': 'mb', 'frequency': 'weekly', 'places': 1},
    'us_distillate': {'label': 'US distillate inventories (mb)', 'unit': 'mb', 'frequency': 'weekly', 'places': 1},
    'us_gas_storage': {'label': 'US natural gas storage (Bcf)', 'unit': 'Bcf', 'frequency': 'weekly', 'places': 0},
    'eu_gas_storage': {'label': 'EU gas storage (% full)', 'unit': '%', 'frequency': 'daily', 'places': 2, 'change_unit': 'pp'},
    'lme_copper': {'label': 'LME copper stocks (t)', 'unit': 't', 'frequency': 'daily', 'places': 0},
    'lme_aluminium': {'label': 'LME aluminium stocks (t)', 'unit': 't', 'frequency': 'daily', 'places': 0},
    'opec_plus': {'label': 'OPEC+ crude output (mb/d)', 'unit': 'mb/d', 'frequency': 'monthly', 'places': 2},
    'wheat_stu': {'label': 'Global wheat stocks-to-use (%)', 'unit': '%', 'frequency': 'publication', 'places': 1, 'change_unit': 'pp'},
    'corn_stu': {'label': 'Global corn stocks-to-use (%)', 'unit': '%', 'frequency': 'publication', 'places': 1, 'change_unit': 'pp'},
    'soybean_stu': {'label': 'Global soybean stocks-to-use (%)', 'unit': '%', 'frequency': 'publication', 'places': 1, 'change_unit': 'pp'},
}
MANUAL_PHYSICAL = ('eu_gas_storage', 'opec_plus')   # no verified automatic access (see README)

# CFTC Disaggregated Commitments of Traders, futures only: contract market code and official market name.
POSITIONING = {
    'wti': {'label': 'WTI crude', 'code': '067651', 'market': 'WTI-PHYSICAL - NEW YORK MERCANTILE EXCHANGE'},
    'gold': {'label': 'Gold', 'code': '088691', 'market': 'GOLD - COMMODITY EXCHANGE INC.'},
    'copper': {'label': 'Copper', 'code': '085692', 'market': 'COPPER- #1 - COMMODITY EXCHANGE INC.'},
    'corn': {'label': 'Corn', 'code': '002602', 'market': 'CORN - CHICAGO BOARD OF TRADE'},
}

EVENT_TYPES = ('Economic', 'Commodity release', 'Other')
EVENT_SLOTS, TEXT_LIMIT = 5, 110


# ---------------------------------------------------------------- reporting cycle
def cutoff(now=None):
    """Latest Thursday 02:00 Amsterdam cut-off at or before now (weekend reruns keep the completed week)."""
    now = now or datetime.now(TZ)
    if now.tzinfo is None:
        raise ValueError('Timezone-aware time required')
    now = now.astimezone(TZ)
    d = now.date() - timedelta(days=(now.weekday() - 3) % 7)
    c = datetime.combine(d, time(2), TZ)
    return c if c <= now else datetime.combine(d - timedelta(days=7), time(2), TZ)


def reference_dates(c):
    """Wednesday reference date, prior Wednesday, one month earlier, Friday edition and the Friday–Thursday event window."""
    anchor = c.date() - timedelta(days=1)
    return {'anchor': anchor, 'prior': anchor - timedelta(days=7),
            'month_ago': (pd.Timestamp(anchor) - pd.DateOffset(months=1)).date(),
            'edition': c.date() + timedelta(days=1),
            'events_start': c.date() + timedelta(days=1), 'events_end': c.date() + timedelta(days=7)}


def num(v):
    if v is None or isinstance(v, bool) or (isinstance(v, str) and not v.strip()):
        return None
    if isinstance(v, str):
        v = v.replace(',', '').strip()
    try:
        x = float(v)
    except (ValueError, TypeError, OverflowError):
        return None
    return x if math.isfinite(x) else None


def day(v):
    if isinstance(v, pd.Timestamp):
        return None if pd.isna(v) else v.date()
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    try:
        return date.fromisoformat(str(v).strip()[:10])
    except (ValueError, TypeError):
        return None


def on_or_before(series, target, max_lag=5):
    """(date, value) of the latest observation dated on or before target, at most max_lag calendar days earlier."""
    eligible = [(d, v) for d, v in series.items() if d <= target and (target - d).days <= max_lag and num(v) is not None]
    return max(eligible, default=(None, None))


# ---------------------------------------------------------------- contract calendars
MONTH_CODES = 'FGHJKMNQUVXZ'


def ym(d):
    """Delivery month 'YYYY-MM' of a date or (year, month)."""
    return f'{d.year:04d}-{d.month:02d}'


def add_months(month, k):
    y, m = int(month[:4]), int(month[5:7])
    n = y * 12 + (m - 1) + k
    return f'{n // 12:04d}-{n % 12 + 1:02d}'


def month_index(month):
    return int(month[:4]) * 12 + int(month[5:7]) - 1


@lru_cache(maxsize=64)
def _business_days(calendar, year):
    import pandas_market_calendars as mcal
    schedule = mcal.get_calendar(calendar).schedule(start_date=f'{year - 1}-12-01', end_date=f'{year + 1}-01-31')
    return tuple(d.date() for d in schedule.index)


def business_days(calendar, start, end):
    days = set()
    for y in range(start.year, end.year + 1):
        days.update(_business_days(calendar, y))
    return sorted(d for d in days if start <= d <= end)


def last_business_day(calendar, month):
    first = date(int(month[:4]), int(month[5:7]), 1)
    return business_days(calendar, first, (pd.Timestamp(first) + pd.offsets.MonthEnd(0)).date())[-1]


def business_days_before(calendar, d, n):
    """The n-th business day strictly before date d."""
    days = business_days(calendar, d - timedelta(days=n * 3 + 15), d - timedelta(days=1))
    return days[-n]


# CME business days: days on which the US exchanges are open (CME holidays coincide with NYSE full-day holidays).
CME_CALENDAR = 'NYSE'


def cme_last_trading_day(root, month):
    """Last trading day of a NYMEX energy contract under the exchange rule book."""
    first = date(int(month[:4]), int(month[5:7]), 1)
    prev = add_months(month, -1)
    if root == 'CL':   # 3 business days before the 25th of the prior month (4 if the 25th is not a business day)
        the25 = date(int(prev[:4]), int(prev[5:7]), 25)
        open_on_25 = the25 in set(business_days(CME_CALENDAR, the25, the25))
        if open_on_25:
            return business_days_before(CME_CALENDAR, the25, 3)
        last_before = business_days_before(CME_CALENDAR, the25, 1)
        return business_days_before(CME_CALENDAR, last_before, 3)
    if root == 'NG':   # 3 business days before the first calendar day of the delivery month
        return business_days_before(CME_CALENDAR, first, 3)
    raise ValueError(f'No last-trading-day rule for {root}')


def cme_first_notice_day(month):
    """COMEX metals and CBOT grains: first notice day = last business day of the month preceding delivery."""
    return last_business_day(CME_CALENDAR, add_months(month, -1))


# Delivery-month cycles near the front of the curve. None: consecutive calendar months are listed (NYMEX CL/NG,
# COMEX GC/SI/HG, ICE Brent, ICE Endex TTF, SGX FEF). A month in the cycle is used only if the exchange actually
# published a settlement for it on the observation date; otherwise the point stays blank.
LISTED_CYCLES = {'ZW': 'HKNUZ', 'ZC': 'HKNUZ', 'ZS': 'FHKNQUX'}


def listed(root, month, on=None):
    """Whether the delivery month belongs to the product's listed contract cycle."""
    cycle = LISTED_CYCLES.get(root)
    return cycle is None or MONTH_CODES[int(month[5:7]) - 1] in cycle


def cme_roll_date(root, month):
    """First date on which the contract is no longer the nearby contract: its last trading day for cash/energy
    contracts (NYMEX CL, NG), its first notice day for physically delivered COMEX metals and CBOT grains."""
    if root in ('CL', 'NG'):
        return cme_last_trading_day(root, month)
    return cme_first_notice_day(month)


def nearby_month(on, roll_dates, root=None):
    """M1: the nearest listed delivery month whose roll date is after `on`. roll_dates: {month: first excluded date}."""
    for month in sorted(roll_dates):
        if month_index(month) < month_index(ym(on)) - 1:
            continue
        if (root is None or listed(root, month, on)) and on < roll_dates[month]:
            return month
    return None


def curve_months(m1):
    """M1, M3, M6 and M12 delivery months: calendar-month distances from M1."""
    return {label: add_months(m1, k) for label, k in MATURITIES} if m1 else {label: None for label, _ in MATURITIES}


def yahoo_symbol(root, month):
    exchange = {'CL': 'NYM', 'NG': 'NYM', 'GC': 'CMX', 'SI': 'CMX', 'HG': 'CMX', 'ZW': 'CBT', 'ZC': 'CBT', 'ZS': 'CBT'}[root]
    return f'{root}{MONTH_CODES[int(month[5:7]) - 1]}{month[2:4]}.{exchange}'


def contract_code(key, month):
    """Readable contract identity, e.g. CLF27, BRENT FEB27."""
    meta = PRICES[key]
    if meta['source'] == 'cme':
        return f'{meta["root"]}{MONTH_CODES[int(month[5:7]) - 1]}{month[2:4]}'
    prefix = {'brent': 'B', 'ttf': 'TFM', 'iron_ore': 'FEF'}[key]
    return f'{prefix}{MONTH_CODES[int(month[5:7]) - 1]}{month[2:4]}'


# ---------------------------------------------------------------- financial calculations
def pct_change(latest, previous):
    """100 × (latest / previous − 1); None unless both prices are positive."""
    a, b = num(latest), num(previous)
    return 100 * (a / b - 1) if a is not None and b is not None and a > 0 and b > 0 else None


def difference(latest, previous):
    a, b = num(latest), num(previous)
    return a - b if a is not None and b is not None else None


def calendar_spread(m1, m6):
    """M1 − M6 in the contract's native price unit."""
    return difference(m1, m6)


def curve_shape(spread):
    s = num(spread)
    if s is None:
        return None
    s = round(s, 6)
    return 'Backwardation' if s > 0 else 'Contango' if s < 0 else 'Flat'


def stocks_to_use(ending_stocks, domestic_use):
    """Stocks-to-use (%) = 100 × ending stocks / total domestic consumption (same publication and marketing year)."""
    e, u = num(ending_stocks), num(domestic_use)
    return 100 * e / u if e is not None and u is not None and u > 0 and e >= 0 else None


def net_position(long, short):
    """Managed-money net = long − short contracts (spreading positions excluded)."""
    a, b = num(long), num(short)
    return a - b if a is not None and b is not None else None
