"""Fill the named content controls of the branded commodities bulletin template (no network here)."""
from datetime import datetime, time, timedelta
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, RGBColor

from calculations import CURVES, EVENT_SLOTS, PHYSICAL, POSITIONING, PRICES, TZ, num, reference_dates
from charts import SIZE, futures_curves

TEMPLATE = Path(__file__).resolve().parent / 'report_template' / 'Lucrum_Commodities_Bulletin.docx'
DASH = '—'
ROLL = '†'
INK = '20232C'
GREEN_BG = 'EEF7F1'; RED_BG = 'FDF1F2'; ZEBRA = 'EEF0F6'; WHITE = 'FFFFFF'; HEADER = '08066F'
CHANGE_UNITS = {'mb': '', 'Bcf': '', 't': '', 'mb/d': '', '%': ' pp'}


def fmt(v, places=2, sign=False, suffix=''):
    v = num(v)
    if v is None:
        return DASH
    v = 0.0 if round(v, places) == 0 else v
    text = format(v, ('+' if sign else '') + f',.{places}f').replace('-', '−')
    return text + suffix


def pct(v, roll=False):
    text = fmt(v, 2, True, '%')
    return text + ROLL if roll and text != DASH else text


def short(text, limit):
    text = ' '.join(str(text or '').split())
    return DASH if not text else text if len(text) <= limit else text[:limit - 1].rstrip() + '…'


def day_month(d):
    return d.strftime('%d %b') if d else DASH


def calendar_value(e, field):
    """Previous or consensus in the event's own measure; rate decisions as a change in pp."""
    v = e.get(field)
    if v is None:
        return DASH
    unit = e.get('unit') or ''
    if unit == 'pp':
        return fmt(v, 2, True, ' pp')
    text = f'{v:,.3f}'.rstrip('0').rstrip('.').replace('-', '−')
    return text + (unit if unit in ('%', 'K', 'M', 'B') else ' ' + unit if unit else '')


def zone_label(c):
    """CET or CEST for the Friday–Thursday event window (both if the clock changes inside it)."""
    dates = reference_dates(c)
    names = {datetime.combine(d, time(12), TZ).tzname() for d in (dates['events_start'], dates['events_end'])}
    return 'CET/CEST' if len(names) > 1 else names.pop()


def content(c, data, draft=False):
    """Display values for every content control and the cells to shade by direction."""
    dates = reference_dates(c)
    values = {'edition_date': dates['edition'].strftime('%d %b %Y'), 'market_cutoff': c.strftime('%d %b %Y, %H:%M %Z')}
    if draft:
        values['edition_date'] = 'DRAFT / ' + values['edition_date']
    shading = []
    for i in (1, 2, 3):
        values[f'development_{i}'] = data['text'].get(f'development_{i}') or DASH
    for k in ('catalyst', 'risk'):
        values[k] = data['text'].get(k) or DASH
    for key, meta in PRICES.items():
        r = data['prices'].get(key, {})
        values[f'price_{key}_level'] = fmt(r.get('price'), meta['places'])
        for p in ('1w', '1m'):
            values[f'price_{key}_{p}'] = pct(r.get(f'{p}_pct'), r.get(f'{p}_roll'))
            shading.append((f'price_{key}_{p}', r.get(f'{p}_pct'), 2))
    for key in CURVES:
        r = data['curves'].get(key, {}); places = PRICES[key]['places'] + (1 if key == 'copper' else 0)
        spread = (r.get('latest') or {}).get('spread')
        values[f'spread_{key}_spread'] = fmt(spread, places, True, ' ' + PRICES[key]['unit']) if num(spread) is not None else DASH
        change = fmt(r.get('change'), places, True)
        values[f'spread_{key}_change'] = change + ROLL if r.get('roll') and change != DASH else change
        values[f'spread_{key}_shape'] = r.get('shape') or DASH
    for key, meta in PHYSICAL.items():
        r = data['physical'].get(key)
        if not r:
            values.update({f'physical_{key}_latest': DASH, f'physical_{key}_change': DASH, f'physical_{key}_period': DASH}); continue
        unit = meta['unit']
        values[f'physical_{key}_latest'] = fmt(r['value'], meta['places'], suffix='%' if unit == '%' else '')
        values[f'physical_{key}_change'] = fmt(r['change'], meta['places'], True, CHANGE_UNITS[unit])
        values[f'physical_{key}_period'] = r.get('period') or DASH
    for key in POSITIONING:
        r = data['positioning'].get(key, {})
        values[f'positioning_{key}_net'] = fmt(r.get('net'), 0, True)
        values[f'positioning_{key}_change'] = fmt(r.get('change'), 0, True)
        values[f'positioning_{key}_asof'] = r['as_of'].strftime('%d %b %Y') if r.get('as_of') else DASH
        shading.append((f'positioning_{key}_change', r.get('change'), 0))
    values['calendar_date_header'] = f'Date / {zone_label(c)}'
    events = data.get('events') or []
    for i in range(1, EVENT_SLOTS + 1):
        e = events[i - 1] if i <= len(events) else None
        values[f'calendar_{i}_date'] = (day_month(e['date']) + (' ' + e['time'] if e['time'] else '')) if e else DASH
        values[f'calendar_{i}_event'] = short(e['name'], 46) if e else DASH
        values[f'calendar_{i}_previous'] = calendar_value(e, 'previous') if e else DASH
        values[f'calendar_{i}_consensus'] = calendar_value(e, 'consensus') if e else DASH
    return values, shading


def tags(doc):
    return {s.find(qn('w:sdtPr')).find(qn('w:tag')).get(qn('w:val')): s for s in doc.element.xpath('.//w:sdt')
            if s.find(qn('w:sdtPr')) is not None and s.find(qn('w:sdtPr')).find(qn('w:tag')) is not None}


def set_tag(s, text):
    nodes = list(s.find(qn('w:sdtContent')).iter(qn('w:t')))
    if not nodes:
        raise ValueError('Template content control missing text')
    nodes[0].text = str(text); nodes[0].set(qn('xml:space'), 'preserve')
    for n in nodes[1:]:
        n.text = ''
    cells = list(s.iterancestors(qn('w:tc')))
    header = cells and cells[0].tcPr is not None and cells[0].tcPr.find(qn('w:shd')) is not None \
        and cells[0].tcPr.find(qn('w:shd')).get(qn('w:fill')) == HEADER
    if cells and not header:   # high-contrast ink for table figures; headers and text keep the template's colours
        for r in s.find(qn('w:sdtContent')).iter(qn('w:r')):
            r.get_or_add_rPr().get_or_add_color().val = RGBColor.from_string(INK)


TCPR_AFTER_SHD = tuple(qn('w:' + t) for t in ('noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark'))


def fill_cell(tc, fill):
    tcpr = tc.get_or_add_tcPr(); shade = tcpr.find(qn('w:shd'))
    if shade is None:
        shade = OxmlElement('w:shd'); later = next((c for c in tcpr if c.tag in TCPR_AFTER_SHD), None)
        tcpr.append(shade) if later is None else later.addprevious(shade)
    shade.set(qn('w:val'), 'clear'); shade.set(qn('w:fill'), fill)
    for attr in ('color', 'themeFill', 'themeFillTint', 'themeFillShade'):
        shade.attrib.pop(qn('w:' + attr), None)


def clear_banding(doc):
    """Body rows are white; the template's alternating row shading is removed (highlights are applied afterwards)."""
    for table in doc.tables[1:]:
        for row in table.rows[1:]:
            for tc in row._tr.findall(qn('w:tc')):
                shade = tc.get_or_add_tcPr().find(qn('w:shd'))
                if shade is not None and (shade.get(qn('w:fill')) or '').upper() == ZEBRA:
                    fill_cell(tc, WHITE)


def shade_change(s, value, places):
    """Green for a rise, red for a fall; zero at displayed precision or missing stays white."""
    v = num(value)
    if v is None or round(v, places) == 0:
        return
    fill_cell(list(s.iterancestors(qn('w:tc')))[0], GREEN_BG if v > 0 else RED_BG)


def replace_chart(p, image):
    """Swap the placeholder picture for the chart at the template's width; paragraph formatting is kept."""
    for r in list(p.runs):
        if r._r.xpath('.//w:drawing'):
            p._p.remove(r._r)
    p.add_run().add_picture(image, width=Inches(SIZE[0]))


def generate(c, data, target, draft=False, template=TEMPLATE):
    """Fill a copy of the template; the master template is never modified."""
    target, template = Path(target), Path(template)
    if target.resolve() == template.resolve():
        raise ValueError('Refusing to overwrite the Word template')
    doc = Document(template)
    values, shading = content(c, data, draft)
    actual = tags(doc)
    if set(actual) != set(values):
        raise ValueError(f'Template fields mismatch: {sorted(set(actual) ^ set(values))}')
    for k, v in values.items():
        set_tag(actual[k], v)
    clear_banding(doc)
    for tag, value, places in shading:
        shade_change(actual[tag], value, places)
    chart = futures_curves(data['curves'])
    charts = [p for p in doc.paragraphs if p._p.xpath('.//w:drawing')]
    if len(charts) != 1:
        raise ValueError('Template must contain exactly one chart placeholder')
    replace_chart(charts[0], chart)
    target.parent.mkdir(parents=True, exist_ok=True)
    tmp = target.with_name(target.stem + '.tmp.docx'); doc.save(tmp)
    try:
        tmp.replace(target)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        raise PermissionError(f'Cannot replace {target}: the file is open in Word. Close it and rerun.') from None
    image = target.with_name(target.stem + '_FuturesCurves.png'); temp = image.with_suffix('.tmp')
    temp.write_bytes(chart.getvalue()); temp.replace(image)
    return target
