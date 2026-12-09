"""Generate the commodities bulletin from the repository root."""
import argparse
import os
from pathlib import Path

from dotenv import dotenv_values

from calculations import EVENT_SLOTS, PHYSICAL, PRICES, cutoff, reference_dates
from data import FILES, apply_selection, collect, update_history, verify_feeds
from report import generate

ROOT = Path(__file__).resolve().parent
SLOTS = ('most important', 'second most important', 'third most important')
REQUIRED = ('brent', 'wti', 'gold')   # a final edition is not published without these settlements


def select_developments(candidates, ask=input, say=print):
    """Let the operator rank up to three development candidates in the terminal.
    Returns the chosen candidates in publication order, or None when cancelled."""
    if not candidates:
        say('No valid development candidates; the development slots stay blank.'); return []
    n = min(3, len(candidates))
    try:
        while True:
            say('\nDevelopment candidates:')
            for i, r in enumerate(candidates, 1):
                say(f'  {i}. [{r["region"]}] {r["text"]}')
            if n < 3:
                say(f'Only {len(candidates)} valid candidate(s): select {n}; the remaining slot(s) stay blank.')
            chosen = []
            for slot in SLOTS[:n]:
                while True:
                    answer = ask(f'Number of the {slot} development: ').strip()
                    if not answer.isdigit() or not 1 <= int(answer) <= len(candidates):
                        say(f'Enter a number from 1 to {len(candidates)}.'); continue
                    if int(answer) - 1 in chosen:
                        say('That development is already selected; choose another.'); continue
                    chosen.append(int(answer) - 1); break
            selected = [candidates[i] for i in chosen]
            say('\nPublication order:')
            for i, r in enumerate(selected, 1):
                say(f'  {i}. [{r["region"]}] {r["text"]}')
            while True:
                answer = ask('Confirm (c), reselect (r) or cancel (x): ').strip().casefold()
                if answer in ('c', 'confirm'):
                    return selected
                if answer in ('x', 'cancel'):
                    return None
                if answer in ('r', 'reselect'):
                    break
                say('Enter c, r or x.')
    except EOFError:
        return None


def api_key(root):
    """EARNINGS_API_KEY from the environment or .env; the value is never printed or written."""
    return os.getenv('EARNINGS_API_KEY') or dotenv_values(Path(root) / '.env').get('EARNINGS_API_KEY') or ''


def run(root=ROOT, draft=False, refresh=False, offline=False, now=None, ask=input, say=print):
    root = Path(root); c = cutoff(now); dates = reference_dates(c)
    say(f'Reporting cut-off: {c.isoformat()} | Wednesday reference date: {dates["anchor"]} | edition: {dates["edition"]}')
    if offline and not draft:
        raise ValueError('--offline requires --draft')
    hist = root / 'history' / 'weekly_metrics.csv'
    key = api_key(root)
    warnings = []

    def warn(s):
        if s not in warnings:
            warnings.append(s); say('WARNING: ' + s)
    data = collect(c, root / 'FILLED_WORKBOOKS_HERE', root / 'cache', hist, refresh, offline, warn, key)
    for name in FILES:
        if name not in data['accepted']:
            warn(f'Workbook not accepted: {name}')
    if not draft:
        missing = [PRICES[k]['label'] for k in REQUIRED if data['prices'].get(k, {}).get('price') is None]
        if missing:
            raise SystemExit(f'Final report stopped: {", ".join(missing)} settlement missing; existing report and history left unchanged.')
    # The ranking is chosen here, never stored in the workbooks.
    selected = select_developments(data.get('candidates', []), ask, say)
    if selected is None:
        raise SystemExit('Cancelled by operator; no report generated')
    apply_selection(data, selected)
    for k in ('development_1', 'development_2', 'development_3', 'catalyst', 'risk'):
        if not data['text'].get(k):
            warn('Missing ' + k)
    if len(data['events']) < EVENT_SLOTS:
        warn(f'Fewer than {EVENT_SLOTS} verified calendar events; unfilled rows stay blank')
    output = root / 'runs' / ('CommoditiesWeeklyDraft.docx' if draft else 'CommoditiesWeeklyReport.docx')
    generate(c, data, output, draft, root / 'report_template' / 'Lucrum_Commodities_Bulletin.docx')
    filled = sum(1 for k in PRICES if data['prices'].get(k, {}).get('price') is not None)
    say(f'Prices {filled}/{len(PRICES)} | physical indicators {len(data["physical"])}/{len(PHYSICAL)} | '
        f'positioning {len(data["positioning"])}/4 | events {len(data["events"])}/{EVENT_SLOTS} | warnings {len(warnings)}')
    say(f'Saved: {output}')
    if not draft:
        update_history(hist, c, data); say(f'History updated: {hist}')
    return output


def main(argv=None):
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('--draft', action='store_true', help='draft report (marked DRAFT); never writes history')
    p.add_argument('--quick', action='store_true', help='offline draft from cached data only; never writes history')
    p.add_argument('--offline', action='store_true', help='with --draft: use cached data only')
    p.add_argument('--refresh', action='store_true', help='ignore cached downloads (stored contract settlements are kept)')
    p.add_argument('--verify-feeds', action='store_true', help='live-check the automatic feeds without generating a report')
    a = p.parse_args(argv)
    if a.verify_feeds:
        passed, failed = verify_feeds(cutoff(), api_key(ROOT)); raise SystemExit(1 if failed else 0)
    try:
        run(draft=a.draft or a.quick, refresh=a.refresh, offline=a.offline or a.quick)
    except PermissionError as e:
        raise SystemExit(str(e)) from None


if __name__ == '__main__':
    main()
