"""Reads a folder of Excel orders and says which deadlines are close.

    python order_deadlines.py FOLDER
    python order_deadlines.py FOLDER --days 14 --every 60

The orders are only read, never changed. Nothing leaves this computer.
"""
import argparse
import datetime
import json
import os
import sys
import time

import find_orders
import read_excel

HERE = os.path.dirname(os.path.abspath(__file__))
NOTES = os.path.join(HERE, 'notes.json')      # what was read last time, so only changed files are opened again
RULES = 1      # raise this after changing find_orders.py, so every file is read again


def load():
    try:
        with open(NOTES, encoding='utf-8') as f:
            notes = json.load(f)
        return notes['folders'] if notes['rules'] == RULES else {}
    except (OSError, ValueError, KeyError, TypeError):
        return {}


def save(folders):
    with open(NOTES + '.part', 'w', encoding='utf-8') as f:
        json.dump({'rules': RULES, 'folders': folders}, f, ensure_ascii=False, default=str)
    os.replace(NOTES + '.part', NOTES)


def read_file(path):
    saved = datetime.date.fromtimestamp(os.path.getmtime(path))
    out = []
    for sheet, hidden, cells in read_excel.read(path):
        if not hidden:
            out += [{**o, 'sheet': sheet} for o in find_orders.orders_in(cells, os.path.basename(path), saved)]
    return out


def look(folder, known):
    """Reads new and changed files. Returns everything known now and how many files were opened."""
    problems = []
    now, opened = {}, 0
    for where, _, names in os.walk(folder, onerror=problems.append):
        for name in sorted(names):
            if not name.lower().endswith(('.xlsx', '.xlsm', '.xls')) or name.startswith('~$'):
                continue
            path = os.path.join(where, name)
            rel = os.path.relpath(path, folder)
            old = known.get(rel)
            try:
                info = os.stat(path)
                stamp = [info.st_mtime_ns, info.st_size]
                if old and old['stamp'] == stamp and not old['error']:
                    now[rel] = old
                    continue
                opened += 1
                now[rel] = {'stamp': stamp, 'error': '', 'orders': json.loads(json.dumps(read_file(path), default=str))}
            except Exception as e:      # one broken file must not hide the others
                now[rel] = {'stamp': None, 'error': str(e) or type(e).__name__, 'orders': old['orders'] if old else []}
    if problems:      # a folder that did not open is not the same as a folder with no orders
        raise OSError(f'Could not open part of the folder: {problems[0]}')
    return now, opened


def plural(n, word):
    return f'{n} {word}' + ('' if n == 1 else 's')


def report(files, days, today):
    close, ask, later, past = [], [], 0, 0
    for rel, f in files.items():
        for o in f['orders']:
            when = o['due'] or o['guess']
            left = (datetime.date.fromisoformat(when) - today).days if when else None
            o = {**o, 'file': rel, 'left': left}
            if o['why']:
                if left is not None and left < -14:
                    past += 1
                else:
                    ask.append(o)
            elif left < 0:
                past += 1
            elif left <= days:
                close.append(o)
            else:
                later += 1
    title = lambda o: ' '.join(filter(None, (o['item'] or '(no item number)', o['name'])))
    place = lambda o: f"{o['file']}, sheet {o['sheet']}" + (f", cell {o['at']}" if o['at'] else '')

    lines = [f'Today is {today}. {plural(len(files), "file")}, {plural(len(close) + len(ask) + later + past, "order")}.', '']
    lines.append(f'Due within {plural(days, "day")}: {len(close)}')
    for o in sorted(close, key=lambda o: o['left']):
        left = 'today' if o['left'] == 0 else f"in {plural(o['left'], 'day')}"
        lines += [f"  {o['due']}  {left:<11}  {title(o)}", f'      {place(o)}']
    lines += ['', f'Not sure, please check: {len(ask)}']
    for o in sorted(ask, key=lambda o: o['guess'] or '9'):
        wrote = f' (written: {" ".join(o["written"].split())})' if o['written'] else ''
        guess = f', maybe {o["guess"]}' if o['guess'] else ''
        lines += [f"  {title(o)}: {find_orders.REASONS[o['why']]}{wrote}{guess}", f'      {place(o)}']
    lines += ['', f'Later: {later}. Already past: {past}.']
    for rel, f in files.items():
        if f['error']:
            kept = ' Showing what was read before.' if f['orders'] else ''
            lines.append(f"Could not read {rel}: {f['error']}.{kept}")
        elif not f['orders']:
            lines.append(f'No orders found in {rel}.')
    return '\n'.join(lines)


def main():
    p = argparse.ArgumentParser(description='Reads a folder of Excel orders and says which deadlines are close.')
    p.add_argument('folder')
    p.add_argument('--days', type=int, default=14, help='how close is close (default 14)')
    p.add_argument('--every', type=int, metavar='SECONDS', help='keep running, look again this often, and report when something changes')
    a = p.parse_args()
    sys.stdout.reconfigure(errors='replace')      # a console that lacks a letter shows ? instead of stopping
    folder = os.path.abspath(a.folder)
    if not os.path.isdir(folder):
        sys.exit(f'Folder not found: {folder}')
    folders = load()
    shown = None
    while True:
        try:
            files, opened = look(folder, folders.get(folder, {}))
        except OSError as e:
            if not a.every:
                sys.exit(str(e))
            text = f'{e}\nWhat changed is unknown. Trying again.'
        else:
            folders[folder] = files
            save(folders)
            text = report(files, a.days, datetime.date.today())
            if shown is None:
                print(f'Opened {plural(opened, "new or changed file")}.')
        if text != shown:
            print(text if shown is None else '\n' + text, flush=True)
            shown = text
        if not a.every:
            return
        time.sleep(max(1, a.every))


if __name__ == '__main__':
    try:
        main()
    except KeyboardInterrupt:
        pass
