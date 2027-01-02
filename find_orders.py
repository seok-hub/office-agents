"""Finds orders and their deadlines in one Excel sheet.

Cell addresses are never fixed. The code looks for a label such as 品番 (item number)
or 納期 (deadline) and reads the cell next to it, because every person lays out a
sheet differently. To support other words, add them to the patterns below.

A date is trusted only when it is complete and makes sense. Anything else is handed
to a person, with a guess when there is one.
"""
import datetime
import re
import unicodedata

from read_excel import colname

Date = datetime.date
Days = datetime.timedelta

ITEM = re.compile(r'^(品番|품번|STYLENO|品番NO)$', re.I)
DUE = re.compile(r'^(本生産|生産|量産|본생산|생산)?(納期|納品日|납기|납기일|납품일)$')
ORDERED = re.compile(r'^(発注日|발주일)$')
NAME = re.compile(r'^(品名|商品名|품명|상품명)$')

REASONS = {
    'blank': 'the deadline cell is empty',
    'nolabel': 'no deadline cell found',
    'words': 'no date in the deadline cell',
    'noyear': 'no year',
    'rough': 'only part of a month',
    'several': 'more than one date',
    'early': 'deadline is before the order date',
    'far': 'deadline is almost a year or more after the order date',
}


def clean(value):
    return unicodedata.normalize('NFKC', str(value)).strip()


def label(value):
    return re.sub(r'[\s:.・]+', '', clean(value))


def make_date(year, month, day):
    try:
        return Date(year, month, day)
    except ValueError:
        return None


def next_after(month, day, start):
    """The first such day on or after the start, with a week of slack."""
    if not start:
        return None
    found = make_date(start.year, month, day)
    if found and found < start - Days(7):
        found = make_date(start.year + 1, month, day)
    return found


def dates_in(text):
    """Every (year or None, month, day) written in a text."""
    pattern = r'(?<![\d/.-])(?:((?:20)?\d\d)\s*[-/.年년]\s*)?(\d{1,2})\s*[-/.月월]\s*(\d{1,2})(?![\d/.-])'
    found = []
    for year, month, day in re.findall(pattern, clean(text)):
        one = (int(year) % 100 + 2000 if year else None, int(month), int(day))
        if make_date(one[0] or 2000, one[1], one[2]) and one not in found:
            found.append(one)
    return found


def rough_date(text, start):
    """'end of March' and the like, as the last day it can mean."""
    m = re.search(r'(?<!\d)(\d{1,2})\s*[月월]\s*(末|말|中旬|중순|初|초|上旬|下旬)', clean(text))
    if not m or not 1 <= int(m[1]) <= 12:
        return None
    day = {'初': 5, '초': 5, '上旬': 10, '中旬': 20, '중순': 20}.get(m[2])
    if day:
        return next_after(int(m[1]), day, start)
    return next((d for d in (next_after(int(m[1]), n, start) for n in (31, 30, 29, 28)) if d), None)


def date_from_name(name):
    m = re.search(r'(?<!\d)(20\d\d)[-._ ]?(\d\d)[-._ ]?(\d\d)(?!\d)', clean(name))
    return make_date(int(m[1]), int(m[2]), int(m[3])) if m else None


def judge(cell, ordered, saved):
    """(deadline, reason, guess). Either the deadline is sure, or there is a reason to ask."""
    if cell is None:
        return None, 'blank', None
    kind, value = cell
    start = ordered or saved
    if kind == 'd':
        due = value
    elif kind != 's':
        return None, 'words', None
    else:
        found = dates_in(value)
        if not found:
            guess = rough_date(value, start)
            return None, 'rough' if guess else 'words', guess
        days = [make_date(*x) if x[0] else next_after(x[1], x[2], start) for x in found]
        if len(found) > 1:
            return None, 'several', min(filter(None, days), default=None)
        if not found[0][0]:
            return None, 'noyear', days[0]
        due = days[0]
    if ordered and due < ordered:
        return None, 'early', next_after(due.month, due.day, ordered)      # often last year's number typed in January
    if (due - start).days > 330:
        return None, 'far', next_after(due.month, due.day, start)
    return due, '', None


def order(item, name, cell, at, ordered, saved, has_label=True):
    due, why, guess = judge(cell, ordered, saved)
    return {
        'item': clean(item).split('\n')[0][:40],
        'name': clean(name).split('\n')[0][:40],
        'due': due,
        'why': why if has_label else 'nolabel',
        'guess': guess,
        'written': '' if cell is None else str(cell[1]) if cell[0] == 'd' else clean(cell[1])[:60],
        'at': at,
    }


def right_of(cells, spot, reach=3):
    """The first filled cell to the right of a label: (address, cell)."""
    y, x = spot
    for xx in range(x + 1, x + 1 + reach):
        if (y, xx) in cells:
            return f'{colname(xx)}{y}', cells[y, xx]
    return f'{colname(x + 1)}{y}', None


def orders_in(cells, file_name, saved):
    """Every order in a sheet. cells comes from read_excel, saved is the day the file was last saved."""
    texts = {spot: label(v[1]) for spot, v in sorted(cells.items()) if v[0] == 's'}
    items = [s for s, t in texts.items() if ITEM.match(t)]
    from_name = date_from_name(file_name)

    # A list: 品番 and 納期 are headings in the same row, and each row below is one order.
    for y, x in items:
        across = {xx: t for (yy, xx), t in texts.items() if yy == y}
        due_x = next((xx for xx, t in across.items() if xx > x and DUE.match(t)), None)
        below = [yy for yy, xx in sorted(cells) if xx == x and yy > y]
        if due_x is None or not below:
            continue
        name_x = next((xx for xx, t in across.items() if NAME.match(t)), None)
        day_x = next((xx for xx, t in across.items() if ORDERED.match(t)), None)
        out = []
        for yy in below:
            if not re.search(r'\d', str(cells[yy, x][1])):
                continue
            ordered = written_day(cells.get((yy, day_x))) or from_name
            name = cells.get((yy, name_x), ('s', ''))[1]
            out.append(order(cells[yy, x][1], name, cells.get((yy, due_x)), f'{colname(due_x)}{yy}', ordered, saved))
        return out

    # A form: each label has its value on the right. The next 品番 starts the next order.
    out = []
    for i, spot in enumerate(items):
        end = items[i + 1][0] if i + 1 < len(items) else 10 ** 9
        part = {s: t for s, t in texts.items() if spot[0] <= s[0] < end}
        find = lambda pattern: next((right_of(cells, s) for s, t in part.items() if pattern.match(t)), None)
        item, name, due, day = right_of(cells, spot)[1], find(NAME), find(DUE), find(ORDERED)
        ordered = written_day(day[1] if day else None) or from_name
        at, cell = due or ('', None)
        out.append(order(item[1] if item else '', name[1][1] if name and name[1] else '', cell, at, ordered, saved, bool(due)))
    return out


def written_day(cell):
    """An order date, only when it is complete."""
    if not cell:
        return None
    if cell[0] == 'd':
        return cell[1]
    found = dates_in(cell[1]) if cell[0] == 's' else []
    return make_date(*found[0]) if len(found) == 1 and found[0][0] else None
