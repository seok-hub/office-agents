"""Writes a few made-up orders into the examples folder.

Every company, item and number here is invented. The dates are counted from today,
so the examples never go stale.
"""
import datetime
import os
import zipfile
from xml.sax.saxutils import escape

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, 'examples')
MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PACK = 'http://schemas.openxmlformats.org/package/2006'


def cell_xml(at, value):
    if isinstance(value, datetime.date):
        return f'<c r="{at}" s="1"><v>{(value - datetime.date(1899, 12, 30)).days}</v></c>'
    if isinstance(value, int):
        return f'<c r="{at}"><v>{value}</v></c>'
    return f'<c r="{at}" t="inlineStr"><is><t>{escape(value)}</t></is></c>'


def write_xlsx(path, rows):
    """One plain sheet. rows is a list of lists, and None is an empty cell."""
    body = ''
    for y, row in enumerate(rows, 1):
        body += f'<row r="{y}">' + ''.join(cell_xml(f'{chr(65 + x)}{y}', v) for x, v in enumerate(row) if v is not None) + '</row>'
    kind = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
    parts = {
        '[Content_Types].xml': f'<Types xmlns="{PACK}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="{kind}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="{kind}.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="{kind}.styles+xml"/></Types>',
        '_rels/.rels': f'<Relationships xmlns="{PACK}/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        'xl/workbook.xml': f'<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
        'xl/_rels/workbook.xml.rels': f'<Relationships xmlns="{PACK}/relationships"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{RELS}/styles" Target="styles.xml"/></Relationships>',
        'xl/styles.xml': f'<styleSheet xmlns="{MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>',
        'xl/worksheets/sheet1.xml': f'<worksheet xmlns="{MAIN}"><sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="6" width="16" customWidth="1"/></cols><sheetData>{body}</sheetData></worksheet>',
    }
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, text in parts.items():
            z.writestr(name, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + text)


def main():
    today = datetime.date.today()
    day = lambda n: today + datetime.timedelta(n)
    short = lambda d: f'{d.month}月{d.day}日'      # a date with the year left out
    os.makedirs(OUT, exist_ok=True)
    save = lambda name, rows: write_xlsx(os.path.join(OUT, name), rows)

    # One order on a form, with a proper date
    save('order-dress.xlsx', [
        ['発注書'], ['発注日', day(-30)], ['品番', 'EX-101'], ['品名', 'ワンピース'], ['数量', 120], ['納期', day(5)]])
    # The same form kept by someone who leaves the year out
    save('order-blouse.xlsx', [
        ['発注日', day(-20)], ['品番', 'EX-102'], ['品名', 'ブラウス'], ['数量', 80], ['納期', short(day(9))]])
    # Another person puts the labels in other places, and last year's number was typed
    wrong = day(40)
    save('order-coat.xlsx', [
        [None, '品番', 'EX-103', None, '発注日', day(-10)], [None, '品名', 'コート'], [], [None, '数量', 60, None, '納期', f'{wrong.year - 1}/{wrong.month}/{min(wrong.day, 28)}']])
    # A list, one order in each row
    save('order-list.xlsx', [
        ['品番', '品名', '数量', '納期'],
        ['EX-201', 'スカート', 200, day(12)],
        ['EX-202', 'パンツ', 150, day(45)],
        ['EX-203', 'シャツ', 90, '至急'],
        ['EX-204', 'ニット', 70, None],
        ['EX-205', 'ベスト', 40, day(-3)]])
    print(f'Wrote 4 made-up files to {OUT}')


if __name__ == '__main__':
    main()
