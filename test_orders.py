import datetime
import unittest

from find_orders import orders_in

D = datetime.date
SAVED = D(2030, 12, 10)


def form(due, ordered=D(2030, 12, 1)):
    cells = {(1, 1): ('s', '品番'), (1, 2): ('s', 'EX-1'), (2, 1): ('s', '発注日'), (2, 2): ('d', ordered), (3, 1): ('s', '納 期：')}
    if due:
        cells[3, 2] = due
    return orders_in(cells, 'order.xlsx', SAVED)[0]


class Deadlines(unittest.TestCase):
    def check(self, cell, due, why, guess):
        o = form(cell)
        self.assertEqual((o['due'], o['why'], o['guess']), (due, why, guess))

    def test_sure(self):
        self.check(('d', D(2031, 1, 20)), D(2031, 1, 20), '', None)
        self.check(('s', '2031年1月20日'), D(2031, 1, 20), '', None)
        self.check(('s', '31/1/20'), D(2031, 1, 20), '', None)

    def test_asks(self):
        self.check(('s', '1/20'), None, 'noyear', D(2031, 1, 20))
        self.check(('d', D(2030, 1, 20)), None, 'early', D(2031, 1, 20))
        self.check(('d', D(2032, 1, 20)), None, 'far', D(2031, 1, 20))
        self.check(('s', '2031/1/20、2031/2/5'), None, 'several', D(2031, 1, 20))
        self.check(('s', '2月末'), None, 'rough', D(2031, 2, 28))
        self.check(('s', '至急'), None, 'words', None)
        self.check(('n', 20310120), None, 'words', None)
        self.check(None, None, 'blank', None)

    def test_two_orders_on_one_sheet(self):
        cells = {(1, 1): ('s', '品番'), (1, 2): ('s', 'EX-1'), (2, 1): ('s', '納期'), (2, 2): ('d', D(2031, 1, 5)),
                 (4, 1): ('s', '品番'), (4, 2): ('s', 'EX-2')}
        got = orders_in(cells, 'a.xlsx', SAVED)
        self.assertEqual([(o['item'], o['due'], o['why']) for o in got], [('EX-1', D(2031, 1, 5), ''), ('EX-2', None, 'nolabel')])


if __name__ == '__main__':
    unittest.main()
