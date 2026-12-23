import sys
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from datetime import date
from decimal import Decimal as D
from io import StringIO
from pathlib import Path

ROOT = Path(__file__).parents[1]
sys.path.insert(0, str(ROOT))
import bankreport as br


class Base(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)

    def file(self, text, name="a.csv", encoding="utf-8"):
        path = self.dir / name
        path.write_bytes(text.encode(encoding))
        return path


class Reading(Base):
    def test_money(self):
        for raw, want in {"1 234,50": "1234.50", "-5 000 ₸": "-5000", "− 12,00": "-12", "1,234.50": "1234.50", "1.234,50": "1234.50", "(700)": "-700", "+10": "10", 5: "5"}.items():
            self.assertEqual(br.money(raw), D(want), raw)
        self.assertIsNone(br.money(" "))
        with self.assertRaises(ValueError):
            br.money("много")

    def test_debit_credit_example(self):
        moves = br.read(ROOT / "example/выписка.csv")
        text = (ROOT / "example/выписка.csv").read_text(encoding="utf-8").splitlines()
        _, debit, credit, *_ = text[-1].split(";")  # итог, посчитанный «банком»
        self.assertEqual(-sum(m.amount for m in moves if m.amount < 0), br.money(debit))
        self.assertEqual(sum(m.amount for m in moves if m.amount > 0), br.money(credit))

    def test_signed_amount(self):
        moves = br.read(self.file("Дата;Сумма, руб.;Описание\n01.12.2026 10:30;-1 500,00;Такси\n02.12.2026;2000;Возврат\n", encoding="cp1251"))
        self.assertEqual([(m.day, m.amount, m.text) for m in moves], [(date(2026, 12, 1), D(-1500), "Такси"), (date(2026, 12, 2), D(2000), "Возврат")])

    def test_1c(self):
        a, b = br.read(ROOT / "example/для-1с.txt")
        self.assertEqual((a.day, a.amount, a.party), (date(2026, 12, 21), D(45000), "ИП Клиент"))
        self.assertEqual((b.amount, b.party), (D("-5000.50"), "ТОО Хостер"))

    def test_1c_dos(self):
        text = (ROOT / "example/для-1с.txt").read_bytes().decode("cp1251").replace("Windows", "DOS")
        self.assertEqual(br.read(self.file(text, "d.txt", "cp866"))[1].party, "ТОО Хостер")

    def test_excel(self):
        from openpyxl import Workbook

        book = Workbook()
        book.active.append(["Счёт такой-то"])
        second = book.create_sheet("Операции")
        second.append(["Дата", "Расход", "Приход", "Детали"])
        second.append([date(2026, 12, 1), 100.5, None, "Кафе"])
        second.append([date(2026, 12, 2), 0, 30, "Возврат"])
        book.save(self.dir / "a.xlsx")
        self.assertEqual([m.amount for m in br.read(self.dir / "a.xlsx")], [D("-100.50"), D(30)])

    def test_bad_files(self):
        for path in (self.file("a;b\n1;2\n"), self.file("Дата;Сумма\n01.12.2026;много\n", "b.csv"), self.file("Дата;Сумма\n32.12.2026;5\n", "c.csv"), self.file("x", "d.pdf"), self.file("x", "e.xlsx"), self.dir / "нет.csv"):
            with self.assertRaises(br.BankError, msg=path):
                br.read(path)


class Sorting(Base):
    def move(self, amount, party="", text="", d=1):
        return br.Move(date(2026, 12, d), D(amount), party, text, "a")

    def test_overlapping_files(self):
        first = [self.move(-5, "Кафе"), self.move(-5, "Кафе"), self.move(-7, "Такси")]
        second = [self.move(-5, "Кафе"), self.move(-5, "Кафе"), self.move(-9, "Азс")]
        moves, repeats = br.combine([first, second])
        self.assertEqual((len(moves), repeats), (4, 2))

    def test_rules(self):
        moves = [self.move(-1, "Такси Город"), self.move(-1, text="Указы"), self.move(9, text="Оплата по счёту 5"), self.move(-9, text="Оплата по счёту 5"), self.move(-1, text="Перевод между своими счетами")]
        br.classify(moves, br.read_rules(ROOT / "rules.toml"))
        self.assertEqual([m.category for m in moves], ["Транспорт", br.OTHER, "Оплата от клиентов", br.OTHER, "Между своими счетами"])
        self.assertTrue(moves[-1].skip)

    def test_empty_month_is_visible(self):
        self.assertEqual(len(br.by_month([br.Move(date(2026, 11, 1), D(1), "", "", ""), br.Move(date(2027, 2, 1), D(1), "", "", "")])), 4)

    def test_grid(self):
        for top in (0.5, 1, 7, 99, 100, 101, 1234567, 9.9e8):
            self.assertLessEqual(top / br.step(top), 5)


class Report(Base):
    def run_cli(self, *args):
        with redirect_stdout(StringIO()) as out, redirect_stderr(StringIO()) as err:
            code = br.main([*map(str, args), "-o", str(self.dir / "r.html")])
        return code, out.getvalue() + err.getvalue()

    def test_command(self):
        code, text = self.run_cli(ROOT / "example/выписка.csv", ROOT / "example/для-1с.txt", "--csv", self.dir / "r.csv", "--from", "01.09.2026")
        self.assertEqual(code, 0, text)
        self.assertIn("По месяцам", (self.dir / "r.html").read_text(encoding="utf-8"))
        self.assertNotIn(";08.2026", (self.dir / "r.csv").read_text(encoding="utf-8-sig"))

    def test_escaping(self):
        self.run_cli(self.file('Дата;Сумма;Описание\n01.12.2026;-5;<script>alert(1)</script>\n02.12.2026;-5;=1+1\n'), "--csv", self.dir / "r.csv")
        self.assertNotIn("<script>alert", (self.dir / "r.html").read_text(encoding="utf-8"))
        self.assertIn(";'=1+1;", (self.dir / "r.csv").read_text(encoding="utf-8-sig"))

    def test_empty(self):
        self.assertEqual(self.run_cli(self.file("Дата;Сумма\n"))[0], 1)


if __name__ == "__main__":
    unittest.main()
