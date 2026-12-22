import unittest
from arithmetic import expression,evaluate
from engine import process
from planner import validate

class ArithmeticTests(unittest.TestCase):
    def test_expressions(self):
        h=["Цена","Количество","Себестоимость","Скидка"]
        r=dict(zip(h,[100,3,60,.2]))
        for source,result in [('col["Цена"]*col["Количество"]',300),('(col["Цена"]-col["Себестоимость"])*col["Количество"]',120),('col["Цена"]*col["Количество"]*(1-col["Скидка"])',240)]:
            self.assertEqual(evaluate(expression(source,h),r),result)

    def test_forbidden_syntax(self):
        for source in ['__import__("os")','col["Нет"]','2**9','[1,2]']:
            with self.assertRaises((ValueError,SyntaxError)):
                expression(source,["Цена"])

    def test_zero_division_and_missing(self):
        with self.assertRaises(ZeroDivisionError):
            evaluate(expression('2/0',[]),{})
        with self.assertRaises(ValueError):
            evaluate(expression('col["Цена"]*2',["Цена"]),{"Цена":None})

    def test_dialogue(self):
        p=dict(headers=["Цена","Количество"],rows=[[7,8],[9,0]],scope="new",request="Рассчитай")
        plan=dict(operation="calculate",expression='col["Цена"]*col["Количество"]')
        t,a=process(p,lambda _:validate(plan,p["headers"]))
        self.assertIn("56",a)
        p.update(previous=t,request="для всех строк")
        t,a=process(p,lambda _:self.fail("Уточнение не должно пересчитывать намерение моделью"))
        p.update(previous=t,request="заполни этим столбец F",mode="edit")
        t,a=process(p,lambda _:self.fail("Запись использует сохранённое выражение"))
        self.assertEqual((t,a),("FORMULA","F|(RC[0]*RC[1])"))

if __name__=="__main__":
    unittest.main()
