import unittest
from engine import process
from planner import validate
from conditions import explicit_conditions

class WorkflowTests(unittest.TestCase):
    def setUp(self):
        self.p=dict(scope="new",source=dict(sheet="Данные",row=1,column=1,count=4),headers=["Заказ","Город","Цена","Количество","Скидка"],rows=[[91,"A",13,4,.2],[92,"B",9,2,0],[93,"A",20,3,.1]],request="сгруппируй")
    def test_group_export(self):
        plan=dict(operation="group",field="Город",expression='col["Цена"]*col["Количество"]*(1-col["Скидка"])',where=None)
        t,a=process(self.p,lambda _:validate(plan,self.p["headers"]))
        self.assertIn("A: 95.60",a)
        self.p.update(previous=t,request="оформи отчет на новом листе",mode="edit")
        t,a=process(self.p,lambda _:self.fail())
        self.assertEqual(t,"TABLE")
        self.assertIn("s:Итого\tf:=SUM(B2:B3)\tf:=SUM(C2:C3)",a)
    def test_two_comparisons_in_one_sentence(self):
        c=explicit_conditions("Число записей, у которых количество больше 1 и цена больше 55?",self.p["headers"])
        self.assertEqual(len(c),2)

    def test_pending_question(self):
        t,a=process(self.p,lambda _:dict(operation="clarify",question="Какое поле?"))
        self.p.update(previous=t,request="цену")
        def planner(payload):
            self.assertIn("сгруппируй",payload["request"])
            self.assertIn("цену",payload["request"])
            return dict(operation="count",where=None)
        self.assertIn("Совпадений: 3",process(self.p,planner)[1])
    def test_explicit_bounds(self):
        c=explicit_conditions("город Москва, цена меньше 170, количество от 2 до 7 включительно, скидка не меньше 4 процентов",self.p["headers"])
        self.assertEqual(len(c),5)
        self.assertEqual(c[-1]["value"],.04)
        self.assertEqual(explicit_conditions("город A или город B",self.p["headers"]),[])

if __name__=="__main__":unittest.main()
