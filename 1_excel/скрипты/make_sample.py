"""Генерирует учебные «грязные» базы клиентов (вымышленные данные) для демо."""
import random, csv
from pathlib import Path
from openpyxl import Workbook
random.seed(7)
OUT = Path(__file__).resolve().parent.parent / "до"
names = ["Иванов Сергей","Петрова Анна","Смирнов Алексей","Кузнецова Ольга","Попов Дмитрий","Васильева Мария",
 "Соколов Игорь","Михайлова Елена","Новиков Павел","Фёдорова Наталья","Морозов Андрей","Волкова Ирина",
 "Алексеев Максим","Лебедева Татьяна","Семёнов Роман","Егорова Светлана","Павлов Виктор","Козлова Юлия",
 "Степанов Олег","Николаева Дарья","Орлов Артём","Андреева Ксения","Макаров Денис","Захарова Полина"]
cities = ["Москва","Санкт-Петербург","Казань","Екатеринбург","Новосибирск","Самара"]
def phone(i):  # один и тот же номер в разных записях пишется по-разному
    d = f"9{(i*7919)%1000:03d}{(i*104729)%10000000:07d}"[:10]
    fm = random.choice(["+7 ({0}{1}{2}) {3}{4}{5}-{6}{7}-{8}{9}","8{0}{1}{2}{3}{4}{5}{6}{7}{8}{9}","7 {0}{1}{2} {3}{4}{5} {6}{7} {8}{9}","+7{0}{1}{2}{3}{4}{5}{6}{7}{8}{9}"])
    return fm.format(*d)
def email(n, i):
    tr = {"Иванов":"ivanov","Петрова":"petrova","Смирнов":"smirnov","Кузнецова":"kuznetsova","Попов":"popov","Васильева":"vasileva",
     "Соколов":"sokolov","Михайлова":"mikhailova","Новиков":"novikov","Фёдорова":"fedorova","Морозов":"morozov","Волкова":"volkova",
     "Алексеев":"alekseev","Лебедева":"lebedeva","Семёнов":"semenov","Егорова":"egorova","Павлов":"pavlov","Козлова":"kozlova",
     "Степанов":"stepanov","Николаева":"nikolaeva","Орлов":"orlov","Андреева":"andreeva","Макаров":"makarov","Захарова":"zakharova"}
    e = f"{tr[n.split()[0]]}{i}@example.ru"
    return random.choice([e, e.upper(), " "+e+" ", e])
people = [(n, i) for i, n in enumerate(names)]
def mess(n):
    return random.choice([n, n.upper(), n.lower(), "  "+n, n.replace(" ", "  ")])
# файл 1: выгрузка CRM, csv ; cp1251
with open(OUT/"crm_vygruzka.csv", "w", newline="", encoding="cp1251") as f:
    w = csv.writer(f, delimiter=";"); w.writerow(["ФИО","Телефон","E-mail","Город"])
    for n, i in people[:14]: w.writerow([mess(n), phone(i), email(n, i), random.choice(cities)])
    w.writerow(["","","",""])
# файл 2: заявки с сайта, другие названия колонок и порядок
wb = Workbook(); ws = wb.active; ws.title = "Лист1"
ws.append(["Телефон клиента","Имя клиента","Почта","Дата заявки"])
for n, i in people[8:20] + people[2:5]:
    ws.append([phone(i), mess(n), email(n, i), f"{random.randint(1,28):02d}.10.2026"])
wb.save(OUT/"zayavki_sait.xlsx")
# файл 3: таблица менеджера, имя и фамилия в разных колонках, есть мусор
wb = Workbook(); ws = wb.active; ws.title = "клиенты"
ws.append(["Клиенты Ольги (не удалять!!)"]); ws.append([])
ws.append(["Фамилия","Имя","тел.","город","коммент"])
for n, i in people[15:24] + people[0:3]:
    f_, i_ = n.split(); ws.append([f_, i_, phone(i), random.choice(cities).lower(), random.choice(["","перезвонить","дорого","ждёт КП"])])
ws.append(["Тест","Тест","123","",""])
wb.save(OUT/"menedzher_olga.xlsx")
print("ok")
