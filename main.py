import argparse
import csv
from datetime import datetime, timedelta
from pathlib import Path
from typing import List, Dict

import win32com.client as win32


def make_data_list(data: Path) -> List[Dict]:
    data_list = []
    with open(data, "r", newline="") as file:
        csv_file = csv.reader(file, delimiter=";")
        csv_file.__next__()

        for name, email, birthday, mailing in csv_file:
            data_list.append({"ФИО": name,
                              "Почта": email,
                              "ДР": datetime.strptime(birthday, '%d.%m.%Y'),
                              "Последняя_рассылка": datetime.strptime(mailing, '%d.%m.%Y')})
    return data_list


def make_mailing_and_birthday_list(data_list: List[Dict], days_spread: int) -> tuple:
    mailing_list, birthday_list = [], []
    for person in data_list:
        if 0 < number_of_days_until_date(person['ДР']) <= days_spread:
            birthday_list.append(person)
        else:
            mailing_list.append(person)
    return mailing_list, birthday_list


def number_of_days_until_date(date: datetime) -> int:
    if not isinstance(date, datetime):
        raise TypeError("Дата должна быть в формате datetime")

    # Если ДР 29 февраля, то предупреждение считаем от 28 февраля
    if all((date.month == 2, date.day == 29)):
        date = date.replace(day=28)

    # Приводим дату к текущему году
    date = date.replace(year=datetime.now().year)

    return (date - datetime.now()).days


def write_file():
    pass


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Описание программы.")
    parser.add_argument("data_file", type=str, help="Путь к файлу с данными")
    parser.add_argument("-d", "--days", type=int, default=5, help="Количество дней до ДР (по умолчанию: 5)")

    args = parser.parse_args()

    data_file_path = Path(args.data_file)

    # ------------------------------------------------------------------------------
    print("Содержание файла:")
    data_list = make_data_list(data_file_path)
    print(data_list)

    print("Аргументы командной строки:")
    print(args.data_file)
    print(args.days)


    dd = datetime.strptime('28.02.2024', '%d.%m.%Y') + timedelta(1)
    print(dd)
    print("Разница дат:", number_of_days_until_date(dd))

    mlist, blist = make_mailing_and_birthday_list(data_list, args.days)

    print("mailing list:", mlist)
    print("birthday list:", blist)

# # Создаем объект Outlook
# outlook = win32.Dispatch('Outlook.Application')
#
# # Создаем новое письмо
# mail = outlook.CreateItem(0)
#
# # Добавляем адресатов
# mail.To = 'test.ing@52cpi.ru'
# ##mail.CC = 'copy@example.com'
# ##mail.Bcc = 'hidden@example.com'
#
# # Тема и тело письма
# mail.Subject = 'Тестовое письмо из Python'
# mail.HTMLBody = '''<H3>Привет!</H3>
# <p>Это письмо создано с помощью <code>Python</code> для тестирования автоматической отправки.</p>
# <font color='blue'>А также для тестирования оформления текста с помощью <u>HTML</u></font>
#
# Вот картинка:<img src="Снимок.jpg">.
# '''
#
# # Добавление вложений (опционально)
# ##mail.Attachments.Add(r'Cпутькфайлу.pdf')
#
# # Отображение окна письма (или отправка напрямую)
# mail.Display(True)  # Для отправки используйте mail.Send()
# ##mail.Send()
