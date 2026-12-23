"""Регрессии сопоставления, выбора периода и сохранности рассылки."""

import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from unittest.mock import patch

import openpyxl
import pandas as pd

import demo_assembly as da


def ответ(имя, логин, статус="В СОСТАВЕ"):
    return {"Клуб": "Клуб", "ФИО Тренера": имя, "Логин расписания": логин,
            "Категория участия": статус}


def нормы(строки):
    return da.колонки_нормализации(pd.DataFrame(строки), "Клуб", "ФИО Тренера",
                                   "Логин расписания")


class Проверки(unittest.TestCase):
    def setUp(self):
        self.тренеры = pd.DataFrame([
            dict.fromkeys(da.КОЛОНКИ_ИТОГА, None) | {
                "ФИО": "Тренер", "LOGIN": логин, "club_report": "Клуб", "EMP_ID": i,
            } for i, логин in enumerate(["first", "second"])
        ])

    def test_тёзки(self):
        один = нормы([ответ("Тренер", "FIRST ")])
        итог = da.собрать_итоговый(self.тренеры, один)
        self.assertEqual(итог["EMP_ID"].tolist(), [0])
        for логин in (None, "other"):
            self.assertTrue(da.собрать_итоговый(self.тренеры, нормы([ответ("Тренер", логин)])).empty)

    def test_нет_повторного_использования_ответа(self):
        self.тренеры.loc[1, ["ФИО", "LOGIN"]] = ["Опечатка", pd.NA]
        ответы = нормы([ответ("Опечатка", "first")])
        итог, связи = da.собрать_итоговый(self.тренеры, ответы, со_связями=True)
        self.assertEqual(итог["EMP_ID"].tolist(), [0])
        self.assertTrue(da.отчёт_почему_потерялись(ответы, итог, None, None, связи).empty)
        self.assertTrue(da.отчёт_почему_потерялись(ответы, итог, None, None).empty)

    def test_неизвестные_клубы(self):
        данные = da.читать_реестр().iloc[[0, 1]].copy()
        данные["ОРГАНИЗАЦИЯ(НАИМЕНОВАНИЕ)"] = ["А", "Б"]
        данные["LOGIN"] = ["first", "second"]
        данные["TAB_NUM"] = 42
        данные["ПОДРАЗДЕЛЕНИЕ"] = "Зал"
        данные["ДОЛЖНОСТЬ"] = next(iter(da.ДОЛЖНОСТИ_В_ПРОЕКТЕ))
        данные["ВИД_ЗАНЯТОСТИ"] = "Основное место"
        словарь = da.читать_справочник()

        def логины(df):
            до = da.тренеры_до_подразделений(df, словарь)
            return sorted(da.тренеры_промежуточный(до)["LOGIN"])

        self.assertEqual(логины(данные), ["first", "second"])
        рук = данные.iloc[[0]].assign(ДОЛЖНОСТЬ=next(iter(da.СЛОВА_РУКОВОДИТЕЛЕЙ)))
        self.assertEqual(логины(pd.concat([данные, рук])), ["second"])

    def test_история_без_логинов(self):
        а, б = ответ("А", None, "НЕТ"), ответ("Б", None)
        for порядок in ([а, б], [б, а]):
            with patch.object(da, "читать_ответ_клубов", return_value=pd.DataFrame(порядок)):
                итог = da.отчёт_сравнение_ответов(pd.DataFrame([б, ответ(" А ", None)]))
                self.assertEqual(итог["ФИО Тренера"].str.strip().tolist(), ["А"])

    def test_нельзя_сдвинуть_ключи(self):
        данные = нормы([ответ(None, None), ответ("А", None) | {"Клуб": None}])
        self.assertFalse(da.сопоставить(нормы([ответ("А", None)]), данные, [])["_найдено"].any())
        self.assertTrue(pd.isna(da.норм_логин(pd.NA)))

    def test_предыдущий_месяц(self):
        with patch.object(da, "FILE_SURVEY_CUR", "02.12.26-31.12.26.xlsx"):
            with self.assertRaisesRegex(ValueError, "предыдущий месяц"):
                da.main("всё")

    def test_сбой_второй_книги(self):
        таблица = pd.DataFrame([ответ("А", "a"), ответ("Б", "b") | {"Клуб": "Б"}])
        for поле in ("Сеть", "Host ПК", "Модель ПК\n(Acer, Dell, Lenovo, МосТех)"):
            таблица[поле] = None

        def собрать(df):
            return da.нарезать_по_организациям(df, datetime(2026, 11, 1), datetime(2026, 11, 30))

        with tempfile.TemporaryDirectory() as корень, patch.object(da, "DIR_OUTPUT", корень):
            папка = Path(собрать(таблица)[0])
            (папка / "notes.txt").write_bytes(b"keep")
            старые = {п.name: п.read_bytes() for п in папка.iterdir()}
            сохранить = openpyxl.Workbook.save

            def сбой(книга, путь):
                if Path(путь).name.startswith("Клуб "):
                    raise OSError("сбой")
                сохранить(книга, путь)

            with patch.object(openpyxl.Workbook, "save", сбой), self.assertRaises(OSError):
                собрать(таблица)
            self.assertEqual(старые, {п.name: п.read_bytes() for п in папка.iterdir()})
            собрать(таблица.head(1))
            self.assertEqual((папка / "notes.txt").read_bytes(), b"keep")
            self.assertEqual(len(list(папка.glob("*.xlsx"))), 1)
            книга = next(папка.glob("*.xlsx"))
            книга.write_bytes(b"manual")
            with self.assertRaises(FileExistsError):
                собрать(таблица)
            self.assertEqual(книга.read_bytes(), b"manual")
