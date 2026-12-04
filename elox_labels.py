# -*- coding: utf-8 -*-
"""
Генератор этикеток (Data Sheet) и протоколов ПСИ систем соединительных АО "ЭЛОКС-ПРОМ".
Справочник типов и кодов — из файла 4.pdf. Макеты: этикетка (альбомный, 2 колонки),
ПСИ (портретный, таблица испытаний, шрифт Times как в образцах P1ru/P1en).
Логотип вшивается в exe через --add-data "logo.png;.".
Переименование отсканированных этикеток + сверка без OCR и без файлов на диске:
грубое позиционирование зон, целостная корреляция (~171 dpi) как гейт, посимвольный
контроль по размытым изображениям символов с доводкой масштаба/перекоса (V_REFINE).
Скан = этикетка, повёрнутая на 90° против часовой: восстановление k=3 первым.
Сборка: pyinstaller --onefile --noconsole --add-data "logo.png;." --name EloxLabels elox_labels.py
"""

import os
import re
import sys
import io
import json
import threading
import traceback
import datetime
import subprocess

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.units import mm
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_JUSTIFY
from reportlab.platypus import Paragraph, Table, TableStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib import colors
from reportlab.lib.utils import ImageReader

APP_TITLE = "ЭЛОКС-ПРОМ — генератор этикеток / Data Sheets / ПСИ"
START_ROW_DEFAULT = 3
COL_NAME, COL_QTY, COL_KKS, COL_UNIT, COL_POS = 4, 6, 7, 9, 2
NB = "\u00a0"
DASH = "\u2013"
SCAN_SKIP = {"desktop.ini", "thumbs.db", ".ds_store"}
FLAG = "_ПРОВЕРИТЬ"

# --- параметры сверки сканов (без OCR, без файлов на диске) ---
V_SCAN_W_COARSE = 1000                         # ширина грубого этапа, px
V_SCAN_W_FINE = 2000                           # ширина точного этапа, px (~171 dpi)
V_DPI_FINE = V_SCAN_W_FINE / (297.0 / 25.4)
V_BAND1 = (0.03, 0.51, 0.24, 0.32)             # только строка "Код KKS: ..."
V_BAND2 = (0.03, 0.51, 0.72, 0.88)             # таблица 1: шапка + первая строка данных
V_T_HOL = 0.45                                 # гейт: строка найдена (целостная корреляция)
V_CHAR_T = 0.55                                # порог "символ совпал" (NCC по размытым)
V_CHAR_MARGIN = 5                              # локальный допоиск символа, px
V_CHAR_MISS = 0                                # допустимое число несовпавших символов в зоне
V_WIN = 14                                     # окно точного поиска вокруг пика, px
V_PEAKS = 6                                    # кандидатов-пиков на грубом этапе
V_NMS = 20                                     # мин. расстояние между пиками, px (грубый масштаб)
# доводка трансформации на символьном этапе: (добавка масштаба, добавка перекоса)
V_REFINE = [(0.0, 0.0), (-0.01, 0.0), (0.01, 0.0), (0.0, -0.5), (0.0, 0.5),
            (-0.01, -0.5), (0.01, 0.5)]
# кандидаты трансформации эталона: (масштаб, перекос в градусах); обычный случай первый
V_PARAMS = [(1.0, 0.0), (1.0, 1.0), (1.0, -1.0), (0.98, 0.0), (1.02, 0.0),
            (1.0, 2.0), (1.0, -2.0), (0.96, 0.0), (1.04, 0.0)]
# скан = этикетка, повёрнутая на 90° ПРОТИВ часовой; восстановление — k=3 (по часовой) первым
V_ROT_PORT = (3, 1)
V_ROT_LAND = (0, 2)

# =============================================================================
#  СПРАВОЧНИК ИЗ 4.pdf
# =============================================================================
TYPES_TABLE = [
    ("ЕА-М1250",     "ЕР.1.001.00-00 ЭТ", "ЕР.1.001.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0001.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0001.E"),
    ("ЕА-М500",      "ЕР.1.002.00-00 ЭТ", "ЕР.1.002.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0002.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0002.E"),
    ("ЕА-М350",      "ЕР.1.003.00-00 ЭТ", "ЕР.1.003.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0003.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0003.E"),
    ("ЕА-М250",      "ЕР.1.004.00-00 ЭТ", "ЕР.1.004.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0004.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0004.E"),
    ("ЕА-А02",       "ЕР.1.005.00-00 ЭТ", "ЕР.1.005.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0005.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0005.E"),
    ("ЕА-А01",       "ЕР.1.006.00-00 ЭТ", "ЕР.1.006.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0006.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0006.E"),
    ("ЕА-А1",        "ЕР.1.007.00-00 ЭТ", "ЕР.1.007.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0007.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0007.E"),
    ("ЕА-А2",        "ЕР.1.008.00-00 ЭТ", "ЕР.1.008.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0008.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0008.E"),
    ("ЕА-А4",        "ЕР.1.009.00-00 ЭТ", "ЕР.1.009.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0009.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0009.E"),
    ("ЕА-А6",        "ЕР.1.010.00-00 ЭТ", "ЕР.1.010.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0010.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0010.E"),
    ("ЕА-А8",        "ЕР.1.011.00-00 ЭТ", "ЕР.1.011.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0011.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0011.E"),
    ("ЕА-А10",       "ЕР.1.012.00-00 ЭТ", "ЕР.1.012.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0012.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0012.E"),
    ("ЕА-А12",       "ЕР.1.013.00-00 ЭТ", "ЕР.1.013.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0013.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0013.E"),
    ("ЕА-А14",       "ЕР.1.014.00-00 ЭТ", "ЕР.1.014.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0014.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0014.E"),
    ("ЕА-А16",       "ЕР.1.015.00-00 ЭТ", "ЕР.1.015.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0015.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0015.E"),
    ("ЕА-А16хк",     "ЕР.1.015.01-00 ЭТ", "ЕР.1.015.01-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0016.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0016.E"),
    ("ЕА-А16ха",     "ЕР.1.015.02-00 ЭТ", "ЕР.1.015.02-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0017.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0017.E"),
    ("ЕА-А18",       "ЕР.1.016.00-00 ЭТ", "ЕР.1.016.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0018.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0018.E"),
    ("ЕА-А18хк",     "ЕР.1.016.01-00 ЭТ", "ЕР.1.016.01-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0019.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0019.E"),
    ("ЕА-А18ха",     "ЕР.1.016.02-00 ЭТ", "ЕР.1.016.02-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0020.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0020.E"),
    ("ЕА-А18ТК-13",  "ЕР.1.016.03-00 ЭТ", "ЕР.1.016.03-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0021.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0021.E"),
    ("ЕА-А18ТК",     "ЕР.1.016.04-00 ЭТ", "ЕР.1.016.04-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0022.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0022.E"),
    ("ЕА-А18хкТК",   "ЕР.1.016.05-00 ЭТ", "ЕР.1.016.05-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0023.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0023.E"),
    ("ЕА-А18хаТК",   "ЕР.1.016.06-00 ЭТ", "ЕР.1.016.06-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0024.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0024.E"),
    ("ЕА-COAX50",    "ЕР.1.017.00-00 ЭТ", "ЕР.1.017.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0025.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0025.E"),
    ("ЕА-COAX75",    "ЕР.1.018.01-00 ЭТ", "ЕР.1.018.01-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0026.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0026.E"),
    ("ЕА-COAX3x50",  "ЕР.1.018.00-00 ЭТ", "ЕР.1.018.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0027.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0027.E"),
    ("ЕА-COAX3x75",  "ЕР.1.018.01-00 ЭТ", "ЕР.1.018.01-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0028.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0028.E"),
    ("ЕА-TRIAX",     "ЕР.1.019.00-00 ЭТ", "ЕР.1.019.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0029.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0029.E"),
    ("ЕА-OPTIC",     "ЕР.1.020.00-00 ЭТ", "ЕР.1.020.00-00 DS", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0030.R", "ED.S.A940.1.0UJA&&.JML&&&.092.ZB.0030.E"),
]

_CYR2LAT = str.maketrans("ЕАМСОРТХКВНУІЅЈЁ", "EAMCOPTXKBHUISJE")


def norm_type(s: str) -> str:
    s = (s or "").strip().upper().translate(_CYR2LAT)
    s = s.replace("–", "-").replace("—", "-").replace("‑", "-")
    s = re.sub(r"\s+", "", s)
    return s


TYPES = {norm_type(t): (t, ru, en, dr, de) for t, ru, en, dr, de in TYPES_TABLE}

# =============================================================================
#  ТЕКСТЫ ЭТИКЕТОК
# =============================================================================
TEXTS = {
    "ru": {
        "head_left": "Атомное производство",
        "head_right": 'АО "ЭЛОКС-ПРОМ"',
        "title": "СИСТЕМА СОЕДИНИТЕЛЬНАЯ ТИПА {type}",
        "sub1": "ЭТИКЕТКА",
        "sub2": "{label}",
        "kks_label": "Код KKS:",
        "s1": "1  Основные технические данные",
        "p11": "1.1 Основные параметры системы соединительной приведены в ТУ 6981-002-33680530-02.",
        "s12_pre": "1.2 Класс безопасности",
        "s12_post": "по НП-001-97 (ПНАЭ Г-01-011-97)",
        "s13_pre": "1.3 Категория сейсмостойкости",
        "s13_post": "по НП-031-01",
        "p14": "1.4 Драгоценные металлы отсутствуют. Цветные металлы содержатся в незначительном количестве, учету и дальнейшей переработке не подлежат.",
        "s2": "2  Данные об изготовлении",
        "p21": "2.1 Дата изготовления:",
        "p22": "2.2 Изготовитель: АО «ЭЛОКС-ПРОМ».",
        "p23": "2.3 Адрес изготовителя: 307220, Российская Федерация, Курская обл., Курчатовский район, п. Иванино, ул. Ленина, 1В.",
        "p24": "2.4 Лицензия регистрационный номер ЦО-12-101-13757 от 15.02.2024 на изготовление оборудования для ядерных установок. Срок действия до 15.02.2029.",
        "s3": "3  Состав партии приведен в таблице 1",
        "tab_caption": "Таблица 1",
        "tab_head1": "Обозначение системы соединительной типа {type}, ТУ 6981-002-33680530-02",
        "tab_head2": "Количество",
        "s4": "4  Гарантии изготовителя (Поставщика)",
        "p41": "4.1 Срок службы системы соединительной типа {type} – {life}. Режим работы – непрерывный.",
        "p42": "4.2 Средний срок сохраняемости системы соединительной типа {type} до ввода в эксплуатацию – {shelf}.",
        "p43": "4.3 Гарантийный срок эксплуатации – {warranty} со дня ввода в эксплуатацию.",
        "s5": "5  Свидетельство о приемке",
        "p51": "5.1 Партия систем соединительных типа {type} изготовлена в соответствии с требованиями действующей технической документацией и отвечает требованиям ТУ 6981-002-33680530-02.",
        "p52": "5.2 План качества № <u>{plan}</u>.",
        "p53": "5.3 Системы соединительные признаны годными для эксплуатации.",
        "p54": "5.4 Обозначение документа, по которому производится поставка: <u>Договор № {contract}</u>",
        "sign_head": "Руководитель СОК",
        "cap_pos": "должность",
        "cap_sign": "подпись",
        "cap_name": "расшифровка подписи",
        "seal": "МП",
        "cap_date": "год, месяц, число",
        "s6": "6  Свидетельство об упаковывании",
        "p61": '6.1 Партия систем соединительных типа {type} упакована в АО "ЭЛОКС-ПРОМ" согласно требованиям действующей технической документации.',
        "years": ("год", "года", "лет"),
        "months": ("месяц", "месяца", "месяцев"),
    },
    "en": {
        "head_left": "Atomic Industry",
        "head_right": "ELOX-PROM JSC",
        "title": "CONNECTING SYSTEM TYPE {type}",
        "sub1": "DATA SHEET",
        "sub2": "{label}",
        "kks_label": "KKS Code:",
        "s1": "1  Main Technical Data",
        "p11": "1.1 Main parameters of the connecting system are given in Specifications TU 6981-002-33680530-02.",
        "s12_pre": "1.2 Safety class",
        "s12_post": "as per NP-001-97 (PNAE G-01-011-97)",
        "s13_pre": "1.3 Seismic category",
        "s13_post": "as per NP-031-01",
        "p14": "1.4 Contain no precious metals. Insignificant amount of non-ferrous metals; no subject to registration or further processing.",
        "s2": "2.  Manufacturing Data",
        "p21": "2.1. Date of manufacture:",
        "p22": "2.2. Manufacturer: ELOX-PROM JSC.",
        "p23": "2.3. Address: 1V, Lenina street, Ivanino village, Kurchatov district, Kursk Oblast, the Russian Federation, 307220.",
        "p24": "2.4. License for the manufacture of the equipment for nuclear power facilities № ЦО-12-101-13757 of 15.02.2024. Valid through 15.02.2029.",
        "s3": "3.  Composition of the batch is given in Table 1",
        "tab_caption": "Table 1",
        "tab_head1": "Designation of connecting system type {type}, Specifications TU 6981-002-33680530-02",
        "tab_head2": "Q-TY",
        "s4": "4.  Manufacturer’s (Supplier’s) Warranty",
        "p41": "4.1. Operational lifetime of connecting system type {type} – {life}. Operation mode – continuous.",
        "p42": "4.2. Average shelf life of connecting system type {type} before putting into operation – {shelf}.",
        "p43": "4.3. Warranty service life – {warranty} from the date of putting into operation.",
        "s5": "5.  Certificate of Acceptance",
        "p51": "5.1. The batch of connecting systems type {type} is manufactured in accordance with the effective technical documentation and meet the requirements of Specifications TU 6981-002-33680530-02.",
        "p52": "5.2. Quality Plan № <u>{plan}</u>.",
        "p53": "5.3. Connecting systems are classified as fit for operation and maintenance.",
        "p54": "5.4. Index of the document referenced to when supplying: <u>Contract № {contract}</u>.",
        "sign_head": "Head of QAS",
        "cap_pos": "position",
        "cap_sign": "signature",
        "cap_name": "full name",
        "seal": "SEAL HERE",
        "cap_date": "year, month, date",
        "s6": "6.  Packing Certificate",
        "p61": "6.1. The batch of connecting systems type {type} is packed at ELOX-PROM JSC according to the requirements set forth in the effective technical documentation.",
        "years": ("year", "years", "years"),
        "months": ("month", "months", "months"),
    },
}

# =============================================================================
#  ТЕКСТЫ ПРОТОКОЛОВ ПСИ
# =============================================================================
PSI_TEXTS = {
    "ru": {
        "report_pre": "ПРОТОКОЛ №: ",
        "report_num_pre": "ПСИ-1483/26-",
        "subtitle": "приемо-сдаточных испытаний соединительных систем типа ЕА",
        "info": [
            ("ИЗГОТОВИТЕЛЬ:", 'АО "ЭЛОКС-ПРОМ"'),
            ("ЗАКАЗ:", "ЭП-1483/24"),
            ("НАИМЕНОВАНИЕ:", "Соединительные системы типа ЕА"),
            ("НАЗНАЧЕНИЕ:", 'АЭС "Эль-Дабаа"'),
            ("НОРМАТИВНЫЕ ДОКУМЕНТЫ:", "ТУ 6981-002-33680530-02<br/>ЕР.1.001.000.00 ПМ3"),
        ],
        "h_des": "Обозначение по договору",
        "h_batch": "№ партии",
        "h_qty": "Кол-во",
        "h_unit": "Единицы измерения (шт.; компл.)",
        "results": "РЕЗУЛЬТАТЫ ИСПЫТАНИЙ",
        "h_test": "Вид испытаний в соответствии с ТУ 6981-002-33680530-02",
        "h_val": "Значение или пункт требований по документации",
        "h_eq": "Оборудование",
        "h_con": "Заключение",
        "h_date": "Дата, подпись",
        "tests": [
            (["Проверка конструкции", "(п. 1.1, 1.2.1, 2.1", "ТУ 6981-002-33680530-02)"], ["Монтажные листы", "Листы комплектации"]),
            (["Проверка материалов", "(п. 1.2.4 ТУ 6981-002-33680530-02)"], ["Инструкция на входной контроль", "ЕР.5.007.00 ИОК"]),
            (["Проверка комплектности", "(п. 1.3 ТУ 6981-002-33680530-02)"], ["Монтажные листы", "Листы комплектации"]),
            (["Проверка маркировки", "(п. 1.4 ТУ 6981-002-33680530-02)"], ["Монтажные листы", "Листы комплектации"]),
            (["Проверка упаковки", "(п. 1.5 ТУ 6981-002-33680530-02)"], ["Инструкция на упаковку", "ЕР.3.0000.000.00 И1", "ЕР.3.0000.000.01 И1"]),
        ],
        "eq": "Визуально",
        "concl": "С",
        "signs": "<b>Условные обозначения:</b> <b>С</b> – соответствует, <b>NC</b> – не соответствует, <b>CR</b> – соответствует после ремонта",
        "ultimate": "ОКОНЧАТЕЛЬНОЕ СООТВЕТСТВИЕ",
        "ultimate_txt": "Соединительные системы соответствуют требованиям ТУ 6981-002-33680530-02",
        "sig1": "ИНЖЕНЕР ОТК",
        "sig2": "РУКОВОДИТЕЛЬ СОК",
        "f_name": "ФАМИЛИЯ",
        "f_sign": "ПОДПИСЬ:",
        "f_date": "ДАТА",
        "mp": "м. п.",
        "code": "ED.S.A940.1.0UJA&&.JML&&&.092.ZH.0001.R",
    },
    "en": {
        "report_pre": "REPORT №: ",
        "report_num_pre": "PSI-1483/26-",
        "subtitle": "Acceptance Tests of Connecting Systems, Type EA",
        "info": [
            ("MANUFACTURER:", "ELOX-PROM, JSC"),
            ("ORDER:", "ЕР-1483/24"),
            ("ITEM NAME :", "Connecting systems, type EA"),
            ("SITE :", "El-Dabaa NPP"),
            ("REGULATORY: DOCUMENTS", "TU 6981-002-33680530-02<br/>EP.1.001.000.00 PM3"),
        ],
        "h_des": "Designation as per the contract",
        "h_batch": "№ of batch",
        "h_qty": "QTY",
        "h_unit": "Measuring units (pc; set)",
        "results": "TEST RESULTS",
        "h_test": "Type of test in accordance with Specifications TU 6981-002-33680530-02",
        "h_val": "Value or item of the requirements as per documentation",
        "h_eq": "Test equipment",
        "h_con": "Conclusion",
        "h_date": "Date, signature",
        "tests": [
            (["Check of design", "(it. 1.1, 1.2.1, 2.1", "TU 6981-002-33680530-02)"], ["Installation Sheets", "Component Parts Lists"]),
            (["Check of materials", "(it.1.2.4 TU 6981-002-33680530-02)"], ["Incoming Inspection Instructions", "EP.5.007.00 QAI"]),
            (["Check of completeness", "(it.1.3 TU 6981-002-33680530-02)"], ["Installation Sheets", "Component Parts Lists"]),
            (["Marking Check", "(it.1.4 TU 6981-002-33680530-02)"], ["Installation Sheets", "Component Parts Lists"]),
            (["Check of packaging", "(it.1.5 TU 6981-002-33680530-02)"], ["Packing Instructions", "EP.3.0000.000.00 I1", "EP.3.0000.000.01 I1"]),
        ],
        "eq": "Visual inspection",
        "concl": "C",
        "signs": "<b>Conventional signs:</b> <b>C</b> – conformance, <b>NC</b> – non-conformance, <b>CR</b> – conformance after repair",
        "ultimate": "ULTIMATE CONFORMANCE",
        "ultimate_txt": "Connecting systems comply with the requirements of Specifications TU 6981-002-33680530-02",
        "sig1": "ENGINEER OF QCD",
        "sig2": "HEAD OF QAS",
        "f_name": "NAME",
        "f_sign": "SIGNATURE:",
        "f_date": "DATE",
        "mp": "stamp here",
        "code": "ED.S.A940.1.0UJA&&.JML&&&.092.ZH.0001.E",
    },
}

# =============================================================================
#  ЧТЕНИЕ ТАБЛИЦЫ
# =============================================================================
def _cell_to_str(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _read_xls(path):
    import xlrd
    wb = xlrd.open_workbook(path, on_demand=True)
    sh = None
    for n in wb.sheet_names():
        if n.strip().lower() == "rptsheet":
            sh = wb.sheet_by_name(n)
            break
    if sh is None:
        sh = wb.sheet_by_index(0)
    rows = []
    for r in range(sh.nrows):
        row = []
        for c in range(sh.ncols):
            cell = sh.cell(r, c)
            v = cell.value
            if cell.ctype == xlrd.XL_CELL_NUMBER and float(v).is_integer():
                v = int(v)
            row.append(_cell_to_str(v))
        rows.append(row)
    return rows


def _read_xlsx(path):
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = None
    for n in wb.sheetnames:
        if n.strip().lower() == "rptsheet":
            ws = wb[n]
            break
    if ws is None:
        ws = wb[wb.sheetnames[0]]
    return [[_cell_to_str(v) for v in row] for row in ws.iter_rows(values_only=True)]


def _read_html_xls(path):
    from html.parser import HTMLParser

    class P(HTMLParser):
        def __init__(self):
            super().__init__()
            self.rows, self.row, self.cell, self.inside = [], None, None, False

        def handle_starttag(self, tag, attrs):
            if tag == "tr":
                self.row = []
            elif tag in ("td", "th"):
                self.cell, self.inside = [], True

        def handle_endtag(self, tag):
            if tag in ("td", "th") and self.inside:
                self.row.append("".join(self.cell).strip())
                self.inside = False
            elif tag == "tr" and self.row is not None:
                self.rows.append(self.row)
                self.row = None

        def handle_data(self, data):
            if self.inside:
                self.cell.append(data)

    raw = open(path, "rb").read()
    text = None
    for enc in ("utf-8", "cp1251", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    p = P()
    p.feed(text)
    return p.rows


def _read_xml_xls(path):
    import xml.etree.ElementTree as ET
    ns = {"ss": "urn:schemas-microsoft-com:office:spreadsheet"}
    root = ET.parse(path).getroot()
    sheets = root.findall("ss:Worksheet", ns)
    chosen = None
    for w in sheets:
        name = w.get("{urn:schemas-microsoft-com:office:spreadsheet}Name", "")
        if name.strip().lower() == "rptsheet":
            chosen = w
            break
    if chosen is None:
        chosen = sheets[0]
    rows = []
    for r in chosen.findall("ss:Table/ss:Row", ns):
        row, idx = [], 0
        for c in r.findall("ss:Cell", ns):
            i = c.get("{urn:schemas-microsoft-com:office:spreadsheet}Index")
            if i:
                i = int(i) - 1
                while idx < i:
                    row.append("")
                    idx += 1
            d = c.find("ss:Data", ns)
            row.append("".join(d.itertext()).strip() if d is not None else "")
            idx += 1
        rows.append(row)
    return rows


def load_table(path):
    with open(path, "rb") as f:
        head = f.read(4096)
    low = head.lower()
    errors = []
    if head[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        order = [_read_xls]
    elif head[:2] == b"PK":
        order = [_read_xlsx]
    else:
        head_txt = low.decode("latin-1", "ignore")
        if "<table" in head_txt or "<html" in head_txt:
            order = [_read_html_xls, _read_xml_xls, _read_xls]
        elif "spreadsheet" in head_txt and "<?xml" in head_txt:
            order = [_read_xml_xls, _read_html_xls, _read_xls]
        else:
            order = [_read_xls, _read_xlsx, _read_html_xls, _read_xml_xls]
    for fn in order:
        try:
            rows = fn(path)
            if rows:
                return rows
        except Exception as e:
            errors.append(f"{fn.__name__}: {e}")
    raise RuntimeError("Не удалось прочитать файл.\n" + "\n".join(errors))


NAME_RE = re.compile(
    r"^\s*(Комплект\s+систем\s+соединительных|Система\s+соединительная)\s+(.+?)\s*$",
    re.IGNORECASE | re.DOTALL,
)


def parse_qty(s):
    s = (s or "").strip().replace(",", ".")
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if not m:
        return None
    try:
        return float(m.group(0))
    except ValueError:
        return None


def fmt_qty(q):
    return str(int(q)) if float(q).is_integer() else str(q).replace(".", ",")


def unit_ru(u):
    u = (u or "").strip().lower().rstrip(".")
    return {"компл": "компл.", "шт": "шт."}.get(u, (u + ".") if u else "")


def unit_en(u, q):
    u = (u or "").strip().lower().rstrip(".")
    if u == "компл":
        return "set" if q == 1 else "sets"
    if u == "шт":
        return "pc" if q == 1 else "pcs"
    return u


def parse_rows(rows, start_row):
    records, warnings, skipped = [], [], 0
    for i in range(start_row - 1, len(rows)):
        row = rows[i]

        def get(idx):
            return row[idx].strip() if idx < len(row) and row[idx] is not None else ""

        name = get(COL_NAME)
        if not name:
            skipped += 1
            continue
        m = NAME_RE.match(name)
        if not m:
            skipped += 1
            continue
        tail = re.sub(r"\s+", " ", m.group(2)).strip()
        typ = tail.split(" ")[0]
        qty = parse_qty(get(COL_QTY))
        if qty is None or qty <= 0:
            warnings.append(f"Строка {i+1}: некорректное количество «{get(COL_QTY)}» — пропущена.")
            skipped += 1
            continue
        kks = re.split(r"[/\s]", get(COL_KKS))[0].strip()
        if not kks:
            warnings.append(f"Строка {i+1}: пустой KKS (столбец H).")
        ref = TYPES.get(norm_type(typ))
        if ref is None:
            warnings.append(f"Строка {i+1}: тип «{typ}» не найден в справочнике (4.pdf).")
            ref = (typ, "", "", "", "")
        u = get(COL_UNIT)
        pos_raw = get(COL_POS)
        try:
            pos = float(pos_raw.replace(",", "."))
        except ValueError:
            pos = float("inf")
        records.append({
            "row": i + 1, "type": ref[0], "label_ru": ref[1], "label_en": ref[2],
            "doc_ru": ref[3], "doc_en": ref[4],
            "tail": tail, "kks": kks, "qty": qty,
            "qty_str": fmt_qty(qty), "unit_ru": unit_ru(u), "unit_en": unit_en(u, qty),
            "unit_raw": u.strip().lower().rstrip("."), "pos": pos,
        })
    return records, warnings, skipped


def order_records(records, sort_by_code):
    if not sort_by_code:
        return list(records)
    return sorted(records, key=lambda r: (r["doc_ru"] or "ZZZ", r["pos"], r["row"]))


def label_numbers(records, sort_by_code):
    nums, counter = [], {}
    for i, rec in enumerate(records, 1):
        if sort_by_code:
            counter[rec["doc_ru"]] = counter.get(rec["doc_ru"], 0) + 1
            nums.append(counter[rec["doc_ru"]])
        else:
            nums.append(i)
    return nums


def paginate_psi(records):
    return [records[i:i + 10] for i in range(0, len(records), 10)]


def psi_unit(lang, rec):
    u = rec["unit_raw"]
    if lang == "ru":
        return "компл" if u == "компл" else "шт"
    if u == "компл":
        return "set." if rec["qty"] == 1 else "sets."
    return "pc." if rec["qty"] == 1 else "pcs."


def safe_fname(s):
    return re.sub(r'[\\/:*?"<>|]', "_", s).strip()


def scan_files(folder):
    out = []
    for nm in os.listdir(folder):
        p = os.path.join(folder, nm)
        if not os.path.isfile(p):
            continue
        if nm.lower() in SCAN_SKIP:
            continue
        try:
            st = os.stat(p)
            attrs = getattr(st, "st_file_attributes", 0)
            if attrs & 0x2 or attrs & 0x4:
                continue
        except Exception:
            pass
        out.append(p)
    return out


def scan_order(files):
    return sorted(files, key=lambda p: (os.path.getctime(p), os.path.basename(p).lower()))


# =============================================================================
#  ШРИФТЫ
# =============================================================================
FONT, FONT_B, FONT_I, FONT_BI = "Helvetica", "Helvetica-Bold", "Helvetica", "Helvetica-Bold"
PF, PF_B, PF_I, PF_BI = "Times-Roman", "Times-Bold", "Times-Italic", "Times-BoldItalic"


def app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def resource(name):
    base = getattr(sys, "_MEIPASS", app_dir())
    return os.path.join(base, name)


def register_fonts():
    global FONT, FONT_B, FONT_I, FONT_BI, PF, PF_B, PF_I, PF_BI
    win = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    regular = [resource("fonts/DejaVuSans.ttf"), os.path.join(app_dir(), "DejaVuSans.ttf"),
               os.path.join(win, "arial.ttf"), os.path.join(win, "calibri.ttf"),
               os.path.join(win, "segoeui.ttf"), os.path.join(win, "times.ttf")]
    bold = [resource("fonts/DejaVuSans-Bold.ttf"), os.path.join(app_dir(), "DejaVuSans-Bold.ttf"),
            os.path.join(win, "arialbd.ttf"), os.path.join(win, "calibrib.ttf"),
            os.path.join(win, "segoeuib.ttf"), os.path.join(win, "timesbd.ttf")]
    ital = [resource("fonts/DejaVuSans-Oblique.ttf"), os.path.join(app_dir(), "DejaVuSans-Oblique.ttf"),
            os.path.join(win, "ariali.ttf"), os.path.join(win, "calibrii.ttf"),
            os.path.join(win, "segoeuii.ttf"), os.path.join(win, "timesi.ttf")]
    bital = [resource("fonts/DejaVuSans-BoldOblique.ttf"), os.path.join(app_dir(), "DejaVuSans-BoldOblique.ttf"),
             os.path.join(win, "arialbi.ttf"), os.path.join(win, "calibrib.ttf"),
             os.path.join(win, "segoeuiz.ttf"), os.path.join(win, "timesbi.ttf")]
    ok = False
    for p in regular:
        if os.path.isfile(p):
            try:
                pdfmetrics.registerFont(TTFont("LBL", p))
                FONT = "LBL"
                ok = True
                break
            except Exception:
                pass
    for p in bold:
        if os.path.isfile(p):
            try:
                pdfmetrics.registerFont(TTFont("LBL-B", p))
                FONT_B = "LBL-B"
                break
            except Exception:
                pass
    for p in ital:
        if os.path.isfile(p):
            try:
                pdfmetrics.registerFont(TTFont("LBL-I", p))
                FONT_I = "LBL-I"
                break
            except Exception:
                pass
    for p in bital:
        if os.path.isfile(p):
            try:
                pdfmetrics.registerFont(TTFont("LBL-BI", p))
                FONT_BI = "LBL-BI"
                break
            except Exception:
                pass
    if ok:
        if FONT_B == "Helvetica-Bold":
            FONT_B = FONT
        if FONT_I == "Helvetica":
            FONT_I = FONT
        if FONT_BI == "Helvetica-Bold":
            FONT_BI = FONT_B
        pdfmetrics.registerFontFamily("LBL", normal=FONT, bold=FONT_B, italic=FONT_I, boldItalic=FONT_BI)
    treg = os.path.join(win, "times.ttf")
    if os.path.isfile(treg):
        try:
            pdfmetrics.registerFont(TTFont("PSI", treg))
            for nm, fn in (("PSI-B", "timesbd.ttf"), ("PSI-I", "timesi.ttf"), ("PSI-BI", "timesbi.ttf")):
                fp = os.path.join(win, fn)
                if os.path.isfile(fp):
                    pdfmetrics.registerFont(TTFont(nm, fp))
            PF, PF_B, PF_I, PF_BI = "PSI", "PSI-B", "PSI-I", "PSI-BI"
            pdfmetrics.registerFontFamily("PSI", normal=PF, bold=PF_B, italic=PF_I, boldItalic=PF_BI)
        except Exception:
            PF, PF_B, PF_I, PF_BI = FONT, FONT_B, FONT_I, FONT_BI
    else:
        PF, PF_B, PF_I, PF_BI = FONT, FONT_B, FONT_I, FONT_BI
    if not ok:
        raise RuntimeError("Не найден шрифт с кириллицей (arial.ttf / DejaVuSans.ttf).")


LOGO_PATH = None


def find_logo():
    global LOGO_PATH
    for p in (resource("logo.png"), os.path.join(app_dir(), "logo.png")):
        if os.path.isfile(p):
            LOGO_PATH = p
            return


def draw_logo(c, cx, cy, h):
    if LOGO_PATH:
        try:
            ir = ImageReader(LOGO_PATH)
            iw, ih = ir.getSize()
            w = h * iw / float(ih)
            c.drawImage(ir, cx - w / 2.0, cy - h / 2.0, w, h, mask="auto")
            return
        except Exception:
            pass
    w = h * 1.55
    beige = colors.Color(0.72, 0.70, 0.66)
    gray = colors.Color(0.62, 0.60, 0.57)
    red = colors.Color(0.72, 0.02, 0.10)
    c.setFillColor(beige)
    c.circle(cx - w * 0.16, cy, h * 0.52, stroke=0, fill=1)
    c.setStrokeColor(gray)
    c.setLineWidth(0.7)
    c.line(cx - w * 0.55, cy + h * 0.42, cx + w * 0.55, cy + h * 0.02)
    c.line(cx - w * 0.45, cy + h * 0.10, cx + w * 0.55, cy - h * 0.28)

    def box(x0, x1, y0, y1):
        p = c.beginPath()
        p.moveTo(x0 + h * 0.10, y1)
        p.lineTo(x1 + h * 0.10, y1)
        p.lineTo(x1, y0)
        p.lineTo(x0, y0)
        p.close()
        c.setFillColor(red)
        c.drawPath(p, fill=1, stroke=0)

    b1y0, b1y1 = cy + h * 0.06, cy + h * 0.40
    b2y0, b2y1 = cy - h * 0.40, cy - h * 0.06
    box(cx - w * 0.18, cx + w * 0.30, b1y0, b1y1)
    box(cx - w * 0.50, cx + w * 0.02, b2y0, b2y1)
    c.setFillColor(colors.white)
    c.setFont(FONT_B, h * 0.24)
    c.drawCentredString(cx + w * 0.06 + h * 0.05, (b1y0 + b1y1) / 2 - h * 0.08, "ELOX")
    c.drawCentredString(cx - w * 0.24 + h * 0.05, (b2y0 + b2y1) / 2 - h * 0.08, "ЭЛОКС")
    c.setFillColor(gray)
    c.setFont(FONT_B, h * 0.15)
    c.drawString(cx + w * 0.30 + h * 0.16, (b1y0 + b1y1) / 2 - h * 0.05, "PROM")
    c.drawString(cx + w * 0.02 + h * 0.16, (b2y0 + b2y1) / 2 - h * 0.05, "ПРОМ")


# =============================================================================
#  ГЕОМЕТРИЯ
# =============================================================================
PAGE_W, PAGE_H = landscape(A4)
LPAGE_W, LPAGE_H = A4
LEFT_M, RIGHT_M, TOP_M = 14 * mm, 12 * mm, 12 * mm
GUTTER = 10 * mm
COL_W = (PAGE_W - LEFT_M - RIGHT_M - GUTTER) / 2.0
BOX_H, BOX_Y = 7 * mm, 7 * mm
AVAIL_TOP = PAGE_H - TOP_M
AVAIL_BOT = BOX_Y + BOX_H + 4 * mm
AVAIL = AVAIL_TOP - AVAIL_BOT
CODE_WIN_W = 80 * mm
NUM_WIN_W = 14 * mm


def draw_code_frame(c, code, num, page_w):
    bx = (page_w - (CODE_WIN_W + NUM_WIN_W)) / 2.0
    c.setStrokeColor(colors.black)
    c.setLineWidth(0.8)
    c.rect(bx, BOX_Y, CODE_WIN_W, BOX_H)
    c.rect(bx + CODE_WIN_W, BOX_Y, NUM_WIN_W, BOX_H)
    c.setFont("Times-Roman", 9.5)
    c.drawCentredString(bx + CODE_WIN_W / 2.0, BOX_Y + (BOX_H - 9.5) / 2.0 + 1, code)
    c.drawCentredString(bx + CODE_WIN_W + NUM_WIN_W / 2.0, BOX_Y + (BOX_H - 9.5) / 2.0 + 1, str(num))


def plural_ru(n, forms):
    try:
        n = int(float(str(n).replace(",", ".")))
    except ValueError:
        return forms[2]
    n = abs(n) % 100
    n1 = n % 10
    if 10 < n < 20:
        return forms[2]
    if n1 == 1:
        return forms[0]
    if 2 <= n1 <= 4:
        return forms[1]
    return forms[2]


def plural_en(n, forms):
    try:
        v = float(str(n).replace(",", "."))
    except ValueError:
        return forms[1]
    return forms[0] if v == 1 else forms[1]


def esc(s):
    return str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


class Flow:
    def __init__(self, c, x, w, y, fs, dry):
        self.c, self.x, self.w, self.y, self.fs, self.dry = c, x, w, y, fs, dry

    def gap(self, d):
        self.y -= d

    def para(self, text, size=None, bold=False, align=TA_JUSTIFY, before=0, after=2, lead=None):
        size = size or self.fs
        st = ParagraphStyle("x", fontName=FONT_B if bold else FONT, fontSize=size,
                            leading=lead or size * 1.25, alignment=align, textColor=colors.black)
        p = Paragraph(text, st)
        _, h = p.wrap(self.w, 10000)
        self.y -= before
        if not self.dry:
            p.drawOn(self.c, self.x, self.y - h)
        self.y -= h + after

    def heading(self, text):
        self.para(text, size=self.fs + 1, bold=True, align=TA_LEFT, before=5, after=4)

    def uline(self, x, w, caption=None):
        if not self.dry:
            c = self.c
            c.setLineWidth(0.5)
            c.line(x, self.y, x + w, self.y)
            if caption:
                c.setFont(FONT, 6.5)
                c.drawCentredString(x + w / 2.0, self.y - 7, caption)


# =============================================================================
#  ЭТИКЕТКА
# =============================================================================
def render_label(c, rec, man, lang, page_no, fs=10.0, dry=False):
    T = TEXTS[lang]
    typ = rec["type"]
    label = rec["label_ru"] if lang == "ru" else rec["label_en"]
    if lang == "ru":
        life = f"{man['life']} {plural_ru(man['life'], T['years'])}"
        shelf = f"{man['shelf']} {plural_ru(man['shelf'], T['months'])}"
        warr = f"{man['warranty']} {plural_ru(man['warranty'], T['months'])}"
        contract = man["contract"]
    else:
        life = f"{man['life']} {plural_en(man['life'], T['years'])}"
        shelf = f"{man['shelf']} {plural_en(man['shelf'], T['months'])}"
        warr = f"{man['warranty']} {plural_en(man['warranty'], T['months'])}"
        contract = re.sub(r"\bот\b", "of", man["contract"], flags=re.IGNORECASE)
    contract = re.sub(r"^\s*№\s*", "", contract)
    ctx = dict(type=esc(typ), label=esc(label), plan=esc(man["plan"]), contract=esc(contract),
               life=esc(life), shelf=esc(shelf), warranty=esc(warr))
    date_ul = f"<u>{NB*3}{esc(man['date'])}{NB*3}</u>" if man["date"] else f"<u>{NB*24}</u>"

    xL, xR = LEFT_M, LEFT_M + COL_W + GUTTER
    y0 = AVAIL_TOP
    L = Flow(c, xL, COL_W, y0, fs, dry)
    R = Flow(c, xR, COL_W, y0, fs, dry)

    logo_h = 15 * mm
    logo_cy = y0 - logo_h / 2.0 - 1 * mm
    if not dry:
        c.setFont(FONT, fs)
        c.drawString(xL, logo_cy - fs * 0.35, T["head_left"])
        c.drawRightString(xL + COL_W, logo_cy - fs * 0.35, T["head_right"])
        draw_logo(c, xL + COL_W / 2.0, logo_cy, logo_h)
    L.y = logo_cy - logo_h / 2.0 - 4 * mm

    L.para(T["title"].format(**ctx), size=fs + 3, bold=True, align=TA_CENTER, before=2, after=6)
    L.para(T["sub1"], size=fs + 2, bold=True, align=TA_CENTER, after=1)
    L.para(T["sub2"].format(**ctx), size=fs + 2, bold=True, align=TA_CENTER, after=6)
    L.para(f'{T["kks_label"]} <u>{NB*4}{esc(rec["kks"])}{NB*4}</u>', size=fs, align=TA_CENTER, after=6)

    L.heading(T["s1"])
    L.para(T["p11"])
    L.para(f'{T["s12_pre"]} <u>{NB*5}{esc(man["safety"])}{NB*5}</u> {T["s12_post"]}', align=TA_LEFT)
    L.para(f'{T["s13_pre"]} <u>{NB*4}{esc(man["seismic"])}{NB*4}</u> {T["s13_post"]}', align=TA_LEFT)
    L.para(T["p14"])

    L.heading(T["s2"])
    L.para(f'{T["p21"]} {date_ul}', align=TA_LEFT)
    L.para(T["p22"], align=TA_LEFT)
    L.para(T["p23"])
    L.para(T["p24"])

    L.heading(T["s3"])
    L.para(T["tab_caption"], align=TA_LEFT, after=3)
    hst = ParagraphStyle("h", fontName=FONT_B, fontSize=fs - 0.5, leading=fs * 1.2, alignment=TA_CENTER)
    lft = ParagraphStyle("l", fontName=FONT, fontSize=fs, leading=fs * 1.2, alignment=TA_LEFT)
    ctr = ParagraphStyle("c", fontName=FONT, fontSize=fs, leading=fs * 1.2, alignment=TA_CENTER)
    qty_text = f"{rec['qty_str']} {rec['unit_ru'] if lang == 'ru' else rec['unit_en']}".strip()
    data = [
        [Paragraph(T["tab_head1"].format(**ctx), hst), Paragraph(T["tab_head2"], hst)],
        [Paragraph(esc(rec["tail"]), lft), Paragraph(esc(qty_text), ctr)],
        ["", ""], ["", ""],
    ]
    tb = Table(data, colWidths=[COL_W * 0.72, COL_W * 0.28], rowHeights=[None, None, 6 * mm, 6 * mm])
    tb.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.6, colors.black),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 4), ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]))
    _, th = tb.wrap(COL_W, 10000)
    if not dry:
        tb.drawOn(c, xL, L.y - th)
    L.y -= th + 2

    R.heading(T["s4"])
    R.para(T["p41"].format(**ctx))
    R.para(T["p42"].format(**ctx))
    R.para(T["p43"].format(**ctx))

    R.heading(T["s5"])
    R.para(T["p51"].format(**ctx))
    R.para(T["p52"].format(**ctx))
    R.para(T["p53"])
    R.para(T["p54"].format(**ctx))
    R.gap(4 * mm)
    R.para(T["sign_head"], align=TA_LEFT, after=0)
    R.gap(12 * mm)
    R.uline(xR + 2 * mm, 40 * mm, T["cap_sign"])
    R.uline(xR + 48 * mm, 62 * mm, T["cap_name"])
    R.gap(12 * mm)
    if not dry:
        c.setFont(FONT, fs)
        c.drawString(xR + 2 * mm, R.y, T["seal"])
    R.uline(xR + 25 * mm, 45 * mm, T["cap_date"])
    R.gap(11 * mm)

    R.heading(T["s6"])
    R.para(T["p61"].format(**ctx))
    R.gap(14 * mm)
    R.uline(xR + 2 * mm, 35 * mm, T["cap_pos"])
    R.uline(xR + 43 * mm, 32 * mm, T["cap_sign"])
    R.uline(xR + 81 * mm, 45 * mm, T["cap_name"])
    R.gap(12 * mm)
    R.uline(xR + 81 * mm, 45 * mm, T["cap_date"])
    R.gap(8 * mm)

    code = ""
    if man.get("show_doc", True):
        code = rec["doc_ru"] if lang == "ru" else rec["doc_en"]
    if code and not dry:
        draw_code_frame(c, code, page_no, PAGE_W)
    return y0 - min(L.y, R.y)


def choose_label_fs(rec, man, lang, num=1):
    for fs in (10.0, 9.5, 9.0, 8.5, 8.0, 7.5, 7.0):
        if render_label(None, rec, man, lang, num, fs=fs, dry=True) <= AVAIL:
            return fs
    return 7.0


def make_labels_pdf(path, records, man, lang, numbers, progress=None):
    c = canvas.Canvas(path, pagesize=landscape(A4))
    c.setTitle("Этикетки / Data Sheets " + ("RU" if lang == "ru" else "EN"))
    c.setAuthor("ELOX-PROM JSC")
    for i, rec in enumerate(records):
        num = numbers[i]
        fs = choose_label_fs(rec, man, lang, num)
        render_label(c, rec, man, lang, num, fs=fs, dry=False)
        c.showPage()
        if progress:
            progress(i + 1)
    c.save()


# =============================================================================
#  ПРОТОКОЛ ПСИ
# =============================================================================
def _pstyle(size, bold=False, ital=False, align=TA_LEFT, lead=None):
    fn = PF_BI if (bold and ital) else PF_B if bold else PF_I if ital else PF
    return ParagraphStyle("p", fontName=fn, fontSize=size, leading=lead or size * 1.18,
                          alignment=align, textColor=colors.black)


def _wrap_h(text, w, size, bold=False, ital=False, align=TA_LEFT):
    p = Paragraph(text, _pstyle(size, bold, ital, align))
    _, h = p.wrap(w, 10000)
    return h


def _ps(c, text, x, y_top, w, size=9.0, bold=False, ital=False, align=TA_LEFT):
    p = Paragraph(text, _pstyle(size, bold, ital, align))
    _, h = p.wrap(w, 10000)
    p.drawOn(c, x, y_top - h)
    return h


def _psc(c, text, x, y_top, row_h, w, size=9.0, bold=False, ital=False, align=TA_LEFT):
    h = _wrap_h(text, w, size, bold, ital, align)
    top = y_top - (row_h - h) / 2.0
    _ps(c, text, x, top, w, size, bold, ital, align)
    return h


def render_psi(c, recs, page_no, report_no, lang):
    T = PSI_TEXTS[lang]
    X0, X1 = 15 * mm, LPAGE_W - 15 * mm
    W = X1 - X0
    y = LPAGE_H - 12 * mm
    top = y

    h = _ps(c, f'<b>{esc(T["report_pre"])}<i>{esc(T["report_num_pre"])}{report_no:03d}</i></b>',
            X0, y - 5 * mm, W, size=10.5, align=TA_CENTER)
    y -= 5 * mm + h + 1.5 * mm
    h = _ps(c, f'<b>{esc(T["subtitle"])}</b>', X0, y, W, size=9.5, align=TA_CENTER)
    y -= h + 2.5 * mm

    cols = [34 * mm, 40 * mm, 35 * mm, 35 * mm, 12 * mm, 24 * mm]
    heads = [T["h_des"], T["h_batch"], T["h_qty"], T["h_unit"]]
    head_h = max(_wrap_h(f'<b>{esc(t)}</b>', cols[j + 2] - 3 * mm, 8.5, align=TA_CENTER)
                 for j, t in enumerate(heads)) + 3 * mm
    row_h = 5.4 * mm
    tbl_h = head_h + 10 * row_h
    y0t = y
    c.setLineWidth(0.8)
    lx0, lx1 = X0, X0 + cols[0] + cols[1]
    c.rect(lx0, y0t - tbl_h, lx1 - lx0, tbl_h)
    step = tbl_h / 5.0
    for i, (lab, val) in enumerate(T["info"]):
        yy = y0t - i * step - 3.5 * mm
        _ps(c, f'<b>{esc(lab)}</b>', lx0 + 1.5 * mm, yy, cols[0] - 3 * mm, size=9)
        _ps(c, f'<i>{val}</i>', lx0 + cols[0] + 1 * mm, yy, cols[1] - 3 * mm, size=8.5)
    rx = lx1
    xs = [rx]
    for wdt in cols[2:]:
        xs.append(xs[-1] + wdt)
    c.rect(rx, y0t - tbl_h, xs[-1] - rx, tbl_h)
    c.line(rx, y0t - head_h, xs[-1], y0t - head_h)
    for r in range(1, 10):
        c.line(rx, y0t - head_h - r * row_h, xs[-1], y0t - head_h - r * row_h)
    for xx in xs[1:-1]:
        c.line(xx, y0t, xx, y0t - tbl_h)
    for j, htxt in enumerate(heads):
        _psc(c, f'<b>{esc(htxt)}</b>', xs[j] + 1 * mm, y0t, head_h, xs[j + 1] - xs[j] - 2 * mm,
             size=8.5, align=TA_CENTER)
    for r in range(10):
        ry = y0t - head_h - r * row_h
        rec = recs[r] if r < len(recs) else None
        vals = [DASH, DASH, DASH, DASH] if rec is None else \
               [esc(rec["tail"]), esc(rec["kks"]), esc(rec["qty_str"]), esc(psi_unit(lang, rec))]
        for j, v in enumerate(vals):
            _psc(c, v, xs[j] + 1 * mm, ry, row_h, xs[j + 1] - xs[j] - 2 * mm,
                 size=8.5, align=TA_CENTER)
    y = y0t - tbl_h

    c.rect(X0, y - 6 * mm, W, 6 * mm)
    _psc(c, f'<b>{esc(T["results"])}</b>', X0, y, 6 * mm, W, size=9.5, align=TA_CENTER)
    y -= 6 * mm

    rcols = [52 * mm, 45 * mm, 30 * mm, 18 * mm, 35 * mm]
    rxs = [X0]
    for wdt in rcols:
        rxs.append(rxs[-1] + wdt)
    hheads = [T["h_test"], T["h_val"], T["h_eq"], T["h_con"], T["h_date"]]
    rh_h = max(_wrap_h(f'<b>{esc(t)}</b>', rcols[j] - 3 * mm, 8.5, align=TA_CENTER)
               for j, t in enumerate(hheads)) + 3 * mm
    c.rect(X0, y - rh_h, W, rh_h)
    for xx in rxs[1:-1]:
        c.line(xx, y, xx, y - rh_h)
    for j, htxt in enumerate(hheads):
        _psc(c, f'<b>{esc(htxt)}</b>', rxs[j] + 1.5 * mm, y, rh_h, rcols[j] - 3 * mm,
             size=8.5, align=TA_CENTER)
    y -= rh_h

    def col1_text(lines):
        return f'<b>{esc(lines[0])}</b><br/>' + '<br/>'.join(esc(t) for t in lines[1:])

    def col2_text(lines):
        return '<br/>'.join(f'<b>{esc(t)}</b>' for t in lines)

    trow_h = 12 * mm
    for t_lines, v_lines in T["tests"]:
        hh = max(_wrap_h(col1_text(t_lines), rcols[0] - 4 * mm, 8.5),
                 _wrap_h(col2_text(v_lines), rcols[1] - 3 * mm, 8.5, align=TA_CENTER))
        trow_h = max(trow_h, hh + 4 * mm)
    for t_lines, v_lines in T["tests"]:
        c.rect(X0, y - trow_h, W, trow_h)
        for xx in rxs[1:-1]:
            c.line(xx, y, xx, y - trow_h)
        _psc(c, col1_text(t_lines), rxs[0] + 2 * mm, y, trow_h, rcols[0] - 4 * mm, size=8.5)
        _psc(c, col2_text(v_lines), rxs[1] + 1.5 * mm, y, trow_h, rcols[1] - 3 * mm,
             size=8.5, align=TA_CENTER)
        _psc(c, f'<b>{esc(T["eq"])}</b>', rxs[2] + 1.5 * mm, y, trow_h, rcols[2] - 3 * mm,
             size=8.5, align=TA_CENTER)
        _psc(c, f'<i>{esc(T["concl"])}</i>', rxs[3] + 1.5 * mm, y, trow_h, rcols[3] - 3 * mm,
             size=8.5, align=TA_CENTER)
        y -= trow_h

    c.rect(X0, y - 7 * mm, W, 7 * mm)
    _psc(c, T["signs"], X0 + 2 * mm, y, 7 * mm, W - 4 * mm, size=8.5)
    y -= 7 * mm

    ult_h = 38 * mm
    c.rect(X0, y - ult_h, W, ult_h)
    _ps(c, f'<b>{esc(T["ultimate"])}</b>', X0, y - 7 * mm, W, size=10, align=TA_CENTER)
    sw, sh_ = 62 * mm, 11 * mm
    sx = (LPAGE_W - sw) / 2.0
    sy = y - ult_h / 2.0 - sh_ / 2.0 + 1 * mm
    c.setFillColor(colors.Color(0.75, 0.75, 0.75))
    c.rect(sx + sw, sy, 2 * mm, sh_, stroke=0, fill=1)
    c.setFillColor(colors.white)
    c.rect(sx, sy, sw, sh_, stroke=1, fill=1)
    c.setFillColor(colors.black)
    _ps(c, esc(T["ultimate_txt"]), X0, y - ult_h + 9 * mm, W, size=10.5, align=TA_CENTER)
    y -= ult_h

    sig_h = 30 * mm
    c.rect(X0, y - sig_h, W, sig_h)
    mid = X0 + W / 2.0
    c.line(mid, y, mid, y - sig_h)
    for half, title in ((X0, T["sig1"]), (mid, T["sig2"])):
        hw = W / 2.0
        _ps(c, f'<b>{esc(title)}</b>', half, y - 6 * mm, hw, size=9.5, align=TA_CENTER)
        col_x = half + 30 * mm
        _ps(c, f'<b>{esc(T["f_name"])}</b>', half + 6 * mm, y - 12 * mm, 26 * mm, size=9)
        c.setFont(PF, 9)
        c.drawString(col_x, y - 12 * mm - 9 * 0.35, ":")
        _ps(c, f'<b>{esc(T["f_sign"])}</b>', half + 6 * mm, y - 17.5 * mm, 26 * mm, size=9)
        c.setFont(PF_I, 8.5)
        c.drawString(half + hw - 24 * mm, y - 17.5 * mm - 8.5 * 0.35, T["mp"])
        _ps(c, f'<b>{esc(T["f_date"])}</b>', half + 6 * mm, y - 23 * mm, 26 * mm, size=9)
        c.setFont(PF, 9)
        c.drawString(col_x, y - 23 * mm - 9 * 0.35, ":")
    y -= sig_h

    c.setLineWidth(1.2)
    c.rect(X0, y, W, top - y)
    c.setLineWidth(0.8)

    draw_code_frame(c, T["code"], page_no, LPAGE_W)


def make_psi_pdf(path, pages, man, lang, progress=None):
    c = canvas.Canvas(path, pagesize=A4)
    c.setTitle("ПСИ / PSI " + ("RU" if lang == "ru" else "EN"))
    c.setAuthor("ELOX-PROM JSC")
    start = man["psi_start"]
    for i, page_recs in enumerate(pages, 1):
        render_psi(c, page_recs, i, start + i - 1, lang)
        c.showPage()
        if progress:
            progress(i)
    c.save()
# =============================================================================
#  СВЕРКА СКАНОВ: без OCR, без файлов на диске.
#  1) Грубо (1000 px): топ-V_PEAKS пиков корреляции с NMS — положение зон.
#  2) Точно (2000 px, ~171 dpi): окно ±V_WIN px, трансформации V_PARAMS;
#     целостная NCC — гейт V_T_HOL и выбор кандидатов.
#  3) Посимвольный контроль по РАЗМЫТЫМ изображениям (Гаусс σ=1.2): устойчив к
#     толщине штриха и шуму скана; порог V_CHAR_T=0.55.
#  4) Доводка трансформации V_REFINE (масштаб ±0.01, перекос ±0.5°) и перебор топ-3
#     кандидатов целостного этапа: принимается комбинация с минимальным числом
#     несовпавших символов; зачёт только при 0 несовпадений в обеих зонах.
#  В журнал пишутся индексы несовпавших символов — диагностика без гаданий.
# =============================================================================
def _imread_gray(path):
    import cv2
    import numpy as np
    data = np.fromfile(path, dtype=np.uint8)
    img = cv2.imdecode(data, cv2.IMREAD_GRAYSCALE)
    if img is None:
        raise ValueError(f"Не читается изображение: {path}")
    return img


def _load_gray_native(path, width):
    """Серый массив скана в исходной ориентации, приведённый к ширине width px."""
    import cv2
    import numpy as np
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        import fitz
        doc = fitz.open(path)
        page = doc[0]
        w_pt = page.rect.width or 1.0
        z = width / w_pt                       # дробный зум: только через matrix
        pix = page.get_pixmap(matrix=fitz.Matrix(z, z), colorspace=fitz.csGRAY)
        arr = np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.width).copy()
        doc.close()
    else:
        img = _imread_gray(path)
        h, w = img.shape
        arr = cv2.resize(img, (width, max(1, int(h * width / w))), interpolation=cv2.INTER_AREA)
    return arr


def _crop_content(arr, pad=2):
    import numpy as np
    mask = arr < 240
    if not mask.any():
        return arr
    ys, xs = np.where(mask)
    y0, y1 = max(int(ys.min()) - pad, 0), min(int(ys.max()) + pad + 1, arr.shape[0])
    x0, x1 = max(int(xs.min()) - pad, 0), min(int(xs.max()) + pad + 1, arr.shape[1])
    return arr[y0:y1, x0:x1]


def _render_tight(text, fs, align):
    """Плотный эталон строки на точном разрешении, обрезанный по контенту."""
    import fitz
    import numpy as np
    st = ParagraphStyle("t", fontName=FONT, fontSize=fs, leading=fs * 1.25, alignment=align)
    p = Paragraph(text, st)
    w, h = p.wrap(10000, 10000)
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(w + 6, h + 6))
    p.drawOn(c, 3, 3)
    c.save()
    doc = fitz.open("pdf", buf.getvalue())
    z = V_DPI_FINE / 72.0
    pix = doc[0].get_pixmap(matrix=fitz.Matrix(z, z), colorspace=fitz.csGRAY)
    arr = np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.width).copy()
    doc.close()
    return _crop_content(arr)


def build_templates(rec, man):
    """Для кеглей RU/EN: (t1_fine, t1_coarse, t2_fine, t2_coarse)."""
    import cv2
    temps, seen = [], set()
    k = V_SCAN_W_COARSE / float(V_SCAN_W_FINE)
    for lang in ("ru", "en"):
        fs = choose_label_fs(rec, man, lang, 1)
        if fs in seen:
            continue
        seen.add(fs)
        t1 = _render_tight(f'<u>{NB*4}{esc(rec["kks"])}{NB*4}</u>', fs, TA_CENTER)
        t2 = _render_tight(esc(rec["tail"]), fs, TA_LEFT)
        temps.append((
            t1, cv2.resize(t1, None, fx=k, fy=k, interpolation=cv2.INTER_AREA),
            t2, cv2.resize(t2, None, fx=k, fy=k, interpolation=cv2.INTER_AREA),
        ))
    return temps


def _tpl_transform(t, s, a):
    import cv2
    if s != 1.0:
        t = cv2.resize(t, None, fx=s, fy=s,
                       interpolation=cv2.INTER_AREA if s < 1.0 else cv2.INTER_LINEAR)
    if a:
        h, w = t.shape
        m = cv2.getRotationMatrix2D((w / 2.0, h / 2.0), a, 1.0)
        cos, sin = abs(m[0, 0]), abs(m[0, 1])
        nw, nh = int(h * sin + w * cos) + 2, int(h * cos + w * sin) + 2
        m[0, 2] += nw / 2.0 - w / 2.0
        m[1, 2] += nh / 2.0 - h / 2.0
        t = cv2.warpAffine(t, m, (nw, nh), borderValue=255)
        t = _crop_content(t, pad=1)
    return t


def _band(arr, pad):
    h, w = arr.shape
    return arr[int(h * pad[2]):int(h * pad[3]), int(w * pad[0]):int(w * pad[1])]


def _match(band, tpl):
    import cv2
    if tpl.shape[0] >= band.shape[0] or tpl.shape[1] >= band.shape[1]:
        return 0.0, None
    r = cv2.matchTemplate(band, tpl, cv2.TM_CCOEFF_NORMED)
    _, mx, _, loc = cv2.minMaxLoc(r)
    return float(mx), loc


def _peaks(resp, n, nms):
    import numpy as np
    if resp is None or resp.size == 0:
        return []
    flat = resp.reshape(-1)
    cols = resp.shape[1]
    order = np.argsort(flat)[::-1][: n * 10]
    picked = []
    nms2 = nms * nms
    for idx in order:
        i = int(idx)
        y, x = divmod(i, cols)
        good = True
        for px, py in picked:
            if (x - px) ** 2 + (y - py) ** 2 <= nms2:
                good = False
                break
        if good:
            picked.append((x, y))
            if len(picked) >= n:
                break
    return picked


def _bin_otsu(arr):
    import cv2
    _, b = cv2.threshold(arr, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
    return b                                   # чернила = 255


def _blur(img):
    import cv2
    return cv2.GaussianBlur(img, (0, 0), 1.2)


def _kill_masks(bin_img):
    """Строки/столбцы со сплошными чернилами: подчёркивание, линии таблиц."""
    rowf = (bin_img > 0).mean(axis=1)
    colf = (bin_img > 0).mean(axis=0)
    return rowf > 0.7, colf > 0.8


def _char_boxes(bin_img, min_w=2):
    """Боксы символов по столбцовому профилю чернил (линии уже удалены)."""
    import numpy as np
    prof = (bin_img > 0).sum(axis=0)
    boxes, x, w = [], 0, len(prof)
    while x < w:
        if prof[x] > 0:
            x0 = x
            while x < w and prof[x] > 0:
                x += 1
            if x - x0 >= min_w:
                cols = bin_img[:, x0:x]
                ys = np.where((cols > 0).any(axis=1))[0]
                if len(ys):
                    boxes.append((x0, x, int(ys.min()), int(ys.max()) + 1))
        else:
            x += 1
    return boxes


def _char_mismatch_gray(band_gray, tpl_gray, loc):
    """Посимвольное сравнение по размытым изображениям.
    Возврат (несовпало, проверено, [индексы несовпавших])."""
    import cv2
    import numpy as np
    tpl_bin = ((tpl_gray < 128).astype(np.uint8)) * 255
    rk, ck = _kill_masks(tpl_bin)
    tpl_k = tpl_gray.copy()
    tpl_k[rk, :] = 255
    tpl_k[:, ck] = 255
    tpl_bin_k = ((tpl_k < 128).astype(np.uint8)) * 255
    band_bin = _bin_otsu(band_gray)
    rk2, ck2 = _kill_masks(band_bin)
    band_k = band_gray.copy()
    band_k[rk2, :] = 255
    band_k[:, ck2] = 255
    mism, tested, idxs = 0, 0, []
    for bi, (bx0, bx1, by0, by1) in enumerate(_char_boxes(tpl_bin_k)):
        t_ch = _blur(tpl_k[by0:by1, bx0:bx1])
        tested += 1
        m = V_CHAR_MARGIN
        y0, x0 = max(loc[1] + by0 - m, 0), max(loc[0] + bx0 - m, 0)
        y1 = min(loc[1] + by1 + m, band_k.shape[0])
        x1 = min(loc[0] + bx1 + m, band_k.shape[1])
        win = band_k[y0:y1, x0:x1]
        sc = 0.0
        if win.shape[0] > t_ch.shape[0] and win.shape[1] > t_ch.shape[1]:
            r = cv2.matchTemplate(_blur(win), t_ch, cv2.TM_CCOEFF_NORMED)
            _, mx, _, _ = cv2.minMaxLoc(r)
            sc = float(mx)
        if sc < V_CHAR_T:
            mism += 1
            idxs.append(bi)
    return mism, tested, idxs


def verify_array(native_f, rec, man):
    """Возврат (ok, hol, [s1, s2], поворот_k, перекос, масштаб, [(mism,tested) x2], [idx x2])."""
    import cv2
    import numpy as np
    temps = build_templates(rec, man)
    h, w = native_f.shape
    rots = V_ROT_LAND if w >= h else V_ROT_PORT
    scale_fc = V_SCAN_W_FINE / float(V_SCAN_W_COARSE)
    best_res = None                            # (tot_mism, -hol, result)
    for k in rots:
        a0 = native_f if k == 0 else np.ascontiguousarray(np.rot90(native_f, k))
        ah, aw = a0.shape
        af = cv2.resize(a0, (V_SCAN_W_FINE, max(1, int(ah * V_SCAN_W_FINE / aw))),
                        interpolation=cv2.INTER_AREA)
        ac = cv2.resize(af, (V_SCAN_W_COARSE, max(1, int(af.shape[0] / scale_fc))),
                        interpolation=cv2.INTER_AREA)
        zones = []
        ok_c = True
        for zi, ratios in enumerate((V_BAND1, V_BAND2)):
            bc = _band(ac, ratios)
            bf = _band(af, ratios)
            acc = None
            for t in temps:
                tc = t[1] if zi == 0 else t[3]
                if tc.shape[0] >= bc.shape[0] or tc.shape[1] >= bc.shape[1]:
                    continue
                r = cv2.matchTemplate(bc, tc, cv2.TM_CCOEFF_NORMED)
                acc = r if acc is None else np.maximum(acc, r)
            peaks = _peaks(acc, V_PEAKS, V_NMS)
            if not peaks:
                ok_c = False
                break
            zones.append((bf, peaks))
        if not ok_c:
            continue
        cands = []
        for (s, ang) in V_PARAMS:
            zinfo, ok_p = [], True
            for zi, (bf, peaks) in enumerate(zones):
                bm = (0.0, None, None)
                for (px, py) in peaks:
                    cx, cy = int(px * scale_fc), int(py * scale_fc)
                    for t in temps:
                        tf = _tpl_transform(t[0] if zi == 0 else t[2], s, ang)
                        x0, y0 = max(cx - V_WIN, 0), max(cy - V_WIN, 0)
                        x1 = min(cx + tf.shape[1] + V_WIN, bf.shape[1])
                        y1 = min(cy + tf.shape[0] + V_WIN, bf.shape[0])
                        win = bf[y0:y1, x0:x1]
                        m, loc = _match(win, tf)
                        if m > bm[0]:
                            bm = (m, (x0 + loc[0], y0 + loc[1]), tf)
                if bm[1] is None or bm[0] < 0.30:
                    ok_p = False
                    break
                zinfo.append((bf, bm))
            if not ok_p:
                continue
            hol = min(zinfo[0][1][0], zinfo[1][1][0])
            cands.append((hol, s, ang, zinfo))
        cands.sort(key=lambda t: -t[0])
        for hol, s, ang, zinfo in cands[:3]:
            if hol < V_T_HOL:
                break
            for (ds, da) in V_REFINE:
                mm, idxs_all = [], []
                for zi, (bf, (m, loc, tf)) in enumerate(zinfo):
                    base_t = temps[0][0] if zi == 0 else temps[0][2]
                    tf2 = _tpl_transform(base_t, s + ds, ang + da)
                    mism, tested, idxs = _char_mismatch_gray(bf, tf2, loc)
                    mm.append((mism, tested))
                    idxs_all.append(idxs)
                tot = mm[0][0] + mm[1][0]
                res = (hol, [zinfo[0][1][0], zinfo[1][1][0]], k, ang + da, s + ds, mm, idxs_all)
                key = (tot, -hol)
                if tot <= V_CHAR_MISS:
                    return True, res[0], res[1], res[2], res[3], res[4], res[5], res[6]
                if best_res is None or key < best_res[0]:
                    best_res = (key, res)
    if best_res is not None:
        r = best_res[1]
        return False, r[0], r[1], r[2], r[3], r[4], r[5], r[6]
    return False, 0.0, [0.0, 0.0], rots[0], 0.0, 1.0, [(0, 0), (0, 0)], [[], []]


def verify_scan(path, rec, man):
    native_f = _load_gray_native(path, V_SCAN_W_FINE)
    return verify_array(native_f, rec, man)


def selftest_verify(rec, man):
    """Самотест: рендер этикетки -> имитация скана (поворот 90° против ч., перекос 0.8°,
    масштаб 1.03, шум) -> verify_array. Ловит ошибки геометрии/масштаба/сегментации
    до работы с реальными файлами."""
    import cv2
    import numpy as np
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=landscape(A4))
    fs = choose_label_fs(rec, man, "ru", 1)
    render_label(c, rec, man, "ru", 1, fs=fs, dry=False)
    c.save()
    import fitz
    doc = fitz.open("pdf", buf.getvalue())
    z = 2400.0 / doc[0].rect.width
    pix = doc[0].get_pixmap(matrix=fitz.Matrix(z, z), colorspace=fitz.csGRAY)
    arr = np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.width).copy()
    doc.close()
    s = np.ascontiguousarray(np.rot90(arr, 1))
    h, w = s.shape
    m = cv2.getRotationMatrix2D((w / 2.0, h / 2.0), 0.8, 1.03)
    s = cv2.warpAffine(s, m, (w, h), borderValue=255)
    rng = np.random.default_rng(7)
    s = np.clip(s.astype(np.int16) + rng.normal(0, 6, s.shape), 0, 255).astype(np.uint8)
    return verify_array(s, rec, man)


# =============================================================================
#  GUI
# =============================================================================
FIELDS = [
    ("safety",   "Класс безопасности", "2", 12),
    ("seismic",  "Категория сейсмостойкости", "I", 12),
    ("life",     "Срок службы, лет", "60", 12),
    ("shelf",    "Средний срок сохраняемости, мес.", "60", 12),
    ("warranty", "Гарантийный срок, мес.", "24", 12),
    ("date",     "Дата изготовления (необязательно)", "", 20),
    ("plan",     "План качества №", "ED-QP-ELOX-PROM-08-2026", 46),
    ("contract", "Договор № … от …", "ЭП-100/24 от 30.05.2024", 46),
]
SETTINGS_FILE = "elox_labels_settings.json"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("960x820")
        self.minsize(920, 780)
        self.records, self.xls_path = [], None
        self.scan_folder = None
        self.vars = {}
        self._build()
        self._load_settings()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _build(self):
        pad = dict(padx=6, pady=3)
        f_file = ttk.LabelFrame(self, text="1. Файл с данными (.xls)")
        f_file.pack(fill="x", padx=10, pady=(10, 4))
        row = ttk.Frame(f_file)
        row.pack(fill="x", **pad)
        ttk.Button(row, text="Выбрать файл…", command=self.choose_file).pack(side="left")
        self.lbl_file = ttk.Label(row, text="файл не выбран", foreground="#666")
        self.lbl_file.pack(side="left", padx=8)
        row2 = ttk.Frame(f_file)
        row2.pack(fill="x", **pad)
        ttk.Label(row2, text="Начальная строка данных:").pack(side="left")
        self.start_row = tk.IntVar(value=START_ROW_DEFAULT)
        ttk.Spinbox(row2, from_=1, to=1000, width=6, textvariable=self.start_row,
                    command=self.reload_rows).pack(side="left", padx=6)
        self.lbl_count = ttk.Label(row2, text="листов: 0", foreground="#0a6")
        self.lbl_count.pack(side="left", padx=12)

        f_man = ttk.LabelFrame(self, text="2. Поля, заполняемые вручную (одинаковы для всех листов)")
        f_man.pack(fill="x", padx=10, pady=4)
        for i, (key, cap, default, width) in enumerate(FIELDS):
            r, col = divmod(i, 2)
            box = ttk.Frame(f_man)
            box.grid(row=r, column=col, sticky="ew", **pad)
            f_man.columnconfigure(col, weight=1)
            ttk.Label(box, text=cap).pack(anchor="w")
            var = tk.StringVar(value=default)
            ttk.Entry(box, textvariable=var, width=width).pack(fill="x")
            self.vars[key] = var

        f_opt = ttk.Frame(self)
        f_opt.pack(fill="x", padx=10, pady=4)
        self.separate = tk.BooleanVar(value=False)
        ttk.Checkbutton(f_opt, text="Сохранять каждый лист отдельным PDF-файлом",
                        variable=self.separate).pack(side="left")
        self.show_doc = tk.BooleanVar(value=True)
        ttk.Checkbutton(f_opt, text="Отображать код документа внизу листа (рамка)",
                        variable=self.show_doc).pack(side="left", padx=(18, 0))
        self.sort_by_code = tk.BooleanVar(value=True)
        ttk.Checkbutton(f_opt, text="Сортировать по коду",
                        variable=self.sort_by_code).pack(side="left", padx=(18, 0))

        f_opt2 = ttk.Frame(self)
        f_opt2.pack(fill="x", padx=10, pady=2)
        ttk.Label(f_opt2, text="ПСИ-1483/26- № (начало нумерации):").pack(side="left")
        self.psi_start = tk.StringVar(value="013")
        ttk.Entry(f_opt2, textvariable=self.psi_start, width=8).pack(side="left", padx=6)

        f_btn = ttk.Frame(self)
        f_btn.pack(fill="x", padx=10, pady=6)
        f_btn.columnconfigure(0, weight=1, uniform="btn")
        f_btn.columnconfigure(1, weight=1, uniform="btn")
        self.btn_ru = ttk.Button(f_btn, text="Русские версии", command=lambda: self.generate("ru", "label"))
        self.btn_en = ttk.Button(f_btn, text="Английские версии", command=lambda: self.generate("en", "label"))
        self.btn_psi_ru = ttk.Button(f_btn, text="ПСИ Рус.", command=lambda: self.generate("ru", "psi"))
        self.btn_psi_en = ttk.Button(f_btn, text="ПСИ Англ.", command=lambda: self.generate("en", "psi"))
        self.btn_ru.grid(row=0, column=0, sticky="ew", padx=(0, 5), pady=(0, 5), ipady=8)
        self.btn_en.grid(row=0, column=1, sticky="ew", padx=(5, 0), pady=(0, 5), ipady=8)
        self.btn_psi_ru.grid(row=1, column=0, sticky="ew", padx=(0, 5), pady=(5, 0), ipady=8)
        self.btn_psi_en.grid(row=1, column=1, sticky="ew", padx=(5, 0), pady=(5, 0), ipady=8)

        f_scan = ttk.LabelFrame(self, text="3. Переименование отсканированных этикеток")
        f_scan.pack(fill="x", padx=10, pady=4)
        r1 = ttk.Frame(f_scan)
        r1.pack(fill="x", **pad)
        ttk.Button(r1, text="Выбрать папку с этикетками", command=self.choose_scan_folder).pack(side="left")
        self.lbl_scan = ttk.Label(r1, text="папка не выбрана", foreground="#666")
        self.lbl_scan.pack(side="left", padx=8)
        r2 = ttk.Frame(f_scan)
        r2.pack(fill="x", **pad)
        self.btn_rename = ttk.Button(r2, text="Переименовать", command=self.rename_scanned)
        self.btn_rename.pack(side="left")
        self.verify_on = tk.BooleanVar(value=True)
        ttk.Checkbutton(r2, text="Сверить после переименования",
                        variable=self.verify_on).pack(side="left", padx=(14, 0))
        self.lbl_scan_info = ttk.Label(r2, text="", foreground="#0a6")
        self.lbl_scan_info.pack(side="left", padx=10)

        self.pb = ttk.Progressbar(self, mode="determinate")
        self.pb.pack(fill="x", padx=10, pady=(4, 2))

        f_log = ttk.LabelFrame(self, text="Журнал")
        f_log.pack(fill="both", expand=True, padx=10, pady=(2, 10))
        self.btn_copy_log = ttk.Button(f_log, text="Скопировать журнал", command=self.copy_log)
        self.btn_copy_log.pack(side="bottom", pady=(4, 0))
        self.log = tk.Text(f_log, height=9, wrap="none")
        self.log.pack(side="left", fill="both", expand=True)
        sb = ttk.Scrollbar(f_log, command=self.log.yview)
        sb.pack(side="right", fill="y")
        sbx = ttk.Scrollbar(f_log, orient="horizontal", command=self.log.xview)
        sbx.pack(side="bottom", fill="x")
        self.log.configure(yscrollcommand=sb.set, xscrollcommand=sbx.set)
        self.log.bind("<Control-c>", self._log_copy_sel)
        self.log.bind("<Control-C>", self._log_copy_sel)

    def _log_copy_sel(self, event=None):
        try:
            sel = self.log.get("sel.first", "sel.last")
        except tk.TclError:
            return None
        self.clipboard_clear()
        self.clipboard_append(sel)
        return "break"

    def copy_log(self):
        self.clipboard_clear()
        self.clipboard_append(self.log.get("1.0", "end-1c"))

    def say(self, msg):
        self.log.insert("end", msg + "\n")
        self.log.see("end")

    def choose_file(self):
        path = filedialog.askopenfilename(
            title="Выберите файл с данными",
            filetypes=[("Excel", "*.xls *.xlsx"), ("Все файлы", "*.*")])
        if not path:
            return
        self.xls_path = path
        self.lbl_file.config(text=os.path.basename(path), foreground="#000")
        self.reload_rows()

    def reload_rows(self):
        if not self.xls_path:
            return
        try:
            rows = load_table(self.xls_path)
            self.records, warns, skipped = parse_rows(rows, self.start_row.get())
        except Exception as e:
            messagebox.showerror("Ошибка чтения", str(e))
            self.say("ОШИБКА: " + str(e))
            return
        self.lbl_count.config(text=f"листов: {len(self.records)}")
        self.log.delete("1.0", "end")
        self.say(f"Загружено: {self.xls_path}")
        self.say(f"Строк-листов: {len(self.records)}; пропущено строк: {skipped}")
        for w in warns[:40]:
            self.say("⚠ " + w)
        if len(warns) > 40:
            self.say(f"… и ещё {len(warns)-40} предупреждений.")
        if not self.records:
            self.say("Нет подходящих строк. Проверьте номер начальной строки и столбцы E/G/H/J.")
        self._refresh_scan_info()

    def choose_scan_folder(self):
        folder = filedialog.askdirectory(title="Папка с отсканированными этикетками")
        if not folder:
            return
        self.scan_folder = folder
        self.lbl_scan.config(text=os.path.basename(folder) or folder, foreground="#000")
        self._refresh_scan_info()
        self.say(f"Папка сканов: {folder} (файлов: {len(scan_files(folder))})")

    def _refresh_scan_info(self):
        txt = ""
        if self.scan_folder and os.path.isdir(self.scan_folder):
            txt = f"файлов: {len(scan_files(self.scan_folder))}; строк .xls: {len(self.records)}"
        self.lbl_scan_info.config(text=txt)

    def manual(self):
        m = {k: v.get().strip() for k, v in self.vars.items()}
        for key in ("safety", "seismic", "life", "shelf", "warranty", "plan", "contract"):
            if not m[key]:
                raise ValueError(f"Не заполнено поле: {key}")
        m["show_doc"] = bool(self.show_doc.get())
        m["sort_by_code"] = bool(self.sort_by_code.get())
        digits = re.sub(r"\D", "", self.psi_start.get()) or "0"
        m["psi_start"] = int(digits)
        return m

    # ---------------- генерация (без создания эталонов и без файлов на диске) ----------------
    def generate(self, lang, kind):
        if not self.records:
            messagebox.showwarning("Нет данных", "Сначала загрузите .xls файл.")
            return
        try:
            man = self.manual()
        except ValueError as e:
            messagebox.showwarning("Проверьте поля", str(e))
            return
        ordered = order_records(self.records, man["sort_by_code"])
        nums = label_numbers(ordered, man["sort_by_code"])
        stamp = datetime.datetime.now().strftime("%Y-%m-%d_%H%M%S")
        suffix = "RU" if lang == "ru" else "EN"
        targets = []
        if kind == "label":
            if self.separate.get():
                folder = filedialog.askdirectory(title="Папка для PDF-файлов")
                if not folder:
                    return
                for i, rec in enumerate(ordered):
                    fname = f"{safe_fname(rec['kks'])}_{safe_fname(rec['tail'])}.pdf"
                    targets.append((os.path.join(folder, fname), ("label", [rec], [nums[i]])))
            else:
                path = filedialog.asksaveasfilename(
                    title="Сохранить PDF", defaultextension=".pdf",
                    initialfile=f"Этикетки_{suffix}_{stamp}.pdf",
                    filetypes=[("PDF", "*.pdf")])
                if not path:
                    return
                targets.append((path, ("label", ordered, nums)))
        else:
            pages = paginate_psi(ordered)
            if self.separate.get():
                folder = filedialog.askdirectory(title="Папка для PDF-файлов ПСИ")
                if not folder:
                    return
                for i, pg in enumerate(pages, 1):
                    num = man["psi_start"] + i - 1
                    fname = f"PSI-1483-26-{num:03d}.pdf"
                    targets.append((os.path.join(folder, fname), ("psi", [pg], None)))
            else:
                path = filedialog.asksaveasfilename(
                    title="Сохранить PDF", defaultextension=".pdf",
                    initialfile=f"PSI_{suffix}_{stamp}.pdf",
                    filetypes=[("PDF", "*.pdf")])
                if not path:
                    return
                targets.append((path, ("psi", pages, None)))

        self._save_settings()
        for b in (self.btn_ru, self.btn_en, self.btn_psi_ru, self.btn_psi_en):
            b.state(["disabled"])
        total = sum(len(items[1]) for _, items in targets)
        self.pb.configure(value=0, maximum=max(total, 1))
        self.say(f"\nГенерация ({suffix}, {kind}): страниц {total}, файлов {len(targets)}…")

        def work():
            done = 0
            try:
                for path, (k, payload, extra) in targets:
                    def prog(i, d=done):
                        self.after(0, lambda v=d + i: self.pb.configure(value=v))
                    if k == "label":
                        make_labels_pdf(path, payload, man, lang, extra, progress=prog)
                    else:
                        make_psi_pdf(path, payload, man, lang, progress=prog)
                    done += len(payload)
                self.after(0, lambda: self._done(targets))
            except Exception as e:
                tb = traceback.format_exc()
                self.after(0, lambda: self._fail(str(e), tb))

        threading.Thread(target=work, daemon=True).start()

    # ---------------- переименование + сверка ----------------
    def rename_scanned(self):
        if not self.records:
            messagebox.showwarning("Нет данных", "Сначала загрузите .xls файл.")
            return
        if not self.scan_folder or not os.path.isdir(self.scan_folder):
            messagebox.showwarning("Нет папки", "Сначала выберите папку с отсканированными этикетками.")
            return
        ordered = order_records(self.records, self.sort_by_code.get())
        files = scan_order(scan_files(self.scan_folder))
        if len(files) != len(ordered):
            msg = (f"Количество не совпадает:\nфайлов в папке: {len(files)}\n"
                   f"строк в отчёте .xls: {len(ordered)}\nПереименование не выполнено.")
            messagebox.showerror("Несоответствие количества", msg)
            self.say("⚠ " + msg.replace("\n", "; "))
            return
        verify = self.verify_on.get()
        try:
            man = self.manual()
        except ValueError as e:
            messagebox.showwarning("Проверьте поля", str(e))
            return
        mode = "с сортировкой по коду" if self.sort_by_code.get() else "без сортировки (порядок строк .xls)"
        vtxt = "\nСверка: включена (самотест + поиск зон + посимвольный контроль)." if verify else "\nСверка: выключена."
        if not messagebox.askyesno(
                "Переименование",
                f"Порядок файлов: по дате создания, {mode}.{vtxt}\n"
                f"Будут переименованы {len(files)} файлов. Продолжить?"):
            return
        self.btn_rename.state(["disabled"])
        self.pb.configure(value=0, maximum=len(files))

        def work():
            plan, flagged, first_tb = [], [], [None]
            try:
                if verify:
                    st = selftest_verify(ordered[0], man)
                    self.after(0, lambda s=st: self.say(
                        f"Самотест конвейера: оценки {s[2][0]:.2f}/{s[2][1]:.2f}, "
                        f"несовп. символов {s[6][0][0]}/{s[6][0][1]} и {s[6][1][0]}/{s[6][1][1]}, "
                        f"поворот {s[3]*90}° — " + ("конвейер исправен" if s[0] else "КОНВЕЙЕР НЕИСПРАВЕН")))
                    if not st[0]:
                        self.after(0, lambda: self._selftest_fail(st))
                        return
                for i, (p, rec) in enumerate(zip(files, ordered)):
                    ok, note = True, ""
                    if verify:
                        try:
                            ok, s, pair, k, ang, sc, mm, idxs = verify_scan(p, rec, man)
                            note = (f"оценки {pair[0]:.2f}/{pair[1]:.2f}, "
                                    f"несовп. симв. {mm[0][0]}/{mm[0][1]} и {mm[1][0]}/{mm[1][1]}")
                            if idxs[0] or idxs[1]:
                                note += f" (позиции {idxs[0]} / {idxs[1]})"
                            note += f", поворот {k*90}°, перекос {ang:g}°, масштаб {sc:.2f}"
                        except Exception as e:
                            ok, note = False, f"ошибка сверки: {e}"
                            if first_tb[0] is None:
                                first_tb[0] = traceback.format_exc()
                    if not ok:
                        flagged.append((os.path.basename(p), rec["row"], note))
                    plan.append((p, rec, ok, note))
                    self.after(0, lambda v=i + 1: self.pb.configure(value=v))
                used, final = {}, []
                for p, rec, ok, note in plan:
                    base = f"{safe_fname(rec['kks'])}_{safe_fname(rec['tail'])}"
                    n = used.get(base, 0)
                    used[base] = n + 1
                    name = base if n == 0 else f"{base}_{n + 1}"
                    if not ok:
                        name += FLAG
                    final.append((p, name + os.path.splitext(p)[1], note))
                tmp = []
                for i, (p, _, _) in enumerate(final):
                    t = os.path.join(os.path.dirname(p), f"__rename_tmp_{i:04d}__{os.path.splitext(p)[1]}")
                    os.replace(p, t)
                    tmp.append(t)
                done_names = []
                for t, (p, nm, note) in zip(tmp, final):
                    dst = os.path.join(os.path.dirname(t), nm)
                    os.replace(t, dst)
                    done_names.append((os.path.basename(p), nm, note))
                self.after(0, lambda: self._rename_done(done_names, flagged, first_tb[0]))
            except Exception as e:
                tb = traceback.format_exc()
                self.after(0, lambda: self._fail(str(e), tb))

        threading.Thread(target=work, daemon=True).start()

    def _selftest_fail(self, st):
        self.btn_rename.state(["!disabled"])
        self.pb.configure(value=0)
        msg = ("Самотест конвейера сверки провален (оценки "
               f"{st[2][0]:.2f}/{st[2][1]:.2f}, несовп. символов {st[6][0][0]}/{st[6][0][1]} и "
               f"{st[6][1][0]}/{st[6][1][1]}, позиции {st[7][0]}/{st[7][1]}). "
               "Переименование прервано, файлы не тронуты. Скопируйте журнал и пришлите его.")
        self.say("⚠ " + msg)
        messagebox.showerror("Самотест сверки", msg)

    def _rename_done(self, done_names, flagged, first_tb=None):
        self.btn_rename.state(["!disabled"])
        self.pb.configure(value=self.pb["maximum"])
        self.say(f"Переименовано файлов: {len(done_names)}; помечено {FLAG}: {len(flagged)}")
        for old, nm, note in done_names[:15]:
            self.say(f"  {old}  →  {nm}" + (f"  [{note}]" if note else ""))
        if len(done_names) > 15:
            self.say(f"  … и ещё {len(done_names) - 15}")
        for old, row, note in flagged:
            self.say(f"⚠ требует проверки: {old} (ожидалась строка {row}; {note})")
        if first_tb:
            self.say("Диагностика: полный текст первой ошибки сверки:")
            self.say(first_tb)
        self._refresh_scan_info()
        msg = f"Переименовано файлов: {len(done_names)}."
        if flagged:
            msg += f"\nПомечено {FLAG}: {len(flagged)} — проверьте их вручную."
        messagebox.showinfo("Готово", msg)

    def _done(self, targets):
        for b in (self.btn_ru, self.btn_en, self.btn_psi_ru, self.btn_psi_en):
            b.state(["!disabled"])
        self.pb.configure(value=self.pb["maximum"])
        for p, _ in targets[:10]:
            self.say("✔ " + p)
        if len(targets) > 10:
            self.say(f"… всего файлов: {len(targets)}")
        first = targets[0][0]
        if messagebox.askyesno("Готово", f"Создано файлов: {len(targets)}.\nОткрыть результат?"):
            try:
                os.startfile(first)  # noqa
            except Exception:
                subprocess.Popen(["explorer", os.path.dirname(first)])

    def _fail(self, msg, tb):
        for b in (self.btn_ru, self.btn_en, self.btn_psi_ru, self.btn_psi_en):
            b.state(["!disabled"])
        self.btn_rename.state(["!disabled"])
        self.say("ОШИБКА: " + tb)
        messagebox.showerror("Ошибка", msg)

    def _settings_path(self):
        p = os.path.join(app_dir(), SETTINGS_FILE)
        try:
            with open(p, "a"):
                pass
            return p
        except Exception:
            return os.path.join(os.environ.get("TEMP", app_dir()), SETTINGS_FILE)

    def _save_settings(self):
        data = {k: v.get() for k, v in self.vars.items()}
        data["start_row"] = self.start_row.get()
        data["separate"] = self.separate.get()
        data["show_doc"] = self.show_doc.get()
        data["sort_by_code"] = self.sort_by_code.get()
        data["psi_start"] = self.psi_start.get()
        data["verify_on"] = self.verify_on.get()
        try:
            with open(self._settings_path(), "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _load_settings(self):
        try:
            with open(self._settings_path(), encoding="utf-8") as f:
                data = json.load(f)
            for k, v in self.vars.items():
                if k in data:
                    v.set(data[k])
            self.start_row.set(int(data.get("start_row", START_ROW_DEFAULT)))
            self.separate.set(bool(data.get("separate", False)))
            self.show_doc.set(bool(data.get("show_doc", True)))
            self.sort_by_code.set(bool(data.get("sort_by_code", True)))
            self.psi_start.set(str(data.get("psi_start", "013")))
            self.verify_on.set(bool(data.get("verify_on", True)))
        except Exception:
            pass

    def _on_close(self):
        self._save_settings()
        self.destroy()


def main():
    try:
        register_fonts()
        find_logo()
    except Exception as e:
        r = tk.Tk()
        r.withdraw()
        messagebox.showerror("Шрифт", str(e))
        return
    App().mainloop()


if __name__ == "__main__":
    main()
