"""
Parking Ehtiyat Qeydiyyat - Hikvision ANPR kameralardan giriş/çıxış nömrələrinin qeydiyyatı.

Əsas parking sistemindən asılı deyil: kameralara yalnız dinləyici kimi qoşulur
və kameranın heç bir ayarını dəyişmir.

Quraşdırma:   pip install requests openpyxl
İşə salmaq:   python parking_logger_app.py
EXE etmək:    pip install pyinstaller
              pyinstaller --noconsole --onefile --name ParkingLogger parking_logger_app.py
"""

import hashlib
import hmac
import io
import json
import logging
import math
import os
import queue
import re
import secrets
import socket
import sqlite3
import sys
import threading
import time
import tkinter as tk
import calendar
from datetime import date, datetime, timedelta
from tkinter import filedialog, messagebox, simpledialog, ttk

import requests
from html import escape
from http.cookies import SimpleCookie
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, quote, urlencode, urlsplit
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from requests.auth import HTTPDigestAuth

# Konsolsuz (--noconsole) rejimində stdout/stderr olmur; bəzi kitabxanalar (məs. model yükləmə
# göstəricisi) buna görə AttributeError verir. Boş axınla əvəz edirik.
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w", encoding="utf-8")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w", encoding="utf-8")

BRAND_NAME = "AQ Parking"
BRAND_OWNER = "Azər Qocayev"
APP_TITLE = BRAND_NAME
BRAND_LOGO_B64 = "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"
BRAND_ICON_B64 = "iVBORw0KGgoAAAANSUhEUgAAAEAAAABACAYAAACqaXHeAAAU30lEQVR42tVbabRcVZX+9jn31lz1pkyPzC+EkADBzCEkMiREBLUx5EFwuRS7227bxWptu1202hJQl9pOS7qxRRcqCLYCbXpJaEQIiTJEEoZgAtFO6MSQeXhDvXo13nv27h/3VtWt4U2BP3krL/XefedW3e+cvb/97b3PITT72rhR4a67BIAAoI73bryKhT9ALCsg3AVwGwAFgT8EgPivEP/Hxus14xvGDX+PDPdeIgCEAeoD4YCAtpPgsfTv791WxgBsJOAurodKDeC7uzUefdQAQMe1Gz8M4DYIL4PWgDEQMd5njRX8sOPeLnhUcAoRiBSEXQC0Q0juyWz/4UP12JpPQPcjGo/eZMat+ZfZbKl7lQ5dLexATAlgGG+0ACJUufcsVt77N8I4//rowUNEym8uAKBJWwApiOtuFZQ+kdlx//76SaB68B3Xfm41KPQwke5gN+9CoPwRikGAEAAG1T2MjAB4xHFvZ+UF4LINiEB5vzFEAAGTFbLApgdcujn90gPPBCeBgqbRcc0XroZlPQGRsLDjAmRBRBiKFIzEIqFDyWj4uG3pnAgMwAR4Hx74r86063/3x3DNgIYxlb+wAKrJ+MB7CUgUiS65bjSbLUwazBWmGyGt4S+0sEukLSEUjZjrsjvv31rGTGXCm/j+L89wHecVAG1iHAMiDREwFDqSkd3tqfifs4Vi20AuP9kpOu2GOVQ1+2Yr1MycRzL7sfp81aI0kROyrb54PHo0EQv19KezU8/0ZxYQBCQCETFQSougT5NalN5535+BjUTo7taYN0/aXzTblA69m928C5AlAhBRaUZn25Z8wWk52ZtZzIIwxDf/URIe+eNG6/Oj4RKqOnzN5AkEIgRN7IxvS72ajEVOHzxyarURjhIEYHHJClliSs9mXp5xFbr3ksbevTIusnIDWdHPsJvzzR5CRM75Uzr+50RPen7PQHG+grGUMBMEBCGIB458vyMfLAWvB8B444a/pwy46XsFrpcRNxknGiwArEzOmVIslmKzpo7/XW86O0NELCJosOuSFZ5pTTrzv86Wn+/W6H5ER/In7gdhEtijEoZSMztbnz7Rk5mfyZsZFlwDEeVxhtDY4jze2VAXtKbGcX50EmgIF11uyeYKrVMndWzvHcjOLk8egQjsziqtnHOf7ph6wRWk9D8LOz43KdWWCO0FC/VkihdbcI2I6LMTOe882w8Dvm4cSJFwweFUyMJgLGyfGsy7nYoYECYi1Wn3hbYpZloHpQEGAyAFNu2pxIFT/ZnFGq6cm+ArHKUsYj7dl1nQmoofsZSUfAXLpDSUmHWKFK+AMf7qE8Ui9pFcvtBhRFnVoH2ugUeAMAXMoHQm25mIhw+xkP+cDAFWKBiZKWI8hhJCPBo6lskXJkMYZX86V8GXOZVIkMkVJiejkRPik6mwgYjMVIC0etpeCGCELCvvlNwWP9TRuQzeH0MEgeM4Ka1VQRHAIsqLNtKqQOWszhsIEWOY7XN95YNjSABhtrUiEqlRq8pqrt48UDQi+OqfKrkB1YE9q6yuercX1wiVjIQrFDcq8JXrBHAQvH/darwJZ7XyzFIdIxWTOuuV11oBInAcg5LrgI338ForhCwNWyuwCAxLzbNjDMkWAFj14GsqBqMB7+ls2JZGIBUFAJQcF4pGn9KKAFoRWAR96UEQgPHtScwaNx6peBTMjN6BQRw72Yfe/gyUpZGKRbzcr1KjGCIDlSaCDAKrQYMz6oAMDV4rQv9AHv9++wZct/ISuIahlYJhhqUUvv/oNnzj/ifQnorDNTLiqlhaYWAwh5CtcdN7luHma5djycVdmDSu1Z9goFAs4dDxHvzupb342ebn8ezLexEJ24iEbBhjmkQB/zNU81zFajTnoWcyOI4IKJYcTJnYig9ftxzJeKShuPSxv1iJ7z38DFzDI/q80gq9/RmsWjQH3/jMLVh+6flNq3WRcAhzZnRizoxO/E33avziie24/VsP4ejJHiQTURjXBAw48BncJGHzih1Btg8OGN7nNRGyuSLWXnYRkvEIHNeARbxvFhjDuGD6JCy/pAvZfAGa1JArr5VCX38Gf7XuCjzzo89j+aXnwzDDGIZrGI5r4Brv23FN5bqIYMN1K/Dcz76EhfNmIpPJedwBaSy8SOCzA7jUkLU5DB/qRARaE7rXLPLeiAiKCEQEpbz4QQTcuGYx3JLrEWIz8FqhNz2IDdctx31f+jgsrWHYcyUigqUVbEvD0t63bWloraAIICI4rsG0znF4/N7PYdbUicjni6Dqh9VEgToiAGSIKFAzY03AEwG5YglzZ0zCqgWzKyYcrLFp5f30/ivehTs6UiiUHGiimhyeCMgVipg9fSLuveMvvRzftwgRQCnCa386hCeffw2Hj/fA1grzzp+CG9YsxYT2FJg98nVdgwkdLfjRVz+J1R+9s2rR9YvLteClWRQYjcjRSiGfK+J9774UkbAN1zAs7ekpx3ERsi0QEZgFkye04colF+KXT+1EazIO47N1OdQVCkVs/Lt1aEnEKu/DzCAi3P7tn+O7Dz6BUqEUMF/Bnfc8gv/Y+HHcsHoJmAWWpeEag5WL5uLm61fiwU1b0dKSCJBiIz6pcIDU+T1QU8lpRobGMGLREG70zb9scf2ZHL55/5MVAmJ/lm9auxQiAqKqyFFEyOaLmNs1GTeuWeK5lB9BlFL40vc34RvfexTRSAhtbUm0tSbQ1pZEe3sKveksbv70d/D71/ZBKYLxJ0xE8IkNa2HbFoTr6pNUxRIUaKqWKKohsIYYg6RBQDZfwMK507BgzrQA2QBv/N9RfPdnv0HfQNbjAiIQgGsuuxgzJo9HvuhUxipFKOaLuHrZRYiEbTCLZxVK4eCRU/j2/Y8jOa4VwgLXNXANw3UNHNdFPBqC47i44+5f+Iq1yj+LL56F2TM6kS+WoCiIqVZnlq+rBuavm6f60KWIUCo5+OBVC/3Zr1rKU9tfx5lDJ7DtpT96LicCw4yWRBTvufwS5HIFnxuqOmPRvBmVT2Z/1Z58/g/IDGRhaR3IyKvP5rgGiXgEO/e8iYNHTnqkK979IdvCvPOnwik6PhlWo4CAG6NALeFhRH3tuAbtLQnccNWCCvtrreC4Bk8+vwcUCWHTllc8DU9Uuf2mtUthWRrC1SiiLIXzJrSh2mXx/t936Dio3O1qpiJFoBQhk83hzbdO1LgcAJw3oQ1gAwosptS0gAILWkt4UhXDIg3gtSJkcwVc/q7z0TVlvO/jXn796t4/Y8/+w0i0JfHbl/+I030ZaEWVkHT5ggswb9Zk5ApFKFXlgUjIbuhR5QulkavIAMQI8oVig1gK21Zt3B9GgtdyQEMOUJdWAnCNwfo1iz3NGDD/x599DcVSCYlICMdP9WHrjr1+8iZwjWeaH7hyIYqFIhQpkHhkOpgvNFhbayJWG7abaHsRgbYUWpPxhgnM5os1oW44FVpRguUks5oNSQP4ouNg8sQ2vHflJRXzt7RCvljCI0+9BDGM9GAenC/iwc0veLGcqBIl1q9dimgsAmMMSBHEdXHo6JnavgGABXNneL9Tc/DlhWhvSWDurCkBIeat56GjpwCt/P7SCPmHDFEPqJ99rQn9mSLWrV6E8W1JGJaK2AEIP7zjVu95icDMCIdsb4aV30kQwfwLpmLJRTOxfdc+tKZiABFe3L0fn7zlmkrUEAHWrrwU06ZMwKkz/YhGQnB9fV8mxFDIQs/JXty8YQUmdLR4odNXoJnBPF7f/xZC4ZBHqlLtHNcu7jD1ADQJgewrwJuuWRJIb70JiIZtXLH4Qgz1RQBcZlhaY901S/HsjjcgLIjGwti643X0pgfRlor7LsNoS8Xxnds/gvW3fQtsGLFo2LcQggij53Qfurom48uf/pCvL7xoZGnCthd349DhE0il4jDlJKz8vKqxBadQL//RaBFEhHzRwexpE3HlkgtBAJSqvZVZGr6D81oef8PVi9DelkTRcREJ2zh69DTu+6+tHgg/nWZm3Lh2OX75vc+ia+oEZLI5pPszSKczKBUdXHvlIjz1k42YPLHdA0FVArj7p49DVYsQQ3CaVP5sYQjBExyoCcjnCrh+1XzEIiHvQQPa31uFxpWXgEpUvjSeft54rFo8F49tfQmtyTjiiSi++aNfYf3aZeiaOjEghwXrrlmG669YiJ279+PIiR5YWmNO12TMnzO9QrDKT4hsS+OB/96Krc/vQqqpDJbaak+jCwxlAAJmIBy20b12ScWmyxnbV374Kzy0+QW0JGMwzDUhMz2QxVf/YQM+uGYJ2LBvcoTu9yzDr57eAcBLZvrTWXzon+7G0z/+IpLxKFzXwLK8rDAcsrFq8bzaifXZvTyptqXx0p79+Pu7foBYLFoRVLWERyjvIgiqV6sx5gctwiOxbK6A+RdMxcILp8MY9mI/EfLFEh7c/AL2HTyGcDgUKEv5CVM6gwcfew7r1iwB+1ZimLF2xXx0TmpH/0AWtlZIJKLYuXs/rv/br+E/v/UpTJnUUQHqGg6EM8/ivHSYKnnDthf3YP0nv4qS48K2LZ/86uI/VV2SAu6gGsmPa8ShIkKp6OAj71uBkG1BawVLa2ilsHPPARw4fBIdbUlEwzZikRBiUe81ErKQ6mjB9l370NM/WMnptVIY357CjWuWIj+Y9xIgY9CaiuOFV/6Iy2/5An6yaRtKjuvXABQsy6sD2JaGZemKuCoryHg0DGbPHcoZ4/B7FqpjdGT6sjsDFygZjxwYzBamiYhN8OSlbWt0r12KXKGEt4734q0TPTh2qh8/eGQr9uw7jFDIm/VyPl8RKorQnx5EPBZG2LZw6NgZHD7eg6Mne5EezGPbjjf8zE3AzIhGQkhncvjlr7fj8d++jFNn0r6fe/6ezRdw8MhJxKNhhGyrEhWmdI7Dgou68NNNW2BZls879eV5cGsyfqg/k+2iSsVdQK2rbqvUrBlEUya0Pn38dP/lhjlGvmuQnwAZ5trStfJK1NJENldNDygUnYaqbbnSIyy1IocISgHZbAFuoQgVttGaiCEaCYNIcOz4Gay/biUevvuzcI2BpXXl9d8e2IxPffEetLS3+NqhyvZEcKafN/53B4+cXENlUhBAR6YtvTMwkFKx6IHBfH6asGcBldKRD9aydOXhtaZhwZfnPqS9+0L+vSFL1/QM6guYwoJQSCMai8K2FEqOQa6QR75QQjQSxqu7/oT2jhZctuBCv/Su4LguLl80Fyd60njhuV2IJmNeclTtUXgWMJDt8ps4VJXCNQG7eV4gKBc8y6bONas3dLtKwOLdU76X6/YZNts5xixwXRfMXu3RtiwvPIog3prA7V//MXb+YV+Fl8J+UnXvV27D+nVXIzuYq9EHQ+UVljSNldK0N3B2vbrhmywy2j1DgcRGkYLDjFs+/U2sWjIPzF6EEfbKbEXH9VJvkRpXrJb8h2iMQKj5Frd3sFE56r2FaCxgVvYEikEoHMLRE2fwwMNPldVYeUscoDTiiWgd7zQ+kwQbI81U4NmCJwiUkoYYXBuP67I9qnvPYJOVvO2CEqjqCjNs20KkLVnJEAXVKMRsmph9Y13QqgVFTeTs2MGXXIWCo8fcqBzuum0bhC1TcYdy3HLdZs3XJj5PgXongs3R+gcIFkbPArzjKnSmclgy7TQM125rqzXnADdQk6ZMYK+wJsGuw2043BuDrc0IbfehJpKCW6qHaoxQYPtp4JbR+rxvqg99ZAtWXNQD5Ks1p7P+EgBhYM+bCVz29Wsbmh6jA1/NaZo3R5tuPxWczYYkEWD7gUnobCkiVyQokmGQjQAcAAshFhY8t38CXCbYmiuTMBbwCFaIh4sCgtFtbmzG9sxASBt8fvMS/OvTl1ZMTYY5NxD0VRmmK53O2whpM3bwqNtSW+fWls+tqnzkwk+2XC+dHnuoIxJEbRd5R7/97fGB3yO2W4kCY1l5qXaiXC63qqoRhi0Q9UPQLsIiQnBdN2JbVrrolFL+Hjkaa5z3iItr2iyVV2oMdTJM/C+z99mC938g27IGDLth9ladhaDB6FcQOQhSFRbP5vKdiWj4mAhAgY2SYxU55a07wdjs9Tqk+fVAdVrQeP0swcMTiIJELHpsMJub6Iv6ciw4qJhlO/w8WoFlMFecmohHTmtv+xG9owpPhld4o3eP0YEvP4sC0JKKHRscLMzQFCytyHaloDZ5B4ygABEjZPWlB6ePb0u+akQReQXhcxI8ibDLUO2tiT2ZTG6iY0yYvIqPghiIYJNKT+t9TgzvImUBAtEw0pPOXpJMRE8mIvqYK6QIwucieCNQsYh9Zlxb6uCpM30LvexdBEqDmXcVF6ae09i7VyLTFg6QstfDOAyCBiDpgdy0rqnjt2XzhVTRkRZFjOpEVF3j7SY2Y99VOmyokzJxuwyKhq1TM6dOevbNQ8fWCEvErwMwtNYw8o/uC4/t1uju1sXfzHo93Nl7FVmhmWDXJUAzxOodyE6fNmnc9pCFgWy+NMkwaZD3GXQWJ8FGK62DlZyR8nnUkiUxCxEg49uTr3VOaHvjzUMnVruuSWnvQ4xobYlxny0euOyzwARFwEYF3CUtS/96BhNeIUibGGNA0OXnGteaeKU1FT86MJifkMnmpzilUhuzCYF88OwXUrhO29f9LDT8YcqxuVNtsUYRObZl9ScSsSMtyeiJgUxu4qnTvUu9MxBe+QakNET6RIUWFfdt9g9NBY7NtSy99Woh/YQIwjCuC/KksmGCpdhJxqMH47HIcUupIhFU3b7S2oerOe4GP/Q024nmjw3uU5Vmcpkbr3P1gJ2wsMsmPJjNTRwczM90XBP2dsyJiMBAkQVIUQxfVzzw9FagWwOPmsDBSW8S4ks+uprIeliR6hC36AJSPTgpXg1QkbxjCm+sJ8aG5BFBZYOEJvHyMmEAxKK0BeYeYffm4oEtz5TBo6EA4E9C8l23zoat7iWlrwYbCDuAwATMs3yASoY7JToWwmtu9sPtVq09EwCIeCG7enQWSkOIAGO2MrufKB3Ysj8IHhjh8HRy8cc+TJDbRGQZqbInmWrF6B0NdWNc+aEiBBEIBBEDFuwg4J7Cm08+5IOrAd98AgCUibGc5bcsvPUqIfMBFqwQ4S6C+Mfn3/7Kjxr8yO7BIugD6ABItgvRY8V9vx7x+Pz/A/hHTqseucznAAAAAElFTkSuQmCC"
APP_DIR = os.path.dirname(sys.executable) if getattr(sys, "frozen", False) \
    else os.path.dirname(os.path.abspath(__file__))
if os.name == "nt" and os.environ.get("PROGRAMDATA"):
    DATA_ROOT = os.path.join(os.environ["PROGRAMDATA"], "ParkingLogger")
else:
    DATA_ROOT = APP_DIR
DATA_DIR = os.path.join(DATA_ROOT, "parking_log")
CONFIG_PATH = os.path.join(DATA_ROOT, "config.json")
HEADERS = ["Tarix", "Saat", "Kamera", "İstiqamət", "Nömrə", "Ölkə", "Maşın növü", "Dəqiqlik",
           "Qara siyahı", "Səbəb"]
BL_LABEL = "QARA SİYAHI"
BL_SIMILAR = "QARA SİYAHI (oxşar)"
BL_EVENT_HEADERS = ["Tarix", "Saat", "Kamera", "İstiqamət", "Nömrə", "Siyahıdakı nömrə", "Səbəb", "Uyğunluq"]


def bl_label(kind):
    return BL_LABEL if kind == 1 else BL_SIMILAR if kind == 2 else ""


def split_wl_line(line):
    """'nömrə <Tab/;/,> ad soyad <Tab/;/,> qeyd' sətrini (nömrə, ad, qeyd) edir. Ayırıcı yoxdursa ilk boşluqdan bölür."""
    line = (line or "").strip()
    if not line:
        return None
    for sep in ("\t", ";", ","):
        if sep in line:
            parts = [x.strip() for x in line.split(sep, 2)]
            break
    else:
        parts = line.split(None, 1)
    while len(parts) < 3:
        parts.append("")
    return parts[0], parts[1], parts[2]


def valid_plate(p):
    return 3 <= len(p) <= 10 and any(ch.isdigit() for ch in p)


def norm_plate(text):
    return re.sub(r"[^A-Z0-9]", "", str(text or "").upper())


# ======================= Dil (AZ / RU / EN) və qaranlıq tema =======================
LANG = "az"
LANGS = [("az", "Azərbaycan"), ("ru", "Русский"), ("en", "English")]

# Format:  azərbaycanca ||| русский ||| english   ({ad} olan sətirlər şablondur)
_TR_SRC = r"""
Panel ||| Панель ||| Panel
Canlı ||| Онлайн ||| Live
Axtarış / Hesabat ||| Поиск / Отчёт ||| Search / Report
Qara siyahı ||| Чёрный список ||| Blacklist
Video analiz ||| Анализ видео ||| Video analysis
Veb giriş ||| Веб-доступ ||| Web access
Telegram ||| Telegram ||| Telegram
Ayarlar ||| Настройки ||| Settings
Lisenziya ||| Лицензия ||| License
Axtarış ||| Поиск ||| Search
Çıxış ||| Выход ||| Logout
Dil: ||| Язык: ||| Language:
MENYU ||| МЕНЮ ||| MENU
Ön kameralar ||| Передние камеры ||| Front cameras
Arxa kameralar ||| Задние камеры ||| Rear cameras
Hamısı ||| Все ||| All
Bildiriş nömrələri ||| Номера для оповещения ||| Alert plates
Bildiriş ||| Оповещение ||| Alert
Bildirişlər ||| Оповещения ||| Alerts
Bu kompüter ||| Этот компьютер ||| This computer
{cpu} • {p} fiziki / {l} məntiqi nüvə • {ram} GB RAM ||| {cpu} • физических ядер: {p} / логических: {l} • {ram} ГБ ОЗУ ||| {cpu} • {p} physical / {l} logical cores • {ram} GB RAM
OCR: videokartda (CUDA) işləyir ||| OCR: работает на видеокарте (CUDA) ||| OCR: running on the graphics card (CUDA)
OCR: qismən videokartda (CUDA), qismən prosessorda ||| OCR: частично на видеокарте (CUDA), частично на процессоре ||| OCR: partly on the graphics card (CUDA), partly on the CPU
OCR: prosessorda işləyir ||| OCR: работает на процессоре ||| OCR: running on the CPU
OCR modeli hələ yüklənməyib (kameralar işə düşəndə yüklənir) ||| Модель OCR ещё не загружена (загружается при запуске камер) ||| The OCR model is not loaded yet (it loads when the cameras start)
OCR üçün videokartdan (CUDA) istifadə et (mümkündürsə) ||| Использовать видеокарту (CUDA) для OCR (если возможно) ||| Use the graphics card (CUDA) for OCR (if possible)
Bu kompüter üçün optimal ayarlar ||| Оптимальные настройки для этого компьютера ||| Optimal settings for this computer
Videokartdan OCR üçün istifadə etmək (bir dəfə): pip uninstall onnxruntime, sonra pip install onnxruntime-gpu[cuda,cudnn], sonra proqramı yenidən açın. NVIDIA drayveri güncəl olmalıdır. ||| Чтобы использовать видеокарту для OCR (один раз): pip uninstall onnxruntime, затем pip install onnxruntime-gpu[cuda,cudnn], затем перезапустите программу. Драйвер NVIDIA должен быть актуальным. ||| To use the graphics card for OCR (once): pip uninstall onnxruntime, then pip install onnxruntime-gpu[cuda,cudnn], then restart the program. The NVIDIA driver must be up to date.
onnxruntime-gpu quraşdırılıb: videokart OCR üçün hazırdır. ||| onnxruntime-gpu установлен: видеокарта готова для OCR. ||| onnxruntime-gpu is installed: the graphics card is ready for OCR.
Optimal ayarlar tətbiq olundu. OCR və videokart ayarlarının qüvvəyə minməsi üçün proqramı bağlayıb yenidən açın. ||| Оптимальные настройки применены. Чтобы настройки OCR и видеокарты вступили в силу, закройте и снова откройте программу. ||| Optimal settings applied. Close and reopen the program for the OCR and graphics card settings to take effect.
Veb istifadəçilər qara siyahını dəyişə bilsin (maşın əlavə etmək / silmək) ||| Веб-пользователи могут изменять чёрный список (добавлять / удалять машины) ||| Web users can edit the blacklist (add / remove cars)
Hamısını seç ||| Выбрать все ||| Select all
Ağ siyahı ||| Белый список ||| Whitelist
Bu siyahıdakı maşın kameralarda görünəndə sahibinin adı və soyadı Panel və Canlı bölmədə, veb paneldə isə kvadratda göstərilir. Nömrələri tək-tək, Excel-dən yapışdıraraq və ya Excel / CSV faylından toplu əlavə etmək olar. ||| Когда машина из этого списка появляется на камерах, имя и фамилия владельца показываются в разделах «Панель» и «Онлайн», а в веб-панели — на квадрате. Номера можно добавлять по одному, вставкой из Excel или списком из файла Excel / CSV. ||| When a car from this list appears on the cameras, the owner's full name is shown in the Panel and Live sections, and on the square in the web panel. Plates can be added one by one, pasted from Excel, or imported in bulk from an Excel / CSV file.
Ad Soyad: ||| Имя Фамилия: ||| Full name:
Ad Soyad ||| Имя Фамилия ||| Full name
Çoxlu əlavə et (Excel-dən yapışdır) ||| Добавить списком (вставить из Excel) ||| Add many (paste from Excel)
Hər sətirdə bir maşın: nömrə, ad soyad, qeyd (qeyd məcburi deyil). Sütunlar Tab, nöqtəli vergül və ya vergül ilə ayrılır. Excel-də xanaları seçib kopyalayın (Ctrl+C) və aşağıya yapışdırın (Ctrl+V). ||| В каждой строке одна машина: номер, имя фамилия, примечание (примечание необязательно). Столбцы разделяются Tab, точкой с запятой или запятой. Выделите ячейки в Excel, скопируйте (Ctrl+C) и вставьте ниже (Ctrl+V). ||| One car per line: plate, full name, note (note is optional). Columns are separated by Tab, semicolon or comma. Select the cells in Excel, copy (Ctrl+C) and paste below (Ctrl+V).
Nümunə:   90UV660   [Tab]   Əli Məmmədov   [Tab]   direktor ||| Пример:   90UV660   [Tab]   Али Мамедов   [Tab]   директор ||| Example:   90UV660   [Tab]   Ali Mammadov   [Tab]   director
Ağ siyahı faylı (1-ci sütun nömrə, 2-ci sütun ad soyad, 3-cü sütun qeyd) ||| Файл белого списка (1-й столбец номер, 2-й имя фамилия, 3-й примечание) ||| Whitelist file (column 1 plate, column 2 full name, column 3 note)
Ad və soyad yazın. ||| Укажите имя и фамилию. ||| Enter the full name.
Düzgün sətir tapılmadı. Hər sətir nömrə ilə başlamalıdır. ||| Подходящих строк не найдено. Каждая строка должна начинаться с номера. ||| No valid lines found. Each line must start with the plate.
Siyahıda {n} maşın var. ||| В списке машин: {n}. ||| The list contains {n} cars.
{n} nömrə ağ siyahıdan silinsin? ||| Удалить из белого списка номеров: {n}? ||| Remove {n} plates from the whitelist?
{n} maşın əlavə olundu / yeniləndi. ||| Добавлено / обновлено машин: {n}. ||| Cars added / updated: {n}.
{n} maşın əlavə olundu / yeniləndi.\nKeçilən sətir: {k} ||| Добавлено / обновлено машин: {n}.\nПропущено строк: {k} ||| Cars added / updated: {n}.\nSkipped lines: {k}
SAĞ PANEL ||| ПРАВАЯ ПАНЕЛЬ ||| RIGHT PANEL
Ayarları saxla ||| Сохранить настройки ||| Save settings
Saxlanıldı ||| Сохранено ||| Saved
Dəyişikliklər saxlanmayıb ||| Изменения не сохранены ||| Changes not saved
Kameranı siçanla tutub istədiyiniz kvadrata buraxın. Geri qaytarmaq üçün bu siyahıya buraxın. ||| Возьмите камеру мышью и отпустите на нужном квадрате. Чтобы вернуть, отпустите её на этот список. ||| Grab a camera with the mouse and drop it on the square you want. To take it back, drop it on this list.
Bildiriş yoxdur ||| Оповещений нет ||| No alerts
GİRİŞ ||| ВЪЕЗД ||| ENTRY
ÇIXIŞ ||| ВЫЕЗД ||| EXIT
giriş ||| въезд ||| entry
çıxış ||| выезд ||| exit
giriş etdi ||| въехал ||| entered
çıxış etdi ||| выехал ||| exited
ÖN ||| ПЕРЕД ||| FRONT
ARXA ||| ЗАД ||| REAR
Ön ||| Перед ||| Front
Arxa ||| Зад ||| Rear
boş ||| пусто ||| empty
yol ||| полос ||| lanes
QARA SİYAHI ||| ЧЁРНЫЙ СПИСОК ||| BLACKLIST
Tarix ||| Дата ||| Date
Saat ||| Время ||| Time
Kamera ||| Камера ||| Camera
Kameralar ||| Камеры ||| Cameras
İstiqamət ||| Направление ||| Direction
Nömrə ||| Номер ||| Plate
Ölkə ||| Страна ||| Country
Maşın növü ||| Тип авто ||| Vehicle type
Dəqiqlik ||| Точность ||| Accuracy
Səbəb ||| Причина ||| Reason
Vaxt ||| Время ||| Time
Hadisə ||| Событие ||| Event
Qeyd ||| Примечание ||| Note
Əlavə olunma ||| Добавлен ||| Added
Vəziyyət ||| Состояние ||| Status
IP ||| IP ||| IP
IP ünvan ||| IP-адрес ||| IP address
Port ||| Порт ||| Port
Mövqe ||| Позиция ||| Position
Ad ||| Название ||| Name
Növ ||| Тип ||| Type
İstifadəçi ||| Пользователь ||| User
Parol ||| Пароль ||| Password
İstifadəçi adı ||| Имя пользователя ||| Username
Yol ||| Полоса ||| Lane
Yol / zolaq (məs. Giriş 1) ||| Полоса (напр. Въезд 1) ||| Lane (e.g. Entry 1)
Mövqe (ön / arxa kamera) ||| Позиция (передняя / задняя камера) ||| Position (front / rear camera)
RTSP yolu (video) ||| RTSP-путь (видео) ||| RTSP path (video)
Zona % (sol,yuxarı,sağ,aşağı) ||| Зона % (лево,верх,право,низ) ||| Zone % (left,top,right,bottom)
Videoda vaxt ||| Время в видео ||| Time in video
Kadr sayı ||| Кадров ||| Frames
Şəkil ||| Снимок ||| Image
Nömrə: ||| Номер: ||| Plate:
Qeyd: ||| Примечание: ||| Note:
Səbəb / qeyd: ||| Причина / примечание: ||| Reason / note:
Səbəb / qeyd ||| Причина / примечание ||| Reason / note
İstifadəçi adı: ||| Имя пользователя: ||| Username:
Bu test mesajıdır ||| Это тестовое сообщение ||| This is a test message
Sınaq kamerası ||| Тестовая камера ||| Test camera
Kamera əlavə et ||| Добавить камеру ||| Add camera
Ləğv et ||| Отмена ||| Cancel
Yadda saxla ||| Сохранить ||| Save
Yoxla ||| Проверить ||| Test
Alt axın (yüngül) ||| Доп. поток (лёгкий) ||| Sub-stream (light)
Əsas axın ||| Основной поток ||| Main stream
Əlavə et ||| Добавить ||| Add
Redaktə ||| Изменить ||| Edit
Sil ||| Удалить ||| Delete
Seçiləni sil ||| Удалить выбранное ||| Delete selected
Sınaq bildirişi ||| Тестовое оповещение ||| Test alert
Təsdiq et (səsi dayandır) ||| Подтвердить (выключить звук) ||| Acknowledge (stop sound)
Nömrə gözlənilir... ||| Ожидание номера... ||| Waiting for a plate...
Dayandır ||| Остановить ||| Stop
Başlat ||| Запустить ||| Start
Dayandırılıb ||| Остановлено ||| Stopped
CPU diaqnostikası ||| Диагностика CPU ||| CPU diagnostics
CPU diaqnostikası - nəticə ||| Диагностика CPU - результат ||| CPU diagnostics - result
Kopyala ||| Копировать ||| Copy
Son nömrələr ||| Последние номера ||| Latest plates
Son bildirişlər ||| Последние оповещения ||| Latest alerts
İzlənilən nömrələr ||| Отслеживаемые номера ||| Watched plates
Tarixdən ||| С даты ||| From date
Tarixə ||| По дату ||| To date
Yalnız qara siyahı ||| Только чёрный список ||| Blacklist only
Axtar ||| Найти ||| Search
Excel-ə ixrac ||| Экспорт в Excel ||| Export to Excel
Excel ||| Excel ||| Excel
Excel / CSV / TXT ||| Excel / CSV / TXT ||| Excel / CSV / TXT
Excel / CSV / TXT-dən yüklə ||| Загрузить из Excel / CSV / TXT ||| Import from Excel / CSV / TXT
Qara siyahı faylı (1-ci sütun nömrə, 2-ci sütun səbəb) ||| Файл чёрного списка (1-й столбец номер, 2-й причина) ||| Blacklist file (column 1 plate, column 2 reason)
Video nömrələri ||| Номера из видео ||| Video plates
Video ||| Видео ||| Video
Video seçin ||| Выберите видео ||| Select video
Video fayl: ||| Видеофайл: ||| Video file:
Seç... ||| Выбрать... ||| Browse...
Analizə başla ||| Начать анализ ||| Start analysis
Hər neçənci kadr analiz olunsun: ||| Анализировать каждый N-й кадр: ||| Analyze every Nth frame:
Minimum dəqiqlik (%): ||| Минимальная точность (%): ||| Minimum accuracy (%):
Nömrə şəkillərini saxla ||| Сохранять снимки номеров ||| Save plate images
1 = hər kadr (ən dəqiq, amma yavaş); 3 = hər üçüncü kadr (sürətli və adətən kifayətdir). ||| 1 = каждый кадр (точнее, но медленно); 3 = каждый третий кадр (быстро и обычно достаточно). ||| 1 = every frame (most accurate, but slow); 3 = every third frame (fast and usually enough).
Şəkli açmaq üçün sətrə iki dəfə klikləyin. ||| Дважды щёлкните по строке, чтобы открыть снимок. ||| Double-click a row to open the image.
Veb giriş aktiv olsun ||| Включить веб-доступ ||| Enable web access
Saxla və tətbiq et ||| Сохранить и применить ||| Save and apply
İstifadəçilər (login / parol) ||| Пользователи (логин / пароль) ||| Users (login / password)
İstifadəçi əlavə et ||| Добавить пользователя ||| Add user
Parolu dəyiş ||| Сменить пароль ||| Change password
Digər kompüterlərdən brauzerlə daxil olub nömrələri axtarmaq üçün ||| Для поиска номеров с других компьютеров через браузер ||| For searching plates from other computers via browser
Windows Firewall-da portu aç (admin icazəsi istəyir) ||| Открыть порт в Windows Firewall (нужны права администратора) ||| Open the port in Windows Firewall (needs admin rights)
Qeyd: digər kompüterin qoşula bilməsi üçün hər iki kompüter eyni şəbəkədə olmalı və bu kompüterdə Windows Firewall həmin portu açmalıdır. Giriş yalnız daxili şəbəkə üçündür; proqramı birbaşa internetə açmayın (parollar şifrələnməmiş HTTP ilə ötürülür). ||| Примечание: чтобы другой компьютер мог подключиться, оба компьютера должны быть в одной сети, а Windows Firewall на этом компьютере должен открыть этот порт. Доступ предназначен только для локальной сети; не открывайте программу напрямую в интернет (пароли передаются по незашифрованному HTTP). ||| Note: for another computer to connect, both computers must be on the same network and Windows Firewall on this computer must open that port. Access is for the local network only; do not expose the program directly to the internet (passwords are sent over unencrypted HTTP).
Kameralar ||| Камеры ||| Cameras
Ümumi ||| Общие ||| General
Eyni nömrə təkrar yazılmasın (saniyə): ||| Не записывать один номер повторно (секунд): ||| Do not log the same plate again (seconds):
Hər gün üçün avtomatik Excel faylı da yazılsın ||| Дополнительно вести ежедневный файл Excel ||| Also write a daily Excel file automatically
Kadrda hərəkət olmayanda OCR yavaşlasın (CPU qənaəti, keyfiyyət dəyişmir) ||| Замедлять OCR, когда в кадре нет движения (экономия CPU, качество не меняется) ||| Slow down OCR when there is no motion (saves CPU, quality unchanged)
Videokart ilə dekodlama (mümkündürsə, prosessoru xeyli azaldır) ||| Декодирование видеокартой (если возможно, сильно разгружает процессор) ||| Decode with the graphics card (if possible, greatly reduces CPU load)
OCR üçün maksimum prosessor nüvəsi: ||| Максимум ядер процессора для OCR: ||| Maximum CPU cores for OCR:
(dəyişiklik proqram yenidən açılandan sonra tətbiq olunur) ||| (изменение применяется после перезапуска программы) ||| (change applies after restarting the program)
OCR-ın maksimum sürəti (kadr/san; az = prosessora yüngül): ||| Максимальная скорость OCR (кадров/сек; меньше = легче для процессора): ||| Maximum OCR speed (frames/sec; lower = lighter on CPU):
Proqramın maksimum nüvə sayı (kompüterdə {total} məntiqi nüvə var; qalanları Windows-a və digər proqramlara qalır): ||| Максимум ядер для программы (в компьютере {total} логических ядер; остальные остаются Windows и другим программам): ||| Maximum cores for the program (this computer has {total} logical cores; the rest are left for Windows and other programs):
Məlumatların saxlandığı qovluq: {p} ||| Папка с данными: {p} ||| Data folder: {p}
Qovluğu aç ||| Открыть папку ||| Open folder
Ayarları yadda saxla və tətbiq et ||| Сохранить и применить настройки ||| Save and apply settings
Ayarlar saxlanıldı. ||| Настройки сохранены. ||| Settings saved.
Seçilmiş kamera silinsin? ||| Удалить выбранную камеру? ||| Delete the selected camera?
Proqram bağlansın? Bağlananda nömrələr yazılmayacaq. ||| Закрыть программу? После закрытия номера записываться не будут. ||| Close the program? Plates will not be logged while it is closed.
Saniyə rəqəm olmalıdır. ||| Секунды должны быть числом. ||| Seconds must be a number.
Port rəqəm olmalıdır. ||| Порт должен быть числом. ||| Port must be a number.
IP ünvanı yazın. ||| Укажите IP-адрес. ||| Enter the IP address.
Ad, IP və istifadəçi doldurulmalıdır. ||| Название, IP и пользователь обязательны. ||| Name, IP and user are required.
Bu adda kamera artıq var. ||| Камера с таким названием уже есть. ||| A camera with this name already exists.
Zona 4 rəqəm olmalıdır: sol,yuxarı,sağ,aşağı (0-100 faiz).\nMəsələn: 0,40,100,100 (kadrın alt 60%-i). Bütün kadr üçün: 0,0,100,100 ||| Зона — 4 числа: лево,верх,право,низ (0-100 процентов).\nНапример: 0,40,100,100 (нижние 60% кадра). Весь кадр: 0,0,100,100 ||| Zone must be 4 numbers: left,top,right,bottom (0-100 percent).\nExample: 0,40,100,100 (bottom 60% of the frame). Whole frame: 0,0,100,100
Əvvəlcə 'Ayarlar' bölməsində kamera əlavə edin. ||| Сначала добавьте камеру в разделе «Настройки». ||| First add a camera in the 'Settings' section.
Diaqnostika üçün 'Video (RTSP + OCR)' növlü kamera lazımdır. ||| Для диагностики нужна камера типа «Video (RTSP + OCR)». ||| Diagnostics requires a camera of type 'Video (RTSP + OCR)'.
Diaqnostika başlayır... ||| Диагностика начинается... ||| Starting diagnostics...
Kopyalandı. İndi mənə yapışdıra bilərsiniz. ||| Скопировано. Теперь можно вставить. ||| Copied. You can paste it now.
Lisenziya bitib ||| Лицензия истекла ||| License expired
  — yük çoxdur, OCR avtomatik yavaşladıldı ||| — высокая нагрузка, OCR автоматически замедлен ||| — heavy load, OCR was slowed down automatically
Tarix formatı: YYYY-MM-DD (məsələn 2026-10-15) ||| Формат даты: YYYY-MM-DD (например 2026-10-15) ||| Date format: YYYY-MM-DD (e.g. 2026-10-15)
Əvvəlcə 'Axtar' düyməsi ilə siyahını çıxarın. ||| Сначала нажмите «Найти», чтобы получить список. ||| First press 'Search' to get the list.
Fayl açıqdır. Excel-də bağlayıb yenidən cəhd edin. ||| Файл открыт. Закройте его в Excel и повторите. ||| The file is open. Close it in Excel and try again.
(ilk 5000 göstərilir, ixracda hamısı olacaq) ||| (показаны первые 5000, при экспорте будут все) ||| (first 5000 shown, export will contain all)
Bu siyahıdakı nömrə kameralarda görünəndə proqram onu avtomatik 'QARA SİYAHI' kimi qeyd edir: bazada və Excel-də qırmızı sətirlə, ekranda xəbərdarlıq və səslə, veb axtarışda isə qırmızı işarə ilə. ||| Когда номер из этого списка появляется на камерах, программа автоматически отмечает его как «ЧЁРНЫЙ СПИСОК»: красной строкой в базе и Excel, предупреждением и звуком на экране, красной отметкой в веб-поиске. ||| When a plate from this list appears on the cameras, the program marks it as 'BLACKLIST' automatically: a red row in the database and Excel, a warning and sound on screen, and a red mark in web search.
Oxşar nömrələri də tut (1 simvol fərqli oxunsa da, 'oxşar' kimi qeyd olunur) ||| Ловить и похожие номера (при отличии в 1 символ помечается как «похожий») ||| Also catch similar plates (a 1-character difference is marked as 'similar')
Qara siyahı nömrəsi görünəndə səs siqnalı ver ||| Подавать звуковой сигнал при появлении номера из чёрного списка ||| Play a sound when a blacklisted plate appears
Nömrə 3-10 simvol olmalıdır (hərf və rəqəm), məsələn 90UV660. ||| Номер — 3-10 символов (буквы и цифры), например 90UV660. ||| Plate must be 3-10 characters (letters and digits), e.g. 90UV660.
Video seçin və 'Analizə başla' düyməsini basın. ||| Выберите видео и нажмите «Начать анализ». ||| Select a video and press 'Start analysis'.
Əvvəlcə video faylı seçin. ||| Сначала выберите видеофайл. ||| Select a video file first.
Başlayır... ||| Запуск... ||| Starting...
Kadr addımı və dəqiqlik rəqəm olmalıdır. ||| Шаг кадров и точность должны быть числами. ||| Frame step and accuracy must be numbers.
İxrac üçün nəticə yoxdur. ||| Нет результатов для экспорта. ||| No results to export.
Veb giriş söndürülüb. ||| Веб-доступ выключен. ||| Web access is turned off.
Port 1024-65535 aralığında rəqəm olmalıdır. ||| Порт — число от 1024 до 65535. ||| Port must be a number between 1024 and 65535.
\nDiqqət: hələ istifadəçi yoxdur, giriş mümkün deyil. ||| \nВнимание: пользователей пока нет, вход невозможен. ||| \nWarning: there are no users yet, so login is not possible.
Parol (ən azı 6 simvol): ||| Пароль (минимум 6 символов): ||| Password (at least 6 characters):
Parol ən azı 6 simvol olmalıdır. ||| Пароль — минимум 6 символов. ||| The password must be at least 6 characters.
Parolu təkrar yazın: ||| Повторите пароль: ||| Repeat the password:
Parollar eyni deyil. ||| Пароли не совпадают. ||| Passwords do not match.
İstifadəçi adı 3-32 simvol olmalıdır (hərf, rəqəm, _ . -). ||| Имя пользователя — 3-32 символа (буквы, цифры, _ . -). ||| Username must be 3-32 characters (letters, digits, _ . -).
Bu istifadəçi artıq var. Parolu dəyişmək üçün 'Parolu dəyiş' düyməsini istifadə edin. ||| Такой пользователь уже есть. Для смены пароля нажмите «Сменить пароль». ||| This user already exists. Use 'Change password' to change the password.
Siyahıdan istifadəçini seçin. ||| Выберите пользователя из списка. ||| Select a user from the list.
Parol dəyişdirildi. ||| Пароль изменён. ||| Password changed.
Windows icazə pəncərəsində 'Bəli' seçin. Qayda əlavə olunandan sonra digər kompüterdən yoxlayın. ||| В окне разрешения Windows выберите «Да». После добавления правила проверьте с другого компьютера. ||| Choose 'Yes' in the Windows permission window. After the rule is added, test from another computer.
Telegram bildirişləri ||| Уведомления Telegram ||| Telegram notifications
Bildiriş nömrəsi kamerada görünəndə mesaj Telegram botuna göndərilir (məsələn: «90UV660 giriş etdi»). ||| Когда номер для оповещения появляется на камере, сообщение отправляется в Telegram-бот (например: «90UV660 въехал»). ||| When an alert plate appears on a camera, a message is sent to the Telegram bot (e.g. '90UV660 entered').
Telegram bildirişləri aktiv olsun ||| Включить уведомления Telegram ||| Enable Telegram notifications
Bot Token: ||| Токен бота: ||| Bot Token:
Göstər ||| Показать ||| Show
Chat ID: ||| Chat ID: ||| Chat ID:
Chat ID-ni tap ||| Найти Chat ID ||| Find Chat ID
Bildiriş nömrələri göndərilsin (giriş etdi / çıxış etdi) ||| Отправлять оповещения по номерам (въехал / выехал) ||| Send alert plates (entered / exited)
Qara siyahı nömrələri də göndərilsin ||| Отправлять и номера из чёрного списка ||| Also send blacklist plates
Test mesajı göndər ||| Отправить тестовое сообщение ||| Send test message
Necə qurulur: 1) Telegram-da @BotFather-ə /newbot yazıb bot yaradın və Token-i bura yapışdırın. 2) Öz hesabınızla botun söhbətində /start yazın (qrupa göndərmək istəyirsinizsə, botu qrupa əlavə edib orada bir mesaj yazın). 3) «Chat ID-ni tap» düyməsini basın. 4) «Yadda saxla», sonra «Test mesajı göndər». Token config.json faylında saxlanılır, onu kənar şəxslərə verməyin. Mesaj göndərmək üçün bu kompüterdə internet olmalıdır. ||| Как настроить: 1) В Telegram напишите @BotFather команду /newbot, создайте бота и вставьте сюда токен. 2) Своим аккаунтом напишите /start в чате с ботом (для группы добавьте бота в группу и напишите там сообщение). 3) Нажмите «Найти Chat ID». 4) «Сохранить», затем «Отправить тестовое сообщение». Токен хранится в файле config.json, не передавайте его посторонним. Для отправки сообщений на этом компьютере нужен интернет. ||| How to set up: 1) In Telegram, message @BotFather with /newbot, create a bot and paste the Token here. 2) With your own account, send /start in the bot's chat (for a group, add the bot to the group and write a message there). 3) Press 'Find Chat ID'. 4) 'Save', then 'Send test message'. The token is stored in config.json, do not share it with others. This computer needs internet access to send messages.
Heç bir söhbət tapılmadı.\nTelegram-da botunuzu açıb /start yazın (qrup üçün botu qrupa əlavə edib bir mesaj yazın), sonra yenidən basın. ||| Чаты не найдены.\nОткройте бота в Telegram и напишите /start (для группы добавьте бота в группу и напишите сообщение), затем нажмите снова. ||| No chats found.\nOpen your bot in Telegram and send /start (for a group, add the bot to the group and write a message), then press again.
Chat tapılmadı: əvvəlcə botun söhbətində /start yazın ||| Чат не найден: сначала напишите /start в чате с ботом ||| Chat not found: first send /start in the bot's chat
Bir neçə söhbət tapıldı, birincisi yazıldı:\n ||| Найдено несколько чатов, записан первый:\n ||| Several chats found, the first one was filled in:\n
Telegram ayarları saxlanıldı. ||| Настройки Telegram сохранены. ||| Telegram settings saved.
Əvvəlcə Bot Token yazın ||| Сначала введите токен бота ||| Enter the Bot Token first
Əvvəlcə Bot Token və Chat ID yazın. ||| Сначала введите токен бота и Chat ID. ||| Enter the Bot Token and Chat ID first.
Göndərilir... ||| Отправка... ||| Sending...
Göndərildi ||| Отправлено ||| Sent
Chat ID axtarılır... ||| Поиск Chat ID... ||| Looking for Chat ID...
Hələ mesaj göndərilməyib ||| Сообщения ещё не отправлялись ||| No messages sent yet
Xəta ||| Ошибка ||| Error
Xəta: token və ya Chat ID yazılmayıb ||| Ошибка: токен или Chat ID не указан ||| Error: token or Chat ID is missing
Bildiriş nömrələri: bu siyahıdakı nömrə kamerada görünəndə SƏSLİ ALARM verilir və ayrıca pəncərədə 'giriş etdi' və ya 'çıxış etdi' yazılır. ||| Номера для оповещения: когда номер из этого списка появляется на камере, включается ЗВУКОВАЯ ТРЕВОГА и в отдельном окне пишется «въехал» или «выехал». ||| Alert plates: when a plate from this list appears on a camera, a SOUND ALARM plays and a separate window says 'entered' or 'exited'.
Səs siqnalı ||| Звуковой сигнал ||| Sound alert
Təsdiq edənə qədər təkrarla (maks. 60 san) ||| Повторять до подтверждения (макс. 60 сек) ||| Repeat until acknowledged (max. 60 sec)
Oxşar nömrələri də tut (1 simvol fərqi) ||| Ловить и похожие номера (разница в 1 символ) ||| Also catch similar plates (1-character difference)
Bu sınaq bildirişidir ||| Это тестовое оповещение ||| This is a test alert
Lisenziyanı artır ||| Продлить лицензию ||| Extend license
Lisenziya açarı ||| Лицензионный ключ ||| License key
Lisenziya müddəti bitəndə yeni nömrələr qeydə alınmır (köhnə qeydlərə baxmaq və axtarmaq mümkün qalır). Eyni məlumat veb girişdə də göstərilir və orada da artırmaq olar. ||| Когда срок лицензии истекает, новые номера не записываются (просмотр и поиск старых записей остаётся доступным). Эта информация показана и в веб-доступе, там тоже можно продлить. ||| When the license expires, new plates are not logged (viewing and searching old records remains possible). The same information is shown in web access, where it can also be extended.
Bitmə tarixi ||| Дата окончания ||| Expiry date
Qalan gün ||| Осталось дней ||| Days left
İlk işə salınma ||| Первый запуск ||| First run
Bitmə tarixi: {d} ||| Дата окончания: {d} ||| Expiry date: {d}
Qalan gün: {n} ||| Осталось дней: {n} ||| Days left: {n}
Lisenziya aktivdir. Bitmə tarixi: {d} ({n} gün qalıb) ||| Лицензия активна. Дата окончания: {d} (осталось дней: {n}) ||| License is active. Expiry date: {d} ({n} days left)
Lisenziya aktivdir. Bitmə tarixi: {d} ({n} gün qalıb). Tezliklə bitir, lisenziyanı artırın. ||| Лицензия активна. Дата окончания: {d} (осталось дней: {n}). Скоро истекает, продлите лицензию. ||| License is active. Expiry date: {d} ({n} days left). It expires soon, please extend the license.
Lisenziya: {d} ({n} gün) ||| Лицензия: {d} ({n} дн.) ||| License: {d} ({n} days)
Lisenziya bitib ({d}) ||| Лицензия истекла ({d}) ||| License expired ({d})
Lisenziyanın müddəti {d} tarixində bitib. Nömrə qeydiyyatı dayandırılıb. ||| Срок лицензии истёк {d}. Запись номеров остановлена. ||| The license expired on {d}. Plate logging has been stopped.
Lisenziya faylı pozulub. Lisenziya açarı daxil edin. ||| Файл лицензии повреждён. Введите лицензионный ключ. ||| The license file is corrupted. Enter a license key.
Lisenziya: xəta ||| Лицензия: ошибка ||| License: error
Sistem saatı geri çəkilib. Saatı düzəldin, sonra proqram işləyəcək. ||| Системные часы переведены назад. Исправьте время, после этого программа заработает. ||| The system clock was set back. Fix the time and the program will work.
Lisenziya: saat xətası ||| Лицензия: ошибка часов ||| License: clock error
Lisenziya açarı yanlışdır. ||| Лицензионный ключ неверен. ||| The license key is incorrect.
Çox sayda səhv cəhd. 10 dəqiqə sonra yenidən cəhd edin. ||| Слишком много неверных попыток. Повторите через 10 минут. ||| Too many failed attempts. Try again in 10 minutes.
Lisenziya 1 ay artırıldı. Yeni bitmə tarixi: {d} ||| Лицензия продлена на 1 месяц. Новая дата окончания: {d} ||| License extended by 1 month. New expiry date: {d}
{n} san əvvəl ||| {n} сек назад ||| {n} s ago
{n} dəq əvvəl ||| {n} мин назад ||| {n} min ago
{n} saat əvvəl ||| {n} ч назад ||| {n} h ago
{n} gün əvvəl ||| {n} дн. назад ||| {n} d ago
"""

TR = {}
_TEMPLATES = []
for _line in _TR_SRC.strip("\n").split("\n"):
    _p = [x.replace("\\n", "\n").strip() for x in _line.split(" ||| ")]
    if len(_p) != 3:
        continue
    TR[_p[0]] = (_p[1], _p[2])
    if re.search(r"\{\w+\}", _p[0]):
        _rx = re.sub(r"\\\{(\w+)\\\}", r"(?P<\1>.+?)", re.escape(_p[0]))
        _TEMPLATES.append((re.compile(_rx, re.S), (_p[1], _p[2])))


def set_lang(code):
    global LANG
    LANG = code if code in ("az", "ru", "en") else "az"


def tr(s):
    """Azərbaycanca mətni seçilmiş dilə çevirir (tapılmasa olduğu kimi qaytarır)."""
    if LANG == "az" or not isinstance(s, str) or not s.strip():
        return s
    core = s.strip()
    i = 0 if LANG == "ru" else 1
    v = TR.get(core)
    out = v[i] if v is not None else None
    if out is None:
        for rx, tv in _TEMPLATES:
            m = rx.fullmatch(core)
            if m:
                try:
                    out = tv[i].format(**m.groupdict())
                except Exception:
                    out = None
                break
    if out is None:
        return s
    return s[:len(s) - len(s.lstrip())] + out + s[len(s.rstrip()):]


# tk widget-lərinin sonradan dəyişdirilən mətnləri (config(text=...)) avtomatik tərcümə olunur
_orig_configure = tk.Misc.configure


def _configure_tr(self, cnf=None, **kw):
    if LANG != "az":
        if isinstance(kw.get("text"), str):
            kw["text"] = tr(kw["text"])
        if isinstance(cnf, dict) and isinstance(cnf.get("text"), str):
            cnf = dict(cnf, text=tr(cnf["text"]))
    return _orig_configure(self, cnf, **kw)


tk.Misc.configure = _configure_tr
tk.Misc.config = _configure_tr


def _i18n_pair(obj, attr, cur):
    """(azərbaycanca mənbə, göstərilən) cütünü saxlayır; mətn kənardan dəyişibsə yeni mənbə sayır."""
    rec = getattr(obj, attr, None)
    if rec is None or rec[1] != cur:
        rec = (cur, cur)
    return rec


def i18n_apply(root):
    """Pəncərədəki bütün düymə, yazı, sekmə və cədvəl başlıqlarını seçilmiş dilə çevirir."""
    def walk(w):
        try:
            keys = w.keys()
        except Exception:
            keys = ()
        if "text" in keys:
            try:
                cur = str(w.cget("text"))
            except Exception:
                cur = ""
            if cur:
                src, _ = _i18n_pair(w, "_i18n", cur)
                new = tr(src)
                if new != cur:
                    _orig_configure(w, text=new)
                w._i18n = (src, new)
        if isinstance(w, ttk.Notebook):
            store = w.__dict__.setdefault("_i18n_tabs", {})
            for t in w.tabs():
                cur = w.tab(t, "text")
                rec = store.get(t)
                if rec is None or rec[1] != cur:
                    rec = (cur, cur)
                new = tr(rec[0])
                w.tab(t, text=new)
                store[t] = (rec[0], new)
        if isinstance(w, ttk.Treeview):
            store = w.__dict__.setdefault("_i18n_heads", {})
            for c in w["columns"]:
                cur = w.heading(c, "text")
                rec = store.get(c)
                if rec is None or rec[1] != cur:
                    rec = (cur, cur)
                new = tr(rec[0])
                w.heading(c, text=new)
                store[c] = (rec[0], new)
        if isinstance(w, (tk.Tk, tk.Toplevel)) and w is not root:
            try:
                cur = w.title()
                src, _ = _i18n_pair(w, "_i18n_title", cur)
                new = tr(src)
                w.title(new)
                w._i18n_title = (src, new)
            except Exception:
                pass
        for ch in w.winfo_children():
            walk(ch)
    walk(root)


def _wrap_dialog(fn):
    def inner(title=None, message=None, *a, **kw):
        return fn(tr(title) if isinstance(title, str) else title,
                  tr(message) if isinstance(message, str) else message, *a, **kw)
    return inner


for _n in ("showinfo", "showwarning", "showerror", "askyesno", "askokcancel", "askretrycancel",
           "askyesnocancel", "askquestion"):
    setattr(messagebox, _n, _wrap_dialog(getattr(messagebox, _n)))
simpledialog.askstring = _wrap_dialog(simpledialog.askstring)

DK = {"bg": "#0d1117", "card": "#161b22", "field": "#0d1117", "fg": "#e6edf3", "muted": "#8b949e",
      "border": "#30363d", "btn": "#21262d", "btn_h": "#30363d", "sel": "#1f6feb"}
DK_MUTED = DK["muted"]


def apply_dark_theme(root):
    """Bütün proqram üçün qara fon."""
    c = DK
    root.configure(bg=c["bg"])
    st = ttk.Style(root)
    try:
        st.theme_use("clam")
    except tk.TclError:
        pass
    st.configure(".", background=c["bg"], foreground=c["fg"], fieldbackground=c["field"], bordercolor=c["border"],
                 lightcolor=c["border"], darkcolor=c["border"], troughcolor=c["card"], focuscolor=c["bg"],
                 insertcolor=c["fg"], selectbackground=c["sel"], selectforeground="#ffffff")
    st.configure("TButton", background=c["btn"], foreground=c["fg"], padding=(10, 5), borderwidth=1, relief="flat")
    st.map("TButton", background=[("active", c["btn_h"]), ("pressed", c["sel"])],
           foreground=[("disabled", c["muted"])])
    for w in ("TEntry", "TSpinbox", "TCombobox"):
        st.configure(w, fieldbackground=c["field"], foreground=c["fg"], insertcolor=c["fg"], arrowcolor=c["fg"],
                     bordercolor=c["border"], background=c["btn"])
    st.map("TCombobox", fieldbackground=[("readonly", c["field"])], foreground=[("readonly", c["fg"])],
           selectbackground=[("readonly", c["field"])], selectforeground=[("readonly", c["fg"])])
    st.configure("TNotebook", background=c["bg"], borderwidth=0, tabmargins=(2, 4, 2, 0))
    st.configure("TNotebook.Tab", background=c["card"], foreground=c["muted"], padding=(12, 6), borderwidth=0)
    st.map("TNotebook.Tab", background=[("selected", c["sel"]), ("active", c["btn_h"])],
           foreground=[("selected", "#ffffff"), ("active", c["fg"])])
    st.configure("TLabelframe", background=c["bg"], bordercolor=c["border"])
    st.configure("TLabelframe.Label", background=c["bg"], foreground=c["fg"])
    st.configure("Treeview", background=c["card"], fieldbackground=c["card"], foreground=c["fg"], rowheight=24,
                 bordercolor=c["border"])
    st.map("Treeview", background=[("selected", c["sel"])], foreground=[("selected", "#ffffff")])
    st.configure("Treeview.Heading", background=c["btn"], foreground=c["fg"], relief="flat")
    st.map("Treeview.Heading", background=[("active", c["btn_h"])])
    for w in ("TCheckbutton", "TRadiobutton"):
        st.configure(w, background=c["bg"], foreground=c["fg"], indicatorbackground=c["field"],
                     indicatorforeground=c["fg"])
        st.map(w, background=[("active", c["bg"])], foreground=[("active", c["fg"])],
               indicatorcolor=[("selected", c["sel"]), ("!selected", c["field"])])
    st.configure("Toolbutton", background=c["btn"], foreground=c["fg"], relief="flat", borderwidth=0)
    st.map("Toolbutton", background=[("selected", c["sel"]), ("active", c["btn_h"])],
           foreground=[("selected", "#ffffff")])
    st.configure("TScrollbar", background=c["btn"], troughcolor=c["card"], arrowcolor=c["fg"],
                 bordercolor=c["border"])
    st.configure("TSeparator", background=c["border"])
    root.option_add("*Background", c["bg"])
    root.option_add("*Foreground", c["fg"])
    root.option_add("*Text.Background", c["field"])
    root.option_add("*Text.Foreground", c["fg"])
    root.option_add("*Text.insertBackground", c["fg"])
    root.option_add("*Listbox.Background", c["field"])
    root.option_add("*Listbox.Foreground", c["fg"])
    root.option_add("*Listbox.selectBackground", c["sel"])
    root.option_add("*Listbox.selectForeground", "#ffffff")
    root.option_add("*TCombobox*Listbox.background", c["field"])
    root.option_add("*TCombobox*Listbox.foreground", c["fg"])
    root.option_add("*TCombobox*Listbox.selectBackground", c["sel"])
    root.option_add("*TCombobox*Listbox.selectForeground", "#ffffff")


def lane_groups(cameras, per_row=4):
    """Panel üçün: [(istiqamət, [yol və ya None, ...]), ...]. Yol = eyni 'Yol' adlı ön + arxa kamera cütü.
    'Yol' boşdursa, kamera adından sonundakı 'ön/arxa/front/rear' sözü atılır ('Giriş 1 Ön' -> 'Giriş 1')."""
    groups = []
    for d in ("GİRİŞ", "ÇIXIŞ"):
        lanes = {}
        for c in cameras:
            if c.get("direction") != d:
                continue
            name = (c.get("lane") or "").strip() or re.sub(
                r"[\s\-_(]+(ön|arxa|front|rear|перед|зад)\)?\s*$", "", c["name"], flags=re.I).strip() or c["name"]
            lane = lanes.setdefault(name.lower(), {"name": name, "cams": {}})
            lane["cams"].setdefault(c.get("pos", "front"), c)
        items = list(lanes.values())
        slots = max(per_row, -(-len(items) // per_row) * per_row)
        groups.append((d, items + [None] * (slots - len(items))))
    return groups


def panel_groups(cameras, per_row=6, views=("front",)):
    """Panel üçün: [(mövqe, istiqamət, [kamera və ya None, ...]), ...]. Hər qrup ən azı bir sıra (6 kvadrat) göstərilir."""
    groups = []
    for pos in views:
        for d in ("GİRİŞ", "ÇIXIŞ"):
            items = [c for c in cameras if c.get("direction") == d and c.get("pos", "front") == pos]
            slots = max(per_row, -(-len(items) // per_row) * per_row)
            groups.append((pos, d, items + [None] * (slots - len(items))))
    return groups


def age_text(sec):
    if sec is None:
        return ""
    sec = int(sec)
    if sec < 60:
        return tr(f"{sec} san əvvəl")
    if sec < 3600:
        return tr(f"{sec // 60} dəq əvvəl")
    if sec < 86400:
        return tr(f"{sec // 3600} saat əvvəl")
    return tr(f"{sec // 86400} gün əvvəl")

DIRECTIONS = ["GİRİŞ", "ÇIXIŞ"]

os.makedirs(DATA_DIR, exist_ok=True)
logging.basicConfig(filename=os.path.join(DATA_DIR, "logger.log"), level=logging.INFO,
                    format="%(asctime)s %(levelname)s %(message)s", encoding="utf-8")


# ======================= Konfiqurasiya =======================
def load_config():
    cfg = {"cameras": [], "cooldown": 10, "auto_excel": True,
           "cpu_threads": max(2, (os.cpu_count() or 4) // 2),
           "motion_gate": True, "hw_decode": True,
           "bl_similar": False, "bl_sound": True,
           "notify_sound": True, "notify_repeat": True, "notify_similar": False, "notify_cooldown": 60,
           "tg_enabled": False, "tg_token": "", "tg_chat": "", "tg_notify": True, "tg_blacklist": False,
           "ocr_fps": 6, "cpu_cores": max(2, (os.cpu_count() or 4) - 2),
           "web_enabled": True, "web_port": 8080, "web_users": {}, "lang": "az"}
    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            cfg.update(json.load(f))
    except FileNotFoundError:
        pass
    except Exception as ex:
        logging.error("config oxunmadı: %s", ex)
    return cfg


def save_config(cfg):
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


# ======================= Verilənlər bazası =======================
class Store:
    def __init__(self):
        self.db = sqlite3.connect(os.path.join(DATA_DIR, "nomreler.db"))
        self.db.execute("PRAGMA journal_mode=WAL")
        self.db.execute("PRAGMA synchronous=NORMAL")
        self.db.execute("""CREATE TABLE IF NOT EXISTS log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            tarix TEXT, saat TEXT, kamera TEXT, istiqamet TEXT,
            nomre TEXT, olke TEXT, masin_novu TEXT, deqiqlik TEXT)""")
        cols = {r[1] for r in self.db.execute("PRAGMA table_info(log)")}
        if "qara" not in cols:
            self.db.execute("ALTER TABLE log ADD COLUMN qara INTEGER DEFAULT 0")
        if "qara_sebeb" not in cols:
            self.db.execute("ALTER TABLE log ADD COLUMN qara_sebeb TEXT")
        self.db.execute("UPDATE log SET qara = 0 WHERE qara IS NULL")
        self.db.execute("CREATE TABLE IF NOT EXISTS blacklist (nomre TEXT PRIMARY KEY, sebeb TEXT, tarix TEXT)")
        self.db.execute("CREATE TABLE IF NOT EXISTS notify (nomre TEXT PRIMARY KEY, qeyd TEXT, tarix TEXT)")
        self.db.execute("CREATE TABLE IF NOT EXISTS whitelist (nomre TEXT PRIMARY KEY, ad TEXT, qeyd TEXT, tarix TEXT)")
        self.db.execute("CREATE TABLE IF NOT EXISTS notify_log (id INTEGER PRIMARY KEY AUTOINCREMENT, tarix TEXT, "
                        "saat TEXT, nomre TEXT, istiqamet TEXT, kamera TEXT, qeyd TEXT)")
        if "tip" not in {r[1] for r in self.db.execute("PRAGMA table_info(notify_log)")}:
            self.db.execute("ALTER TABLE notify_log ADD COLUMN tip TEXT DEFAULT 'n'")
        self.db.execute("CREATE TABLE IF NOT EXISTS meta (k TEXT PRIMARY KEY, v TEXT)")
        self.db.execute("CREATE INDEX IF NOT EXISTS ix_qara ON log(qara)")
        self.db.execute("CREATE INDEX IF NOT EXISTS ix_kamera_id ON log(kamera, id)")
        self.db.execute("CREATE INDEX IF NOT EXISTS ix_tarix ON log(tarix)")
        self.db.execute("CREATE INDEX IF NOT EXISTS ix_nomre ON log(nomre)")
        self.db.execute("UPDATE log SET nomre = REPLACE(nomre, '-', '') WHERE nomre LIKE '%-%'")
        self.db.execute("UPDATE log SET olke = 'Səfirlik' WHERE (olke IS NULL OR olke = '') "
                        "AND nomre GLOB '[0-9][0-9][0-9][A-Z][0-9][0-9][0-9]'")
        self.db.execute("UPDATE log SET olke = 'AZE' WHERE olke IS NULL OR olke = ''")
        self.db.commit()

    def add(self, row, qara=0, sebeb=""):
        self.db.execute("INSERT INTO log (tarix,saat,kamera,istiqamet,nomre,olke,masin_novu,deqiqlik,qara,qara_sebeb) "
                        "VALUES (?,?,?,?,?,?,?,?,?,?)", tuple(row[:8]) + (qara, sebeb))
        self.db.commit()

    def search(self, d_from, d_to, plate, direction, only_bl=False, limit=20000):
        sql = ("SELECT tarix,saat,kamera,istiqamet,nomre,olke,masin_novu,deqiqlik,qara,qara_sebeb FROM log "
               "WHERE tarix BETWEEN ? AND ? AND REPLACE(nomre, '-', '') LIKE ?")
        args = [d_from, d_to, f"%{plate.upper().replace('-', '').replace(' ', '')}%"]
        if direction in DIRECTIONS:
            sql += " AND istiqamet = ?"
            args.append(direction)
        if only_bl:
            sql += " AND qara > 0"
        sql += " ORDER BY id DESC LIMIT ?"
        args.append(limit)
        return [r[:8] + (bl_label(r[8]), r[9] or "") for r in self.db.execute(sql, args).fetchall()]

    def last_per_camera(self, names):
        """Hər kamera üçün bazadakı son nömrə (panel proqram yenidən açılanda boş qalmasın)."""
        out = {}
        for name in names:
            r = self.db.execute("SELECT istiqamet, nomre, olke, qara, qara_sebeb, tarix, saat FROM log "
                                "WHERE kamera = ? ORDER BY id DESC LIMIT 1", (name,)).fetchone()
            if r:
                try:
                    ts = datetime.strptime(f"{r[5]} {r[6]}", "%Y-%m-%d %H:%M:%S").timestamp()
                except ValueError:
                    ts = 0.0
                out[name] = {"direction": r[0], "plate": r[1], "country": r[2] or "", "bl": r[3] or 0,
                             "note": r[4] or "", "time": r[6], "ts": ts}
        return out

    # ---- bildiriş nömrələri ----
    def notify_all(self):
        return {n: (q or "") for n, q in self.db.execute("SELECT nomre, qeyd FROM notify")}

    def notify_rows(self):
        return self.db.execute("SELECT nomre, qeyd, tarix FROM notify ORDER BY tarix DESC, nomre").fetchall()

    def notify_add(self, plate, note=""):
        self.db.execute("INSERT OR REPLACE INTO notify (nomre, qeyd, tarix) VALUES (?,?,?)",
                        (plate, note, datetime.now().strftime("%Y-%m-%d %H:%M")))
        self.db.commit()

    def notify_del(self, plate):
        self.db.execute("DELETE FROM notify WHERE nomre = ?", (plate,))
        self.db.commit()

    def notify_log_add(self, tarix, saat, plate, direction, camera, note="", tip="n"):
        cur = self.db.execute("INSERT INTO notify_log (tarix, saat, nomre, istiqamet, kamera, qeyd, tip) "
                              "VALUES (?,?,?,?,?,?,?)", (tarix, saat, plate, direction, camera, note, tip))
        self.db.commit()
        return cur.lastrowid

    def notify_log_recent(self, n=50):
        return self.db.execute("SELECT id, tarix, saat, nomre, istiqamet, kamera, qeyd FROM notify_log "
                               "WHERE COALESCE(tip, 'n') = 'n' ORDER BY id DESC LIMIT ?", (n,)).fetchall()

    def notify_log_feed(self, n=50):
        """Bildiriş paneli üçün: izlənilən nömrələr + qara siyahı hadisələri (son sütun: 'n' və ya 'b')."""
        return self.db.execute("SELECT id, tarix, saat, nomre, istiqamet, kamera, qeyd, COALESCE(tip, 'n') "
                               "FROM notify_log ORDER BY id DESC LIMIT ?", (n,)).fetchall()

    # ---- qara siyahı ----
    def bl_all(self):
        return {n: (r or "") for n, r in self.db.execute("SELECT nomre, sebeb FROM blacklist")}

    def bl_rows(self):
        return self.db.execute("SELECT nomre, sebeb, tarix FROM blacklist ORDER BY tarix DESC, nomre").fetchall()

    def bl_add(self, plate, reason=""):
        self.db.execute("INSERT OR REPLACE INTO blacklist (nomre, sebeb, tarix) VALUES (?,?,?)",
                        (plate, reason, datetime.now().strftime("%Y-%m-%d %H:%M")))
        self.db.commit()

    def bl_del(self, plate):
        self.db.execute("DELETE FROM blacklist WHERE nomre = ?", (plate,))
        self.db.commit()

    def bl_del_many(self, plates):
        self.db.executemany("DELETE FROM blacklist WHERE nomre = ?", [(p,) for p in plates])
        self.db.commit()

    # ---- ağ siyahı (maşın sahibi: ad və soyad) ----
    def wl_all(self):
        return {n: (a or "", q or "") for n, a, q in self.db.execute("SELECT nomre, ad, qeyd FROM whitelist")}

    def wl_rows(self):
        return self.db.execute("SELECT nomre, ad, qeyd, tarix FROM whitelist ORDER BY tarix DESC, nomre").fetchall()

    def wl_add_many(self, rows):
        now = datetime.now().strftime("%Y-%m-%d %H:%M")
        self.db.executemany("INSERT OR REPLACE INTO whitelist (nomre, ad, qeyd, tarix) VALUES (?,?,?,?)",
                            [(p, a, q, now) for p, a, q in rows])
        self.db.commit()

    def wl_del(self, plate):
        self.db.execute("DELETE FROM whitelist WHERE nomre = ?", (plate,))
        self.db.commit()

    def wl_del_many(self, plates):
        self.db.executemany("DELETE FROM whitelist WHERE nomre = ?", [(p,) for p in plates])
        self.db.commit()


# ======================= Excel =======================
RED_FILL = PatternFill("solid", fgColor="FFC7CE")
RED_FONT = Font(bold=True, color="9C0006")


def mark_red(ws):
    """Son əlavə olunan sətri qırmızı rənglə işarələyir (qara siyahı)."""
    for cell in ws[ws.max_row]:
        cell.fill = RED_FILL
        cell.font = RED_FONT


def new_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = "Nömrələr"
    ws.append(HEADERS)
    for col, w in zip("ABCDEFGHIJ", (12, 10, 20, 11, 16, 12, 13, 10, 22, 36)):
        ws.column_dimensions[col].width = w
    return wb, ws


def export_xlsx(path, rows):
    wb, ws = new_workbook()
    for r in rows:
        ws.append(list(r))
        if len(r) > 8 and r[8]:
            mark_red(ws)
    wb.save(path)


def daily_append(row):
    path = os.path.join(DATA_DIR, f"nomreler_{row[0]}.xlsx")
    if os.path.exists(path):
        wb = load_workbook(path)
        ws = wb.active
        if ws.max_column < len(HEADERS):          # köhnə fayl: yeni sütun başlıqlarını əlavə et
            for i, h in enumerate(HEADERS, 1):
                ws.cell(row=1, column=i, value=h)
    else:
        wb, ws = new_workbook()
    ws.append(list(row))
    if len(row) > 8 and row[8]:
        mark_red(ws)
    wb.save(path)


def check_blacklist(bl, plate, fuzzy=False):
    """(növ, siyahıdakı nömrə, səbəb). növ: 0 = yoxdur, 1 = dəqiq uyğunluq, 2 = oxşar (1 simvol fərqi)."""
    p = norm_plate(plate)
    if p in bl:
        return 1, p, bl[p]
    if fuzzy and len(p) >= 5:
        for q, reason in bl.items():
            if len(q) >= 5 and similar(p, q):
                return 2, q, reason
    return 0, "", ""


def bl_event_append(ext, matched, reason, kind):
    """Qara siyahıya düşən hər nömrə ayrıca Excel faylında da toplanır."""
    path = os.path.join(DATA_DIR, "qara_siyahi_tapildi.xlsx")
    if os.path.exists(path):
        wb = load_workbook(path)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Qara siyahı"
        ws.append(BL_EVENT_HEADERS)
        for col, w in zip("ABCDEFGH", (12, 10, 20, 11, 16, 18, 36, 12)):
            ws.column_dimensions[col].width = w
    ws.append([ext[0], ext[1], ext[2], ext[3], ext[4], matched, reason, "Dəqiq" if kind == 1 else "Oxşar"])
    mark_red(ws)
    wb.save(path)


# ======================= Kamera dinləyicisi =======================
def tag(text, name):
    m = re.search(rf"<{name}>(.*?)</{name}>", text, re.S)
    if m:
        return m.group(1).strip()
    m = re.search(rf'"{name}"\s*:\s*"?([^",}}]*)"?', text)
    return m.group(1).strip() if m else ""


def extract_events(buf):
    found = []
    closing = b"</EventNotificationAlert>"
    while True:
        s = buf.find(b"<EventNotificationAlert")
        e = buf.find(closing)
        if s == -1 or e == -1 or e < s:
            break
        end = e + len(closing)
        found.append(buf[s:end].decode("utf-8", "ignore"))
        buf = buf[end:]
    while True:
        s = buf.find(b'{"ipAddress"')
        if s == -1:
            break
        e = buf.find(b"}\r\n", s)
        if e == -1:
            break
        found.append(buf[s:e + 1].decode("utf-8", "ignore"))
        buf = buf[e + 1:]
    if len(buf) > 5_000_000:
        buf = buf[-100_000:]
    return found, buf


def http_hint(code):
    hints = {
        400: "kamera sorğunu qəbul etmədi, bağlantı limiti dolmuş ola bilər",
        403: "bu istifadəçinin icazəsi çatmır; kamerada hesaba uzaqdan hadisə/izləmə icazəsi verin",
        404: "kamera bu funksiyanı (alertStream) dəstəkləmir və ya ISAPI söndürülüb",
        500: "kameranın daxili xətası",
        503: "kamera məşğuldur, eyni anda bağlantı limiti dolub",
    }
    return hints.get(code, "naməlum səbəb")


def test_camera(c):
    """Kameranı addım-addım yoxlayır, nəticəni mətn kimi qaytarır."""
    if c.get("type") == "rtsp":
        return test_rtsp(c)
    base = f"http://{c['ip']}:{c['port']}"
    auth = HTTPDigestAuth(c["user"], c["password"])
    lines = []
    try:
        r = requests.get(base + "/ISAPI/System/deviceInfo", auth=auth, timeout=8)
        if r.status_code == 200:
            model = tag(r.text, "model")
            lines.append(f"1) Kameraya qoşulma və login: OK (model: {model or 'məlum deyil'})")
        elif r.status_code == 401:
            return "Login və ya parol səhvdir (401)."
        else:
            lines.append(f"1) deviceInfo cavabı: HTTP {r.status_code} - {http_hint(r.status_code)}")
    except requests.exceptions.ConnectTimeout:
        return "Kameraya çatmaq olmur (vaxt bitdi). IP ünvanı və şəbəkəni yoxlayın."
    except requests.exceptions.ConnectionError:
        return "Kameraya qoşulmaq olmur. IP ünvanı və portu yoxlayın."
    except Exception as ex:
        return f"Xəta: {ex}"
    try:
        with requests.get(base + "/ISAPI/Event/notification/alertStream", auth=auth,
                          stream=True, timeout=(8, 8)) as r:
            if r.status_code == 200:
                lines.append("2) Hadisə axını (nömrə bildirişləri): OK")
            else:
                lines.append(f"2) Hadisə axını: HTTP {r.status_code} - {http_hint(r.status_code)}")
    except Exception as ex:
        lines.append(f"2) Hadisə axını yoxlanılmadı: {type(ex).__name__}")
    return "\n".join(lines)


class CameraWorker(threading.Thread):
    def __init__(self, cam, out_q, stop, status):
        super().__init__(daemon=True)
        self.cam, self.q, self.stop, self.status = cam, out_q, stop, status

    def run(self):
        cam = self.cam
        name = cam["name"]
        url = f"http://{cam['ip']}:{cam.get('port', 80)}/ISAPI/Event/notification/alertStream"
        auth = HTTPDigestAuth(cam["user"], cam["password"])
        while not self.stop.is_set():
            try:
                self.status[name] = "Qoşulur..."
                with requests.get(url, auth=auth, stream=True, timeout=(10, 90)) as r:
                    if r.status_code == 401:
                        self.status[name] = "İstifadəçi adı / parol səhvdir"
                        logging.error("%s: 401", name)
                        self.stop.wait(15)
                        continue
                    if r.status_code != 200:
                        self.status[name] = f"Kamera rədd etdi: HTTP {r.status_code} ({http_hint(r.status_code)})"
                        logging.error("%s: HTTP %s", name, r.status_code)
                        self.stop.wait(15)
                        continue
                    self.status[name] = "Qoşuldu"
                    logging.info("%s: qoşuldu", name)
                    buf = b""
                    for chunk in r.iter_content(chunk_size=4096):
                        if self.stop.is_set():
                            return
                        if not chunk:
                            continue
                        buf += chunk
                        texts, buf = extract_events(buf)
                        for text in texts:
                            plate = tag(text, "licensePlate").upper()
                            if not plate or plate.lower() == "unknown":
                                continue
                            self.q.put({"camera": name, "direction": cam["direction"],
                                        "plate": normalize_az(plate), "country": plate_country(normalize_az(plate)),
                                        "vtype": tag(text, "vehicleType"),
                                        "conf": tag(text, "confidenceLevel")})
            except Exception as ex:
                self.status[name] = f"Bağlantı yoxdur, təkrar cəhd... ({type(ex).__name__})"
                logging.warning("%s: %s", name, ex)
                self.stop.wait(5)


# ======================= Video (RTSP) + OCR =======================
os.environ.setdefault("OPENCV_FFMPEG_CAPTURE_OPTIONS", "rtsp_transport;tcp")
DEFAULT_RTSP_PATH = "/cam/realmonitor?channel=1&subtype=0"   # Dahua standartı
TYPE_LABELS = {"rtsp": "Video (RTSP + OCR)", "isapi": "Hikvision ANPR (ISAPI)"}
TYPE_CODES = {v: k for k, v in TYPE_LABELS.items()}
POS_LABELS = {"front": "Ön", "rear": "Arxa"}
POS_CODES = {v: k for k, v in POS_LABELS.items()}

# CPU yükünü azaltmaq üçün ayarlar (Ayarlar tabından idarə olunur)
PERF = {"threads": 2, "motion_gate": True, "hw_decode": True, "ocr_fps": 6,
        "cores": 0, "throttle": 1.0, "n_cams": 1}


PERF_PROFILE = "hw-v1"          # ayarlar kompüterə uyğun bir dəfə avtomatik seçilir (bu versiyada ilk açılışda)
ONNX_SESSIONS = []              # hər ONNX modelinin əslində istifadə etdiyi icra provayderləri (CUDA / CPU)
_HW_CACHE = {}


def cpu_topology():
    """Hər fiziki nüvənin məntiqi nüvə nömrələri: [[0, 1], [2, 3], ...] (Hyper-Threading cütləri). Alınmasa None."""
    try:
        import ctypes
        from ctypes import wintypes

        class SLPI(ctypes.Structure):
            _fields_ = [("ProcessorMask", ctypes.c_size_t), ("Relationship", wintypes.DWORD),
                        ("Reserved", ctypes.c_ulonglong * 2)]

        k = ctypes.windll.kernel32
        size = wintypes.DWORD(0)
        k.GetLogicalProcessorInformation(None, ctypes.byref(size))
        n = size.value // ctypes.sizeof(SLPI)
        if n <= 0:
            return None
        buf = (SLPI * n)()
        if not k.GetLogicalProcessorInformation(buf, ctypes.byref(size)):
            return None
        cores = []
        for e in buf:
            if e.Relationship == 0:                      # RelationProcessorCore
                bits = [i for i in range(64) if (e.ProcessorMask >> i) & 1]
                if bits:
                    cores.append(bits)
        return cores or None
    except Exception:
        return None


def pick_logical(n, topo, total):
    """n məntiqi nüvə seçir. Windows-a ən aşağı fiziki nüvə qalır; əvvəlcə hər fiziki nüvənin bir thread-i, sonra
    Hyper-Threading cütləri seçilir (məs. 4 nüvə / 8 thread: 6 -> 3 fiziki nüvə x 2 thread)."""
    topo = [sorted(g) for g in (topo or [[i] for i in range(total)])]
    topo.sort(key=lambda g: g[0])
    reserved = topo[0] if len(topo) > 1 else None
    pool = topo[1:] if reserved else topo
    order = []
    for rank in range(max(len(g) for g in pool)):
        for g in reversed(pool):
            if rank < len(g):
                order.append(g[rank])
    if reserved:
        order += reserved
    return order[:max(1, min(int(n), total))]


def limit_cores(n):
    """Proqramın istifadə edə biləcəyi nüvələrin sayını məhdudlaşdırır. Qalan nüvələr Windows-a və digər
    proqramlara (parking sistemi və s.) qalır, ona görə kompüter yük altında donmur. Hyper-Threading nəzərə alınır."""
    try:
        import ctypes
        total = os.cpu_count() or 1
        if total > 64:      # Windows bir 'prosessor qrupunda' ən çox 64 nüvəni idarə edir; bu halda limit tətbiq olunmur
            logging.info("%s məntiqi nüvə: nüvə limiti tətbiq olunmadı", total)
            return
        n = max(1, min(int(n), total))
        chosen = pick_logical(n, cpu_topology(), total)
        mask = 0
        for i in chosen:
            mask |= 1 << i
        ctypes.windll.kernel32.SetProcessAffinityMask(ctypes.c_void_p(-1), ctypes.c_size_t(mask))
        logging.info("Nüvə limiti: %s / %s (məntiqi nüvələr: %s)", n, total, sorted(chosen))
    except Exception:
        pass


def cpu_name():
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"HARDWARE\DESCRIPTION\System\CentralProcessor\0") as k:
            return re.sub(r"\s+", " ", str(winreg.QueryValueEx(k, "ProcessorNameString")[0])).strip()
    except Exception:
        import platform
        return platform.processor() or "CPU"


def total_ram_gb():
    try:
        import ctypes

        class MS(ctypes.Structure):
            _fields_ = [("dwLength", ctypes.c_ulong), ("dwMemoryLoad", ctypes.c_ulong),
                        ("ullTotalPhys", ctypes.c_ulonglong), ("ullAvailPhys", ctypes.c_ulonglong),
                        ("ullTotalPageFile", ctypes.c_ulonglong), ("ullAvailPageFile", ctypes.c_ulonglong),
                        ("ullTotalVirtual", ctypes.c_ulonglong), ("ullAvailVirtual", ctypes.c_ulonglong),
                        ("sullAvailExtendedVirtual", ctypes.c_ulonglong)]
        st = MS()
        st.dwLength = ctypes.sizeof(MS)
        ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(st))
        return st.ullTotalPhys / 2 ** 30
    except Exception:
        return 0.0


def ort_providers():
    try:
        import onnxruntime as ort
        return list(ort.get_available_providers())
    except Exception:
        return []


def hw_info():
    """Kompüterin xüsusiyyətləri (bir dəfə hesablanır)."""
    if not _HW_CACHE:
        total = os.cpu_count() or 1
        topo = cpu_topology()
        _HW_CACHE.update(cpu=cpu_name(), logical=total, physical=len(topo) if topo else total,
                         ram=total_ram_gb(), cuda="CUDAExecutionProvider" in ort_providers())
    return dict(_HW_CACHE)


def recommend_perf():
    """Bu kompüter üçün tövsiyə olunan ayarlar. Nümunə: i7-3770 (4 nüvə / 8 thread) + 12 GB + GTX 1650 Ti ->
    6 məntiqi nüvə proqrama (Windows-a bir fiziki nüvə qalır); videokart varsa OCR 10 kadr/san, yoxdursa 6."""
    h = hw_info()
    ht = h["logical"] > h["physical"]
    cores = max(2, h["logical"] - (2 if ht else 1))
    if h["cuda"]:
        threads, fps = 2, 10
    else:
        threads, fps = max(2, min(4, h["physical"] - 1)), 6
    return {"cpu_cores": cores, "cpu_threads": threads, "ocr_fps": fps, "motion_gate": True, "hw_decode": True,
            "gpu_ocr": True}


def ocr_status():
    n = len(ONNX_SESSIONS)
    c = sum(1 for p in ONNX_SESSIONS if "CUDAExecutionProvider" in p)
    if n and c == n:
        return "OCR: videokartda (CUDA) işləyir"
    if c:
        return "OCR: qismən videokartda (CUDA), qismən prosessorda"
    if n:
        return "OCR: prosessorda işləyir"
    return "OCR modeli hələ yüklənməyib (kameralar işə düşəndə yüklənir)"


GPU_HINT = ("Videokartdan OCR üçün istifadə etmək (bir dəfə): pip uninstall onnxruntime, sonra pip install "
            "onnxruntime-gpu[cuda,cudnn], sonra proqramı yenidən açın. NVIDIA drayveri güncəl olmalıdır.")


class OcrGate:
    """Eyni anda yalnız məhdud sayda OCR işləsin. Növbə ədalətlidir: slot boşalanda ən uzun müddətdir
    OCR almayan kameraya verilir; köhnələnmiş kadrlar atılır (yük bölgüsü)."""

    def __init__(self, slots=1):
        self.lock = threading.Lock()
        self.free = slots
        self.waiting = {}                      # kamera -> (son OCR vaxtı, son cəhd vaxtı)

    def try_acquire(self, who="", last_ocr=0.0):
        now = time.time()
        with self.lock:
            self.waiting[who] = (last_ocr, now)
            for k in [k for k, (_, t) in self.waiting.items() if now - t > 0.5]:
                del self.waiting[k]            # artıq gözləməyənləri sil
            if self.free <= 0:
                return False
            if min(self.waiting, key=lambda k: self.waiting[k][0]) != who:
                return False                   # növbə başqa kameradadır
            self.free -= 1
            self.waiting.pop(who, None)
            return True

    def release(self):
        with self.lock:
            self.free += 1

    @property
    def busy(self):
        return self.free <= 0


OCR_GATE = OcrGate(1)


class Governor(threading.Thread):
    """Proqramın öz prosessor yükünü izləyir; yük həddi aşanda OCR sürətini avtomatik azaldır,
    yük düşəndə yenidən artırır (kompüter donmasın deyə)."""

    def __init__(self, interval=2.0):
        super().__init__(daemon=True)
        self.interval = interval
        self.load = 0.0
        self.halt = threading.Event()

    def run(self):
        last_c, last_w = time.process_time(), time.time()
        while not self.halt.wait(self.interval):
            c, w = time.process_time(), time.time()
            cores = PERF.get("cores") or (os.cpu_count() or 4)
            self.load = (c - last_c) / max(w - last_w, 1e-6) / cores
            last_c, last_w = c, w
            t = PERF.get("throttle", 1.0)
            if self.load > 0.88:
                t = max(0.15, t * 0.75)
            elif self.load < 0.65:
                t = min(1.0, t * 1.15)
            PERF["throttle"] = t


def apply_perf(cfg):
    total = os.cpu_count() or 4
    try:
        PERF["cores"] = max(1, min(total, int(cfg.get("cpu_cores", max(2, total - 2)))))
    except (ValueError, TypeError):
        PERF["cores"] = max(2, total - 2)
    limit_cores(PERF["cores"])
    try:
        PERF["threads"] = max(1, min(32, int(cfg.get("cpu_threads", 2))))
    except (ValueError, TypeError):
        PERF["threads"] = 2
    try:
        PERF["ocr_fps"] = max(1, min(15, int(cfg.get("ocr_fps", 6))))
    except (ValueError, TypeError):
        PERF["ocr_fps"] = 6
    PERF["motion_gate"] = bool(cfg.get("motion_gate", True))
    PERF["hw_decode"] = bool(cfg.get("hw_decode", True))
    PERF["gpu"] = bool(cfg.get("gpu_ocr", True))


def limit_onnx_threads(n):
    """ONNX Runtime-ın istifadə etdiyi nüvə sayını məhdudlaşdırır (CPU yükünü xeyli azaldır)."""
    try:
        import onnxruntime as ort
        if getattr(ort, "_pl_limited", False):
            return
        base = ort.InferenceSession

        class LimitedSession(base):
            def __init__(self, path_or_bytes, sess_options=None, *args, **kwargs):
                try:
                    so = sess_options if sess_options is not None else ort.SessionOptions()
                    so.intra_op_num_threads = max(1, int(n))
                    so.inter_op_num_threads = 1
                except Exception:
                    so = sess_options
                super().__init__(path_or_bytes, so, *args, **kwargs)
                try:
                    ONNX_SESSIONS.append(tuple(self.get_providers()))
                except Exception:
                    pass

        ort.InferenceSession = LimitedSession
        ort._pl_limited = True
        logging.info("ONNX nüvə limiti: %s", n)
    except Exception as ex:
        logging.warning("ONNX nüvə limiti tətbiq olunmadı: %s", ex)


def lower_priority():
    """Eyni kompüterdə işləyən əsas parking sisteminə üstünlük verilsin deyə prioriteti azaldır."""
    try:
        import ctypes
        k = ctypes.windll.kernel32
        k.SetPriorityClass(k.GetCurrentProcess(), 0x00004000)   # BELOW_NORMAL
    except Exception:
        pass

_alpr = None
_alpr_lock = threading.Lock()


def get_alpr():
    global _alpr
    with _alpr_lock:
        if _alpr is None:
            limit_onnx_threads(PERF["threads"])
            from fast_alpr import ALPR
            import inspect
            try:
                params = set(inspect.signature(ALPR.__init__).parameters)
            except (TypeError, ValueError):
                params = set()

            def options(gpu):
                kw = dict(detector_model="yolo-v9-t-384-license-plate-end2end",
                          ocr_model="global-plates-mobile-vit-v2-model")
                prov = ["CUDAExecutionProvider", "CPUExecutionProvider"] if gpu else ["CPUExecutionProvider"]
                if "detector_providers" in params:
                    kw["detector_providers"] = prov
                if "ocr_device" in params:
                    kw["ocr_device"] = "cuda" if gpu else "cpu"
                elif "ocr_providers" in params:
                    kw["ocr_providers"] = prov
                return kw

            want_gpu = bool(PERF.get("gpu", True)) and "CUDAExecutionProvider" in ort_providers()
            if want_gpu:
                try:
                    import onnxruntime as ort
                    if hasattr(ort, "preload_dlls"):
                        ort.preload_dlls()          # pip ilə gələn CUDA / cuDNN DLL-lərini yükləyir
                except Exception as ex:
                    logging.info("CUDA DLL-ləri əvvəlcədən yüklənmədi: %s", ex)
            try:
                _alpr = ALPR(**options(want_gpu))
            except Exception as ex:
                if not want_gpu:
                    raise
                logging.warning("Videokartla OCR işə düşmədi (%s), prosessora qayıdılır", ex)
                ONNX_SESSIONS.clear()
                _alpr = ALPR(**options(False))
            logging.info("OCR cihazı: %s", ocr_status())
        return _alpr


_DIGIT_FIX = {"O": "0", "Q": "0", "D": "0", "I": "1", "L": "1",
              "Z": "2", "S": "5", "G": "6", "B": "8"}
_ALPHA_FIX = {"0": "O", "1": "I", "2": "Z", "4": "A", "5": "S", "6": "G", "8": "B"}
STD_RE = r"\d{2}[A-Z]{2}\d{3}"        # adi nömrə:      10AB123
DIP_RE = r"\d{3}[A-Z]\d{3}"           # səfirlik (qırmızı): 001D046


def _fix(t, digit_idx, alpha_idx):
    chars = list(t)
    for i in digit_idx:
        chars[i] = _DIGIT_FIX.get(chars[i], chars[i])
    for i in alpha_idx:
        chars[i] = _ALPHA_FIX.get(chars[i], chars[i])
    return "".join(chars)


def normalize_az(text, red=None):
    """Nömrəni tiresiz formata salır və tipik OCR səhvlərini düzəldir.
    red=True  -> lövhə qırmızıdır (səfirlik): 001D046
    red=False -> adi lövhə: 10AB123
    red=None  -> rəng məlum deyil, nömrənin quruluşuna görə qərar verilir."""
    t = re.sub(r"[^A-Z0-9]", "", text.upper())
    if len(t) == 7:
        std = _fix(t, (0, 1, 4, 5, 6), (2, 3))
        dip = _fix(t, (0, 1, 2, 4, 5, 6), (3,))
        std_ok = re.fullmatch(STD_RE, std) is not None
        dip_ok = re.fullmatch(DIP_RE, dip) is not None
        if red is None:
            red = dip_ok and t[2].isdigit() and t[3].isalpha()
        order = [(dip, dip_ok), (std, std_ok)] if red else [(std, std_ok), (dip, dip_ok)]
        for cand, ok in order:
            if ok:
                return cand
    return t


def accept_plate(plate, n_total, avg):
    """Tək və zəif oxunuşlar (yalan ehtimalı) atılır; düzgün formatlı nömrələr üçün tələb yumşaqdır."""
    valid = re.fullmatch(STD_RE, plate) or re.fullmatch(DIP_RE, plate)
    return n_total >= 2 or avg >= 0.90 or (valid is not None and avg >= 0.80)


# "Ölkə" sütununa yazılan qeydlər (istəsəniz mətnləri burada dəyişə bilərsiniz)
LABEL_STD = "AZE"
LABEL_EMBASSY = "Səfirlik"          # qırmızı lövhə
LABEL_TAXI = "Taxi London"          # göy lövhə

_KIND_HINT = {}                     # nömrə -> (qeyd, vaxt): lövhənin rəngindən müəyyən edilib
_HINT_TTL = 600


def remember_kind(plate, label):
    if len(_KIND_HINT) > 1000:
        _KIND_HINT.clear()
    _KIND_HINT[plate] = (label, time.time())


def plate_country(plate):
    """Lövhənin rənginə və formatına görə 'Ölkə' qeydi:
    qırmızı -> Səfirlik, göy -> Taxi London, qalanları -> AZE."""
    hint = _KIND_HINT.get(plate)
    if hint and time.time() - hint[1] < _HINT_TTL:
        return hint[0]
    return LABEL_EMBASSY if re.fullmatch(DIP_RE, plate) else LABEL_STD


def color_ratios(frame, box):
    """Lövhənin (qırmızı, göy) rəngli hissəsinin payı (0-1). Rəng məlumatı yoxdursa (gecə/IR) None."""
    try:
        import numpy as np
        if box is None:
            return None
        h, w = frame.shape[:2]
        x1, y1, x2, y2 = box
        x1, y1, x2, y2 = max(0, x1), max(0, y1), min(w, x2), min(h, y2)
        if x2 - x1 < 8 or y2 - y1 < 4:
            return None
        small = frame[::8, ::8].astype(np.int16)
        if float((small.max(axis=2) - small.min(axis=2)).mean()) < 12:
            return None                      # qara-ağ görüntü, rəngə güvənmək olmaz
        crop = frame[y1:y2, x1:x2].astype(np.int16)
        b, g, r = crop[..., 0], crop[..., 1], crop[..., 2]
        red = (r > 110) & (r > g * 1.7) & (r > b * 1.7)
        blue = (b > 90) & (b > g * 1.4) & (b > r * 1.8)
        return float(red.mean()), float(blue.mean())
    except Exception:
        return None


def red_ratio(frame, box):
    ratios = color_ratios(frame, box)
    return None if ratios is None else ratios[0]


def read_plates_boxes(frame):
    """Kadrdakı nömrələri [(nömrə, dəqiqlik 0-1, (x1,y1,x2,y2) və ya None), ...] kimi qaytarır."""
    alpr = get_alpr()
    with _alpr_lock:
        results = alpr.predict(frame)
    out = []
    for r in results:
        if r.ocr is None:
            continue
        conf = r.ocr.confidence
        try:
            conf = float(sum(conf) / len(conf))
        except TypeError:
            conf = float(conf)
        except ZeroDivisionError:
            conf = 0.0
        try:
            bb = r.detection.bounding_box
            box = (int(bb.x1), int(bb.y1), int(bb.x2), int(bb.y2))
        except Exception:
            box = None
        ratios = color_ratios(frame, box)
        red = blue = None
        if ratios is not None:
            red = ratios[0] >= 0.20
            # adi nömrələrdəki dar göy zolaq (~10-15%) göy lövhə sayılmasın deyə hədd yüksəkdir
            blue = (not red) and ratios[1] >= 0.35
        plate = normalize_az(r.ocr.text, red)
        if len(plate) < 4:
            continue
        if red:
            remember_kind(plate, LABEL_EMBASSY)
        elif blue:
            remember_kind(plate, LABEL_TAXI)
        out.append((plate, conf, box))
    return out


def read_plates(frame):
    """Kadrdakı nömrələri [(nömrə, dəqiqlik 0-1), ...] kimi qaytarır."""
    return [(p, c) for p, c, _ in read_plates_boxes(frame)]


def build_rtsp_url(c):
    path = c.get("rtsp_path") or DEFAULT_RTSP_PATH
    if not path.startswith("/"):
        path = "/" + path
    return (f"rtsp://{quote(c['user'], safe='')}:{quote(c['password'], safe='')}"
            f"@{c['ip']}:{c.get('port', 554)}{path}")


def open_capture(cv2, url):
    params = [cv2.CAP_PROP_OPEN_TIMEOUT_MSEC, 8000, cv2.CAP_PROP_READ_TIMEOUT_MSEC, 8000]
    if PERF.get("hw_decode") and hasattr(cv2, "CAP_PROP_HW_ACCELERATION"):
        params += [cv2.CAP_PROP_HW_ACCELERATION, cv2.VIDEO_ACCELERATION_ANY]   # videokart ilə dekodlama
    try:
        return cv2.VideoCapture(url, cv2.CAP_FFMPEG, params)
    except Exception:
        return cv2.VideoCapture(url, cv2.CAP_FFMPEG)


def parse_zone(text):
    """'sol,yuxarı,sağ,aşağı' (faizlə, 0-100) -> (x1,y1,x2,y2) 0-1 aralığında; səhvdirsə None."""
    try:
        a = [float(x) for x in str(text if text not in (None, "") else "0,0,100,100").replace(";", ",").split(",")]
    except ValueError:
        return None
    if len(a) != 4:
        return None
    x1, y1, x2, y2 = [max(0.0, min(100.0, v)) / 100.0 for v in a]
    if x2 - x1 < 0.1 or y2 - y1 < 0.1:
        return None
    return x1, y1, x2, y2


def crop_zone(frame, zone):
    """Kadrın yalnız seçilmiş zonasını qaytarır (həm sürətləndirir, həm lövhəni böyük göstərir)."""
    if not zone or zone == (0.0, 0.0, 1.0, 1.0):
        return frame
    h, w = frame.shape[:2]
    return frame[int(h * zone[1]):int(h * zone[3]), int(w * zone[0]):int(w * zone[2])].copy()


def stream_info(cv2, cap):
    """Axının ölçüsü, kodek və kadr sürəti, məs. '2688x1520 H.265 25fps'."""
    try:
        w, h = int(cap.get(cv2.CAP_PROP_FRAME_WIDTH)), int(cap.get(cv2.CAP_PROP_FRAME_HEIGHT))
        fps = cap.get(cv2.CAP_PROP_FPS)
        fc = int(cap.get(cv2.CAP_PROP_FOURCC))
        code = "".join(chr((fc >> (8 * i)) & 0xFF) for i in range(4)).strip("\x00 ").upper()
        codec = {"H264": "H.264", "AVC1": "H.264", "X264": "H.264",
                 "HEVC": "H.265", "HEV1": "H.265", "HVC1": "H.265", "H265": "H.265"}.get(code, "")
        parts = [f"{w}x{h}" if w and h else "", codec, f"{fps:.0f}fps" if 1 <= fps <= 120 else ""]
        return " ".join(x for x in parts if x)
    except Exception:
        return ""


LAST_SNAPSHOT = {"path": ""}


def save_snapshot(cv2, frame, zone=None):
    """Kadrı 10%-lik şəbəkə ilə saxlayır ki, zonanı faizlə müəyyən etmək asan olsun."""
    img = frame.copy()
    h, w = img.shape[:2]
    t = max(1, w // 1000)
    for i in range(1, 10):
        x, y = int(w * i / 10), int(h * i / 10)
        cv2.line(img, (x, 0), (x, h), (255, 255, 255), t)
        cv2.line(img, (0, y), (w, y), (255, 255, 255), t)
        cv2.putText(img, f"{i * 10}%", (x + 6, 34 * t), cv2.FONT_HERSHEY_SIMPLEX, 0.9 * t, (0, 255, 255), 2 * t)
        cv2.putText(img, f"{i * 10}%", (6, y - 8), cv2.FONT_HERSHEY_SIMPLEX, 0.9 * t, (0, 255, 255), 2 * t)
    if zone:
        cv2.rectangle(img, (int(w * zone[0]), int(h * zone[1])), (int(w * zone[2]), int(h * zone[3])),
                      (0, 200, 0), 4 * t)
    if w > 1600:
        img = cv2.resize(img, (1600, int(h * 1600 / w)))
    ok, buf = cv2.imencode(".jpg", img, [cv2.IMWRITE_JPEG_QUALITY, 85])
    if not ok:
        return ""
    path = os.path.join(DATA_DIR, "kamera_kadri.jpg")
    with open(path, "wb") as f:
        f.write(buf.tobytes())
    LAST_SNAPSHOT["path"] = path
    return path


def scene_changed(frame, bg):
    """Kadrda hərəkət varmı? Yavaş yenilənən fon modeli ilə müqayisə edir (yavaş maşınları da tutur).
    (hərəkət, yeni fon) qaytarır."""
    import numpy as np
    sub = frame[::6, ::6].mean(axis=2)
    h, w = sub.shape
    h, w = h - h % 2, w - w % 2
    small = sub[:h, :w].reshape(h // 2, 2, w // 2, 2).mean(axis=(1, 3)).astype(np.float32)
    if bg is None or bg.shape != small.shape:
        return True, small
    changed = float((np.abs(small - bg) > 14).mean())
    return changed > 0.0015, bg * 0.85 + small * 0.15


def test_rtsp(c):
    port = int(c.get("port") or 554)
    try:
        socket.create_connection((c["ip"], port), timeout=6).close()
    except OSError:
        return (f"Kameraya çatmaq olmur ({c['ip']}:{port}).\n"
                "IP ünvanını, RTSP portunu (adətən 554) və şəbəkəni yoxlayın.")
    try:
        import cv2
    except Exception as ex:
        return f"OpenCV modulu yoxdur: {ex}"
    cap = open_capture(cv2, build_rtsp_url(c))
    if not cap.isOpened():
        cap.release()
        return ("Port açıqdır, amma video açılmadı: istifadəçi/parol və ya RTSP yolu səhvdir.\n"
                "Dahua yolu: /cam/realmonitor?channel=1&subtype=0\n"
                "Hikvision yolu: /Streaming/Channels/101")
    ok, frame = cap.read()
    info = stream_info(cv2, cap)
    cap.release()
    if not ok or frame is None:
        return "Video açıldı, amma kadr alınmadı."
    h, w = frame.shape[:2]
    lines = [f"1) Video axını: OK ({w}x{h})" + (f" • {info}" if info else "")]
    if "H.265" in info:
        lines.append("   Diqqət: H.265 axınını köhnə videokartlar (məs. Intel HD 4000) aparatla aça bilmir, "
                     "prosessor yüklənir. Kamerada alt axını H.264 edib RTSP yolunda subtype=1 yazmaq yükü xeyli azaldır.")
    zone = parse_zone(c.get("zone"))
    snap = ""
    try:
        snap = save_snapshot(cv2, frame, zone)
    except Exception:
        logging.exception("snapshot saxlanmadı")
    try:
        plates = read_plates(crop_zone(frame, zone))
        if plates:
            lines.append("2) OCR: bu kadrda nömrə oxundu: " +
                         ", ".join(f"{p} ({cf:.0%})" for p, cf in plates))
        else:
            lines.append("2) OCR modeli işləyir, amma bu kadrda nömrə yoxdur (maşın kadrda olmaya bilər).")
    except Exception as ex:
        logging.exception("test_rtsp: OCR xətası")
        lines.append(f"2) OCR modeli yüklənmədi: {type(ex).__name__}: {str(ex)[:200]}\n"
                     "   (İlk dəfə internet lazımdır. Ətraflı: parking_log\\logger.log)")
    if snap:
        lines.append("3) Kadr nümunəsi 10%-lik şəbəkə ilə saxlandı (zonanı seçmək üçün). Şəkil ayrıca açılacaq.")
    return "\n".join(lines)


def similar(a, b):
    """İki nömrə eynidirsə və ya yalnız 1 simvol fərqlidirsə (OCR titrəməsi) True."""
    if a == b:
        return True
    if abs(len(a) - len(b)) > 1:
        return False
    if len(a) == len(b):
        return sum(x != y for x, y in zip(a, b)) <= 1
    if len(a) > len(b):
        a, b = b, a
    return any(a == b[:i] + b[i + 1:] for i in range(len(b)))


class RtspWorker(threading.Thread):
    MIN_CONF = 0.75        # bundan aşağı dəqiqlikli oxunuşlar nəzərə alınmır
    MAX_FPS = 10           # OCR-ın maksimum sürəti (kadr/san); əslində CPU-dan asılıdır
    IDLE_TICK = 0.2        # boş vaxtda hərəkət yoxlamasının aralığı (san)
    IDLE_OCR = 1.0         # boş vaxtda OCR-ın ən azı bu aralıqla yoxlaması (san)
    info = ""

    def __init__(self, cam, out_q, stop, status):
        super().__init__(daemon=True)
        self.cam, self.q, self.stop, self.status = cam, out_q, stop, status

    def run(self):
        name = self.cam["name"]
        try:
            import cv2
        except Exception as ex:
            self.status[name] = f"OpenCV modulu yoxdur ({ex})"
            return
        while not self.stop.is_set():
            self.status[name] = "OCR modeli yüklənir (ilk dəfə internet lazımdır)..."
            try:
                get_alpr()
                break
            except Exception as ex:
                self.status[name] = f"OCR modeli yüklənmədi: {type(ex).__name__}: {str(ex)[:150]}"
                logging.exception("%s: OCR modeli yüklənmədi", name)
                self.stop.wait(30)
        if self.stop.is_set():
            return
        url = build_rtsp_url(self.cam)
        while not self.stop.is_set():
            self.status[name] = "Videoya qoşulur..."
            cap = open_capture(cv2, url)
            if not cap.isOpened():
                cap.release()
                self.status[name] = "Videoya qoşulmaq olmur (parol/IP/RTSP yolu), təkrar cəhd..."
                self.stop.wait(5)
                continue
            self.info = stream_info(cv2, cap)
            self.status[name] = "Qoşuldu (video + OCR)" + (f" • {self.info}" if self.info else "")
            logging.info("%s: video qoşuldu %s", name, self.info)
            try:
                self.process(cap)
            except Exception as ex:
                logging.error("%s: %s", name, ex)
            cap.release()
            if not self.stop.is_set():
                self.status[name] = "Video kəsildi, təkrar cəhd..."
                self.stop.wait(5)

    def process(self, cap):
        """Bu thread videonu fasiləsiz alır (geriləmə yaranmır); ayrıca OCR thread-i
        həmişə ən son kadrı analiz edir."""
        try:
            import cv2
            cv2.setNumThreads(PERF["threads"])
        except Exception:
            pass
        self.slot = None
        self.want = threading.Event()
        self.have = threading.Event()
        self.done = threading.Event()
        ocr = threading.Thread(target=self.ocr_loop, daemon=True)
        ocr.start()
        fails = 0
        try:
            while not self.stop.is_set() and ocr.is_alive():
                if not cap.grab():
                    fails += 1
                    if fails > 30:
                        break
                    time.sleep(0.1)
                    continue
                fails = 0
                if self.want.is_set():          # OCR yeni kadr gözləyir
                    ok, frame = cap.retrieve()
                    if ok:
                        self.slot = frame
                        self.want.clear()
                        self.have.set()
        finally:
            self.done.set()
            ocr.join(timeout=15)

    def ocr_loop(self):
        name = self.cam["name"]
        zone = parse_zone(self.cam.get("zone"))      # yalnız seçilmiş zona analiz olunur
        tracks, bg = [], None
        last_motion, last_ocr, last_status, ocr_ms, last_req = 0.0, 0.0, 0.0, 0.0, 0.0
        try:
            while not (self.stop.is_set() or self.done.is_set()):
                now0 = time.time()
                self.flush_old(tracks, now0)
                recent = any(now0 - t["last"] < 0.7 for t in tracks)      # lövhə hazırda görünür
                # OCR məşğuldursa lazımsız kadr almırıq (kadr almaq da prosessor yeyir)
                if OCR_GATE.busy and now0 - last_req < (0.1 if recent else 0.25):
                    self.stop.wait(0.03)
                    continue
                last_req = now0
                self.have.clear()
                self.want.set()
                if not self.have.wait(1.0):
                    continue
                frame = crop_zone(self.slot, zone)
                now = time.time()
                active = True
                if PERF.get("motion_gate", True):
                    try:
                        moved, bg = scene_changed(frame, bg)
                    except Exception:
                        moved = True
                    if moved:
                        last_motion = now
                    active = moved or recent or now - last_motion < 1.5
                    if not active and now - last_ocr < self.IDLE_OCR:
                        self.stop.wait(self.idle_tick())
                        continue
                if not OCR_GATE.try_acquire(name, last_ocr):      # növbə başqasındadır: bu kadr atılır
                    self.stop.wait(0.03)
                    continue
                last_ocr = now
                t0 = time.time()
                try:
                    found = read_plates(frame)
                except Exception as ex:
                    logging.error("OCR xətası: %s", ex)
                    self.stop.wait(0.3)
                    continue
                finally:
                    OCR_GATE.release()
                dt = time.time() - t0
                ocr_ms = dt * 1000 if ocr_ms == 0 else ocr_ms * 0.8 + dt * 1000 * 0.2
                now = time.time()
                used = set()            # eyni kadrdakı iki lövhə bir maşın sayılmasın
                for plate, conf in found:
                    if conf < self.MIN_CONF:
                        continue
                    idx = None
                    for i, t in enumerate(tracks):
                        if i not in used and any(similar(plate, q) for q in t["cands"]):
                            idx = i
                            break
                    if idx is None:
                        tracks.append({"cands": {}, "first": now, "last": now})
                        idx = len(tracks) - 1
                    used.add(idx)
                    t = tracks[idx]
                    c = t["cands"].setdefault(plate, [0, 0.0])
                    c[0] += 1
                    c[1] += conf
                    t["last"] = now
                if now - last_status > 3 and str(self.status.get(name, "")).startswith("Qoşuldu"):
                    last_status = now
                    self.status[name] = ("Qoşuldu (video + OCR)" + (f" • {self.info}" if self.info else "") +
                                         f" • OCR: {ocr_ms:.0f} ms/kadr • {'aktiv' if active else 'gözləyir'}")
                gap = 1.0 / max(0.5, PERF.get("ocr_fps", 6) * PERF.get("throttle", 1.0))
                if dt < gap:
                    self.stop.wait(gap - dt)
        except Exception:
            logging.exception("%s: OCR thread xətası", name)
        finally:
            self.flush_all(tracks)

    def idle_tick(self):
        """Boş vaxtda hərəkət yoxlamasının aralığı: kameraların sayı artdıqca və yük çoxaldıqca seyrəkləşir."""
        base = max(self.IDLE_TICK, 0.04 * PERF.get("n_cams", 1))
        return min(2.0, base / max(PERF.get("throttle", 1.0), 0.25))

    def flush_old(self, tracks, now):
        for t in list(tracks):
            if now - t["last"] > 1.5 or now - t["first"] > 20:
                self.emit(t)
                tracks.remove(t)

    def flush_all(self, tracks):
        for t in tracks:
            self.emit(t)
        tracks.clear()

    def emit(self, t):
        if not t["cands"]:
            return
        n_total = sum(c[0] for c in t["cands"].values())
        plate, (n, total) = max(t["cands"].items(), key=lambda kv: kv[1][1])
        avg = total / n
        if not accept_plate(plate, n_total, avg):
            return
        self.q.put({"camera": self.cam["name"], "direction": self.cam["direction"],
                    "plate": plate, "country": plate_country(plate), "vtype": "", "conf": f"{avg:.0%}"})


# ======================= Video fayldan nömrə oxuma =======================
def fmt_vt(sec):
    sec = int(sec)
    return f"{sec // 3600:02d}:{sec % 3600 // 60:02d}:{sec % 60:02d}"


def annotate_jpg(cv2, frame, box, plate):
    """Nömrəni çərçivəyə alıb kadrı JPEG baytlarına çevirir."""
    img = frame.copy()
    if box:
        cv2.rectangle(img, (box[0], box[1]), (box[2], box[3]), (0, 255, 0), 3)
        cv2.putText(img, plate, (box[0], max(30, box[1] - 10)),
                    cv2.FONT_HERSHEY_SIMPLEX, 1.2, (0, 255, 0), 3)
    h, w = img.shape[:2]
    if w > 1600:
        img = cv2.resize(img, (1600, int(h * 1600 / w)))
    ok, buf = cv2.imencode(".jpg", img, [cv2.IMWRITE_JPEG_QUALITY, 85])
    return buf.tobytes() if ok else None


def analyze_video(path, step, min_conf, save_dir, stop, q):
    """Video faylı kadr-kadr analiz edib nəticələri q növbəsinə göndərir."""
    try:
        import cv2
    except Exception as ex:
        q.put(("error", f"OpenCV modulu yoxdur: {ex}"))
        return
    cap = cv2.VideoCapture(path)
    if not cap.isOpened():
        q.put(("error", "Video faylı açılmadı (format dəstəklənmir və ya fayl zədəlidir)."))
        return
    fps = cap.get(cv2.CAP_PROP_FPS) or 25.0
    if fps < 1 or fps > 240:
        fps = 25.0
    total = int(cap.get(cv2.CAP_PROP_FRAME_COUNT) or 0)

    q.put(("status", "OCR modeli yüklənir (ilk dəfə internet lazımdır)..."))
    try:
        get_alpr()
    except Exception as ex:
        logging.exception("video: OCR modeli yüklənmədi")
        cap.release()
        q.put(("error", f"OCR modeli yüklənmədi: {type(ex).__name__}: {str(ex)[:150]}"))
        return

    gap = max(1.5, 3.0 * step / fps)       # maşının kadrdan çıxdığını bildirən fasilə (video saniyəsi)
    tracks, state = [], {"num": 0}
    if save_dir:
        os.makedirs(save_dir, exist_ok=True)

    def finish(tr):
        if not tr["cands"]:
            return
        n_total = sum(c[0] for c in tr["cands"].values())
        plate, (n, tot) = max(tr["cands"].items(), key=lambda kv: kv[1][1])
        avg = tot / n
        if not accept_plate(plate, n_total, avg):
            return
        state["num"] += 1
        img_path = ""
        if save_dir and tr["jpg"]:
            img_path = os.path.join(save_dir, f"{state['num']:03d}_{plate}.jpg")
            try:
                with open(img_path, "wb") as f:
                    f.write(tr["jpg"])
            except OSError:
                img_path = ""
        q.put(("plate", (state["num"], plate, plate_country(plate), fmt_vt(tr["first"]),
                         f"{avg:.0%}", n_total, img_path)))

    idx, analyzed, t0, last_prog = -1, 0, time.time(), 0.0
    try:
        while not stop.is_set():
            if not cap.grab():
                break
            idx += 1
            vt = idx / fps
            for tr in list(tracks):
                if vt - tr["last"] > gap or vt - tr["first"] > 30:
                    finish(tr)
                    tracks.remove(tr)
            if idx % step:
                continue
            ok, frame = cap.retrieve()
            if not ok:
                continue
            analyzed += 1
            try:
                found = read_plates_boxes(frame)
            except Exception as ex:
                logging.error("video OCR xətası: %s", ex)
                continue
            used = set()
            for plate, conf, box in found:
                if conf < min_conf:
                    continue
                j = None
                for i, t in enumerate(tracks):
                    if i not in used and any(similar(plate, x) for x in t["cands"]):
                        j = i
                        break
                if j is None:
                    tracks.append({"cands": {}, "first": vt, "last": vt, "best": 0.0, "jpg": None})
                    j = len(tracks) - 1
                used.add(j)
                t = tracks[j]
                c = t["cands"].setdefault(plate, [0, 0.0])
                c[0] += 1
                c[1] += conf
                t["last"] = vt
                if conf > t["best"]:
                    t["best"] = conf
                    t["jpg"] = annotate_jpg(cv2, frame, box, plate) if save_dir else None
            now = time.time()
            if now - last_prog > 0.5:
                last_prog = now
                rate = analyzed / max(now - t0, 1e-6)
                eta = (total - idx) / step / rate if total and rate else 0
                q.put(("progress", idx, total, state["num"], eta))
        for tr in tracks:
            finish(tr)
    except Exception as ex:
        logging.exception("video analiz xətası")
        cap.release()
        q.put(("error", f"Analiz xətası: {type(ex).__name__}: {str(ex)[:150]}"))
        return
    cap.release()
    q.put(("done", ("Dayandırıldı" if stop.is_set() else "Analiz tamamlandı") +
           f". Tapılan nömrə: {state['num']}"))


# ======================= Veb server (digər kompüterlərdən axtarış) =======================
WEB_HEADERS = ["Tarix", "Saat", "Kamera", "İstiqamət", "Nömrə", "Ölkə", "Dəqiqlik", "Qara siyahı"]
WEB_PER_PAGE = 100
SESSION_TTL = 12 * 3600

WEB_CSS = """
:root{--bg:#f4f6f9;--card:#fff;--text:#1c2430;--muted:#5d6978;--line:#dfe3ea;--accent:#0b5fff;--btn-text:#fff;--in:#1a7f37;--out:#b42318;--chip-red:#fde8e6;--chip-blue:#e3edff}
@media (prefers-color-scheme:dark){:root{--bg:#11151b;--card:#1a2029;--text:#e7eaf0;--muted:#9aa6b5;--line:#2b3440;--accent:#6ea2ff;--btn-text:#0b1220;--in:#4cc77a;--out:#ff7b70;--chip-red:#4a1f1c;--chip-blue:#1d2f52}}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--text);font:15px/1.5 system-ui,"Segoe UI",Arial,sans-serif}
header{display:flex;justify-content:space-between;align-items:center;gap:12px;padding:12px 20px;background:var(--card);border-bottom:1px solid var(--line)}
header h1{font-size:17px;margin:0}
header form{display:flex;align-items:center;gap:10px;margin:0;color:var(--muted)}
main{max-width:1200px;margin:0 auto;padding:18px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:16px;margin-bottom:16px}
form.filters{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px;align-items:end}
label{display:block;font-size:13px;color:var(--muted);margin-bottom:4px}
input,select{width:100%;padding:8px 10px;border:1px solid var(--line);border-radius:7px;background:var(--bg);color:var(--text);font:inherit}
button{padding:9px 16px;border:1px solid var(--accent);border-radius:7px;background:var(--accent);color:var(--btn-text);font:inherit;cursor:pointer}
button.secondary{background:transparent;color:var(--accent)}
.actions{display:flex;gap:8px;flex-wrap:wrap}
.sum{display:flex;gap:20px;flex-wrap:wrap;color:var(--muted);margin-bottom:10px}
.sum b{color:var(--text)}
.tw{overflow-x:auto}
table{border-collapse:collapse;width:100%}
th,td{text-align:left;padding:8px 10px;border-bottom:1px solid var(--line);white-space:nowrap}
th{font-size:13px;color:var(--muted);font-weight:600}
td.plate{font-weight:700;letter-spacing:1px}
.in{color:var(--in);font-weight:600}.out{color:var(--out);font-weight:600}
.chip{padding:2px 8px;border-radius:10px;font-size:13px}
.chip.red{background:var(--chip-red);color:var(--out)}.chip.blue{background:var(--chip-blue);color:var(--accent)}
.pager{display:flex;gap:10px;align-items:center;margin-top:12px;flex-wrap:wrap}
.pager a{color:var(--accent);text-decoration:none;padding:5px 10px;border:1px solid var(--line);border-radius:7px}
.err{color:var(--out);margin:0 0 10px}
.login{max-width:360px;margin:12vh auto}
.login input{margin-bottom:12px}
.muted{color:var(--muted)}
.brand{display:flex;align-items:center;gap:10px}
.brand span{display:flex;flex-direction:column;line-height:1.15}
.brand small{font-size:12px;font-weight:400;color:var(--muted)}
.foot{text-align:center;color:var(--muted);font-size:13px;padding:20px}
tr.bl td{background:var(--chip-red)}
.bl-badge{background:var(--out);color:#fff;padding:2px 8px;border-radius:10px;font-size:12px;font-weight:700}
.bl-note{color:var(--out);font-size:13px;margin-left:6px}
.sum .bad b{color:var(--out)}
.nav{display:flex;gap:6px}
.nav a{padding:6px 14px;border-radius:7px;color:var(--muted);text-decoration:none;font-weight:600}
.nav a.on{background:var(--chip-blue);color:var(--accent)}
main.wide{max-width:2200px}
.live-status{text-align:right;font-size:13px;margin-bottom:4px}
.live.ok{color:var(--in)}.live.bad{color:var(--out)}
.pgroup h2{font-size:16px;margin:16px 0 10px;display:flex;align-items:center;gap:8px}
.pgroup h2 small{color:var(--muted);font-weight:400}
.dot{width:12px;height:12px;border-radius:50%;display:inline-block}
.dot.in{background:var(--in)}.dot.out{background:var(--accent)}
.pgrid{display:grid;grid-template-columns:repeat(6,minmax(0,1fr));gap:10px}
@media(max-width:900px){.pgrid{grid-template-columns:repeat(3,minmax(0,1fr))}}
@media(max-width:520px){.pgrid{grid-template-columns:repeat(2,minmax(0,1fr))}}
.tile{aspect-ratio:1/1.12;container-type:inline-size;background:var(--card);border:1px solid var(--line);border-top:6px solid var(--line);border-radius:12px;padding:6px 8px;display:flex;flex-direction:column;gap:2px;overflow:hidden}
.tile.in{border-top-color:var(--in)}.tile.out{border-top-color:var(--accent)}
.tile.fresh{box-shadow:0 0 0 3px var(--accent)}.tile.in.fresh{box-shadow:0 0 0 3px var(--in)}
.tile.empty{border-style:dashed;opacity:.55}
.t-head{display:flex;justify-content:space-between;align-items:baseline;gap:6px}
.t-name{font-size:13px;font-size:clamp(10px,8cqw,15px);font-weight:700;color:var(--text);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.t-dir{font-size:9px;font-size:clamp(8px,5.5cqw,11px);font-weight:700;color:var(--in);white-space:nowrap}.t-dir.out{color:var(--accent)}
.cam{flex:1;min-height:0;display:flex;flex-direction:column;justify-content:center;gap:1px}
.cam-l{font-size:9px;font-size:clamp(8px,5.5cqw,11px);font-weight:700;color:var(--muted);letter-spacing:.5px}
.v-front .cam.rear,.v-rear .cam.front{display:none}
.plate{align-self:center;max-width:100%;box-sizing:border-box;background:#fff;color:#111;border:2px solid #111;border-radius:6px;padding:2px 6px;text-align:center;white-space:nowrap;overflow:hidden;font:700 15px/1.15 Consolas,"Roboto Mono",monospace;font:700 clamp(10px,12.5cqw,24px)/1.15 Consolas,"Roboto Mono",monospace}
.plate.red{background:#c62828;color:#fff;border-color:#7f1d1d}
.plate.blue{background:#1e56b8;color:#fff;border-color:#12337a}
.cam:not(.has) .plate,.tile.empty .plate{background:transparent;color:var(--muted);border:2px dashed var(--line)}
.t-meta{font-size:11px;font-size:clamp(8px,6.2cqw,12px);color:var(--muted);display:flex;justify-content:space-between;gap:4px;min-height:1.3em;white-space:nowrap;overflow:hidden}
.t-bl.own{color:var(--in)}
.t-bl{color:var(--out);font-weight:700;font-size:11px;font-size:clamp(8px,6cqw,12px);text-align:center;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.tile.bl{border-color:var(--out);background:var(--chip-red);animation:blink 1s steps(2,start) infinite}
@keyframes blink{50%{background:var(--card)}}
.layout{display:grid;grid-template-columns:190px minmax(0,1fr) 240px;gap:14px;align-items:start}
.layout.v-notify{grid-template-columns:190px minmax(0,1fr)}.v-notify .nside{display:none}
.nside{position:sticky;top:12px;background:var(--card);border:1px solid var(--line);border-radius:12px;padding:10px;max-height:calc(100vh - 40px);overflow-y:auto}
.ni{border-left:5px solid var(--in);padding:3px 8px;margin-bottom:8px}
.ni.out{border-left-color:var(--accent)}
.ni b{font:700 14px Consolas,monospace;letter-spacing:1px}
.ni .na{font-size:12px;font-weight:700;color:var(--in);margin-left:6px}.ni.out .na{color:var(--accent)}
.ni small{display:block;font-size:11px;color:var(--muted)}
.tile[draggable=true]{cursor:grab}.tile.dragging{opacity:.4}.tile.dropt{outline:3px solid #d29922}
.chint{font-size:12px;color:var(--muted);margin:0 4px 10px}
.cchip{display:flex;align-items:center;justify-content:space-between;gap:8px;border:1px solid var(--line);border-left:5px solid var(--in);border-radius:8px;padding:6px 10px;margin-bottom:6px;cursor:grab;background:var(--card)}
.cchip.out{border-left-color:var(--accent)}.cchip b{font-size:13px}.cchip small{color:var(--muted);font-size:11px}
.cchip.placed{opacity:.5}.cchip.dragging{opacity:.3}
#lsave{margin-top:8px}#lmsg{font-size:12px;margin-left:8px;color:var(--muted)}
.layout.rp-cams #nblock{display:none}.layout:not(.rp-cams) #cblock{display:none}
.dogrun{position:fixed;left:0;right:0;bottom:0;height:0;pointer-events:none;z-index:5}
.dg{position:fixed;left:0;bottom:6px;width:56px;height:66px;will-change:transform}
.dg svg{display:block;width:56px;height:66px}
.dg2 svg{position:absolute;left:0;top:0}
.dg1{animation:d1 10s ease-in-out .4s 1 both}
.dg2{animation:d2 10s ease-in-out .4s 1 both}
.dg2 .face-l{animation:fl 10s linear .4s 1 both}
.dg2 .face-r{animation:fr 10s linear .4s 1 both}
@keyframes d1{0%{transform:translateX(-80px)}34%{transform:translateX(calc(50vw - 49px))}64%{transform:translateX(calc(50vw - 49px))}100%{transform:translateX(calc(100vw - 144px))}}
@keyframes d2{0%{transform:translateX(calc(100vw + 30px))}34%{transform:translateX(calc(50vw - 3px))}64%{transform:translateX(calc(50vw - 3px))}100%{transform:translateX(calc(100vw - 98px))}}
@keyframes fl{0%,64%{opacity:1}65%,97%{opacity:0}98%,100%{opacity:1}}
@keyframes fr{0%,64%{opacity:0}65%,97%{opacity:1}98%,100%{opacity:0}}
.howl{position:fixed;left:50%;bottom:80px;transform:translateX(-50%);padding:6px 16px;border:2px solid var(--line);border-radius:18px;background:var(--card);color:var(--text);font:800 18px/1.2 system-ui,sans-serif;letter-spacing:1px;box-shadow:0 2px 8px rgba(0,0,0,.25);animation:howl 10s linear .4s 1 both}
.howl span{display:inline-block;animation:wob .5s ease-in-out infinite}
@keyframes howl{0%,35%{opacity:0;transform:translateX(-50%) translateY(8px) scale(.8)}38%{opacity:1;transform:translateX(-50%) translateY(0) scale(1)}60%{opacity:1;transform:translateX(-50%) translateY(0) scale(1)}64%,100%{opacity:0;transform:translateX(-50%) translateY(-6px) scale(.9)}}
@keyframes wob{0%,100%{transform:rotate(-3deg) scale(1)}50%{transform:rotate(3deg) scale(1.08)}}
@media(max-width:700px){.dogrun{display:none}}
@media(prefers-reduced-motion:reduce){.dg1,.dg2,.dg2 .face-l,.dg2 .face-r,.howl{animation:none}.dg1{transform:translateX(calc(100vw - 144px))}.dg2{transform:translateX(calc(100vw - 98px))}.dg2 .face-r{opacity:0}.howl{display:none}}
@media(max-width:1200px){.layout{grid-template-columns:210px minmax(0,1fr)}.nside{grid-column:1/-1;position:static;max-height:360px}}
.side{position:sticky;top:12px;background:var(--card);border:1px solid var(--line);border-radius:12px;padding:12px}
.side-t{font-size:12px;font-weight:700;color:var(--muted);margin:2px 4px 8px;letter-spacing:1px}
.side button{display:block;width:100%;text-align:left;margin-bottom:6px;background:transparent;color:var(--text);border:1px solid var(--line)}
.side button.on{background:var(--accent);color:var(--btn-text);border-color:var(--accent)}
.side button.snd{margin-top:14px;font-size:13px;color:var(--muted)}
.nbadge{display:none;background:var(--out);color:#fff;border-radius:10px;padding:0 7px;font-size:12px;margin-left:6px}
@media(max-width:820px){.layout{grid-template-columns:1fr}.side{position:static;display:flex;flex-wrap:wrap;gap:6px}.side-t{display:none}.side button{width:auto;margin:0}}
.v-front .pgroup[data-pos=rear],.v-rear .pgroup[data-pos=front],.v-notify .pgroup{display:none}
#notify-view{display:none}.v-notify #notify-view{display:block}
.nchips{display:flex;flex-wrap:wrap;gap:8px;margin-bottom:8px}
.nchip{background:var(--chip-blue);color:var(--accent);border-radius:8px;padding:6px 12px;font:700 15px Consolas,monospace}
.nchip small{font:12px system-ui,sans-serif;margin-left:8px;color:var(--muted)}
#toasts{position:fixed;top:14px;right:14px;display:flex;flex-direction:column;gap:10px;z-index:50;max-width:min(390px,92vw)}
.toast{background:var(--card);border:2px solid var(--in);border-left-width:12px;border-radius:12px;padding:12px 16px;box-shadow:0 8px 28px rgba(0,0,0,.3);cursor:pointer}
.toast.out{border-color:var(--accent)}
.toast-p{font:700 28px Consolas,monospace;letter-spacing:1px}
.toast-a{font-size:18px;font-weight:700;color:var(--in)}.toast.out .toast-a{color:var(--accent)}
.toast-m{font-size:13px;color:var(--muted);margin-top:4px}
.toast.bl{border-color:#f85149;background:#3a1316;color:#ffd7d5;animation:blflash 1s infinite}
.toast.bl .toast-a{color:#ff7b72;font-size:16px}.toast.bl .toast-m{color:#ffb4ae}
@keyframes blflash{0%,100%{box-shadow:0 8px 28px rgba(248,81,73,.25)}50%{box-shadow:0 0 0 6px rgba(248,81,73,.55)}}
.ni.bl{border-left-color:#f85149}.ni.bl .na{color:#f85149}
.side select{width:100%;margin-top:6px;padding:6px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--text);font-size:12px}
.side button#voice{margin-top:6px}.side-hint{font-size:11px;color:var(--muted);margin-top:6px}
.blform{display:flex;gap:12px;flex-wrap:wrap;align-items:flex-end}.blform label{display:flex;flex-direction:column;font-size:13px;gap:4px}
textarea{width:100%;box-sizing:border-box;padding:8px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--text);font:13px Consolas,monospace}
.blplate{font:700 15px Consolas,monospace;letter-spacing:1px}.delbox summary{cursor:pointer;color:var(--out)}.delbox form{margin-top:6px}
.lic{padding:3px 11px;border-radius:12px;font-size:13px;font-weight:600;text-decoration:none}
.lic.ok{background:var(--chip-blue);color:var(--in)}
.lic.warn{background:#fff0d6;color:#9a5b00}
.lic.bad{background:var(--chip-red);color:var(--out)}
.lic-banner{padding:10px 20px;font-weight:600;text-align:center}
.lic-banner.warn{background:#fff0d6;color:#9a5b00}
.lic-banner.bad{background:var(--chip-red);color:var(--out)}
.lic-banner a{color:inherit;margin-left:10px}
.lic-big{font-size:18px;font-weight:700}
.lic-big.ok{color:var(--in)}.lic-big.warn{color:#9a5b00}.lic-big.bad{color:var(--out)}
.okmsg{color:var(--in);font-weight:600;margin:0 0 10px}
"""


WEB_LOGO = ('<svg width="38" height="38" viewBox="0 0 64 64" aria-hidden="true">'
            '<rect width="64" height="64" rx="14" fill="#0b2a4a"/>'
            '<text x="32" y="40" text-anchor="middle" font-family="Poppins,Arial,Helvetica,sans-serif" '
            'font-weight="700" font-size="26" fill="#fff">AQ</text>'
            '<rect x="19" y="46" width="26" height="3" rx="1.5" fill="#f2b600"/></svg>')
WEB_FAVICON = "data:image/svg+xml," + quote(WEB_LOGO.replace(' aria-hidden="true"', "").replace(
    "<svg ", '<svg xmlns="http://www.w3.org/2000/svg" ', 1))


def panel_kind(country):
    return "red" if country == LABEL_EMBASSY else "blue" if country == LABEL_TAXI else ""


def web_live(db_path, cameras):
    """Hər kamera üçün son nömrə (canlı panel üçün)."""
    con = sqlite3.connect(db_path, timeout=5)
    out = []
    try:
        con.execute("PRAGMA query_only = ON")
        now = datetime.now()
        for cam in cameras:
            item = {"name": cam["name"], "direction": cam["direction"], "pos": cam.get("pos", "front"),
                    "lane": cam.get("lane", ""), "owner": "", "plate": "", "country": "", "kind": "",
                    "bl": 0, "note": "", "date": "", "time": "", "age": None}
            r = con.execute("SELECT nomre, olke, qara, qara_sebeb, tarix, saat FROM log "
                            "WHERE kamera = ? ORDER BY id DESC LIMIT 1", (cam["name"],)).fetchone()
            if r:
                try:
                    age = max(0, int((now - datetime.strptime(f"{r[4]} {r[5]}", "%Y-%m-%d %H:%M:%S")).total_seconds()))
                except ValueError:
                    age = None
                item.update(plate=r[0], country=r[1] or "", kind=panel_kind(r[1]), bl=r[2] or 0,
                            note=r[3] or "", date=r[4], time=r[5], age=age)
                try:
                    w = con.execute("SELECT ad FROM whitelist WHERE nomre = ?", (r[0],)).fetchone()
                    item["owner"] = (w[0] if w else "") or ""
                except sqlite3.Error:
                    pass
            out.append(item)
    finally:
        con.close()
    return out


def _notify_ev(r):
    return {"id": r[0], "date": r[1], "time": r[2], "plate": r[3], "dir": r[4], "camera": r[5], "note": r[6] or "",
            "tip": (r[7] if len(r) > 7 else "n") or "n"}


def web_notify(db_path, since=None):
    """(son id, since-dən sonrakı yeni bildirişlər). since=None olanda yalnız son id qaytarılır."""
    con = sqlite3.connect(db_path, timeout=5)
    try:
        con.execute("PRAGMA query_only = ON")
        last = con.execute("SELECT COALESCE(MAX(id), 0) FROM notify_log").fetchone()[0]
        events = []
        if since is not None:
            events = [_notify_ev(r) for r in con.execute(
                "SELECT id, tarix, saat, nomre, istiqamet, kamera, qeyd, COALESCE(tip, 'n') FROM notify_log "
                "WHERE id > ? ORDER BY id LIMIT 20", (since,))]
        return last, events
    finally:
        con.close()


def web_notify_page(db_path):
    con = sqlite3.connect(db_path, timeout=5)
    try:
        con.execute("PRAGMA query_only = ON")
        last = con.execute("SELECT COALESCE(MAX(id), 0) FROM notify_log").fetchone()[0]
        hist = [_notify_ev(r) for r in con.execute(
            "SELECT id, tarix, saat, nomre, istiqamet, kamera, qeyd, COALESCE(tip, 'n') FROM notify_log "
            "WHERE COALESCE(tip, 'n') = 'n' ORDER BY id DESC LIMIT 300")]
        lst = con.execute("SELECT nomre, qeyd FROM notify ORDER BY tarix DESC, nomre").fetchall()
        return {"last_id": last, "history": hist, "list": lst}
    finally:
        con.close()


def web_bl_rows(db_path, limit=1000):
    con = sqlite3.connect(db_path, timeout=5)
    try:
        con.execute("PRAGMA query_only = ON")
        total = con.execute("SELECT COUNT(*) FROM blacklist").fetchone()[0]
        rows = con.execute("SELECT nomre, sebeb, tarix FROM blacklist ORDER BY tarix DESC, nomre LIMIT ?",
                           (limit,)).fetchall()
        return rows, total
    finally:
        con.close()


def web_bl_apply(db_path, form):
    """Veb formadan qara siyahını dəyişir: act = add (tək), bulk (Excel-dən yapışdırılmış), del (silmək).
    (uğurlu?, mesaj) qaytarır."""
    act = form.get("act", "")
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    con = sqlite3.connect(db_path, timeout=5)
    try:
        if act == "add":
            p = norm_plate(form.get("plate", ""))
            if not 3 <= len(p) <= 10:
                return False, "Nömrə 3-10 simvol olmalıdır (hərf və rəqəm), məsələn 90UV660."
            con.execute("INSERT OR REPLACE INTO blacklist (nomre, sebeb, tarix) VALUES (?,?,?)",
                        (p, form.get("reason", "").strip()[:200], now))
            con.commit()
            return True, f"{p} qara siyahıya əlavə olundu."
        if act == "bulk":
            rows, skipped = [], 0
            for line in form.get("bulk", "").splitlines():
                r = split_wl_line(line)
                if not r:
                    continue
                p = norm_plate(r[0])
                if not valid_plate(p):
                    skipped += 1
                    continue
                rows.append((p, ", ".join(x for x in (r[1], r[2]) if x)[:200], now))
            if not rows:
                return False, "Düzgün sətir tapılmadı. Hər sətir nömrə ilə başlamalıdır."
            con.executemany("INSERT OR REPLACE INTO blacklist (nomre, sebeb, tarix) VALUES (?,?,?)", rows)
            con.commit()
            return True, f"{len(rows)} nömrə qara siyahıya əlavə olundu / yeniləndi." + (
                f" Keçilən sətir: {skipped}." if skipped else "")
        if act == "del":
            p = norm_plate(form.get("plate", ""))
            con.execute("DELETE FROM blacklist WHERE nomre = ?", (p,))
            con.commit()
            return True, f"{p} qara siyahıdan silindi."
        return False, "Naməlum əməliyyat."
    finally:
        con.close()


def render_blacklist(user, rows, total, lic=None, msg="", ok=False, can_edit=True):
    e = lambda v: escape("" if v is None else str(v), quote=True)
    m = f'<p class="{"okmsg" if ok else "err"}">{e(msg)}</p>' if msg else ""
    forms = ""
    if can_edit:
        forms = (
            '<div class="card"><h2 style="margin-top:0">Qara siyahıya maşın əlavə et</h2>' + m +
            '<form method="post" action="/blacklist" class="blform"><input type="hidden" name="act" value="add">'
            '<label>Nömrə<input name="plate" maxlength="12" required autocomplete="off"></label>'
            '<label>Səbəb<input name="reason" maxlength="200" autocomplete="off"></label>'
            '<button type="submit">Əlavə et</button></form></div>'
            '<div class="card"><h2 style="margin-top:0">Çoxlu əlavə et (Excel-dən yapışdırın)</h2>'
            '<p class="muted">Hər sətirdə bir maşın: nömrə, səbəb. Sütunlar Tab, nöqtəli vergül və ya vergül ilə ayrılır. '
            'Excel-də xanaları kopyalayıb (Ctrl+C) aşağıya yapışdırın (Ctrl+V).</p>'
            '<form method="post" action="/blacklist"><input type="hidden" name="act" value="bulk">'
            '<textarea name="bulk" rows="7" spellcheck="false" aria-label="bulk"></textarea>'
            '<button type="submit" style="margin-top:8px">Əlavə et</button></form></div>')
    else:
        forms = f'<div class="card">{m}<p class="muted">Qara siyahını dəyişmək icazəsi söndürülüb.</p></div>'
    body_rows = []
    for plate, reason, tarix in rows:
        act = ""
        if can_edit:
            act = ('<details class="delbox"><summary>Sil</summary><form method="post" action="/blacklist">'
                   f'<input type="hidden" name="act" value="del"><input type="hidden" name="plate" value="{e(plate)}">'
                   '<button type="submit" class="secondary">Təsdiq et</button></form></details>')
        body_rows.append(f'<tr><td><b class="blplate">{e(plate)}</b></td><td>{e(reason)}</td><td>{e(tarix)}</td>'
                         f'<td>{act}</td></tr>')
    if not body_rows:
        body_rows = ['<tr><td colspan="4" class="muted">Qara siyahı boşdur.</td></tr>']
    note = f' <span class="muted">(ilk {len(rows)} göstərilir)</span>' if total > len(rows) else ""
    table = (f'<div class="card"><h2 style="margin-top:0">Qara siyahı: {total} nömrə{note}</h2>'
             '<div style="overflow-x:auto"><table><thead><tr><th>Nömrə</th><th>Səbəb</th><th>Əlavə olunma</th>'
             '<th></th></tr></thead><tbody>' + "".join(body_rows) + '</tbody></table></div></div>')
    return html_page("Qara siyahı", header_html(user, "blacklist", lic) + "<main>" + forms + table + "</main>")


def header_html(user, active, lic=None):
    e = lambda v: escape("" if v is None else str(v), quote=True)
    on = lambda n: ' class="on"' if n == active else ""
    badge = banner = ""
    if lic:
        badge = f'<a class="lic {lic["level"]}" href="/license">{e(tr(lic["short"]))}</a>'
        if lic["level"] != "ok":
            banner = (f'<div class="lic-banner {lic["level"]}">{e(tr(lic["text"]))} '
                      f'<a href="/license">{e(tr("Lisenziyanı artır"))}</a></div>')
    return (f'<header><h1 class="brand">{WEB_LOGO}<span>{BRAND_NAME}<small>{BRAND_OWNER}</small></span></h1>'
            f'<nav class="nav"><a href="/panel"{on("panel")}>{e(tr("Panel"))}</a>'
            f'<a href="/search"{on("search")}>{e(tr("Axtarış"))}</a>'
            f'<a href="/blacklist"{on("blacklist")}>{e(tr("Qara siyahı"))}</a>'
            f'<a href="/license"{on("license")}>{e(tr("Lisenziya"))}</a></nav>'
            f'<form method="post" action="/logout">{badge}<span>{e(user)}</span>'
            f'<button class="secondary" type="submit">{e(tr("Çıxış"))}</button></form></header>{banner}')


def render_license(user, lic, msg="", ok=False):
    e = lambda v: escape("" if v is None else str(v), quote=True)
    m = f'<p class="{"okmsg" if ok else "err"}">{e(tr(msg))}</p>' if msg else ""
    body = (header_html(user, "license", lic) +
            f'<main><div class="card"><h2 style="margin-top:0">{e(tr("Lisenziya"))}</h2>'
            f'<p class="lic-big {lic["level"]}">{e(tr(lic["text"]))}</p>'
            '<table><tbody>'
            f'<tr><th>{e(tr("Bitmə tarixi"))}</th><td>{e(lic["expiry"] or "—")}</td></tr>'
            f'<tr><th>{e(tr("Qalan gün"))}</th><td>{e(lic["days_left"] if lic["expiry"] else "—")}</td></tr>'
            f'<tr><th>{e(tr("İlk işə salınma"))}</th><td>{e(lic["first_run"] or "—")}</td></tr>'
            '</tbody></table></div>'
            f'<div class="card"><h2 style="margin-top:0">{e(tr("Lisenziyanı artır"))}</h2>' + m +
            '<form method="post" action="/license">'
            '<input id="k" name="key" type="password" autocomplete="off" required aria-label="key" '
            'style="max-width:340px;margin:6px 0 12px;display:block">'
            f'<button type="submit">{e(tr("Lisenziyanı artır"))}</button></form></div></main>')
    return html_page(tr("Lisenziya"), body)


PANEL_JS = """
(function(){
 var layout=document.getElementById('layout');
 var since=parseInt(layout.getAttribute('data-last'),10)||0;
 var unseen=0;
 var tiles={},camEls={};
 document.querySelectorAll('.tile[data-lane]').forEach(function(t){tiles[t.getAttribute('data-lane')]=t;});
 document.querySelectorAll('.cam[data-cam]').forEach(function(x){camEls[x.getAttribute('data-cam')]=x;});
 var st=document.getElementById('live-status');
 function ageText(s){if(s===null||s===undefined)return '';if(s<60)return s+' san əvvəl';
  if(s<3600)return Math.floor(s/60)+' dəq əvvəl';if(s<86400)return Math.floor(s/3600)+' saat əvvəl';
  return Math.floor(s/86400)+' gün əvvəl';}
 function showBadge(){var n=document.getElementById('nbadge');n.textContent=unseen>0?unseen:'';n.style.display=unseen>0?'inline-block':'none';}
 /* ---- menyu ---- */
 var btns=document.querySelectorAll('.side button[data-v]');
 function setView(v){
  var rp=layout.classList.contains('rp-cams');layout.className='layout v-'+v+(rp?' rp-cams':'');
  btns.forEach(function(b){b.classList.toggle('on',b.getAttribute('data-v')===v);});
  try{localStorage.setItem('pl_view2',v);}catch(e){}
  if(v==='notify'){unseen=0;showBadge();}
 }
 btns.forEach(function(b){b.addEventListener('click',function(){setView(b.getAttribute('data-v'));});});
 var saved='all';try{saved=localStorage.getItem('pl_view2')||'all';}catch(e){}
 setView(saved);
 /* ---- səs ---- */
 var soundOn=false;try{soundOn=localStorage.getItem('pl_sound')==='1';}catch(e){}
 var snd=document.getElementById('snd'),ac=null;
 function sndLabel(){snd.textContent=soundOn?'🔔 Səs siqnalı: aktiv':'🔕 Səs siqnalı: söndürülüb';}
 function ctx(){if(!ac){var C=window.AudioContext||window.webkitAudioContext;if(C)ac=new C();}
  if(ac&&ac.state==='suspended')ac.resume();return ac;}
 function beep(){if(!soundOn)return;var a=ctx();if(!a)return;
  [1100,1500,1100,1500].forEach(function(f,i){var o=a.createOscillator(),g=a.createGain();
   o.type='square';o.frequency.value=f;g.gain.value=0.15;o.connect(g);g.connect(a.destination);
   var t0=a.currentTime+i*0.25;o.start(t0);o.stop(t0+0.2);});}
 snd.addEventListener('click',function(){soundOn=!soundOn;try{localStorage.setItem('pl_sound',soundOn?'1':'0');}catch(e){}
  sndLabel();if(soundOn){ctx();beep();}});
 document.addEventListener('click',function(){if(soundOn)ctx();});
 sndLabel();
 setInterval(function(){if(document.querySelector('.toast'))beep();},4000);
 /* ---- səsli mesaj (qız səsi): «qadağan olunmuş avtomobil» ---- */
 var SS=window.speechSynthesis||null,voiceOn=false,vpick='';
 try{voiceOn=localStorage.getItem('pl_voice')==='1';vpick=localStorage.getItem('pl_vsel')||'';}catch(e){}
 var vbtn=document.getElementById('voice'),vsel=document.getElementById('vsel');
 var FEM=/banu|emel|filiz|yelda|aylin|zira|hazel|susan|jenny|aria|samantha|karen|tessa|svetlana|dariya|irina|katya|zhenya|elena|female|woman|kad[ıi]n/i;
 var MAL=/tolga|ahmet|pavel|dmitry|david|mark|guy|ryan|george|james|\bmale\b|erkek/i;
 function vscore(v){var l=(v.lang||'').toLowerCase().replace('_','-'),n=v.name||'',s=0;
  if(l.indexOf('az')===0)s+=100;else if(l.indexOf('tr')===0)s+=60;else if(l.indexOf('ru')===0)s+=40;else if(l.indexOf('en')===0)s+=20;else s-=50;
  if(FEM.test(n))s+=30;if(MAL.test(n))s-=40;if(/natural|online/i.test(n))s+=5;return s;}
 function vlist(){var a=SS?SS.getVoices():[];return Array.prototype.slice.call(a);}
 function bestVoice(){var vs=vlist(),i;
  if(vpick){for(i=0;i<vs.length;i++)if(vs[i].name===vpick)return vs[i];}
  vs.sort(function(a,b){return vscore(b)-vscore(a);});return vs.length?vs[0]:null;}
 function phraseFor(v){var l=v?(v.lang||'').toLowerCase():'az';
  if(!v||l.indexOf('az')===0)return 'qadağan olunmuş avtomobil';
  if(l.indexOf('tr')===0)return 'kadağan olunmuş avtomobil';
  if(l.indexOf('ru')===0)return 'кадаган олунмуш автомобил';
  return 'kadagan olunmush avtomobil';}
 function speakBl(){if(!voiceOn||!SS)return;
  try{var v=bestVoice(),u=new SpeechSynthesisUtterance(phraseFor(v));
   if(v){u.voice=v;u.lang=v.lang;}else{u.lang='az-AZ';}
   u.pitch=(v&&FEM.test(v.name||''))?1.05:1.35;u.rate=0.95;u.volume=1;
   SS.cancel();SS.speak(u);}catch(e){}}
 function fillSel(){if(!vsel||!SS)return;
  var vs=vlist().sort(function(a,b){return vscore(b)-vscore(a);}).slice(0,40);
  vsel.innerHTML='<option value="">Avtomatik (qız səsi)</option>';
  vs.forEach(function(v){var o=document.createElement('option');o.value=v.name;o.textContent=v.name+' ('+v.lang+')';vsel.appendChild(o);});
  vsel.value=vpick;}
 function vLabel(){vbtn.textContent=voiceOn?'🗣 Səsli mesaj: aktiv':'🔇 Səsli mesaj: söndürülüb';}
 if(SS){fillSel();if('onvoiceschanged' in SS)SS.onvoiceschanged=fillSel;
  vbtn.addEventListener('click',function(){voiceOn=!voiceOn;try{localStorage.setItem('pl_voice',voiceOn?'1':'0');}catch(e){}vLabel();if(voiceOn)speakBl();});
  vsel.addEventListener('change',function(){vpick=vsel.value;try{localStorage.setItem('pl_vsel',vpick);}catch(e){}speakBl();});
  vLabel();
  setInterval(function(){if(document.querySelector('.toast.bl'))speakBl();},6000);
 }else{vbtn.disabled=true;vbtn.textContent='Səsli mesaj bu brauzerdə dəstəklənmir';vsel.style.display='none';}
 /* ---- kvadratları və kameraları siçanla yerləşdirmək ---- */
 var pool=document.getElementById('pool');
 var grids=Array.prototype.slice.call(document.querySelectorAll('.pgrid'));
 var orig={};
 grids.forEach(function(g){Array.prototype.forEach.call(g.children,function(t){var n=t.getAttribute('data-lane');if(n)orig[n]=g;});});
 function emptyTile(){var d=document.createElement('div');d.className='tile empty';
  d.innerHTML='<div class="t-name">boş</div><div class="plate">—</div><div class="t-meta"></div><div class="t-bl"></div>';return d;}
 var lmsg=document.getElementById('lmsg');
 function setMsg(t,c){if(lmsg){lmsg.textContent=t;lmsg.style.color=c||'';}}
 function renderChips(){document.querySelectorAll('.cchip').forEach(function(c){
   var t=tiles[c.getAttribute('data-lane')];c.classList.toggle('placed',!!t&&t.parentNode!==pool);});}
 function markDirty(){setMsg('Dəyişikliklər saxlanmayıb','#d29922');renderChips();}
 function layoutState(){var g={};grids.forEach(function(x){
   g[x.getAttribute('data-key')]=Array.prototype.map.call(x.children,function(t){return t.getAttribute('data-lane')||'';});});
  return {grids:g,known:Object.keys(tiles)};}
 var L=null;try{L=JSON.parse(localStorage.getItem('pl_layout3')||'null');}catch(e){L=null;}
 if(L&&L.grids){
  var loose=[],placedN={};
  grids.forEach(function(g){if(!L.grids[g.getAttribute('data-key')])return;
   Array.prototype.slice.call(g.children).forEach(function(t){g.removeChild(t);if(t.getAttribute('data-lane'))loose.push(t);});});
  grids.forEach(function(g){var arr=L.grids[g.getAttribute('data-key')];if(!arr)return;
   arr.forEach(function(n){var t=n?tiles[n]:null;
    if(t&&!placedN[n]&&loose.indexOf(t)>=0){placedN[n]=1;g.appendChild(t);}else{g.appendChild(emptyTile());}});});
  loose.forEach(function(t){var n=t.getAttribute('data-lane');if(placedN[n])return;
   if(L.known&&L.known.indexOf(n)>=0){pool.appendChild(t);return;}
   var g=orig[n],slot=null;
   if(g){Array.prototype.forEach.call(g.children,function(c){if(!slot&&!c.getAttribute('data-lane'))slot=c;});}
   if(g&&slot){g.insertBefore(t,slot);g.removeChild(slot);}else if(g){g.appendChild(t);}else{pool.appendChild(t);}});
 }
 document.querySelectorAll('.tile[data-lane]').forEach(function(t){t.draggable=true;});
 renderChips();
 function place(name,target){var el=tiles[name];if(!el||el===target)return;
  if(el.parentNode===pool){
   var occ=target.getAttribute('data-lane');
   target.parentNode.insertBefore(el,target);
   if(occ){pool.appendChild(target);}else{target.parentNode.removeChild(target);}
  }else{
   var ph=document.createElement('div');
   el.parentNode.insertBefore(ph,el);target.parentNode.insertBefore(el,target);
   ph.parentNode.insertBefore(target,ph);ph.parentNode.removeChild(ph);
  }
  markDirty();}
 function unplace(name){var el=tiles[name];if(!el||el.parentNode===pool)return;
  el.parentNode.insertBefore(emptyTile(),el);pool.appendChild(el);markDirty();}
 var dragName=null,over=null;
 function clearOver(){if(over){over.classList.remove('dropt');over=null;}}
 function up(el,sel){while(el&&el.nodeType!==1)el=el.parentNode;return el&&el.closest?el.closest(sel):null;}
 function inGrid(t){return !!(t&&t.parentNode&&t.parentNode.classList&&t.parentNode.classList.contains('pgrid'));}
 document.addEventListener('dragstart',function(e){
  var c=up(e.target,'.cchip'),t=c?null:up(e.target,'.tile');
  var n=c?c.getAttribute('data-lane'):((t&&inGrid(t))?t.getAttribute('data-lane'):null);
  if(!n)return;
  dragName=n;(c||t).classList.add('dragging');
  try{e.dataTransfer.effectAllowed='move';e.dataTransfer.setData('text/plain',n);}catch(x){}
 });
 document.addEventListener('dragover',function(e){
  if(!dragName)return;
  var t=up(e.target,'.tile');
  if(t&&inGrid(t)){e.preventDefault();
   if(t!==over){clearOver();if(t!==tiles[dragName]){t.classList.add('dropt');over=t;}}return;}
  if(up(e.target,'#cblock')){e.preventDefault();clearOver();}
 });
 document.addEventListener('drop',function(e){
  if(!dragName)return;
  var t=up(e.target,'.tile');
  if(t&&inGrid(t)){e.preventDefault();clearOver();place(dragName,t);return;}
  if(up(e.target,'#cblock')){e.preventDefault();unplace(dragName);}
 });
 document.addEventListener('dragend',function(){clearOver();
  document.querySelectorAll('.dragging').forEach(function(x){x.classList.remove('dragging');});dragName=null;});
 var sv=document.getElementById('lsave');
 if(sv)sv.addEventListener('click',function(){
  try{localStorage.setItem('pl_layout3',JSON.stringify(layoutState()));setMsg('Saxlanıldı ✓','#3fb950');}
  catch(e){setMsg('Saxlamaq mümkün olmadı','#f85149');}});
 /* ---- sağ panel: Bildirişlər / Kameralar ---- */
 var rpb=document.querySelectorAll('.side button[data-rp]');
 function setRP(m){
  if(m==='cams'&&layout.className.indexOf('v-notify')>=0)setView('all');
  layout.classList.toggle('rp-cams',m==='cams');
  rpb.forEach(function(b){b.classList.toggle('on',b.getAttribute('data-rp')===m);});
  try{localStorage.setItem('pl_rp',m);}catch(e){}
 }
 rpb.forEach(function(b){b.addEventListener('click',function(){setRP(b.getAttribute('data-rp'));});});
 var rp0='notif';try{rp0=localStorage.getItem('pl_rp')||'notif';}catch(e){}
 setRP(rp0==='cams'?'cams':'notif');
 /* ---- bildirişlər ---- */
 function cell(tr,text,cls){var td=document.createElement('td');td.textContent=text;if(cls)td.className=cls;tr.appendChild(td);}
 function onEvent(ev){
  var isIn=ev.dir==='GİRİŞ',isBl=ev.tip==='b',cls=isBl?'bl':(isIn?'in':'out');
  var t=document.createElement('div');t.className='toast '+cls;
  var p=document.createElement('div');p.className='toast-p';p.textContent=ev.plate;
  var a=document.createElement('div');a.className='toast-a';a.textContent=isBl?'QARA SİYAHI — QADAĞAN OLUNMUŞ AVTOMOBİL':(isIn?'GİRİŞ ETDİ':'ÇIXIŞ ETDİ');
  var m=document.createElement('div');m.className='toast-m';m.textContent=(isBl?ev.dir+' • ':'')+ev.time+' • '+ev.camera+(ev.note?' • '+ev.note:'');
  t.appendChild(p);t.appendChild(a);t.appendChild(m);
  t.addEventListener('click',function(){if(t.parentNode)t.parentNode.removeChild(t);});
  var box=document.getElementById('toasts');box.insertBefore(t,box.firstChild);
  setTimeout(function(){if(t.parentNode)t.parentNode.removeChild(t);},60000);
  var nl=document.getElementById('nlist');
  if(nl){
   var emp=document.getElementById('nempty');if(emp&&emp.parentNode)emp.parentNode.removeChild(emp);
   var it=document.createElement('div');it.className='ni '+cls;
   var ib=document.createElement('b');ib.textContent=ev.plate;
   var ia=document.createElement('span');ia.className='na';ia.textContent=isBl?'qara siyahı':(isIn?'giriş etdi':'çıxış etdi');
   var is=document.createElement('small');is.textContent=ev.date+' '+ev.time+' • '+ev.camera+(ev.note?' • '+ev.note:'');
   it.appendChild(ib);it.appendChild(ia);it.appendChild(is);nl.insertBefore(it,nl.firstChild);
  }
  if(!isBl){var tr=document.createElement('tr');
  cell(tr,ev.date+' '+ev.time);cell(tr,ev.plate,'plate');cell(tr,isIn?'giriş etdi':'çıxış etdi',isIn?'in':'out');
  cell(tr,ev.camera);cell(tr,ev.note);
  var tb=document.getElementById('nhist');tb.insertBefore(tr,tb.firstChild);}
  if(layout.className.indexOf('v-notify')<0){unseen++;showBadge();}
  beep();
  if(isBl)speakBl();
 }
 /* ---- canlı panel ---- */
 function tileState(tl){
  var has=false,bl=false,fresh=false;
  tl.querySelectorAll('.cam').forEach(function(x){
   if(x.classList.contains('has'))has=true;if(x.classList.contains('bl'))bl=true;if(x.classList.contains('fresh'))fresh=true;});
  tl.classList.toggle('has',has);tl.classList.toggle('bl',bl);tl.classList.toggle('fresh',fresh);
 }
 function upd(t,c){
  var has=!!c.plate;
  t.classList.toggle('has',has);
  t.classList.toggle('bl',c.bl>0);
  t.classList.toggle('fresh',c.age!==null&&c.age<30);
  var p=t.querySelector('.plate');p.textContent=has?c.plate:'—';p.className='plate'+(c.kind?' '+c.kind:'');
  t.querySelector('.t-time').textContent=has?c.time:'';
  t.querySelector('.t-age').textContent=has?ageText(c.age):'';
  var tb=t.querySelector('.t-bl');
  tb.textContent=c.bl>0?('QARA SİYAHI'+(c.note?': '+c.note:'')):(c.owner||'');
  tb.classList.toggle('own',!(c.bl>0)&&!!c.owner);
  var tl=t.closest?t.closest('.tile'):null;if(tl)tileState(tl);
 }
 function tick(){
  fetch('/api/live?since='+since,{cache:'no-store',credentials:'same-origin'}).then(function(r){
   if(r.status===401){location.href='/login';return null;}return r.json();
  }).then(function(d){
   if(!d)return;
   d.cams.forEach(function(c){var t=camEls[c.name];if(t)upd(t,c);});
   if(d.notify){since=d.notify.last_id;d.notify.events.forEach(onEvent);}
   st.textContent='Canlı • '+new Date().toLocaleTimeString();st.className='live ok';
  }).catch(function(){st.textContent='Bağlantı yoxdur';st.className='live bad';});
 }
 setInterval(tick,1000);tick();
})();
"""


def render_panel(user, cams, nonce, notify=None, lic=None):
    e = lambda v: escape("" if v is None else str(v), quote=True)
    notify = notify or {"last_id": 0, "history": [], "list": []}
    sections = []
    lane_key = lambda d, ln: f"{d}:{ln['name'].lower()}"
    empty_tile = ('<div class="tile empty"><div class="t-name">boş</div><div class="plate">—</div>'
                  '<div class="t-meta"></div><div class="t-bl"></div></div>')

    def cam_html(pos, c):
        lab = "ÖN" if pos == "front" else "ARXA"
        if c is None:
            return (f'<div class="cam {pos} none"><div class="cam-l">{lab}</div><div class="plate">—</div>'
                    '<div class="t-meta"></div></div>')
        has = bool(c.get("plate"))
        cls = f"cam {pos}" + (" has" if has else "") + (" bl" if c.get("bl") else "")
        if c.get("age") is not None and c["age"] < 30:
            cls += " fresh"
        note = ("QARA SİYAHI" + (": " + c["note"] if c.get("note") else "")) if c.get("bl") else (c.get("owner") or "")
        own = " own" if (not c.get("bl") and c.get("owner")) else ""
        return (f'<div class="{cls}" data-cam="{e(c["name"])}" data-pos="{pos}"><div class="cam-l">{lab}</div>'
                f'<div class="plate {c.get("kind", "")}">{e(c.get("plate") or "—")}</div>'
                f'<div class="t-meta"><span class="t-time">{e(c.get("time") if has else "")}</span>'
                f'<span class="t-age">{e(age_text(c.get("age")) if has else "")}</span></div>'
                f'<div class="t-bl{own}">{e(note)}</div></div>')

    lane_chips = []
    for d, items in lane_groups(cams, 6):
        cls = "in" if d == "GİRİŞ" else "out"
        tiles = []
        for ln in items:
            if ln is None:
                tiles.append(empty_tile)
                continue
            fc, rc = ln["cams"].get("front"), ln["cams"].get("rear")
            both = [x for x in (fc, rc) if x]
            classes = (f"tile lane {cls}" + (" has" if any(x.get("plate") for x in both) else "")
                       + (" bl" if any(x.get("bl") for x in both) else "")
                       + (" fresh" if any(x.get("age") is not None and x["age"] < 30 for x in both) else ""))
            key = lane_key(d, ln)
            tiles.append(f'<div class="{classes}" data-lane="{e(key)}"><div class="t-head">'
                         f'<span class="t-name">{e(ln["name"])}</span><span class="t-dir {cls}">{d}</span></div>'
                         + cam_html("front", fc) + cam_html("rear", rc) + '</div>')
            kinds = ("ÖN" if fc else "") + ("+" if fc and rc else "") + ("ARXA" if rc else "")
            lane_chips.append(f'<div class="cchip {cls}" draggable="true" data-lane="{e(key)}">'
                              f'<b>{e(ln["name"])}</b><small>{kinds} • {d}</small></div>')
        n = sum(1 for x in items if x)
        sections.append(f'<section class="pgroup" data-pos="{cls}"><h2><span class="dot {cls}"></span>{d} '
                        f'<small>{n} yol</small></h2><div class="pgrid" data-key="{cls}">{"".join(tiles)}</div></section>')
    extra_tiles = empty_tile * 6
    sections.append('<section class="pgroup" data-pos="extra"><h2><span class="dot"></span>Əlavə '
                    '<small>hələlik boş</small></h2><div class="pgrid" data-key="extra">' + extra_tiles + '</div></section>')
    cblock = ('<div id="cblock"><div class="side-t">KAMERALAR</div><div class="chint">Kameranı siçanla tutub '
              'istədiyiniz kvadrata buraxın. Geri qaytarmaq üçün bu siyahıya buraxın.</div>'
              f'<div id="clist">{"".join(lane_chips)}</div><button type="button" id="lsave">Ayarları saxla</button>'
              '<span id="lmsg"></span></div>')
    chips = "".join(f'<span class="nchip">{e(n)}' + (f"<small>{e(q)}</small>" if q else "") + "</span>"
                    for n, q in notify["list"]) or '<span class="muted">Siyahı boşdur (nömrəni proqramda Panel, Bildiriş nömrələri bölməsindən əlavə edin).</span>'
    hist = "".join(
        f'<tr><td>{e(ev["date"])} {e(ev["time"])}</td><td class="plate">{e(ev["plate"])}</td>'
        f'<td class="{"in" if ev["dir"] == "GİRİŞ" else "out"}">{"giriş etdi" if ev["dir"] == "GİRİŞ" else "çıxış etdi"}</td>'
        f'<td>{e(ev["camera"])}</td><td>{e(ev["note"])}</td></tr>' for ev in notify["history"][:30])
    side_items = "".join(
        f'<div class="ni {"in" if ev["dir"] == "GİRİŞ" else "out"}"><b>{e(ev["plate"])}</b>'
        f'<span class="na">{"giriş etdi" if ev["dir"] == "GİRİŞ" else "çıxış etdi"}</span>'
        f'<small>{e(ev["date"])} {e(ev["time"])} • {e(ev["camera"])}' + (f' • {e(ev["note"])}' if ev["note"] else "") +
        '</small></div>' for ev in notify["history"]) or '<div class="muted" id="nempty">Bildiriş yoxdur</div>'
    notify_view = (f'<section id="notify-view"><h2>Bildiriş nömrələri <small class="muted">'
                   f'{len(notify["list"])} nömrə izlənilir</small></h2><div class="nchips">{chips}</div>'
                   '<h2>Son bildirişlər</h2><div class="card tw"><table><thead><tr><th>Vaxt</th><th>Nömrə</th>'
                   '<th>Hadisə</th><th>Kamera</th><th>Qeyd</th></tr></thead>'
                   f'<tbody id="nhist">{hist}</tbody></table></div></section>')
    body = (header_html(user, "panel", lic) +
            f'<main class="wide"><div class="layout v-all" id="layout" data-last="{int(notify["last_id"])}">'
            '<aside class="side"><div class="side-t">MENYU</div>'
            '<button type="button" data-v="front">Ön kameralar</button>'
            '<button type="button" data-v="rear">Arxa kameralar</button>'
            '<button type="button" data-v="all">Hamısı</button>'
            '<button type="button" data-v="notify">Bildiriş nömrələri <span class="nbadge" id="nbadge"></span></button>'
            '<div class="side-t" style="margin-top:14px">SAĞ PANEL</div>'
            '<button type="button" data-rp="notif" class="on">Bildirişlər</button>'
            '<button type="button" data-rp="cams">Kameralar</button>'
            '<button type="button" id="snd" class="snd">Səs siqnalı</button>'
            '<button type="button" id="voice" class="snd">Səsli mesaj</button>'
            '<select id="vsel" aria-label="Səs seçimi"><option value="">Avtomatik (qız səsi)</option></select>'
            '<div class="side-hint">Brauzer qaydası: səhifə açılandan sonra səsin işləməsi üçün səhifədə bir dəfə '
            'klikləyin. Azərbaycan dili səsi üçün Microsoft Edge tövsiyə olunur.</div></aside>'
            '<div class="content"><div class="live-status"><span id="live-status" class="live">Bağlanır...</span></div>'
            f'<div id="groups">{"".join(sections)}</div>{notify_view}</div><aside class="nside"><div id="nblock"><div class="side-t">BİLDİRİŞLƏR</div><div id="nlist">{side_items}</div></div>{cblock}</aside></div></main><div id="pool" hidden></div><div id="toasts"></div>'
            f'<script nonce="{nonce}">{PANEL_JS}</script>')
    return html_page("Panel", body)


def hash_password(password, salt=None):
    salt = salt or secrets.token_hex(16)
    h = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), bytes.fromhex(salt), 200_000)
    return {"salt": salt, "hash": h.hex()}


def check_password(password, rec):
    try:
        h = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), bytes.fromhex(rec["salt"]), 200_000).hex()
        return hmac.compare_digest(h, rec["hash"])
    except Exception:
        return False


def lan_ips():
    ips = set()
    try:
        for ip in socket.gethostbyname_ex(socket.gethostname())[2]:
            if not ip.startswith("127."):
                ips.add(ip)
    except OSError:
        pass
    try:
        sk = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        sk.connect(("10.255.255.255", 1))
        ips.add(sk.getsockname()[0])
        sk.close()
    except OSError:
        pass
    return sorted(i for i in ips if not i.startswith("127."))


def parse_dt(value, end=False):
    """'2026-10-15T08:30' / '2026-10-15' -> '2026-10-15 08:30:00' (və ya None)."""
    v = (value or "").strip().replace("T", " ")
    if not v:
        return None
    try:
        if len(v) == 10:
            d = datetime.strptime(v, "%Y-%m-%d")
            return d.strftime("%Y-%m-%d") + (" 23:59:59" if end else " 00:00:00")
        if len(v) == 16:
            d = datetime.strptime(v, "%Y-%m-%d %H:%M")
            return d.strftime("%Y-%m-%d %H:%M:") + ("59" if end else "00")
        datetime.strptime(v, "%Y-%m-%d %H:%M:%S")
        return v
    except ValueError:
        return None


def web_filters(params):
    where, args = ["1=1"], []
    dfrom, dto = parse_dt(params.get("dfrom")), parse_dt(params.get("dto"), end=True)
    if dfrom:
        where.append("tarix >= ? AND (tarix || ' ' || saat) >= ?")
        args += [dfrom[:10], dfrom]
    if dto:
        where.append("tarix <= ? AND (tarix || ' ' || saat) <= ?")
        args += [dto[:10], dto]
    plate = re.sub(r"[^A-Z0-9]", "", (params.get("plate") or "").upper())
    if plate:
        where.append("REPLACE(nomre, '-', '') LIKE ?")
        args.append(f"%{plate}%")
    if params.get("dir") in DIRECTIONS:
        where.append("istiqamet = ?")
        args.append(params["dir"])
    if params.get("cam"):
        where.append("kamera = ?")
        args.append(params["cam"])
    if params.get("country"):
        where.append("olke = ?")
        args.append(params["country"])
    if params.get("qara") == "1":
        where.append("qara > 0")
    return " AND ".join(where), args


def web_query(db_path, params, page=1, export=False):
    where, args = web_filters(params)
    con = sqlite3.connect(db_path, timeout=5)
    try:
        con.execute("PRAGMA query_only = ON")
        total, n_in, n_out, n_bl = con.execute(
            "SELECT COUNT(*), COALESCE(SUM(istiqamet = ?), 0), COALESCE(SUM(istiqamet = ?), 0), "
            f"COALESCE(SUM(qara > 0), 0) FROM log WHERE {where}", [DIRECTIONS[0], DIRECTIONS[1]] + args).fetchone()
        limit, offset = (100000, 0) if export else (WEB_PER_PAGE, (page - 1) * WEB_PER_PAGE)
        rows = con.execute(
            "SELECT tarix, saat, kamera, istiqamet, nomre, olke, deqiqlik, qara, qara_sebeb FROM log "
            f"WHERE {where} ORDER BY tarix DESC, saat DESC, id DESC LIMIT ? OFFSET ?",
            args + [limit, offset]).fetchall()
        cams = [r[0] for r in con.execute("SELECT DISTINCT kamera FROM log ORDER BY kamera") if r[0]]
        return rows, total or 0, n_in or 0, n_out or 0, n_bl or 0, cams
    finally:
        con.close()


def _dogs_svg():
    """Veb səhifənin sağ aşağı küncü: iki it (sarı və ağ-qara) arxa ayaqları üstə durub oynayır."""
    COL = {
        "y": {"body": "#e9b53a", "belly": "#f6d98a", "dark": "#a8731a", "ear": "#9a6416", "out": "#5b3d0a",
              "paw": "#f6d98a"},
        "bw": {"body": "#f7f7f7", "belly": "#ffffff", "dark": "#1c1c1c", "ear": "#1c1c1c", "out": "#3a3a3a",
               "paw": "#ffffff"},
    }

    def dog(cx, flip, kind, begin):
        c = COL[kind]

        def el(x1, y1, x2, y2, fill, stroke=None):
            st = f' stroke="{stroke}" stroke-width="1"' if stroke else ""
            return (f'<ellipse cx="{(x1 + x2) / 2:g}" cy="{(y1 + y2) / 2:g}" rx="{abs(x2 - x1) / 2:g}" '
                    f'ry="{abs(y2 - y1) / 2:g}" fill="{fill}"{st}/>')

        def ln(pts, w, col):
            p = " ".join(f"{x:g},{y:g}" for x, y in pts)
            return (f'<polyline points="{p}" fill="none" stroke="{col}" stroke-width="{w}" stroke-linecap="round" '
                    'stroke-linejoin="round"/>')

        def leg(pts, w=4):
            return ln(pts, w + 2, c["out"]) + ln(pts, w, c["body"])

        def anim(kind_, values, dur, extra=""):
            return (f'<animateTransform attributeName="transform" type="{kind_}" values="{values}" dur="{dur}" '
                    f'begin="{begin}" repeatCount="indefinite"{extra}/>')

        hx, hy = 5, 42
        p = []
        tail = leg([(-8, 14), (-14, 19), (-17, 27)], 4)
        if kind == "bw":
            tail += el(-20, 24, -14, 30, c["dark"])
        p.append(f'<g>{anim("rotate", "-12 -8 14;12 -8 14;-12 -8 14", "0.38s")}{tail}</g>')
        for base in (-3, 4):
            p.append(leg([(base, 2), (base * 0.4, 13)], 5) + el(base - 3.5, 0, base + 3.5, 3.5, c["dark"], c["out"]))
        p.append(el(-9, 10, 9, 35, c["body"], c["out"]))
        p.append(el(2, 14, 9, 31, c["belly"]))
        if kind == "bw":
            p.append(el(-9, 18, -1, 33, c["dark"]))
        p.append(el(hx + 3, hy - 9, hx + 12, hy - 4, c["body"], c["out"]))
        p.append('<polygon points="9,40 20,42 16,34" fill="#d6336c" opacity="0"><animate attributeName="opacity" '
                 f'values="0;0;1;1;0;0" keyTimes="0;0.5;0.55;0.8;0.85;1" dur="0.7s" begin="{begin}" '
                 'repeatCount="indefinite"/></polygon>')
        p.append(el(hx - 7, hy - 7, hx + 7, hy + 7, c["body"], c["out"]))
        if kind == "bw":
            p.append(el(hx - 6, hy + 1, hx + 3, hy + 8, c["dark"]))
        p.append(el(hx + 3, hy - 5, hx + 14, hy + 2, c["body"], c["out"]))
        p.append(el(hx + 12, hy - 1, hx + 16, hy + 3, "#111111"))
        p.append(el(hx + 3, hy + 2, hx + 6.5, hy + 5.5, "#111111"))
        p.append(f'<g>{anim("rotate", "-8 1 48;8 1 48;-8 1 48", "0.45s")}{el(hx - 8, hy - 6, hx - 1, hy + 8, c["ear"], c["out"])}</g>')
        arms = ""
        for px, py in ((19, 33), (17, 25)):
            arms += leg([(6, 30), ((6 + px) / 2, (30 + py) / 2 - 3), (px, py)], 4) + el(
                px - 3, py - 2.5, px + 3, py + 2.5, c["paw"], c["out"])
        p.append(f'<g>{anim("translate", "0 0;0 3;0 0;0 -2;0 0", "0.9s")}{arms}</g>')
        f = -1 if flip else 1
        kt = ' keyTimes="0;0.25;0.5;1"'
        hop = anim("translate", "0 0;0 -3;0 0;0 0", "0.52s", kt)
        return (f'<g transform="translate({cx},61)"><g>{hop}'
                f'<g transform="scale({f},-1)">{"".join(p)}</g></g></g>')

    def lean(inner):
        return ('<g><animateTransform attributeName="transform" type="translate" values="-3 0;3 0;-3 0" dur="1.96s" '
                'repeatCount="indefinite"/>' + inner + '</g>')

    def svg(inner, cls=""):
        return (f'<svg{cls} xmlns="http://www.w3.org/2000/svg" viewBox="0 0 56 66" width="56" height="66">'
                + inner + '</svg>')

    # səhifə açılanda: sarı it soldan, ağ-qara it sağdan gəlir, ortada görüşüb «auuuuu» deyir, sonra sağ küncə keçirlər
    return ('<div class="dogrun" aria-hidden="true">'
            '<div class="dg dg1">' + svg(lean(dog(26, False, "y", "0s"))) + '</div>'
            '<div class="dg dg2">' + svg(lean(dog(26, True, "bw", "-0.3s")), ' class="face-l"')
            + svg(lean(dog(26, False, "bw", "-0.3s")), ' class="face-r"') + '</div>'
            '<div class="howl"><span>auuuuu</span></div></div>')


DOGS_SVG = _dogs_svg()


def html_page(title, body):
    return (f'<!doctype html><html lang="{LANG}"><head><meta charset="utf-8">'
            '<meta name="viewport" content="width=device-width, initial-scale=1">'
            f"<title>{escape(title)} — {BRAND_NAME}</title>"
            f'<link rel="icon" href="{WEB_FAVICON}"><style>{WEB_CSS}</style></head><body>{body}'
            f'<footer class="foot">© {datetime.now().year} {BRAND_OWNER} · {BRAND_NAME}</footer>{DOGS_SVG}</body></html>'
            ).encode("utf-8")


def render_login(error=""):
    err = f'<p class="err">{escape(error)}</p>' if error else ""
    return html_page("Giriş", f"""
<main><div class="card login"><h2 class="brand" style="margin-top:0">{WEB_LOGO}<span>{BRAND_NAME}<small>{BRAND_OWNER}</small></span></h2>
{err}
<form method="post" action="/login">
<label for="u">İstifadəçi adı</label><input id="u" name="username" autocomplete="username" autofocus required>
<label for="p">Parol</label><input id="p" name="password" type="password" autocomplete="current-password" required>
<button type="submit">Daxil ol</button></form></div></main>""")


def render_search(user, params, rows, total, n_in, n_out, n_bl, cams, page, lic=None):
    e = lambda v: escape("" if v is None else str(v), quote=True)

    def opts(options, current, all_label):
        out = [f'<option value="">{all_label}</option>']
        for o in options:
            out.append(f'<option value="{e(o)}"{" selected" if o == current else ""}>{e(o)}</option>')
        return "".join(out)

    body_rows = []
    for tarix, saat, kamera, ist, nomre, olke, deq, qara, sebeb in rows:
        cls = "in" if ist == DIRECTIONS[0] else "out"
        chip = olke or ""
        if olke == LABEL_EMBASSY:
            chip = f'<span class="chip red">{e(olke)}</span>'
        elif olke == LABEL_TAXI:
            chip = f'<span class="chip blue">{e(olke)}</span>'
        else:
            chip = e(olke)
        bl_cell = ""
        if qara:
            bl_cell = (f'<span class="bl-badge">{e(bl_label(qara))}</span>' +
                       (f'<span class="bl-note">{e(sebeb)}</span>' if sebeb else ""))
        body_rows.append(f'<tr class="{"bl" if qara else ""}"><td>{e(tarix)}</td><td>{e(saat)}</td><td>{e(kamera)}</td>'
                         f'<td class="{cls}">{e(ist)}</td><td class="plate">{e(nomre)}</td>'
                         f'<td>{chip}</td><td>{e(deq)}</td><td>{bl_cell}</td></tr>')
    table = ("".join(f"<th>{h}</th>" for h in WEB_HEADERS))
    if not body_rows:
        body_rows = [f'<tr><td colspan="{len(WEB_HEADERS)}" class="muted">Heç nə tapılmadı.</td></tr>']

    pages = max(1, -(-total // WEB_PER_PAGE))
    base = {k: v for k, v in params.items() if k != "page" and v != ""}

    def link(n, text):
        return f'<a href="/search?{e(urlencode({**base, "page": n}))}">{text}</a>'

    pager = ""
    if pages > 1:
        parts = []
        if page > 1:
            parts += [link(1, "« İlk"), link(page - 1, "‹ Əvvəlki")]
        parts.append(f'<span class="muted">Səhifə {page} / {pages}</span>')
        if page < pages:
            parts += [link(page + 1, "Növbəti ›"), link(pages, "Son »")]
        pager = f'<div class="pager">{"".join(parts)}</div>'

    return html_page("Nömrə axtarışı", f"""
{header_html(user, "search", lic)}
<main>
<div class="card"><form class="filters" method="get" action="/search">
<div><label>Tarixdən (saat ilə)</label><input type="datetime-local" name="dfrom" value="{e(params.get('dfrom'))}"></div>
<div><label>Tarixə (saat ilə)</label><input type="datetime-local" name="dto" value="{e(params.get('dto'))}"></div>
<div><label>Nömrə (hissəsi də olar)</label><input name="plate" value="{e(params.get('plate'))}" placeholder="məs. 90UV"></div>
<div><label>İstiqamət</label><select name="dir">{opts(DIRECTIONS, params.get('dir'), 'Hamısı')}</select></div>
<div><label>Kamera</label><select name="cam">{opts(cams, params.get('cam'), 'Hamısı')}</select></div>
<div><label>Ölkə / növ</label><select name="country">{opts([LABEL_STD, LABEL_EMBASSY, LABEL_TAXI], params.get('country'), 'Hamısı')}</select></div>
<div><label>Qara siyahı</label><select name="qara"><option value="">Hamısı</option><option value="1"{" selected" if params.get('qara') == "1" else ""}>Yalnız qara siyahı</option></select></div>
<div class="actions"><button type="submit">Axtar</button>
<button class="secondary" type="submit" formaction="/export.xlsx">Excel-ə yüklə</button></div>
</form></div>
<div class="card">
<div class="sum"><span>Tapıldı: <b>{total}</b></span><span>Giriş: <b>{n_in}</b></span><span>Çıxış: <b>{n_out}</b></span><span class="{"bad" if n_bl else ""}">Qara siyahı: <b>{n_bl}</b></span></div>
<div class="tw"><table><thead><tr>{table}</tr></thead><tbody>{"".join(body_rows)}</tbody></table></div>
{pager}</div></main>""")


class WebApp:
    """Daxili veb server: login/parol ilə giriş, tarix/saat/nömrə üzrə axtarış, Excel ixracı."""

    def __init__(self, get_users, db_path, get_cameras=None, license=None):
        self.get_users, self.db_path = get_users, db_path
        self.license = license
        self.get_cameras = get_cameras or (lambda: [])
        self.bl_edit = lambda: True                 # veb istifadəçilər qara siyahını dəyişə bilərmi (masaüstündə ayarlanır)
        self.bl_dirty = threading.Event()           # veb qara siyahını dəyişdi -> masaüstü yenidən oxusun
        self._live = None
        self.sessions, self.fails = {}, {}
        self.lock = threading.Lock()
        self.httpd = None
        self.error = ""

    def lic_status(self):
        return self.license.status() if self.license else None

    def live(self):
        """Canlı panel məlumatı (bir neçə brauzer eyni anda baxsa da bazaya saniyədə ~2 sorğu gedir)."""
        now = time.time()
        with self.lock:
            if self._live and now - self._live[0] < 0.5:
                return self._live[1]
        cams = [{"name": c["name"], "direction": c.get("direction", "GİRİŞ"), "pos": c.get("pos", "front"),
                 "lane": c.get("lane", "")} for c in self.get_cameras()]
        data = web_live(self.db_path, cams)
        with self.lock:
            self._live = (now, data)
        return data

    def start(self, port):
        self.stop()
        try:
            self.httpd = ThreadingHTTPServer(("0.0.0.0", int(port)), self._make_handler())
        except OSError as ex:
            self.httpd = None
            self.error = f"port {port} açılmadı ({ex.strerror or ex})"
            logging.error("Veb server başlamadı: %s", ex)
            return False
        self.httpd.daemon_threads = True
        threading.Thread(target=self.httpd.serve_forever, daemon=True).start()
        self.error = ""
        logging.info("Veb server işləyir: port %s", port)
        return True

    def stop(self):
        if self.httpd:
            try:
                self.httpd.shutdown()
                self.httpd.server_close()
            except Exception:
                pass
            self.httpd = None

    def _make_handler(self):
        app = self

        class Handler(BaseHTTPRequestHandler):
            server_version = "ParkingLogger"
            timeout = 20

            def log_message(self, fmt, *args):
                logging.info("WEB %s %s", self.client_address[0], fmt % args)

            def _send(self, code, body, ctype="text/html; charset=utf-8", extra=(), nonce=None):
                self.send_response(code)
                self.send_header("Content-Type", ctype)
                self.send_header("Content-Length", str(len(body)))
                self.send_header("Cache-Control", "no-store")
                self.send_header("X-Content-Type-Options", "nosniff")
                self.send_header("X-Frame-Options", "DENY")
                csp = "default-src 'none'; style-src 'unsafe-inline'; img-src data:; form-action 'self'; base-uri 'none'"
                if nonce:       # yalnız canlı panel səhifəsi üçün öz skriptimizə icazə
                    csp += f"; script-src 'nonce-{nonce}'; connect-src 'self'"
                self.send_header("Content-Security-Policy", csp)
                for k, v in extra:
                    self.send_header(k, v)
                self.end_headers()
                self.wfile.write(body)

            def _redirect(self, location, extra=()):
                self.send_response(303)
                self.send_header("Location", location)
                self.send_header("Content-Length", "0")
                for k, v in extra:
                    self.send_header(k, v)
                self.end_headers()

            def _user(self):
                raw = self.headers.get("Cookie")
                if not raw:
                    return None
                try:
                    token = SimpleCookie(raw)["pl_session"].value
                except Exception:
                    return None
                with app.lock:
                    rec = app.sessions.get(token)
                    if not rec:
                        return None
                    if rec[1] < time.time():
                        app.sessions.pop(token, None)
                        return None
                    return rec[0] if rec[0] in app.get_users() else None

            def do_GET(self):
                u = urlsplit(self.path)
                params = {k: v[0] for k, v in parse_qs(u.query, keep_blank_values=True).items()}
                user = self._user()
                if u.path == "/login":
                    return self._redirect("/panel") if user else self._send(200, render_login())
                if u.path == "/":
                    return self._redirect("/panel" if user else "/login")
                if u.path == "/api/live":
                    if not user:
                        return self._send(401, b'{"error":"login"}', "application/json; charset=utf-8")
                    try:
                        since = int(params["since"]) if "since" in params else None
                    except ValueError:
                        since = None
                    try:
                        last_id, events = web_notify(app.db_path, since)
                    except sqlite3.Error:
                        last_id, events = 0, []
                    payload = {"cams": app.live(), "notify": {"last_id": last_id, "events": events}}
                    return self._send(200, json.dumps(payload, ensure_ascii=False).encode("utf-8"),
                                      "application/json; charset=utf-8")
                if not user:
                    return self._redirect("/login")
                if u.path == "/blacklist":
                    try:
                        rows, total = web_bl_rows(app.db_path)
                    except sqlite3.Error as ex:
                        logging.error("Veb qara siyahı xətası: %s", ex)
                        return self._send(500, html_page("Xəta", "<main><p>Verilənlər bazası xətası.</p></main>"))
                    return self._send(200, render_blacklist(user, rows, total, app.lic_status(),
                                                            can_edit=app.bl_edit()))
                if u.path == "/license":
                    lic = app.lic_status()
                    if not lic:
                        return self._send(404, html_page("Tapılmadı", "<main><p>Lisenziya sistemi aktiv deyil.</p></main>"))
                    return self._send(200, render_license(user, lic))
                if u.path == "/panel":
                    nonce = secrets.token_urlsafe(16)
                    try:
                        notify = web_notify_page(app.db_path)
                    except sqlite3.Error:
                        notify = None
                    return self._send(200, render_panel(user, app.live(), nonce, notify, app.lic_status()), nonce=nonce)
                if u.path in ("/search", "/export.xlsx"):
                    if not u.query:      # ilk giriş: bu günün bütün qeydləri
                        today = datetime.now().strftime("%Y-%m-%d")
                        params = {"dfrom": today + "T00:00", "dto": today + "T23:59"}
                    try:
                        page = max(1, int(params.get("page") or 1))
                    except ValueError:
                        page = 1
                    try:
                        if u.path == "/export.xlsx":
                            return self._export(params)
                        rows, total, n_in, n_out, n_bl, cams = web_query(app.db_path, params, page)
                    except sqlite3.Error as ex:
                        logging.error("Veb axtarış xətası: %s", ex)
                        return self._send(500, html_page("Xəta", "<main><p>Verilənlər bazası xətası.</p></main>"))
                    return self._send(200, render_search(user, params, rows, total, n_in, n_out, n_bl, cams, page,
                                                         app.lic_status()))
                self._send(404, html_page("Tapılmadı", "<main><p>Səhifə tapılmadı.</p></main>"))

            def _export(self, params):
                rows = web_query(app.db_path, params, export=True)[0]
                wb = Workbook()
                ws = wb.active
                ws.title = "Nömrələr"
                ws.append(WEB_HEADERS + ["Səbəb"])
                for col, w in zip("ABCDEFGHI", (12, 10, 20, 11, 16, 14, 10, 22, 36)):
                    ws.column_dimensions[col].width = w
                for r in rows:
                    ws.append(list(r[:7]) + [bl_label(r[7]), r[8] or ""])
                    if r[7]:
                        mark_red(ws)
                bio = io.BytesIO()
                wb.save(bio)
                name = f"nomreler_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
                self._send(200, bio.getvalue(),
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           [("Content-Disposition", f'attachment; filename="{name}"')])

            def do_POST(self):
                path = urlsplit(self.path).path
                try:
                    length = int(self.headers.get("Content-Length") or 0)
                except ValueError:
                    length = 0
                if length > (300000 if path == "/blacklist" else 4096):
                    return self._send(413, html_page("Xəta", "<main><p>Sorğu çox böyükdür.</p></main>"))
                form = {k: v[0] for k, v in parse_qs(self.rfile.read(length).decode("utf-8", "ignore")).items()}
                if path == "/logout":
                    try:
                        token = SimpleCookie(self.headers.get("Cookie", ""))["pl_session"].value
                        with app.lock:
                            app.sessions.pop(token, None)
                    except Exception:
                        pass
                    return self._redirect("/login", [("Set-Cookie", "pl_session=; Max-Age=0; Path=/; HttpOnly; SameSite=Strict")])
                if path == "/blacklist":
                    user = self._user()
                    if not user:
                        return self._redirect("/login")
                    msg, ok = "", False
                    if app.bl_edit():
                        ok, msg = web_bl_apply(app.db_path, form)
                        logging.info("Veb qara siyahı (%s): %s → %s", user, form.get("act", ""), msg)
                        if ok:
                            app.bl_dirty.set()          # masaüstü proqram siyahını yenidən oxuyur
                    else:
                        msg = "Qara siyahını dəyişmək icazəsi söndürülüb."
                    rows, total = web_bl_rows(app.db_path)
                    return self._send(200, render_blacklist(user, rows, total, app.lic_status(), msg, ok,
                                                            can_edit=app.bl_edit()), )
                if path == "/license":
                    user = self._user()
                    if not user:
                        return self._redirect("/login")
                    if not app.license:
                        return self._send(404, html_page("Tapılmadı", "<main><p>Lisenziya sistemi aktiv deyil.</p></main>"))
                    ok, msg = app.license.redeem(form.get("key", ""))
                    logging.info("Veb lisenziya cəhdi (%s): %s", user, "uğurlu" if ok else msg)
                    return self._send(200, render_license(user, app.lic_status(), msg, ok))
                if path != "/login":
                    return self._send(404, html_page("Tapılmadı", "<main><p>Səhifə tapılmadı.</p></main>"))

                ip = self.client_address[0]
                now = time.time()
                with app.lock:
                    n, until = app.fails.get(ip, (0, 0))
                    if until > now:
                        return self._send(429, render_login("Çox sayda səhv cəhd. Bir neçə dəqiqə sonra yenidən cəhd edin."))
                    if until and until <= now:
                        n = 0
                name, pw = form.get("username", "").strip(), form.get("password", "")
                rec = app.get_users().get(name)
                ok = check_password(pw, rec) if rec else (check_password(pw, {"salt": "00", "hash": "x"}) and False)
                if not ok:
                    with app.lock:
                        n += 1
                        app.fails[ip] = (n, now + 300 if n >= 5 else 0)
                    logging.warning("Veb giriş uğursuz: %s (%s)", name, ip)
                    return self._send(401, render_login("İstifadəçi adı və ya parol səhvdir."))
                token = secrets.token_urlsafe(32)
                with app.lock:
                    app.fails.pop(ip, None)
                    app.sessions[token] = (name, now + SESSION_TTL)
                    for t in [t for t, r in app.sessions.items() if r[1] < now]:
                        app.sessions.pop(t, None)
                logging.info("Veb giriş: %s (%s)", name, ip)
                self._redirect("/panel", [("Set-Cookie",
                               f"pl_session={token}; Max-Age={SESSION_TTL}; Path=/; HttpOnly; SameSite=Strict")])

        return Handler


# ======================= CPU diaqnostikası =======================
def cpu_diagnostics(cam, progress, n_cams=1):
    """Prosessor yükünün harada olduğunu ölçür: dekodlama (videokartla / prosessorla), hərəkət yoxlaması, OCR.
    progress(mətn) çağırılaraq gedişat bildirilir; hazır hesabat mətnini qaytarır."""
    import cv2
    ncpu = os.cpu_count() or 4
    zone = parse_zone(cam.get("zone"))
    url = build_rtsp_url(cam)
    out = [f"Kamera: {cam['name']}   |   Kompüter: {ncpu} məntiqi nüvə"]
    _h = hw_info()
    out.append(f"Avadanlıq: {_h['cpu']}, {_h['physical']} fiziki / {_h['logical']} məntiqi nüvə, {_h['ram']:.0f} GB RAM; "
               f"onnxruntime: {', '.join(ort_providers()) or 'yoxdur'}")

    def cpu_pct(c0, w0, c1, w1):
        wall = max(w1 - w0, 1e-6)
        core = (c1 - c0) / wall * 100.0            # 100% = bir tam nüvə
        return core, core / ncpu                   # (nüvənin %-i, bütün kompüterin %-i)

    def decode_test(seconds, hw):
        old = PERF["hw_decode"]
        PERF["hw_decode"] = hw
        try:
            cap = open_capture(cv2, url)
            if not cap.isOpened():
                cap.release()
                return None
            info = stream_info(cv2, cap)
            for _ in range(10):                    # isinmə
                cap.grab()
            frames, c0, w0 = 0, time.process_time(), time.time()
            while time.time() - w0 < seconds:
                if cap.grab():
                    frames += 1
                else:
                    time.sleep(0.05)
            c1, w1 = time.process_time(), time.time()
            cap.release()
            core, machine = cpu_pct(c0, w0, c1, w1)
            return info, frames / (w1 - w0), core, machine
        finally:
            PERF["hw_decode"] = old

    progress("1/4: Boş vəziyyət ölçülür (3 san)...")
    c0, w0 = time.process_time(), time.time()
    time.sleep(3)
    base_core, base_machine = cpu_pct(c0, w0, time.process_time(), time.time())
    out.append(f"\n0) Proqram boşdadır: {base_core:.1f}% nüvə ({base_machine:.1f}% kompüter)")

    progress("2/4: Dekodlama, videokart ilə (8 san)...")
    hw = decode_test(8, True)
    if hw is None:
        return "Kameraya qoşulmaq olmadı. Əvvəlcə kamera ayarlarını 'Yoxla' ilə yoxlayın."
    out.append(f"1) Video axını: {hw[0]}")
    out.append(f"   Dekodlama (videokart cəhdi ilə): {hw[1]:.0f} kadr/san, {hw[2]:.0f}% nüvə = {hw[3]:.1f}% kompüter")

    progress("3/4: Dekodlama, yalnız prosessor ilə (8 san)...")
    sw = decode_test(8, False)
    if sw:
        out.append(f"   Dekodlama (yalnız prosessor):   {sw[1]:.0f} kadr/san, {sw[2]:.0f}% nüvə = {sw[3]:.1f}% kompüter")
        if sw[2] > 0 and hw[2] < sw[2] * 0.7:
            out.append("   -> Videokart dekodlaması İŞLƏYİR (prosessor yükü xeyli azalıb).")
        else:
            out.append("   -> Videokart dekodlaması İŞLƏMİR (yük demək olar ki, eynidir). Səbəb: H.265 axını və ya videokart sürücüsü.")

    progress("4/4: OCR ölçülür (təxminən 15 san)...")
    cap = open_capture(cv2, url)
    frame = None
    if cap.isOpened():
        for _ in range(5):
            ok, f = cap.read()
            if ok:
                frame = f
        cap.release()
    if frame is None:
        out.append("\n2) OCR üçün kadr alınmadı.")
    else:
        crop = crop_zone(frame, zone)
        read_plates(crop)                          # isinmə (model yüklənməsi daxil)
        times, c0, w0 = [], time.process_time(), time.time()
        for _ in range(8):
            t0 = time.time()
            read_plates(crop)
            times.append(time.time() - t0)
        c1, w1 = time.process_time(), time.time()
        n = len(times)
        wall_ms = sum(times) / n * 1000
        cpu_ms = (c1 - c0) / n * 1000              # bütün nüvələr üzrə cəmi CPU vaxtı
        fps = PERF.get("ocr_fps", 6)
        est = min(fps, 1000.0 / max(wall_ms, 1)) * cpu_ms / 1000.0 / ncpu * 100.0
        out.append(f"\n2) OCR (bir kadr, zona: {'bütün kadr' if not zone else cam.get('zone')}): "
                   f"{wall_ms:.0f} ms gözləmə, {cpu_ms:.0f} ms CPU vaxtı")
        out.append(f"   OCR aktiv olanda təxmini yük: {est:.1f}% kompüter ({PERF.get('threads')} nüvə, {fps} kadr/san limiti)")
        out.append(f"   {ocr_status()}")
        out.append("   (Maşın olmayan kadrda OCR yüngül olur; kadrda lövhə olanda bir qədər artır.)")

    # nəticə
    dec = (hw[3] if hw else 0)
    out.append("\nNəticə:")
    out.append(f"  - Dekodlama təxminən {dec:.0f}% kompüter yükü verir (bu kameradan).")
    if n_cams > 1:
        total = dec * n_cams
        verdict = ("bu kompüter çatmır, alt axın (H.264) və ya daha güclü kompüter lazımdır" if total > 60
                   else "kompüter çatır")
        out.append(f"  - Sizdə {n_cams} kamera var: yalnız dekodlama üçün təxminən {total:.0f}% kompüter yükü ({verdict}).")
    out.append("  - Dekodlama yükü kameraların sayı qədər artır; OCR yükü isə maşın sayına görə dəyişir.")
    return "\n".join(out)


# ======================= Kamera əlavə/redaktə pəncərəsi =======================
class CameraDialog(tk.Toplevel):
    def __init__(self, parent, cam=None, existing_names=()):
        super().__init__(parent)
        self.title("Kamera")
        self.resizable(False, False)
        self.result = None
        self.existing = set(existing_names) - ({cam["name"]} if cam else set())
        cam = dict(cam) if cam else {"type": "rtsp", "name": "", "ip": "", "port": 554,
                                     "user": "", "password": "", "direction": "GİRİŞ"}
        cam.setdefault("type", "isapi")
        if not cam.get("rtsp_path"):
            cam["rtsp_path"] = DEFAULT_RTSP_PATH
        cam.setdefault("zone", "0,0,100,100")
        cam.setdefault("pos", "front")
        cam.setdefault("lane", "")
        keys = ("name", "lane", "ip", "port", "user", "password", "direction", "rtsp_path", "zone")
        self.vars = {k: tk.StringVar(value=str(cam.get(k, ""))) for k in keys}
        self.vars["type"] = tk.StringVar(value=TYPE_LABELS.get(cam["type"], TYPE_LABELS["rtsp"]))
        self.vars["type"].trace_add("write", self._type_changed)
        self.vars["pos"] = tk.StringVar(value=POS_LABELS.get(cam["pos"], "Ön"))
        labels = [("Növ", "type"), ("Ad", "name"), ("Yol / zolaq (məs. Giriş 1)", "lane"), ("IP ünvan", "ip"), ("Port", "port"),
                  ("İstifadəçi", "user"), ("Parol", "password"), ("İstiqamət", "direction"),
                  ("Mövqe (ön / arxa kamera)", "pos"),
                  ("RTSP yolu (video)", "rtsp_path"),
                  ("Zona % (sol,yuxarı,sağ,aşağı)", "zone")]
        frm = ttk.Frame(self, padding=14)
        frm.pack()
        for i, (text, key) in enumerate(labels):
            ttk.Label(frm, text=text).grid(row=i, column=0, sticky="w", pady=4, padx=(0, 10))
            if key == "direction":
                w = ttk.Combobox(frm, textvariable=self.vars[key], values=DIRECTIONS,
                                 state="readonly", width=24)
            elif key == "type":
                w = ttk.Combobox(frm, textvariable=self.vars[key], values=list(TYPE_LABELS.values()),
                                 state="readonly", width=24)
            elif key == "pos":
                w = ttk.Combobox(frm, textvariable=self.vars[key], values=list(POS_LABELS.values()),
                                 state="readonly", width=24)
            else:
                w = ttk.Entry(frm, textvariable=self.vars[key], width=27,
                              show="*" if key == "password" else "")
            w.grid(row=i, column=1, pady=4)
        btns = ttk.Frame(frm)
        btns.grid(row=len(labels), column=0, columnspan=2, pady=(12, 0), sticky="e")
        ttk.Button(btns, text="Ləğv et", command=self.destroy).pack(side="right", padx=4)
        ttk.Button(btns, text="Yadda saxla", command=self.ok).pack(side="right")
        ttk.Button(btns, text="Yoxla", command=self.check).pack(side="right", padx=(0, 12))
        ttk.Button(btns, text="Alt axın (yüngül)", command=lambda: self._set_sub(1)).pack(side="left")
        ttk.Button(btns, text="Əsas axın", command=lambda: self._set_sub(0)).pack(side="left", padx=(6, 0))
        i18n_apply(self)
        self.transient(parent)
        self.grab_set()

    def _set_sub(self, n):
        """RTSP yolunu əsas (0) və ya alt (1) axına keçirir (alt axın prosessora xeyli yüngüldür)."""
        path = self.vars["rtsp_path"].get().strip() or DEFAULT_RTSP_PATH
        if "subtype=" in path:
            path = re.sub(r"subtype=\d+", f"subtype={n}", path)
        elif "/Streaming/Channels/" in path:
            path = re.sub(r"/Streaming/Channels/\d+", f"/Streaming/Channels/10{n + 1}", path)
        else:
            path = DEFAULT_RTSP_PATH.replace("subtype=0", f"subtype={n}")
        self.vars["rtsp_path"].set(path)

    def _type_changed(self, *args):
        port = self.vars["port"].get().strip()
        kind = TYPE_CODES.get(self.vars["type"].get())
        if kind == "rtsp" and port in ("", "80"):
            self.vars["port"].set("554")
        elif kind == "isapi" and port in ("", "554"):
            self.vars["port"].set("80")

    def check(self):
        v = {k: x.get().strip() for k, x in self.vars.items()}
        v["type"] = TYPE_CODES.get(v["type"], "rtsp")
        v["pos"] = POS_CODES.get(v["pos"], "front")
        try:
            v["port"] = int(v["port"] or 80)
        except ValueError:
            messagebox.showwarning(APP_TITLE, "Port rəqəm olmalıdır.", parent=self)
            return
        if not v["ip"]:
            messagebox.showwarning(APP_TITLE, "IP ünvanı yazın.", parent=self)
            return
        self.config(cursor="watch")
        self.update_idletasks()
        LAST_SNAPSHOT["path"] = ""
        msg = test_camera(v)
        self.config(cursor="")
        snap = LAST_SNAPSHOT["path"]
        if snap and os.path.exists(snap) and hasattr(os, "startfile"):
            try:
                os.startfile(snap)
            except OSError:
                pass
        messagebox.showinfo(APP_TITLE, msg, parent=self)

    def ok(self):
        v = {k: x.get().strip() for k, x in self.vars.items()}
        v["type"] = TYPE_CODES.get(v["type"], "rtsp")
        v["pos"] = POS_CODES.get(v["pos"], "front")
        if not v["name"] or not v["ip"] or not v["user"]:
            messagebox.showwarning(APP_TITLE, "Ad, IP və istifadəçi doldurulmalıdır.", parent=self)
            return
        if v["name"] in self.existing:
            messagebox.showwarning(APP_TITLE, "Bu adda kamera artıq var.", parent=self)
            return
        try:
            v["port"] = int(v["port"] or 80)
        except ValueError:
            messagebox.showwarning(APP_TITLE, "Port rəqəm olmalıdır.", parent=self)
            return
        if parse_zone(v.get("zone")) is None:
            messagebox.showwarning(APP_TITLE, "Zona 4 rəqəm olmalıdır: sol,yuxarı,sağ,aşağı (0-100 faiz).\n"
                                   "Məsələn: 0,40,100,100 (kadrın alt 60%-i). Bütün kadr üçün: 0,0,100,100", parent=self)
            return
        self.result = v
        self.destroy()


# ======================= Əsas pəncərə =======================
# ======================= Lisenziya =======================
LICENSE_SECRET = b"AQ-Parking::Azer-Qocayev::license::v1::7f3a9c1e"     # lisenziya faylının imzası üçün
LICENSE_KEY_RE = re.compile(r"^\s*AzerQocayev1984-(\d{1,3})\s*$", re.I)
LICENSE_MAX_KEYS = 100
TRIAL_DAYS = 30                 # ilk işə salmadan sonra pulsuz müddət (0 yazsanız, açar daxil edilənə qədər bağlı olur)


def add_months(d, n=1):
    y = d.year + (d.month - 1 + n) // 12
    m = (d.month - 1 + n) % 12 + 1
    return d.replace(year=y, month=m, day=min(d.day, calendar.monthrange(y, m)[1]))


class License:
    """Aylıq lisenziya: bitmə tarixi və açarla artırma. Vəziyyət imzalı faylda və bazanın surətində saxlanılır
    (faylı əl ilə dəyişmək və ya silmək lisenziyanı uzatmır)."""

    def __init__(self, path, db_path=None):
        self.path, self.db_path = path, db_path
        self.lock = threading.RLock()
        self.fails = []
        self._last_save = 0.0
        self.state = self._load()

    def _today(self):
        return date.today()

    @staticmethod
    def _sign(st):
        body = json.dumps({k: v for k, v in st.items() if k != "sig"}, sort_keys=True,
                          ensure_ascii=False).encode("utf-8")
        return hmac.new(LICENSE_SECRET, body, hashlib.sha256).hexdigest()

    def _valid(self, st):
        try:
            return isinstance(st, dict) and "expiry" in st and hmac.compare_digest(str(st.get("sig", "")), self._sign(st))
        except Exception:
            return False

    def _read_file(self):
        try:
            with open(self.path, "r", encoding="utf-8") as f:
                st = json.load(f)
        except FileNotFoundError:
            return None, False
        except Exception:
            return None, True
        return (st, False) if self._valid(st) else (None, True)

    def _read_db(self):
        if not self.db_path:
            return None
        try:
            con = sqlite3.connect(self.db_path, timeout=5)
            try:
                row = con.execute("SELECT v FROM meta WHERE k = 'license'").fetchone()
            finally:
                con.close()
            if row:
                st = json.loads(row[0])
                return st if self._valid(st) else None
        except Exception:
            return None
        return None

    def _write(self, st):
        st["sig"] = self._sign(st)
        os.makedirs(os.path.dirname(self.path) or ".", exist_ok=True)
        tmp = self.path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(st, f, ensure_ascii=False)
        os.replace(tmp, self.path)
        if self.db_path:
            try:
                con = sqlite3.connect(self.db_path, timeout=5)
                try:
                    con.execute("INSERT OR REPLACE INTO meta (k, v) VALUES ('license', ?)",
                                (json.dumps(st, ensure_ascii=False),))
                    con.commit()
                finally:
                    con.close()
            except Exception as ex:
                logging.warning("Lisenziya surəti bazaya yazılmadı: %s", ex)

    def _load(self):
        fst, bad = self._read_file()
        dst = self._read_db()
        cands = [x for x in (fst, dst) if x]
        if cands:
            st = max(cands, key=lambda x: x.get("seq", 0))
            if fst is None or fst.get("seq", 0) < st.get("seq", 0):
                self._write(dict(st))               # fayl silinib/dəyişdirilib: bazadakı surətdən bərpa
            return st
        if bad:
            return {"tamper": True, "seq": 0}       # fayl var, amma pozulub və bərpa mümkün deyil
        today = self._today()
        st = {"first_run": today.isoformat(), "expiry": (today + timedelta(days=TRIAL_DAYS)).isoformat(),
              "used": [], "seq": 1, "last_seen": time.time()}
        self._write(st)
        return st

    def _mk(self, active, level, expiry, days_left, text, short):
        return {"active": active, "level": level, "expiry": expiry, "days_left": days_left, "text": text,
                "short": short, "used_count": len(self.state.get("used", [])), "max_keys": LICENSE_MAX_KEYS,
                "first_run": self.state.get("first_run", "")}

    def status(self):
        with self.lock:
            st = self.state
            if st.get("tamper"):
                return self._mk(False, "bad", "", 0, "Lisenziya faylı pozulub. Lisenziya açarı daxil edin.",
                                "Lisenziya: xəta")
            expiry = date.fromisoformat(st["expiry"])
            days_left = (expiry - self._today()).days
            if time.time() < st.get("last_seen", 0) - 2 * 86400:
                return self._mk(False, "bad", expiry.isoformat(), days_left,
                                "Sistem saatı geri çəkilib. Saatı düzəldin, sonra proqram işləyəcək.", "Lisenziya: saat xətası")
            if days_left < 0:
                return self._mk(False, "bad", expiry.isoformat(), days_left,
                                f"Lisenziyanın müddəti {expiry.isoformat()} tarixində bitib. Nömrə qeydiyyatı dayandırılıb.",
                                f"Lisenziya bitib ({expiry.isoformat()})")
            level = "warn" if days_left <= 7 else "ok"
            text = f"Lisenziya aktivdir. Bitmə tarixi: {expiry.isoformat()} ({days_left} gün qalıb)"
            if level == "warn":
                text += ". Tezliklə bitir, lisenziyanı artırın."
            return self._mk(True, level, expiry.isoformat(), days_left, text,
                            f"Lisenziya: {expiry.isoformat()} ({days_left} gün)")

    def touch(self):
        """Sistem saatının geri çəkilməsini aşkarlamaq üçün son görülən vaxtı saatda bir yazır."""
        with self.lock:
            now = time.time()
            if self.state.get("tamper") or now <= self.state.get("last_seen", 0) or now - self._last_save < 3600:
                return
            self.state["last_seen"] = now
            self.state["seq"] = self.state.get("seq", 0) + 1
            self._last_save = now
            try:
                self._write(self.state)
            except Exception as ex:
                logging.warning("Lisenziya yazılmadı: %s", ex)

    def redeem(self, key):
        """Açarı yoxlayır; düzgündürsə lisenziyanı 1 ay artırır. (uğurlu, mesaj) qaytarır."""
        with self.lock:
            now = time.time()
            self.fails = [t for t in self.fails if now - t < 600]
            if len(self.fails) >= 5:
                return False, "Çox sayda səhv cəhd. 10 dəqiqə sonra yenidən cəhd edin."
            m = LICENSE_KEY_RE.match(key or "")
            n = int(m.group(1)) if m else 0
            if not m or not 1 <= n <= LICENSE_MAX_KEYS:
                self.fails.append(now)
                return False, "Lisenziya açarı yanlışdır."
            tamper = bool(self.state.get("tamper"))
            used = set(self.state.get("used", []))
            if n in used:
                self.fails.append(now)
                return False, "Lisenziya açarı yanlışdır."
            today = self._today()
            if tamper:
                base = today
            else:
                base = max(today, date.fromisoformat(self.state["expiry"]))
            new_expiry = add_months(base, 1)
            used.add(n)
            st = {k: v for k, v in self.state.items() if k not in ("sig", "tamper")}
            st.update({"expiry": new_expiry.isoformat(), "used": sorted(used),
                       "seq": int(time.time()) if tamper else self.state.get("seq", 0) + 1,
                       "last_seen": max(now, self.state.get("last_seen", 0)),
                       "first_run": self.state.get("first_run") or today.isoformat()})
            self._write(st)
            self.state = st
            return True, f"Lisenziya 1 ay artırıldı. Yeni bitmə tarixi: {new_expiry.isoformat()}"


# ======================= Telegram =======================
def tg_text(kind, plate, direction, camera, pos, tarix, saat, note=""):
    entered = direction == "GİRİŞ"
    if kind == "notify":
        head = f"{'🟢' if entered else '🔵'} <b>{escape(plate)}</b> {tr('giriş etdi') if entered else tr('çıxış etdi')}"
    else:
        head = f"⚠️ <b>{tr('QARA SİYAHI')}</b>: {escape(plate)} ({tr('giriş') if entered else tr('çıxış')})"
    lines = [head, f"{tr('Kamera')}: {escape(camera)} ({tr('Arxa') if pos == 'rear' else tr('Ön')})",
             f"{tr('Vaxt')}: {tarix} {saat}"]
    if note:
        lines.append(f"{tr('Qeyd')}: {escape(note)}")
    return "\n".join(lines)


class TelegramSender(threading.Thread):
    """Mesajları növbə ilə Telegram botuna göndərir (proqramı ləngitmir, uğursuz olanı təkrarlayır)."""
    API = "https://api.telegram.org/bot{token}/{method}"

    def __init__(self, get_cfg):
        super().__init__(daemon=True)
        self.get_cfg = get_cfg
        self.q = queue.Queue(maxsize=200)
        self.halt = threading.Event()
        self.status = "Hələ mesaj göndərilməyib"
        self.found = None                  # "Chat ID-ni tap" nəticəsi

    def _creds(self):
        c = self.get_cfg()
        return str(c.get("tg_token", "")).strip(), str(c.get("tg_chat", "")).strip()

    def configured(self):
        token, chat = self._creds()
        return bool(self.get_cfg().get("tg_enabled") and token and chat)

    def send(self, text):
        if self.configured():
            try:
                self.q.put_nowait(text)
            except queue.Full:
                pass

    def _clean(self, msg):
        token, _ = self._creds()
        return str(msg).replace(token, "***") if token else str(msg)      # token heç yerdə görünməsin

    def run(self):
        while not self.halt.is_set():
            try:
                text = self.q.get(timeout=1)
            except queue.Empty:
                continue
            self.deliver(text)
            time.sleep(0.4)

    def deliver(self, text, attempts=3):
        token, chat = self._creds()
        if not token or not chat:
            self.status = "Xəta: token və ya Chat ID yazılmayıb"
            return False
        err = ""
        for i in range(attempts):
            try:
                r = requests.post(self.API.format(token=token, method="sendMessage"),
                                  json={"chat_id": chat, "text": text, "parse_mode": "HTML",
                                        "disable_web_page_preview": True}, timeout=10)
                try:
                    data = r.json()
                except ValueError:
                    data = {}
                if r.status_code == 200 and data.get("ok"):
                    self.status = f"Göndərildi ({datetime.now():%H:%M:%S})"
                    return True
                err = data.get("description") or f"HTTP {r.status_code}"
                if r.status_code == 429:
                    time.sleep(min(int((data.get("parameters") or {}).get("retry_after", 2)), 10))
                    continue
                if r.status_code in (400, 401, 403, 404):
                    break                  # token və ya Chat ID səhvdir, təkrar mənasızdır
            except requests.RequestException as ex:
                err = f"{type(ex).__name__}: {self._clean(ex)}"
            time.sleep(1.5 * (i + 1))
        self.status = "Xəta: " + self._clean(err)[:200]
        logging.warning("Telegram: %s", self.status)
        return False

    def find_chats(self):
        """Botla yazışmış söhbətlərin Chat ID-lərini tapır: {id: ad}."""
        token, _ = self._creds()
        if not token:
            raise ValueError("Əvvəlcə Bot Token yazın")
        r = requests.get(self.API.format(token=token, method="getUpdates"), timeout=10)
        data = r.json()
        if not data.get("ok"):
            raise ValueError(data.get("description") or f"HTTP {r.status_code}")
        chats = {}
        for upd in data.get("result", []):
            for key in ("message", "channel_post", "edited_message", "my_chat_member"):
                m = upd.get(key)
                if m and "chat" in m:
                    ch = m["chat"]
                    chats[ch["id"]] = ch.get("title") or ch.get("username") or ch.get("first_name") or ""
        return chats


def play_alarm(kind="notify"):
    """Səs siqnalı ayrıca thread-də çalınır ki, pəncərə donmasın."""
    def run():
        try:
            import winsound
            seq = [(1100, 180), (1500, 180), (1100, 180), (1500, 400)] if kind == "notify" else [(1200, 250), (900, 250)]
            for freq, ms in seq:
                winsound.Beep(freq, ms)
        except Exception:
            pass
    threading.Thread(target=run, daemon=True).start()


class NotifyWindow(tk.Toplevel):
    """Bildiriş nömrəsi görünəndə çıxan ayrıca pəncərə: 'XXX giriş etdi' / 'XXX çıxış etdi'."""

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.title(f"{APP_TITLE} — {tr('Bildiriş')}")
        self.attributes("-topmost", True)
        self.geometry("540x420")
        self.resizable(False, False)
        self.protocol("WM_DELETE_WINDOW", self.ack)
        self.head = tk.Label(self, text="", font=("Consolas", 38, "bold"), pady=10)
        self.head.pack(fill="x")
        self.act = tk.Label(self, text="", font=("Segoe UI", 22, "bold"), fg="white", pady=8)
        self.act.pack(fill="x")
        self.info = tk.Label(self, text="", font=("Segoe UI", 11), wraplength=500, justify="center")
        self.info.pack(pady=8)
        self.history = tk.Listbox(self, height=6, font=("Segoe UI", 10))
        self.history.pack(fill="x", padx=12)
        ttk.Button(self, text="Təsdiq et (səsi dayandır)", command=self.ack).pack(pady=10)
        self.withdraw()

    def show(self, plate, direction, camera, tm, note):
        entered = direction == "GİRİŞ"
        action = tr("giriş etdi") if entered else tr("çıxış etdi")
        self.head.config(text=plate)
        self.act.config(text=action.upper(), bg="#1a7f37" if entered else "#1f6feb")
        self.info.config(text=f"{tm}  •  {camera}" + (f"\n{note}" if note else ""))
        self.history.insert(0, f"{tm}   {plate}   {action}   ({camera})")
        while self.history.size() > 30:
            self.history.delete("end")
        self.deiconify()
        self.lift()
        self.attributes("-topmost", True)

    def ack(self):
        self.app.stop_alarm()
        self.withdraw()


def lane_all(cameras, per_row=6):
    """Bütün yollar (ön + arxa kamera cütü) düz siyahı kimi; hər birinə istiqamət ('d') və açar ('key') əlavə olunur."""
    out = []
    for d, items in lane_groups(cameras, per_row):
        for x in items:
            if x:
                x["d"] = d
                x["key"] = f"{d}:{x['name'].lower()}"
                out.append(x)
    return out


class PlatePanel(tk.Canvas):
    """Qara fonda kvadrat pəncərələr: soldan sağa 6 ədəd bir cərgədə; ən azı 3 cərgə (1-ci giriş, 2-ci çıxış,
    3-cü əlavə, hələlik boş). Hər kvadrat bir yoldur (ön kameranın nömrəsi, altında arxa kameranın nömrəsi).
    Kvadratı siçanla istənilən xanaya sürüşdürmək olar; sağdakı «Kameralar» siyahısından da kvadrata buraxmaq olar.
    Yerləşdirmə «Ayarları saxla» ilə saxlanılır (self.slots = {yol_açarı: xana}; -1 = siyahıda, panelə qoyulmayıb)."""
    COLS, ROWS = 6, 3
    ACC = {"GİRİŞ": "#238636", "ÇIXIŞ": "#1f6feb"}
    VIEWS = {"front": ("front",), "rear": ("rear",), "all": ("front", "rear")}

    def __init__(self, master):
        super().__init__(master, highlightthickness=0, bg=DK["bg"])
        self.cams, self.data, self.blink, self.mode = [], {}, False, "all"
        self.slots = {}
        self.on_change = None       # yerləşdirmə dəyişəndə çağırılır
        self.on_outside = None      # kvadrat panelin kənarına buraxılanda çağırılır (xr, yr, açar)
        self.hit, self.drag, self.hover = [], None, None
        self.bind("<Configure>", lambda e: self.redraw())
        self.bind("<ButtonPress-1>", self._press)
        self.bind("<B1-Motion>", self._motion)
        self.bind("<ButtonRelease-1>", self._release)

    def set_cameras(self, cams):
        self.cams = [{"name": c["name"], "direction": c.get("direction", "GİRİŞ"), "pos": c.get("pos", "front"),
                      "lane": c.get("lane", "")} for c in cams]
        self.redraw()

    def set_mode(self, mode):
        self.mode = mode if mode in self.VIEWS else "all"
        self.redraw()

    def set_data(self, name, info):
        self.data[name] = info
        self.redraw()

    def tick(self):
        self.blink = not self.blink
        self.redraw()

    # ---- xanaların bölgüsü
    def lanes(self):
        return lane_all(self.cams, self.COLS)

    def cells(self):
        """{xana: yol}. Yeri saxlanmayan yollar susmaya görə: giriş -> 1-ci cərgə, çıxış -> 2-ci cərgə."""
        cells, pending = {}, []
        for ln in self.lanes():
            k = self.slots.get(ln["key"])
            if isinstance(k, int) and k < 0:
                continue
            if isinstance(k, int) and k >= 0 and k not in cells:
                cells[k] = ln
            else:
                pending.append(ln)
        for ln in pending:
            i = 0 if ln["d"] == "GİRİŞ" else self.COLS
            while i in cells:
                i += 1
            cells[i] = ln
        return cells

    def export(self):
        keys = {ln["key"] for ln in self.lanes()}
        out = {k: v for k, v in self.slots.items() if isinstance(v, int) and v < 0 and k in keys}
        for i, ln in self.cells().items():
            out[ln["key"]] = i
        return out

    def placed(self, key):
        return any(ln["key"] == key for ln in self.cells().values())

    def _count(self, cells):
        top = max(cells) + 1 if cells else 0
        return max(self.COLS * self.ROWS, -(-top // self.COLS) * self.COLS)

    def _changed(self):
        if self.on_change:
            try:
                self.on_change()
            except Exception:
                pass
        self.redraw()

    def move(self, key, target):
        cells = self.cells()
        lane = next((ln for ln in self.lanes() if ln["key"] == key), None)
        if lane is None:
            return
        src = next((i for i, ln in cells.items() if ln["key"] == key), None)
        if src == target:
            return
        other = cells.get(target)
        self.slots = self.export()
        if other is not None:
            self.slots[other["key"]] = src if src is not None else -1     # dolu xana ilə yer dəyişir
        self.slots[key] = target
        self._changed()

    def unplace(self, key):
        if not self.placed(key):
            return
        self.slots = self.export()
        self.slots[key] = -1
        self._changed()

    def cell_at(self, x, y):
        if x is None or y is None:
            return None
        for r in self.hit:
            if r["x"] <= x <= r["x"] + r["s"] and r["y"] <= y <= r["y"] + r["s"]:
                return r
        return None

    def set_hover(self, x, y):
        self.hover = self.cell_at(x, y)
        self.redraw()

    def drop_lane(self, key, x, y):
        r = self.cell_at(x, y)
        if r:
            self.move(key, r["i"])
            return True
        return False

    # ---- siçanla sürüşdürmə
    def _press(self, e):
        self.drag = None
        r = self.cell_at(e.x, e.y)
        if r and r["lane"]:
            self.drag = {"i": r["i"], "lane": r["lane"], "s": r["s"], "ox": e.x - r["x"], "oy": e.y - r["y"],
                         "sx": e.x, "sy": e.y, "mx": e.x, "my": e.y, "on": False}

    def _motion(self, e):
        d = self.drag
        if not d:
            return
        d["mx"], d["my"] = e.x, e.y
        if not d["on"] and abs(e.x - d["sx"]) + abs(e.y - d["sy"]) > 6:
            d["on"] = True
            self.config(cursor="fleur")
        if d["on"]:
            self.redraw()

    def _release(self, e):
        d, self.drag = self.drag, None
        self.config(cursor="")
        if d and d["on"]:
            W, H = self.winfo_width(), self.winfo_height()
            if 0 <= e.x < W and 0 <= e.y < H:
                r = self.cell_at(e.x, e.y)
                if r and r["i"] != d["i"]:
                    self.move(d["lane"]["key"], r["i"])
                    return
            elif self.on_outside:
                self.on_outside(e.x_root, e.y_root, d["lane"]["key"])
        self.redraw()

    def redraw(self):
        self.delete("all")
        self.hit = []
        W, H = self.winfo_width(), self.winfo_height()
        if W < 100 or H < 100:
            return
        if not self.cams:
            self.create_text(W / 2, H / 2, text=tr("Əvvəlcə 'Ayarlar' bölməsində kamera əlavə edin."),
                             fill=DK["muted"], font=("Segoe UI", 13))
            return
        cells = self.cells()
        n = self._count(cells)
        rows = n // self.COLS
        gap, margin = 10, 10
        s_w = (W - 2 * margin - gap * (self.COLS - 1)) / self.COLS
        s_h = (H - 2 * margin - gap * (rows - 1)) / rows
        s = max(60.0, min(s_w, s_h))
        x0 = (W - (self.COLS * s + (self.COLS - 1) * gap)) / 2
        drag = self.drag if (self.drag and self.drag["on"]) else None
        for i in range(n):
            r, c = divmod(i, self.COLS)
            tx, ty = x0 + c * (s + gap), margin + r * (s + gap)
            lane = cells.get(i)
            self.hit.append({"x": tx, "y": ty, "s": s, "i": i, "lane": lane})
            lifted = drag is not None and drag["i"] == i
            self.draw_tile(tx, ty, s, None if lifted else lane, self.ACC.get(lane["d"], "#8b949e") if lane else "#8b949e")
        target = self.cell_at(drag["mx"], drag["my"]) if drag else self.hover
        if target and (drag is None or target["i"] != drag["i"]):
            self.create_rectangle(target["x"] - 3, target["y"] - 3, target["x"] + target["s"] + 3,
                                  target["y"] + target["s"] + 3, outline="#d29922", width=3)
        if drag:
            self.draw_tile(drag["mx"] - drag["ox"], drag["my"] - drag["oy"], drag["s"], drag["lane"],
                           self.ACC.get(drag["lane"]["d"], "#8b949e"))

    def draw_tile(self, x, y, s, lane, accent):
        f = lambda k: ("Segoe UI", -max(8, int(s * k)))
        if lane is None:
            self.create_rectangle(x, y, x + s, y + s, outline=DK["border"], dash=(4, 3), fill=DK["bg"])
            self.create_text(x + s / 2, y + s / 2, text=tr("boş"), fill=DK["muted"], font=f(0.09))
            return
        rows = self.VIEWS.get(self.mode, self.VIEWS["all"])
        infos = []
        for pos in rows:
            cam = lane["cams"].get(pos)
            infos.append((pos, cam, (self.data.get(cam["name"]) or {}) if cam else {}))
        now = time.time()
        bl_any = any(i.get("plate") and i.get("bl") for _, _, i in infos)
        fresh = any(i.get("plate") and i.get("ts") and now - i["ts"] < 30 for _, _, i in infos)
        bg = (("#5a1d1d" if self.blink else "#3a1316") if bl_any else DK["card"])
        border = "#f85149" if bl_any else accent
        self.create_rectangle(x, y, x + s, y + s, fill=bg, outline=border, width=4 if (bl_any or fresh) else 2)
        self.create_rectangle(x, y, x + s, y + max(5, s * 0.04), fill=border, outline=border)
        title = lane["name"] if len(lane["name"]) <= 12 else lane["name"][:11] + "…"
        self.create_text(x + 8, y + s * 0.125, anchor="w", text=title, fill=DK["fg"],
                         font=("Segoe UI", -max(10, int(s * 0.085)), "bold"))
        self.create_text(x + s - 8, y + s * 0.125, anchor="e", text=tr(lane.get("d", "")), fill=accent,
                         font=("Segoe UI", -max(8, int(s * 0.055)), "bold"))
        top = y + s * 0.20
        rh = (s * 0.78) / len(infos)
        for k, (pos, cam, info) in enumerate(infos):
            ry = top + k * rh
            self.create_text(x + 8, ry + rh * 0.10, anchor="w", text=tr("ÖN" if pos == "front" else "ARXA"),
                             fill=DK["muted"], font=("Segoe UI", -max(8, int(s * 0.065)), "bold"))
            pw, ph = s * 0.88, min(s * 0.27, rh * 0.55)
            px, py = x + (s - pw) / 2, ry + rh * 0.20
            if cam is None or not info.get("plate"):
                self.create_rectangle(px, py, px + pw, py + ph, outline=DK["border"], dash=(4, 3))
                self.create_text(px + pw / 2, py + ph / 2, text="—", fill=DK["muted"], font=f(0.12))
                continue
            plate, country = info["plate"], info.get("country", "")
            fill, fg, ol = "#ffffff", "#111111", "#111111"
            if country == LABEL_EMBASSY:
                fill, fg, ol = "#c62828", "#ffffff", "#7f1d1d"
            elif country == LABEL_TAXI:
                fill, fg, ol = "#1e56b8", "#ffffff", "#12337a"
            self.create_rectangle(px, py, px + pw, py + ph, fill=fill, outline=ol, width=max(2, int(s * 0.02)))
            size = ph * 0.72 * (7 / max(7, len(plate)))
            self.create_text(px + pw / 2, py + ph / 2, text=plate, fill=fg,
                             font=("Consolas", -max(8, int(size)), "bold"))
            age = now - info["ts"] if info.get("ts") else None
            sub = (info.get("time", "") + ("  •  " + age_text(age) if age is not None else "")).strip()
            if info.get("bl"):
                self.create_text(px + pw / 2, py + ph + rh * 0.14, text=tr("QARA SİYAHI"), fill="#f85149",
                                 font=("Segoe UI", -max(8, int(s * 0.065)), "bold"))
            elif info.get("owner"):
                nm = info["owner"] if len(info["owner"]) <= 16 else info["owner"][:15] + "…"
                self.create_text(px + pw / 2, py + ph + rh * 0.13, text=nm, fill="#3fb950",
                                 font=("Segoe UI", -max(8, int(s * 0.07)), "bold"))
            else:
                self.create_text(px + pw / 2, py + ph + rh * 0.13, text=sub, fill=DK["muted"], font=f(0.06))


class DogFight(tk.Canvas):
    """Sağ aşağı küncdə: iki it (sarı və ağ-qara) arxa ayaqları üstə durub bir-biri ilə oynayır (animasiya)."""
    W, H = 170, 66
    COL = {
        "y": {"body": "#e9b53a", "belly": "#f6d98a", "dark": "#a8731a", "ear": "#9a6416", "out": "#5b3d0a",
              "paw": "#f6d98a"},
        "bw": {"body": "#f7f7f7", "belly": "#ffffff", "dark": "#1c1c1c", "ear": "#1c1c1c", "out": "#3a3a3a",
               "paw": "#ffffff"},
    }

    def __init__(self, master):
        super().__init__(master, width=self.W, height=self.H, bg=DK["bg"], highlightthickness=0)
        self.t0 = time.time()
        self.after(100, self._step)

    def _step(self):
        try:
            if not self.winfo_exists():
                return
            self.draw(time.time() - self.t0)
        except tk.TclError:
            return
        self.after(70, self._step)

    def draw(self, t):
        self.delete("all")
        self.create_line(6, self.H - 3, self.W - 6, self.H - 3, fill=DK["border"], width=2)
        a = math.sin(t * 3.2)                 # kim itələyir: bir irəli, bir geri
        self._dog(62 + 3 * a, 1, t, 0.0, "y", a)
        self._dog(108 + 3 * a, -1, t, 1.3, "bw", -a)

    def _dog(self, cx, f, t, ph, kind, lean):
        c = self.COL[kind]
        g = self.H - 5
        hop = max(0.0, math.sin(t * 6 + ph)) * 3
        sh = lean * 3
        X = lambda lx: cx + f * lx
        Y = lambda ly: g - ly - hop

        def ov(x1, y1, x2, y2, fill, outline=""):
            self.create_oval(X(x1), Y(y1), X(x2), Y(y2), fill=fill, outline=outline)

        def ln(pts, width, fill):
            flat = []
            for x, y in pts:
                flat += [X(x), Y(y)]
            self.create_line(*flat, width=width, fill=fill, capstyle="round", joinstyle="round")

        def leg(pts, width=4):
            ln(pts, width + 2, c["out"])
            ln(pts, width, c["body"])

        # quyruq (yellə)
        wag = 5 * math.sin(t * 16 + ph)
        ln([(-8, 14), (-14, 19), (-17, 27 + wag)], 6, c["out"])
        ln([(-8, 14), (-14, 19), (-17, 27 + wag)], 4, c["body"])
        if kind == "bw":
            ov(-20, 24 + wag, -14, 30 + wag, c["dark"])
        # arxa ayaqlar
        for k, base in enumerate((-3, 4)):
            fx = base + 2 * math.sin(t * 7 + ph + 3 * k)
            leg([(fx, 2 + (hop * 0.3 if k else 0)), (base * 0.4, 13)], 5)
            ov(fx - 3.5, 0, fx + 3.5, 3.5, c["dark"], c["out"])
        # bədən
        ov(-9 + sh * 0.3, 10, 9 + sh * 0.5, 35, c["body"], c["out"])
        ov(2 + sh * 0.5, 14, 9 + sh * 0.5, 31, c["belly"])
        if kind == "bw":
            ov(-9 + sh * 0.3, 18, -1 + sh * 0.4, 33, c["dark"])
        # baş
        hx, hy = 5 + sh, 42
        bite = math.sin(t * 9 + ph) > 0.35
        if bite:
            self.create_polygon(X(hx + 4), Y(hy - 2), X(hx + 15), Y(hy), X(hx + 11), Y(hy - 8),
                                fill="#d6336c", outline="")
            ov(hx + 3, hy - 9, hx + 12, hy - 4, c["body"], c["out"])
        ov(hx - 7, hy - 7, hx + 7, hy + 7, c["body"], c["out"])
        if kind == "bw":
            ov(hx - 6, hy + 1, hx + 3, hy + 8, c["dark"])
        ov(hx + 3, hy - 5, hx + 14, hy + 2, c["body"], c["out"])
        ov(hx + 12, hy - 1, hx + 16, hy + 3, "#111111")
        ov(hx + 3, hy + 2, hx + 6.5, hy + 5.5, "#111111")
        ex = 2 * math.sin(t * 9 + ph)
        ov(hx - 8 + ex, hy - 6, hx - 1 + ex, hy + 8, c["ear"], c["out"])
        # ön ayaqlar (rəqibin sinəsinə dayanır)
        s1 = math.sin(t * 7 + ph)
        s2 = math.sin(t * 7 + ph + 2)
        sx, sy = 6 + sh * 0.8, 30
        for px, py in ((19 + lean * 3, 33 + 3 * s1), (17 + lean * 3, 25 + 3 * s2)):
            leg([(sx, sy), ((sx + px) / 2, (sy + py) / 2 - 3), (px, py)], 4)
            ov(px - 3, py - 2.5, px + 3, py + 2.5, c["paw"], c["out"])


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        apply_dark_theme(self)
        self.title(f"{APP_TITLE} — {BRAND_OWNER}")
        self.geometry("1400x780")
        self.minsize(1100, 560)
        self.cfg = load_config()
        set_lang(self.cfg.get("lang", "az"))
        if self.cfg.get("perf_profile") != PERF_PROFILE:        # bu versiyada ilk açılış: kompüterə uyğun ayarlar
            self.cfg.update(recommend_perf())
            self.cfg["perf_profile"] = PERF_PROFILE
            try:
                save_config(self.cfg)
            except OSError:
                pass
        apply_perf(self.cfg)
        self.gov = Governor()
        self.gov.start()
        self.store = Store()
        self.bl = self.store.bl_all()
        self.watch = self.store.notify_all()
        self.watch_seen = {}
        self.alarm_stop, self.alarm_job, self.alarm_deadline = True, None, 0.0
        self.lic = License(os.path.join(DATA_ROOT, "license.dat"), os.path.join(DATA_DIR, "nomreler.db"))
        self._lic_cache = (0.0, None)
        self.lic_stopped = False
        self.tg = TelegramSender(lambda: self.cfg)
        self.tg.start()
        self.web = WebApp(lambda: self.cfg.get("web_users", {}), os.path.join(DATA_DIR, "nomreler.db"),
                          lambda: self.cfg.get("cameras", []), self.lic)
        self.web.bl_edit = lambda: bool(self.cfg.get("web_bl_edit", True))
        self.q = queue.Queue()
        self.dq = queue.Queue()
        self.diag_running = False
        self.status = {}
        self.stop_event = threading.Event()
        self.workers = []
        self.last_seen = {}
        self.last_results = []
        self.running = False

        try:
            self._icon = tk.PhotoImage(data=BRAND_ICON_B64)
            self.iconphoto(True, self._icon)
            self._logo = tk.PhotoImage(data=BRAND_LOGO_B64)
        except tk.TclError:
            self._logo = None
        hdr = ttk.Frame(self)
        hdr.pack(fill="x", padx=12, pady=(8, 0))
        if self._logo:
            ttk.Label(hdr, image=self._logo).pack(side="left")
        self.lic_label = tk.Label(hdr, text="", font=("Segoe UI", 10, "bold"), padx=12, pady=6)
        self.lic_label.pack(side="right")
        self.lang_var = tk.StringVar(value=dict(LANGS).get(LANG, "Azərbaycan"))
        lang_cb = ttk.Combobox(hdr, textvariable=self.lang_var, values=[n for _, n in LANGS],
                               state="readonly", width=12)
        lang_cb.pack(side="right", padx=(0, 12))
        lang_cb.bind("<<ComboboxSelected>>", self.on_lang)
        ttk.Label(hdr, text="Dil:").pack(side="right", padx=(0, 6))
        foot = tk.Frame(self, bg=DK["bg"])
        foot.pack(side="bottom", fill="x")
        self.dogs = DogFight(foot)
        self.dogs.pack(side="right", padx=(0, 10))
        ttk.Label(foot, text=f"© {datetime.now().year} {BRAND_OWNER}  •  {BRAND_NAME}",
                  foreground=DK_MUTED).pack(side="left", expand=True, pady=(0, 4))
        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=8, pady=8)
        self.tab_live = ttk.Frame(nb, padding=10)
        self.tab_search = ttk.Frame(nb, padding=10)
        self.tab_panel = ttk.Frame(nb, padding=4)
        self.tab_video = ttk.Frame(nb, padding=10)
        self.tab_web = ttk.Frame(nb, padding=10)
        self.tab_bl = ttk.Frame(nb, padding=10)
        self.tab_wl = ttk.Frame(nb, padding=10)
        self.tab_tg = ttk.Frame(nb, padding=10)
        self.tab_lic = ttk.Frame(nb, padding=10)
        self.tab_set = ttk.Frame(nb, padding=10)
        nb.add(self.tab_panel, text="  Panel  ")
        nb.add(self.tab_live, text="  Canlı  ")
        nb.add(self.tab_search, text="  Axtarış / Hesabat  ")
        nb.add(self.tab_bl, text="  Qara siyahı  ")
        nb.add(self.tab_wl, text="  Ağ siyahı  ")
        nb.add(self.tab_video, text="  Video analiz  ")
        nb.add(self.tab_web, text="  Veb giriş  ")
        nb.add(self.tab_tg, text="  Telegram  ")
        nb.add(self.tab_set, text="  Ayarlar  ")
        nb.add(self.tab_lic, text="  Lisenziya  ")
        self.build_panel()
        self.build_live()
        self.build_search()
        self.build_blacklist()
        self.build_whitelist()
        self.build_video()
        self.build_web()
        self.build_telegram()
        self.build_license()
        self.build_settings()

        self.nw = NotifyWindow(self)
        self.apply_lang()
        self.lic_tick()
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.after(300, self.poll)
        self.restart_web()
        if self.cfg["cameras"]:
            self.start_monitoring()

    # ---------- Lisenziya ----------
    def lic_status(self, force=False):
        ts, st = self._lic_cache
        if force or st is None or time.time() - ts > 2:
            st = self.lic.status()
            self._lic_cache = (time.time(), st)
        return st

    def lic_tick(self):
        st = self.lic_status(force=True)
        bg, fg = {"ok": ("#12261a", "#3fb950"), "warn": ("#2d2208", "#d29922"), "bad": ("#2d1215", "#f85149")}[st["level"]]
        self.lic_label.config(text=st["short"], bg=bg, fg=fg)
        if hasattr(self, "lic_big"):
            self.lic_big.config(text=st["text"], fg=fg)
            self.lic_exp.config(text=f"Bitmə tarixi: {st['expiry'] or '—'}")
            self.lic_left.config(text=f"Qalan gün: {st['days_left'] if st['expiry'] else '—'}")
        if not st["active"]:
            if self.running:
                self.stop_monitoring()
                self.status = {c["name"]: "Lisenziya bitib" for c in self.cfg["cameras"]}
                self.refresh_cam_tree()
            self.lic_stopped = True
        elif self.lic_stopped and self.cfg["cameras"] and not self.diag_running:
            self.lic_stopped = False
            self.start_monitoring()
        self.lic.touch()

    def build_license(self):
        t = self.tab_lic
        ttk.Label(t, text="Lisenziya", font=("Segoe UI", 12, "bold")).pack(anchor="w")
        self.lic_big = tk.Label(t, text="", font=("Segoe UI", 14, "bold"), anchor="w", justify="left", wraplength=900)
        self.lic_big.pack(anchor="w", pady=(10, 6))
        self.lic_exp = ttk.Label(t, text="", font=("Segoe UI", 11))
        self.lic_exp.pack(anchor="w")
        self.lic_left = ttk.Label(t, text="", font=("Segoe UI", 11))
        self.lic_left.pack(anchor="w")
        box = ttk.LabelFrame(t, text="Lisenziyanı artır", padding=12)
        box.pack(anchor="w", fill="x", pady=16)
        row = ttk.Frame(box)
        row.pack(anchor="w", pady=8)
        self.lic_key = tk.StringVar()
        ttk.Entry(row, textvariable=self.lic_key, width=30, show="•").pack(side="left")
        ttk.Button(row, text="Lisenziyanı artır", command=self.lic_redeem).pack(side="left", padx=8)
        self.lic_msg = tk.Label(box, text="", anchor="w", justify="left", wraplength=800)
        self.lic_msg.pack(anchor="w")
        ttk.Label(t, text="Lisenziya müddəti bitəndə yeni nömrələr qeydə alınmır (köhnə qeydlərə baxmaq və axtarmaq "
                          "mümkün qalır). Eyni məlumat veb girişdə də göstərilir və orada da artırmaq olar.",
                  foreground=DK_MUTED, wraplength=900, justify="left").pack(anchor="w")
        self.lic_tick()

    def lic_redeem(self):
        ok, msg = self.lic.redeem(self.lic_key.get())
        self.lic_msg.config(text=msg, fg="#3fb950" if ok else "#f85149")
        if ok:
            self.lic_key.set("")
        self.lic_status(force=True)
        self.lic_tick()

    def on_lang(self, _event=None):
        codes = {n: c for c, n in LANGS}
        set_lang(codes.get(self.lang_var.get(), "az"))
        self.cfg["lang"] = LANG
        try:
            save_config(self.cfg)
        except OSError:
            pass
        self.apply_lang()

    def apply_lang(self):
        """Bütün pəncərələri seçilmiş dilə çevirir."""
        i18n_apply(self)
        self.lic_status(force=True)
        self.lic_tick()
        self.refresh_cam_tree()
        self.refresh_set_tree()
        self.panel.redraw()
        self.wl_refresh()
        self.bl_refresh()
        self.cams_refresh()
        self.side_notify_refresh()

    # ---------- Telegram ----------
    def build_telegram(self):
        t = self.tab_tg
        ttk.Label(t, text="Telegram bildirişləri", font=("Segoe UI", 12, "bold")).pack(anchor="w")
        ttk.Label(t, text="Bildiriş nömrəsi kamerada görünəndə mesaj Telegram botuna göndərilir "
                          "(məsələn: «90UV660 giriş etdi»).", wraplength=900, justify="left").pack(anchor="w", pady=(2, 10))
        c = self.cfg
        self.tg_on = tk.BooleanVar(value=bool(c.get("tg_enabled", False)))
        self.tg_token = tk.StringVar(value=str(c.get("tg_token", "")))
        self.tg_chat = tk.StringVar(value=str(c.get("tg_chat", "")))
        self.tg_n = tk.BooleanVar(value=bool(c.get("tg_notify", True)))
        self.tg_b = tk.BooleanVar(value=bool(c.get("tg_blacklist", False)))
        ttk.Checkbutton(t, text="Telegram bildirişləri aktiv olsun", variable=self.tg_on).pack(anchor="w")
        form = ttk.Frame(t)
        form.pack(anchor="w", pady=10)
        ttk.Label(form, text="Bot Token:").grid(row=0, column=0, sticky="w", pady=4, padx=(0, 10))
        self.tg_token_entry = ttk.Entry(form, textvariable=self.tg_token, width=52, show="*")
        self.tg_token_entry.grid(row=0, column=1, pady=4)
        ttk.Button(form, text="Göstər", command=self.tg_toggle_token).grid(row=0, column=2, padx=6)
        ttk.Label(form, text="Chat ID:").grid(row=1, column=0, sticky="w", pady=4, padx=(0, 10))
        ttk.Entry(form, textvariable=self.tg_chat, width=24).grid(row=1, column=1, sticky="w", pady=4)
        ttk.Button(form, text="Chat ID-ni tap", command=self.tg_find).grid(row=1, column=2, padx=6)
        ttk.Checkbutton(t, text="Bildiriş nömrələri göndərilsin (giriş etdi / çıxış etdi)",
                        variable=self.tg_n).pack(anchor="w")
        ttk.Checkbutton(t, text="Qara siyahı nömrələri də göndərilsin", variable=self.tg_b).pack(anchor="w")
        row = ttk.Frame(t)
        row.pack(anchor="w", pady=12)
        ttk.Button(row, text="Yadda saxla", command=self.tg_save).pack(side="left", padx=(0, 8))
        ttk.Button(row, text="Test mesajı göndər", command=self.tg_test).pack(side="left")
        self.tg_status = ttk.Label(t, text="", font=("Segoe UI", 10, "bold"))
        self.tg_status.pack(anchor="w")
        ttk.Label(t, foreground=DK_MUTED, wraplength=900, justify="left", text=(
            "Necə qurulur: 1) Telegram-da @BotFather-ə /newbot yazıb bot yaradın və Token-i bura yapışdırın. "
            "2) Öz hesabınızla botun söhbətində /start yazın (qrupa göndərmək istəyirsinizsə, botu qrupa əlavə edib "
            "orada bir mesaj yazın). 3) «Chat ID-ni tap» düyməsini basın. 4) «Yadda saxla», sonra «Test mesajı göndər». "
            "Token config.json faylında saxlanılır, onu kənar şəxslərə verməyin. Mesaj göndərmək üçün bu kompüterdə "
            "internet olmalıdır.")).pack(anchor="w", pady=(12, 0))

    def tg_toggle_token(self):
        self.tg_token_entry.config(show="" if self.tg_token_entry.cget("show") else "*")

    def tg_save(self):
        self.cfg.update({"tg_enabled": bool(self.tg_on.get()), "tg_token": self.tg_token.get().strip(),
                         "tg_chat": self.tg_chat.get().strip(), "tg_notify": bool(self.tg_n.get()),
                         "tg_blacklist": bool(self.tg_b.get())})
        save_config(self.cfg)
        messagebox.showinfo(APP_TITLE, "Telegram ayarları saxlanıldı.")

    def tg_test(self):
        self.tg_save_quiet()
        if not (self.cfg.get("tg_token") and self.cfg.get("tg_chat")):
            messagebox.showwarning(APP_TITLE, "Əvvəlcə Bot Token və Chat ID yazın.")
            return
        self.tg.status = "Göndərilir..."
        text = tg_text("notify", "TEST123", "GİRİŞ", "Sınaq kamerası", "front", datetime.now().strftime("%Y-%m-%d"),
                       datetime.now().strftime("%H:%M:%S"), "Bu test mesajıdır")
        threading.Thread(target=lambda: self.tg.deliver(text, attempts=1), daemon=True).start()

    def tg_save_quiet(self):
        self.cfg.update({"tg_token": self.tg_token.get().strip(), "tg_chat": self.tg_chat.get().strip()})
        save_config(self.cfg)

    def tg_find(self):
        self.tg_save_quiet()
        self.tg.status = "Chat ID axtarılır..."

        def work():
            try:
                self.tg.found = {"chats": self.tg.find_chats(), "error": ""}
            except Exception as ex:
                self.tg.found = {"chats": {}, "error": self.tg._clean(f"{type(ex).__name__}: {ex}")}
        threading.Thread(target=work, daemon=True).start()

    def poll_tg(self):
        st = self.tg.status
        if self.tg_status.cget("text") != st:
            ok = st.startswith("Göndərildi")
            self.tg_status.config(text=st, foreground="#3fb950" if ok else ("#f85149" if st.startswith("Xəta") else "#555"))
        found, self.tg.found = self.tg.found, None
        if found is not None:
            if found["error"]:
                self.tg.status = "Xəta: " + found["error"][:200]
            elif not found["chats"]:
                self.tg.status = "Chat tapılmadı: əvvəlcə botun söhbətində /start yazın"
                messagebox.showinfo(APP_TITLE, "Heç bir söhbət tapılmadı.\nTelegram-da botunuzu açıb /start yazın "
                                    "(qrup üçün botu qrupa əlavə edib bir mesaj yazın), sonra yenidən basın.")
            else:
                ids = list(found["chats"])
                self.tg_chat.set(str(ids[0]))
                self.tg.status = f"Chat ID tapıldı: {ids[0]}"
                if len(ids) > 1:
                    messagebox.showinfo(APP_TITLE, "Bir neçə söhbət tapıldı, birincisi yazıldı:\n" + "\n".join(
                        f"{i}  —  {n}" for i, n in found["chats"].items()))

    def cam_pos(self, name):
        for c in self.cfg.get("cameras", []):
            if c["name"] == name:
                return c.get("pos", "front")
        return "front"

    def tg_notify(self, kind, plate, direction, camera, tarix, saat, note=""):
        tg = getattr(self, "tg", None)
        if tg is None or not self.cfg.get("tg_notify" if kind == "notify" else "tg_blacklist", kind == "notify"):
            return
        tg.send(tg_text(kind, plate, direction, camera, self.cam_pos(camera), tarix, saat, note))

    # ---------- Panel ----------
    def build_panel(self):
        side = ttk.Frame(self.tab_panel, width=190)
        side.pack(side="left", fill="y", padx=(0, 8))
        side.pack_propagate(False)
        ttk.Label(side, text="MENYU", font=("Segoe UI", 9, "bold"), foreground=DK_MUTED).pack(anchor="w", pady=(6, 6))
        self.panel_view = tk.StringVar(value="all")
        ttk.Style().configure("Menu.Toolbutton", padding=(10, 10), font=("Segoe UI", 10, "bold"))
        for key, text in (("all", "Hamısı"), ("front", "Ön kameralar"), ("rear", "Arxa kameralar"),
                          ("notify", "Bildiriş nömrələri")):
            ttk.Radiobutton(side, text=text, value=key, variable=self.panel_view, style="Menu.Toolbutton",
                            command=self.show_panel_view).pack(fill="x", pady=2)
        ttk.Label(side, text="SAĞ PANEL", font=("Segoe UI", 9, "bold"), foreground=DK_MUTED).pack(anchor="w",
                                                                                                    pady=(14, 6))
        self.right_mode = "notify"
        self.right_var = tk.StringVar(value="notify")
        for key, text in (("notify", "Bildirişlər"), ("cams", "Kameralar")):
            ttk.Radiobutton(side, text=text, value=key, variable=self.right_var, style="Menu.Toolbutton",
                            command=self.on_right).pack(fill="x", pady=2)
        self.build_side_notify(self.tab_panel)
        self.build_side_cams(self.tab_panel)
        content = ttk.Frame(self.tab_panel)
        content.pack(side="left", fill="both", expand=True)
        self.panel = PlatePanel(content)
        slots = self.cfg.get("tile_slots")
        if not isinstance(slots, dict):             # köhnə «tile_order» ayarından köçürmə
            slots, old, off = {}, self.cfg.get("tile_order") or {}, 0
            for d in ("GİRİŞ", "ÇIXIŞ"):
                lst = old.get(d) if isinstance(old.get(d), list) else []
                for i, k in enumerate(lst):
                    if k:
                        slots[f"{d}:{k}"] = off + i
                if d == "GİRİŞ":
                    off = max(self.panel.COLS, -(-len(lst) // self.panel.COLS) * self.panel.COLS)
        self.panel.slots = {k: v for k, v in slots.items() if isinstance(v, int)}
        self.panel.on_change = self.on_layout_change
        self.panel.on_outside = self.grid_drop_outside
        self.panel.pack(fill="both", expand=True)
        self.build_notify(content)
        self.refresh_panel()
        self.show_right("notify")

    # ---------- Kvadratların yeri və «Kameralar» siyahısı ----------
    def save_layout(self):
        self.cfg["tile_slots"] = self.panel.export()
        try:
            save_config(self.cfg)
            self.layout_msg.config(text=tr("Saxlanıldı"), fg="#3fb950")
        except Exception as ex:
            logging.error("Kvadratların yeri saxlanmadı: %s", ex)
            self.layout_msg.config(text=tr("Xəta"), fg="#f85149")

    def on_layout_change(self):
        self.cams_refresh()
        self.layout_msg.config(text=tr("Dəyişikliklər saxlanmayıb"), fg="#d29922")

    def build_side_cams(self, parent):
        """Sağ panelin ikinci görünüşü: bütün yollar siyahıda; siçanla tutub istənilən kvadrata buraxmaq olar."""
        f = self.side_cams = tk.Frame(parent, width=270, bg=DK["card"], highlightthickness=1,
                                      highlightbackground=DK["border"])
        f.pack_propagate(False)
        tk.Label(f, text="Kameralar", bg=DK["card"], fg=DK["fg"], font=("Segoe UI", 11, "bold"), anchor="w",
                 padx=8, pady=6).pack(fill="x")
        tk.Label(f, text="Kameranı siçanla tutub istədiyiniz kvadrata buraxın. Geri qaytarmaq üçün bu siyahıya "
                         "buraxın.", bg=DK["card"], fg=DK_MUTED, font=("Segoe UI", 9), wraplength=245,
                 justify="left", anchor="w", padx=8).pack(fill="x")
        self.cam_list = tk.Listbox(f, bg=DK["field"], fg=DK["fg"], selectbackground=DK["btn_h"],
                                   selectforeground=DK["fg"], activestyle="none", relief="flat",
                                   highlightthickness=0, font=("Segoe UI", 10), exportselection=False)
        self.cam_list.pack(fill="both", expand=True, padx=8, pady=8)
        row = tk.Frame(f, bg=DK["card"])
        row.pack(fill="x", padx=8, pady=(0, 8))
        ttk.Button(row, text="Ayarları saxla", command=self.save_layout).pack(side="left")
        self.layout_msg = tk.Label(row, text="", bg=DK["card"], fg=DK_MUTED, font=("Segoe UI", 9))
        self.layout_msg.pack(side="left", padx=8)
        self.cam_keys, self._cdrag, self._ghost = [], None, None
        self.cam_list.bind("<ButtonPress-1>", self._cl_press)
        self.cam_list.bind("<B1-Motion>", self._cl_motion)
        self.cam_list.bind("<ButtonRelease-1>", self._cl_release)

    def cams_refresh(self):
        lb = getattr(self, "cam_list", None)
        if lb is None:
            return
        lanes = self.panel.lanes()
        self.cam_keys = [ln["key"] for ln in lanes]
        lb.delete(0, "end")
        for i, ln in enumerate(lanes):
            placed = self.panel.placed(ln["key"])
            lb.insert("end", f"{'●' if placed else '○'}  {ln['name']}   ·   {tr(ln['d'])}")
            lb.itemconfig(i, foreground=DK_MUTED if placed else DK["fg"])

    def _cl_press(self, e):
        self._cdrag = None
        i = self.cam_list.nearest(e.y)
        bb = self.cam_list.bbox(i) if i >= 0 else None
        if i < 0 or i >= len(self.cam_keys) or not bb or not (bb[1] <= e.y <= bb[1] + bb[3]):
            return
        self.cam_list.selection_clear(0, "end")
        self.cam_list.selection_set(i)
        self._cdrag = {"key": self.cam_keys[i], "on": False, "sx": e.x_root, "sy": e.y_root}

    def _cl_motion(self, e):
        d = self._cdrag
        if not d:
            return
        if not d["on"] and abs(e.x_root - d["sx"]) + abs(e.y_root - d["sy"]) > 6:
            d["on"] = True
            name = next((ln["name"] for ln in self.panel.lanes() if ln["key"] == d["key"]), "")
            g = self._ghost = tk.Toplevel(self)
            g.overrideredirect(True)
            try:
                g.attributes("-topmost", True)
            except tk.TclError:
                pass
            tk.Label(g, text=name, bg=DK["sel"], fg="#ffffff", font=("Segoe UI", 11, "bold"), padx=14,
                     pady=8).pack()
        if d["on"] and self._ghost is not None:
            self._ghost.geometry(f"+{e.x_root + 14}+{e.y_root + 14}")
            self.panel.set_hover(e.x_root - self.panel.winfo_rootx(), e.y_root - self.panel.winfo_rooty())

    def _cl_release(self, e):
        d, self._cdrag = self._cdrag, None
        if self._ghost is not None:
            self._ghost.destroy()
            self._ghost = None
        self.panel.set_hover(None, None)
        if d and d["on"]:
            self.panel.drop_lane(d["key"], e.x_root - self.panel.winfo_rootx(), e.y_root - self.panel.winfo_rooty())

    def grid_drop_outside(self, xr, yr, key):
        """Kvadrat panelin kənarına buraxılıb: «Kameralar» siyahısının üstündədirsə, paneldən götürülür."""
        f = self.side_cams
        if (f.winfo_ismapped() and f.winfo_rootx() <= xr < f.winfo_rootx() + f.winfo_width()
                and f.winfo_rooty() <= yr < f.winfo_rooty() + f.winfo_height()):
            self.panel.unplace(key)

    def show_right(self, which):
        self.right_mode = which
        self.right_var.set(which)
        for fr in (self.side_notify, self.side_cams):
            fr.pack_forget()
        fr = self.side_notify if which == "notify" else self.side_cams
        fr.pack(side="right", fill="y", padx=(8, 0), before=self.panel.master)
        if which == "notify":
            self.side_notify_refresh()
        else:
            self.cams_refresh()

    def on_right(self):
        if self.panel_view.get() == "notify":
            self.panel_view.set("all")
            self.show_panel_view()
        self.show_right(self.right_var.get())

    def build_side_notify(self, parent):
        """Panelin ən sağında: balaca düzbucaqlı pəncərə, bütün bildirişlər orada görünür."""
        f = self.side_notify = tk.Frame(parent, width=270, bg=DK["card"], highlightthickness=1,
                                        highlightbackground=DK["border"])
        f.pack_propagate(False)
        tk.Label(f, text=tr("Bildirişlər"), bg=DK["card"], fg=DK["fg"], font=("Segoe UI", 11, "bold"),
                 anchor="w", padx=8, pady=6).pack(fill="x")
        body = tk.Frame(f, bg=DK["card"])
        body.pack(fill="both", expand=True)
        self.side_txt = tk.Text(body, width=1, wrap="word", bg=DK["card"], fg=DK["fg"], relief="flat",
                                highlightthickness=0, font=("Segoe UI", 9), padx=8, pady=2, cursor="arrow",
                                state="disabled")
        sb = ttk.Scrollbar(body, orient="vertical", command=self.side_txt.yview)
        self.side_txt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.side_txt.pack(side="left", fill="both", expand=True)
        self.side_txt.tag_configure("in", foreground="#3fb950", font=("Segoe UI", 10, "bold"))
        self.side_txt.tag_configure("out", foreground="#58a6ff", font=("Segoe UI", 10, "bold"))
        self.side_txt.tag_configure("bl", foreground="#f85149", font=("Segoe UI", 10, "bold"))
        self.side_txt.tag_configure("plate", foreground=DK["fg"], font=("Consolas", 11, "bold"))
        self.side_txt.tag_configure("sub", foreground=DK["muted"], font=("Segoe UI", 8), spacing3=6)
        self.side_notify_refresh()

    def side_notify_refresh(self):
        t = getattr(self, "side_txt", None)
        if t is None:
            return
        t.configure(state="normal")
        t.delete("1.0", "end")
        rows = self.store.notify_log_feed(300)
        if not rows:
            t.insert("end", tr("Bildiriş yoxdur"), "sub")
        for _id, tarix, saat, nomre, ist, kamera, qeyd, tip in rows:
            entered = ist == "GİRİŞ"
            t.insert("end", nomre + "  ", "plate")
            if tip == "b":
                t.insert("end", tr("QARA SİYAHI"), "bl")
            else:
                t.insert("end", tr("giriş etdi") if entered else tr("çıxış etdi"), "in" if entered else "out")
            t.insert("end", f"\n{tarix} {saat}  •  {kamera}" + (f"\n{qeyd}" if qeyd else "") + "\n", "sub")
        t.configure(state="disabled")
        t.yview_moveto(0)

    def show_panel_view(self):
        v = self.panel_view.get()
        if v == "notify":
            self.panel.pack_forget()
            self.side_notify.pack_forget()
            self.side_cams.pack_forget()
            self.notify_frame.pack(fill="both", expand=True)
            self.notify_refresh()
        else:
            self.notify_frame.pack_forget()
            if not (self.side_notify.winfo_ismapped() or self.side_cams.winfo_ismapped()):
                self.show_right(self.right_mode)
            self.panel.pack(fill="both", expand=True)
            self.panel.set_mode(v)

    def refresh_panel(self):
        cams = self.cfg.get("cameras", [])
        for name, info in self.store.last_per_camera([c["name"] for c in cams]).items():
            if name not in self.panel.data or info["ts"] > self.panel.data[name].get("ts", 0):
                self.panel.data[name] = info
        self.panel.set_cameras(cams)
        self.cams_refresh()

    # ---------- Bildiriş nömrələri ----------
    def build_notify(self, parent):
        f = self.notify_frame = ttk.Frame(parent)
        ttk.Label(f, text="Bildiriş nömrələri: bu siyahıdakı nömrə kamerada görünəndə SƏSLİ ALARM verilir və ayrıca "
                          "pəncərədə 'giriş etdi' və ya 'çıxış etdi' yazılır.", wraplength=820,
                  justify="left").pack(anchor="w", pady=(4, 0))
        row = ttk.Frame(f)
        row.pack(fill="x", pady=10)
        self.n_plate, self.n_note = tk.StringVar(), tk.StringVar()
        ttk.Label(row, text="Nömrə:").pack(side="left")
        ttk.Entry(row, textvariable=self.n_plate, width=14).pack(side="left", padx=(4, 12))
        ttk.Label(row, text="Qeyd:").pack(side="left")
        ttk.Entry(row, textvariable=self.n_note, width=30).pack(side="left", padx=(4, 12))
        ttk.Button(row, text="Əlavə et", command=self.notify_add).pack(side="left", padx=(0, 6))
        ttk.Button(row, text="Seçiləni sil", command=self.notify_remove).pack(side="left", padx=(0, 6))
        ttk.Button(row, text="Sınaq bildirişi", command=self.notify_test).pack(side="left")

        self.n_sound = tk.BooleanVar(value=bool(self.cfg.get("notify_sound", True)))
        self.n_repeat = tk.BooleanVar(value=bool(self.cfg.get("notify_repeat", True)))
        self.n_similar = tk.BooleanVar(value=bool(self.cfg.get("notify_similar", False)))
        opt = ttk.Frame(f)
        opt.pack(fill="x")
        ttk.Checkbutton(opt, text="Səs siqnalı", variable=self.n_sound, command=self.notify_save_opts).pack(side="left")
        ttk.Checkbutton(opt, text="Təsdiq edənə qədər təkrarla (maks. 60 san)", variable=self.n_repeat,
                        command=self.notify_save_opts).pack(side="left", padx=12)
        ttk.Checkbutton(opt, text="Oxşar nömrələri də tut (1 simvol fərqi)", variable=self.n_similar,
                        command=self.notify_save_opts).pack(side="left")

        ttk.Label(f, text="İzlənilən nömrələr", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(12, 2))
        self.n_tree = ttk.Treeview(f, columns=("n", "q", "t"), show="headings", height=6)
        for c, txt, w in (("n", "Nömrə", 140), ("q", "Qeyd", 420), ("t", "Əlavə olunma", 140)):
            self.n_tree.heading(c, text=txt)
            self.n_tree.column(c, width=w, anchor="w")
        self.n_tree.pack(fill="x")
        ttk.Label(f, text="Son bildirişlər", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(12, 2))
        frame = ttk.Frame(f)
        frame.pack(fill="both", expand=True)
        self.n_hist = ttk.Treeview(frame, columns=("t", "n", "e", "k", "q"), show="headings")
        for c, txt, w in (("t", "Vaxt", 150), ("n", "Nömrə", 110), ("e", "Hadisə", 100), ("k", "Kamera", 150), ("q", "Qeyd", 260)):
            self.n_hist.heading(c, text=txt)
            self.n_hist.column(c, width=w, anchor="w")
        self.n_hist.tag_configure("in", foreground="#3fb950")
        self.n_hist.tag_configure("out", foreground="#1f6feb")
        sb = ttk.Scrollbar(frame, orient="vertical", command=self.n_hist.yview)
        self.n_hist.configure(yscrollcommand=sb.set)
        self.n_hist.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.notify_refresh()

    def notify_refresh(self):
        self.watch = self.store.notify_all()
        self.n_tree.delete(*self.n_tree.get_children())
        for n, q, t in self.store.notify_rows():
            self.n_tree.insert("", "end", iid=n, values=(n, q, t))
        self.notify_history_refresh()

    def notify_history_refresh(self):
        self.side_notify_refresh()
        self.n_hist.delete(*self.n_hist.get_children())
        for _id, tarix, saat, nomre, ist, kamera, qeyd in self.store.notify_log_recent(100):
            self.n_hist.insert("", "end", values=(f"{tarix} {saat}", nomre,
                                                  "giriş etdi" if ist == "GİRİŞ" else "çıxış etdi", kamera, qeyd),
                               tags=("in" if ist == "GİRİŞ" else "out",))

    def notify_save_opts(self):
        self.cfg["notify_sound"] = bool(self.n_sound.get())
        self.cfg["notify_repeat"] = bool(self.n_repeat.get())
        self.cfg["notify_similar"] = bool(self.n_similar.get())
        save_config(self.cfg)

    def notify_add(self):
        plate = norm_plate(self.n_plate.get())
        if not 3 <= len(plate) <= 10:
            messagebox.showwarning(APP_TITLE, "Nömrə 3-10 simvol olmalıdır (hərf və rəqəm), məsələn 90UV660.")
            return
        self.store.notify_add(plate, self.n_note.get().strip())
        self.n_plate.set("")
        self.n_note.set("")
        self.notify_refresh()
        if self.cfg.get("notify_sound", True):
            play_alarm("notify")                    # əlavə olunduğunu səslə təsdiqləyir

    def notify_remove(self):
        sel = self.n_tree.selection()
        if sel and messagebox.askyesno(APP_TITLE, f"{len(sel)} nömrə bildiriş siyahısından silinsin?"):
            for n in sel:
                self.store.notify_del(n)
            self.notify_refresh()

    def notify_test(self):
        self.show_notification("TEST123", "GİRİŞ", "Sınaq kamerası", datetime.now().strftime("%H:%M:%S"),
                               "Bu sınaq bildirişidir")

    def on_notify_hit(self, ev, row, matched, note, kind):
        """Bildiriş siyahısındakı nömrə görünəndə: bazaya yaz, pəncərə aç, alarm ver."""
        key = (norm_plate(ev["plate"]), ev["direction"])
        now = time.time()
        seen = getattr(self, "watch_seen", None)
        if seen is None:
            seen = self.watch_seen = {}
        if now - seen.get(key, 0) < int(self.cfg.get("notify_cooldown", 60)):
            return                                 # ön və arxa kamera eyni maşını görəndə təkrar bildiriş olmasın
        seen[key] = now
        qeyd = note if kind == 1 else (f"{matched}: {note}" if note else matched)
        try:
            self.store.notify_log_add(row[0], row[1], ev["plate"], ev["direction"], ev["camera"], qeyd)
        except Exception as ex:
            logging.error("Bildiriş bazaya yazılmadı: %s", ex)
        logging.warning("BİLDİRİŞ: %s %s (%s) %s", ev["plate"], "giriş etdi" if ev["direction"] == "GİRİŞ" else "çıxış etdi",
                        ev["camera"], qeyd)
        self.show_notification(ev["plate"], ev["direction"], ev["camera"], row[1], qeyd)
        self.tg_notify("notify", ev["plate"], ev["direction"], ev["camera"], row[0], row[1], qeyd)

    def show_notification(self, plate, direction, camera, tm, note=""):
        nw = getattr(self, "nw", None)
        if nw is not None:
            nw.show(plate, direction, camera, tm, note)
        if self.cfg.get("notify_sound", True):
            self.start_alarm()
        if hasattr(self, "n_hist"):
            self.notify_history_refresh()

    def start_alarm(self):
        self.alarm_stop = False
        self.alarm_deadline = time.time() + 60
        play_alarm("notify")
        if self.cfg.get("notify_repeat", True) and not self.alarm_job:
            self.alarm_job = self.after(4000, self._alarm_tick)

    def _alarm_tick(self):
        self.alarm_job = None
        if self.alarm_stop or time.time() > self.alarm_deadline:
            return
        play_alarm("notify")
        self.alarm_job = self.after(4000, self._alarm_tick)

    def stop_alarm(self):
        self.alarm_stop = True
        if self.alarm_job:
            self.after_cancel(self.alarm_job)
            self.alarm_job = None

    # ---------- Canlı ----------
    def build_live(self):
        top = ttk.Frame(self.tab_live)
        top.pack(fill="x")
        self.big = tk.Label(top, text="—", font=("Segoe UI", 30, "bold"), anchor="w")
        self.big.pack(side="left", padx=(0, 20))
        self.big_info = ttk.Label(top, text="Nömrə gözlənilir...", font=("Segoe UI", 11))
        self.big_info.pack(side="left")
        self.btn_toggle = ttk.Button(top, text="Dayandır", command=self.toggle)
        self.btn_toggle.pack(side="right")
        self.btn_diag = ttk.Button(top, text="CPU diaqnostikası", command=self.diag_start)
        self.btn_diag.pack(side="right", padx=(0, 8))

        self.load_label = ttk.Label(self.tab_live, text="", foreground=DK_MUTED)
        self.load_label.pack(anchor="w", pady=(6, 0))
        self.alert_label = tk.Label(self.tab_live, text="", bg="#da3633", fg="white",
                                    font=("Segoe UI", 15, "bold"), pady=6, wraplength=1000)
        self.alert_after = None
        ttk.Label(self.tab_live, text="Kameralar", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(12, 2))
        self.cam_tree = ttk.Treeview(self.tab_live, columns=("name", "dir", "ip", "status"),
                                     show="headings", height=4)
        for c, t, w in (("name", "Kamera", 200), ("dir", "İstiqamət", 90),
                        ("ip", "IP", 140), ("status", "Vəziyyət", 400)):
            self.cam_tree.heading(c, text=t)
            self.cam_tree.column(c, width=w, anchor="w")
        self.cam_tree.pack(fill="x")

        ttk.Label(self.tab_live, text="Son nömrələr", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(12, 2))
        self.live_tree = self.make_tree(self.tab_live)

    def make_tree(self, parent):
        frame = ttk.Frame(parent)
        frame.pack(fill="both", expand=True)
        tree = ttk.Treeview(frame, columns=HEADERS, show="headings")
        tree.tag_configure("qara", background="#4a1519", foreground="#ffa198")
        tree.tag_configure("ag", background="#10301b", foreground="#7ee787")
        for c, w in zip(HEADERS, (90, 80, 150, 80, 120, 80, 90, 70, 140, 220)):
            tree.heading(c, text=c)
            tree.column(c, width=w, anchor="w")
        sb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        return tree

    def refresh_cam_tree(self):
        self.cam_tree.delete(*self.cam_tree.get_children())
        for i, c in enumerate(self.cfg["cameras"]):
            self.cam_tree.insert("", "end", iid=str(i),
                                 values=(c["name"], tr(c["direction"]), c["ip"],
                                         tr(self.status.get(c["name"], "Dayandırılıb"))))

    def start_monitoring(self):
        self.stop_monitoring()
        if not self.lic_status()["active"]:
            self.lic_stopped = True
            self.status = {c["name"]: "Lisenziya bitib" for c in self.cfg["cameras"]}
            self.refresh_cam_tree()
            return
        self.stop_event = threading.Event()
        self.status = {}
        PERF["n_cams"] = max(1, len(self.cfg["cameras"]))
        for cam in self.cfg["cameras"]:
            cls = RtspWorker if cam.get("type") == "rtsp" else CameraWorker
            w = cls(cam, self.q, self.stop_event, self.status)
            w.start()
            self.workers.append(w)
        self.running = True
        self.btn_toggle.config(text="Dayandır")
        self.refresh_cam_tree()

    def stop_monitoring(self):
        self.stop_event.set()
        self.workers = []
        self.running = False
        self.btn_toggle.config(text="Başlat")

    def toggle(self):
        if self.running:
            self.stop_monitoring()
            for k in list(self.status):
                self.status[k] = "Dayandırılıb"
        else:
            if not self.cfg["cameras"]:
                messagebox.showinfo(APP_TITLE, "Əvvəlcə 'Ayarlar' bölməsində kamera əlavə edin.")
                return
            self.start_monitoring()

    def poll(self):
        if self.web.bl_dirty.is_set():
            self.web.bl_dirty.clear()
            self.bl_refresh()
        try:
            while True:
                self.handle_event(self.q.get_nowait())
        except queue.Empty:
            pass
        for i, c in enumerate(self.cfg["cameras"]):
            if self.cam_tree.exists(str(i)):
                st = self.status.get(c["name"], "Dayandırılıb")
                self.cam_tree.set(str(i), "status", st)
        thr = PERF.get("throttle", 1.0)
        self.load_label.config(text=(f"Proqramın yükü: {int(self.gov.load * 100)}% (limit: {PERF['cores']} nüvə)  •  "
                                     f"OCR sürəti: {int(thr * 100)}%" +
                                     ("  — yük çoxdur, OCR avtomatik yavaşladıldı" if thr < 0.7 else "")))
        self.watchdog()
        self._ptick = getattr(self, "_ptick", 0) + 1
        if self._ptick % 3 == 0:                      # təxminən saniyədə bir: yaş mətni və yanıb-sönmə
            self.panel.tick()
        self._ltick = getattr(self, "_ltick", 0) + 1
        if self._ltick % 10 == 0:                     # təxminən 3 saniyədən bir
            self.lic_tick()
        self.poll_tg()
        self.poll_diag()
        self.after(300, self.poll)

    def watchdog(self):
        """Dayanmış kamera thread-i varsa yenidən başladır."""
        now = time.time()
        if not self.running or self.diag_running or now - getattr(self, "_last_watch", 0) < 10:
            return
        self._last_watch = now
        for i, w in enumerate(self.workers):
            if not w.is_alive() and not self.stop_event.is_set():
                logging.warning("%s: thread dayanmışdı, yenidən başladılır", w.cam["name"])
                cls = RtspWorker if w.cam.get("type") == "rtsp" else CameraWorker
                nw = cls(w.cam, self.q, self.stop_event, self.status)
                nw.start()
                self.workers[i] = nw

    # ---------- CPU diaqnostikası ----------
    def diag_start(self):
        if self.diag_running:
            return
        cams = [c for c in self.cfg["cameras"] if c.get("type") == "rtsp"]
        if not cams:
            messagebox.showinfo(APP_TITLE, "Diaqnostika üçün 'Video (RTSP + OCR)' növlü kamera lazımdır.")
            return
        sel = self.cam_tree.selection()
        cam = next((c for i, c in enumerate(self.cfg["cameras"]) if sel and str(i) == sel[0]
                    and c.get("type") == "rtsp"), cams[0])
        if not messagebox.askokcancel(APP_TITLE, f"Diaqnostika '{cam['name']}' kamerası üçün təxminən 40 saniyə çəkəcək.\n"
                                      "Bu müddətdə canlı qeydiyyat DAYANACAQ və sonda avtomatik davam edəcək.\n"
                                      "(Başqa kameranı yoxlamaq üçün əvvəlcə siyahıdan onu seçin.) Davam edilsin?"):
            return
        self.was_running = self.running
        self.stop_monitoring()
        self.diag_running = True
        self.btn_diag.config(state="disabled")
        self.big_info.config(text="Diaqnostika başlayır...")

        def work():
            try:
                text = cpu_diagnostics(cam, lambda m: self.dq.put(("progress", m)), len(self.cfg["cameras"]))
            except Exception as ex:
                logging.exception("diaqnostika xətası")
                text = f"Diaqnostika xətası: {type(ex).__name__}: {ex}"
            self.dq.put(("done", text))
        threading.Thread(target=work, daemon=True).start()

    def poll_diag(self):
        try:
            while True:
                kind, text = self.dq.get_nowait()
                if kind == "progress":
                    self.big_info.config(text="Diaqnostika: " + text)
                else:
                    self.diag_running = False
                    self.btn_diag.config(state="normal")
                    self.big_info.config(text="Nömrə gözlənilir...")
                    logging.info("CPU diaqnostikası:\n%s", text)
                    self.show_report(text)
                    if getattr(self, "was_running", False) and self.cfg["cameras"]:
                        self.start_monitoring()
        except queue.Empty:
            pass

    def show_report(self, text):
        win = tk.Toplevel(self)
        win.title(tr("CPU diaqnostikası - nəticə"))
        win.geometry("760x460")
        box = tk.Text(win, wrap="word", font=("Consolas", 10))
        box.insert("1.0", text)
        box.pack(fill="both", expand=True, padx=8, pady=8)

        def copy():
            self.clipboard_clear()
            self.clipboard_append(text)
            messagebox.showinfo(APP_TITLE, "Kopyalandı. İndi mənə yapışdıra bilərsiniz.", parent=win)
        ttk.Button(win, text="Kopyala", command=copy).pack(pady=(0, 8))
        i18n_apply(win)

    def handle_event(self, ev):
        lic = getattr(self, "lic", None)
        if lic is not None and not self.lic_status()["active"]:
            return                                 # lisenziya bitib: yeni nömrə qeydə alınmır
        key = (ev["camera"], ev["plate"])
        now = time.time()
        if now - self.last_seen.get(key, 0) < int(self.cfg.get("cooldown", 10)):
            return
        self.last_seen[key] = now
        dt = datetime.now()
        row = (dt.strftime("%Y-%m-%d"), dt.strftime("%H:%M:%S"), ev["camera"], ev["direction"],
               ev["plate"], ev["country"], ev["vtype"], ev["conf"])
        kind, matched, reason = check_blacklist(self.bl, ev["plate"], bool(self.cfg.get("bl_similar", False)))
        note = ""
        if kind == 1:
            note = reason
        elif kind == 2:
            note = f"{matched}: {reason}" if reason else matched
        ext = row + (bl_label(kind), note)
        owner = (getattr(self, "wl", None) or {}).get(ev["plate"], ("", ""))[0]
        try:
            self.store.add(row, kind, note)
        except Exception as ex:
            logging.error("DB yazılmadı: %s", ex)
        if self.cfg.get("auto_excel", True):
            try:
                daily_append(ext)
            except Exception as ex:  # Excel açıqdırsa: bazada qalır, xəta yalnız log-a yazılır
                logging.warning("Günlük Excel yazılmadı: %s", ex)
        logging.info("%s | %s | %s%s", ev["direction"], ev["plate"], ev["camera"],
                     f" | QARA SİYAHI ({note})" if kind else "")

        self.live_tree.insert("", 0, values=ext, tags=("qara",) if kind else (("ag",) if owner else ()))
        panel = getattr(self, "panel", None)
        if panel is not None:
            panel.set_data(ev["camera"], {"plate": ev["plate"], "country": ev["country"], "bl": kind, "note": note,
                                          "time": row[1], "ts": time.time(), "direction": ev["direction"],
                                          "owner": owner})
        for iid in self.live_tree.get_children()[300:]:
            self.live_tree.delete(iid)
        color = "#3fb950" if ev["direction"] == "GİRİŞ" else "#f85149"
        self.big.config(text=ev["plate"], fg=color)
        self.big_info.config(text=f'{ev["direction"]}  •  {ev["camera"]}  •  {row[1]}'
                                  + (f"  •  {owner}" if owner else ""))
        if kind:
            self.on_blacklist_hit(ext, matched, reason, kind)
        watch = getattr(self, "watch", None)
        if watch:
            nkind, nmatched, nnote = check_blacklist(watch, ev["plate"], bool(self.cfg.get("notify_similar", False)))
            if nkind:
                self.on_notify_hit(ev, row, nmatched, nnote, nkind)

    def on_blacklist_hit(self, ext, matched, reason, kind):
        """Qara siyahıdakı nömrə görünəndə: ayrıca Excel, ekranda xəbərdarlıq, səs."""
        try:
            bl_event_append(ext, matched, reason, kind)
        except Exception as ex:
            logging.warning("Qara siyahı Excel faylı yazılmadı: %s", ex)
        logging.warning("QARA SİYAHI: %s (%s) %s %s", ext[4], "dəqiq" if kind == 1 else f"oxşar: {matched}",
                        ext[2], reason)
        try:
            self.store.notify_log_add(ext[0], ext[1], ext[4], ext[3], ext[2],
                                      reason if kind == 1 else f"oxşar: {matched}" + (f" ({reason})" if reason else ""),
                                      tip="b")
            self.side_notify_refresh()
        except Exception as ex:
            logging.warning("Qara siyahı bildirişi yazılmadı: %s", ex)
        self.big.config(fg="#f85149")
        self.big_info.config(text=f'QARA SİYAHI!  {ext[3]}  •  {ext[2]}  •  {ext[1]}' + (f"  •  {reason}" if reason else ""))
        text = f"QARA SİYAHI: {ext[4]}" + (f"  ({'oxşar: ' + matched})" if kind == 2 else "") + \
               (f"  —  {reason}" if reason else "") + f"   [{ext[3]}, {ext[2]}, {ext[1]}]"
        self.show_alert(text)
        self.tg_notify("blacklist", ext[4], ext[3], ext[2], ext[0], ext[1],
                       reason if kind == 1 else f"oxşar: {matched}" + (f" ({reason})" if reason else ""))
        if self.cfg.get("bl_sound", True):
            play_alarm("blacklist")

    def show_alert(self, text):
        self.alert_label.config(text=text)
        if not self.alert_label.winfo_ismapped():
            self.alert_label.pack(fill="x", pady=(8, 0), before=self.load_label)
        if self.alert_after:
            self.after_cancel(self.alert_after)
        self.alert_after = self.after(20000, self.hide_alert)

    def hide_alert(self):
        self.alert_label.pack_forget()
        self.alert_after = None

    # ---------- Axtarış ----------
    def build_search(self):
        f = ttk.Frame(self.tab_search)
        f.pack(fill="x")
        today = datetime.now().strftime("%Y-%m-%d")
        self.s_from = tk.StringVar(value=today)
        self.s_to = tk.StringVar(value=today)
        self.s_plate = tk.StringVar()
        self.s_dir = tk.StringVar(value="Hamısı")
        for text, var, w in (("Tarixdən", self.s_from, 12), ("Tarixə", self.s_to, 12),
                             ("Nömrə", self.s_plate, 14)):
            ttk.Label(f, text=text).pack(side="left", padx=(0, 4))
            ttk.Entry(f, textvariable=var, width=w).pack(side="left", padx=(0, 12))
        ttk.Label(f, text="İstiqamət").pack(side="left", padx=(0, 4))
        ttk.Combobox(f, textvariable=self.s_dir, values=["Hamısı"] + DIRECTIONS,
                     state="readonly", width=9).pack(side="left", padx=(0, 12))
        self.s_bl = tk.BooleanVar(value=False)
        ttk.Checkbutton(f, text="Yalnız qara siyahı", variable=self.s_bl).pack(side="left", padx=(0, 12))
        ttk.Button(f, text="Axtar", command=self.do_search).pack(side="left", padx=4)
        ttk.Button(f, text="Excel-ə ixrac", command=self.do_export).pack(side="left", padx=4)
        self.s_count = ttk.Label(self.tab_search, text="")
        self.s_count.pack(anchor="w", pady=6)
        self.search_tree = self.make_tree(self.tab_search)

    def do_search(self):
        try:
            datetime.strptime(self.s_from.get(), "%Y-%m-%d")
            datetime.strptime(self.s_to.get(), "%Y-%m-%d")
        except ValueError:
            messagebox.showwarning(APP_TITLE, "Tarix formatı: YYYY-MM-DD (məsələn 2026-10-15)")
            return
        rows = self.store.search(self.s_from.get(), self.s_to.get(),
                                 self.s_plate.get().strip(), self.s_dir.get(), self.s_bl.get())
        self.last_results = rows
        self.search_tree.delete(*self.search_tree.get_children())
        for r in rows[:5000]:
            self.search_tree.insert("", "end", values=r, tags=("qara",) if r[8] else ())
        n_in = sum(1 for r in rows if r[3] == "GİRİŞ")
        n_out = sum(1 for r in rows if r[3] == "ÇIXIŞ")
        shown = " (ilk 5000 göstərilir, ixracda hamısı olacaq)" if len(rows) > 5000 else ""
        n_bl = sum(1 for r in rows if r[8])
        self.s_count.config(text=f"Cəmi: {len(rows)}   |   Giriş: {n_in}   |   Çıxış: {n_out}   |   "
                                 f"Qara siyahı: {n_bl}{shown}")

    def do_export(self):
        if not self.last_results:
            messagebox.showinfo(APP_TITLE, "Əvvəlcə 'Axtar' düyməsi ilə siyahını çıxarın.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
            initialfile=f"nomreler_{self.s_from.get()}_{self.s_to.get()}.xlsx")
        if not path:
            return
        try:
            export_xlsx(path, list(reversed(self.last_results)))
            messagebox.showinfo(APP_TITLE, f"Saxlanıldı:\n{path}")
        except PermissionError:
            messagebox.showerror(APP_TITLE, "Fayl açıqdır. Excel-də bağlayıb yenidən cəhd edin.")

    # ---------- Qara siyahı ----------
    def build_blacklist(self):
        t = self.tab_bl
        ttk.Label(t, text="Bu siyahıdakı nömrə kameralarda görünəndə proqram onu avtomatik 'QARA SİYAHI' kimi "
                          "qeyd edir: bazada və Excel-də qırmızı sətirlə, ekranda xəbərdarlıq və səslə, "
                          "veb axtarışda isə qırmızı işarə ilə.", wraplength=1000, justify="left").pack(anchor="w")
        row = ttk.Frame(t)
        row.pack(fill="x", pady=10)
        self.b_plate = tk.StringVar()
        self.b_reason = tk.StringVar()
        ttk.Label(row, text="Nömrə:").pack(side="left")
        ttk.Entry(row, textvariable=self.b_plate, width=14).pack(side="left", padx=(4, 12))
        ttk.Label(row, text="Səbəb / qeyd:").pack(side="left")
        ttk.Entry(row, textvariable=self.b_reason, width=40).pack(side="left", padx=(4, 12))
        ttk.Button(row, text="Əlavə et", command=self.bl_add).pack(side="left")

        row2 = ttk.Frame(t)
        row2.pack(fill="x")
        ttk.Button(row2, text="Hamısını seç",
                   command=lambda: self.b_tree.selection_set(self.b_tree.get_children())).pack(side="left", padx=(0, 6))
        ttk.Button(row2, text="Seçiləni sil", command=self.bl_remove).pack(side="left", padx=(0, 6))
        ttk.Button(row2, text="Excel / CSV / TXT-dən yüklə", command=self.bl_import).pack(side="left", padx=(0, 6))
        ttk.Button(row2, text="Excel-ə ixrac", command=self.bl_export).pack(side="left")
        self.b_similar = tk.BooleanVar(value=bool(self.cfg.get("bl_similar", False)))
        self.b_sound = tk.BooleanVar(value=bool(self.cfg.get("bl_sound", True)))
        opt = ttk.Frame(t)
        opt.pack(fill="x", pady=8)
        ttk.Checkbutton(opt, text="Oxşar nömrələri də tut (1 simvol fərqli oxunsa da, 'oxşar' kimi qeyd olunur)",
                        variable=self.b_similar, command=self.bl_save_opts).pack(anchor="w")
        ttk.Checkbutton(opt, text="Qara siyahı nömrəsi görünəndə səs siqnalı ver",
                        variable=self.b_sound, command=self.bl_save_opts).pack(anchor="w")
        self.b_count = ttk.Label(t, text="")
        self.b_count.pack(anchor="w", pady=(4, 2))
        frame = ttk.Frame(t)
        frame.pack(fill="both", expand=True)
        self.b_tree = ttk.Treeview(frame, columns=("n", "s", "t"), show="headings", selectmode="extended")
        for c, txt, w in (("n", "Nömrə", 150), ("s", "Səbəb / qeyd", 520), ("t", "Əlavə olunma", 150)):
            self.b_tree.heading(c, text=txt)
            self.b_tree.column(c, width=w, anchor="w")
        sb = ttk.Scrollbar(frame, orient="vertical", command=self.b_tree.yview)
        self.b_tree.configure(yscrollcommand=sb.set)
        self.b_tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.bind_tree_keys(self.b_tree, self.bl_remove)
        self.bl_refresh()

    def bl_refresh(self):
        self.bl = self.store.bl_all()
        self.b_tree.delete(*self.b_tree.get_children())
        for n, r, t in self.store.bl_rows():
            self.b_tree.insert("", "end", iid=n, values=(n, r, t))
        self.b_count.config(text=f"Siyahıda {len(self.bl)} nömrə var.")

    def bl_save_opts(self):
        self.cfg["bl_similar"] = bool(self.b_similar.get())
        self.cfg["bl_sound"] = bool(self.b_sound.get())
        save_config(self.cfg)

    def bl_add(self):
        plate = norm_plate(self.b_plate.get())
        if not 3 <= len(plate) <= 10:
            messagebox.showwarning(APP_TITLE, "Nömrə 3-10 simvol olmalıdır (hərf və rəqəm), məsələn 90UV660.")
            return
        self.store.bl_add(plate, self.b_reason.get().strip())
        self.b_plate.set("")
        self.b_reason.set("")
        self.bl_refresh()

    def bl_remove(self):
        sel = self.b_tree.selection()
        if sel and messagebox.askyesno(APP_TITLE, f"{len(sel)} nömrə qara siyahıdan silinsin?"):
            self.store.bl_del_many(sel)
            self.bl_refresh()

    def bl_import(self):
        path = filedialog.askopenfilename(
            title="Qara siyahı faylı (1-ci sütun nömrə, 2-ci sütun səbəb)",
            filetypes=[("Excel / CSV / TXT", "*.xlsx *.csv *.txt"), ("Hamısı", "*.*")])
        if not path:
            return
        rows = []
        try:
            if path.lower().endswith(".xlsx"):
                wb = load_workbook(path, read_only=True, data_only=True)
                for r in wb.active.iter_rows(values_only=True):
                    rows.append((r[0] if r else "", r[1] if r and len(r) > 1 else ""))
            else:
                with open(path, "r", encoding="utf-8-sig", errors="ignore") as f:
                    for line in f:
                        parts = re.split(r"[;,\t]", line.strip(), maxsplit=1)
                        rows.append((parts[0], parts[1] if len(parts) > 1 else ""))
        except Exception as ex:
            messagebox.showerror(APP_TITLE, f"Fayl oxunmadı: {ex}")
            return
        added = 0
        for plate, reason in rows:
            p = norm_plate(plate)
            if not 3 <= len(p) <= 10 or not any(ch.isdigit() for ch in p):
                continue                       # başlıq sətri və ya yanlış sətir
            self.store.bl_add(p, str(reason or "").strip())
            added += 1
        self.bl_refresh()
        messagebox.showinfo(APP_TITLE, f"{added} nömrə əlavə olundu / yeniləndi.")

    def bl_export(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
                                            initialfile="qara_siyahi.xlsx")
        if not path:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "Qara siyahı"
        ws.append(["Nömrə", "Səbəb / qeyd", "Əlavə olunma"])
        for r in self.store.bl_rows():
            ws.append(list(r))
        for col, w in zip("ABC", (16, 50, 18)):
            ws.column_dimensions[col].width = w
        try:
            wb.save(path)
            messagebox.showinfo(APP_TITLE, f"Saxlanıldı:\n{path}")
        except PermissionError:
            messagebox.showerror(APP_TITLE, "Fayl açıqdır. Excel-də bağlayıb yenidən cəhd edin.")

    def bind_tree_keys(self, tree, remove_cmd):
        """Cədvəldə Ctrl+A hamısını seçir, Delete seçilənləri silir; siçan üstünə gələndə klaviatura cədvələ keçir."""
        def ctrl(e):
            if e.keysym.lower() in ("a", "cyrillic_ef") or e.keycode == 65:
                tree.selection_set(tree.get_children())
                return "break"
        tree.bind("<Control-KeyPress>", ctrl)
        tree.bind("<Delete>", lambda e: remove_cmd())
        tree.bind("<Enter>", lambda e: tree.focus_set())

    # ---------- Ağ siyahı ----------
    def build_whitelist(self):
        t = self.tab_wl
        ttk.Label(t, text="Bu siyahıdakı maşın kameralarda görünəndə sahibinin adı və soyadı Panel və Canlı "
                          "bölmədə, veb paneldə isə kvadratda göstərilir. Nömrələri tək-tək, Excel-dən "
                          "yapışdıraraq və ya Excel / CSV faylından toplu əlavə etmək olar.",
                  wraplength=1000, justify="left").pack(anchor="w")
        row = ttk.Frame(t)
        row.pack(fill="x", pady=10)
        self.w_plate, self.w_name, self.w_note = tk.StringVar(), tk.StringVar(), tk.StringVar()
        ttk.Label(row, text="Nömrə:").pack(side="left")
        ttk.Entry(row, textvariable=self.w_plate, width=14).pack(side="left", padx=(4, 12))
        ttk.Label(row, text="Ad Soyad:").pack(side="left")
        ttk.Entry(row, textvariable=self.w_name, width=30).pack(side="left", padx=(4, 12))
        ttk.Label(row, text="Qeyd:").pack(side="left")
        ttk.Entry(row, textvariable=self.w_note, width=26).pack(side="left", padx=(4, 12))
        ttk.Button(row, text="Əlavə et", command=self.wl_add).pack(side="left")

        row2 = ttk.Frame(t)
        row2.pack(fill="x")
        ttk.Button(row2, text="Hamısını seç",
                   command=lambda: self.w_tree.selection_set(self.w_tree.get_children())).pack(side="left", padx=(0, 6))
        ttk.Button(row2, text="Seçiləni sil", command=self.wl_remove).pack(side="left", padx=(0, 6))
        ttk.Button(row2, text="Çoxlu əlavə et (Excel-dən yapışdır)", command=self.wl_bulk).pack(side="left", padx=(0, 6))
        ttk.Button(row2, text="Excel / CSV / TXT-dən yüklə", command=self.wl_import).pack(side="left", padx=(0, 6))
        ttk.Button(row2, text="Excel-ə ixrac", command=self.wl_export).pack(side="left")
        self.w_count = ttk.Label(t, text="")
        self.w_count.pack(anchor="w", pady=(10, 2))
        frame = ttk.Frame(t)
        frame.pack(fill="both", expand=True)
        self.w_tree = ttk.Treeview(frame, columns=("n", "a", "q", "t"), show="headings", selectmode="extended")
        for c, txt, w in (("n", "Nömrə", 150), ("a", "Ad Soyad", 300), ("q", "Qeyd", 320), ("t", "Əlavə olunma", 150)):
            self.w_tree.heading(c, text=txt)
            self.w_tree.column(c, width=w, anchor="w")
        sb = ttk.Scrollbar(frame, orient="vertical", command=self.w_tree.yview)
        self.w_tree.configure(yscrollcommand=sb.set)
        self.w_tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.w_tree.bind("<Double-1>", self.wl_edit)
        self.bind_tree_keys(self.w_tree, self.wl_remove)
        self.wl_refresh()

    def wl_refresh(self):
        self.wl = self.store.wl_all()
        self.w_tree.delete(*self.w_tree.get_children())
        for n, a, q, tm in self.store.wl_rows():
            self.w_tree.insert("", "end", iid=n, values=(n, a, q, tm))
        self.w_count.config(text=f"Siyahıda {len(self.wl)} maşın var.")

    def wl_add(self):
        plate = norm_plate(self.w_plate.get())
        name = self.w_name.get().strip()
        if not 3 <= len(plate) <= 10:
            messagebox.showwarning(APP_TITLE, "Nömrə 3-10 simvol olmalıdır (hərf və rəqəm), məsələn 90UV660.")
            return
        if not name:
            messagebox.showwarning(APP_TITLE, "Ad və soyad yazın.")
            return
        self.store.wl_add_many([(plate, name, self.w_note.get().strip())])
        for v in (self.w_plate, self.w_name, self.w_note):
            v.set("")
        self.wl_refresh()

    def wl_edit(self, _event=None):
        sel = self.w_tree.selection()
        if sel:
            n, a, q, _t = self.w_tree.item(sel[0], "values")
            self.w_plate.set(n)
            self.w_name.set(a)
            self.w_note.set(q)

    def wl_remove(self):
        sel = self.w_tree.selection()
        if sel and messagebox.askyesno(APP_TITLE, f"{len(sel)} nömrə ağ siyahıdan silinsin?"):
            self.store.wl_del_many(sel)
            self.wl_refresh()

    def wl_save_rows(self, raw_rows):
        """raw_rows: (nömrə, ad soyad, qeyd) sətirləri. (əlavə olunan, keçilən) qaytarır."""
        rows, skipped = [], 0
        for plate, name, note in raw_rows:
            p = norm_plate(plate)
            if not valid_plate(p):
                skipped += 1                    # başlıq sətri və ya yanlış sətir
                continue
            rows.append((p, str(name or "").strip(), str(note or "").strip()))
        if rows:
            self.store.wl_add_many(rows)
            self.wl_refresh()
        return len(rows), skipped

    def wl_report(self, added, skipped):
        if not added:
            messagebox.showwarning(APP_TITLE, "Düzgün sətir tapılmadı. Hər sətir nömrə ilə başlamalıdır.")
        elif skipped:
            messagebox.showinfo(APP_TITLE, f"{added} maşın əlavə olundu / yeniləndi.\nKeçilən sətir: {skipped}")
        else:
            messagebox.showinfo(APP_TITLE, f"{added} maşın əlavə olundu / yeniləndi.")

    def wl_bulk(self):
        """Excel-dən kopyalanmış cədvəli yapışdırıb bir neçə maşını bir anda əlavə etmək."""
        win = tk.Toplevel(self)
        win.title(tr("Çoxlu əlavə et (Excel-dən yapışdır)"))
        win.geometry("780x500")
        win.transient(self)
        ttk.Label(win, text="Hər sətirdə bir maşın: nömrə, ad soyad, qeyd (qeyd məcburi deyil). Sütunlar Tab, "
                            "nöqtəli vergül və ya vergül ilə ayrılır. Excel-də xanaları seçib kopyalayın (Ctrl+C) "
                            "və aşağıya yapışdırın (Ctrl+V).", wraplength=740, justify="left").pack(anchor="w", padx=12,
                                                                                                  pady=(12, 4))
        ttk.Label(win, text="Nümunə:   90UV660   [Tab]   Əli Məmmədov   [Tab]   direktor",
                  foreground=DK_MUTED).pack(anchor="w", padx=12, pady=(0, 6))
        box = ttk.Frame(win)
        box.pack(fill="both", expand=True, padx=12)
        txt = tk.Text(box, wrap="none", font=("Consolas", 11), undo=True)
        sb = ttk.Scrollbar(box, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=sb.set)
        txt.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        btns = ttk.Frame(win)
        btns.pack(fill="x", padx=12, pady=10)

        def do_add():
            raw = [split_wl_line(line) for line in txt.get("1.0", "end").splitlines()]
            added, skipped = self.wl_save_rows([r for r in raw if r])
            self.wl_report(added, skipped)
            if added:
                win.destroy()

        ttk.Button(btns, text="Əlavə et", command=do_add).pack(side="left")
        ttk.Button(btns, text="Ləğv et", command=win.destroy).pack(side="left", padx=8)
        i18n_apply(win)
        txt.focus_set()

    def wl_import(self):
        path = filedialog.askopenfilename(
            title="Ağ siyahı faylı (1-ci sütun nömrə, 2-ci sütun ad soyad, 3-cü sütun qeyd)",
            filetypes=[("Excel / CSV / TXT", "*.xlsx *.csv *.txt"), ("Hamısı", "*.*")])
        if not path:
            return
        rows = []
        try:
            if path.lower().endswith(".xlsx"):
                wb = load_workbook(path, read_only=True, data_only=True)
                for r in wb.active.iter_rows(values_only=True):
                    r = tuple(r or ())
                    rows.append(tuple((r[i] if len(r) > i and r[i] is not None else "") for i in range(3)))
            else:
                with open(path, "r", encoding="utf-8-sig", errors="ignore") as f:
                    rows = [x for x in (split_wl_line(line) for line in f) if x]
        except Exception as ex:
            messagebox.showerror(APP_TITLE, f"Fayl oxunmadı: {ex}")
            return
        added, skipped = self.wl_save_rows(rows)
        self.wl_report(added, skipped)

    def wl_export(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
                                            initialfile="ag_siyahi.xlsx")
        if not path:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "Ağ siyahı"
        ws.append(["Nömrə", "Ad Soyad", "Qeyd", "Əlavə olunma"])
        for r in self.store.wl_rows():
            ws.append(list(r))
        for col, w in zip("ABCD", (16, 34, 40, 18)):
            ws.column_dimensions[col].width = w
        try:
            wb.save(path)
            messagebox.showinfo(APP_TITLE, f"Saxlanıldı:\n{path}")
        except PermissionError:
            messagebox.showerror(APP_TITLE, "Fayl açıqdır. Excel-də bağlayıb yenidən cəhd edin.")

    # ---------- Video analiz ----------
    def build_video(self):
        self.vq = queue.Queue()
        self.v_stop = threading.Event()
        self.v_thread = None
        self.v_rows = []
        self.v_path = tk.StringVar()
        self.v_step = tk.IntVar(value=3)
        self.v_conf = tk.IntVar(value=75)
        self.v_save = tk.BooleanVar(value=True)
        t = self.tab_video

        r1 = ttk.Frame(t)
        r1.pack(fill="x")
        ttk.Label(r1, text="Video fayl:").pack(side="left")
        ttk.Entry(r1, textvariable=self.v_path, state="readonly").pack(side="left", fill="x", expand=True, padx=8)
        ttk.Button(r1, text="Seç...", command=self.video_pick).pack(side="left")

        r2 = ttk.Frame(t)
        r2.pack(fill="x", pady=10)
        ttk.Label(r2, text="Hər neçənci kadr analiz olunsun:").pack(side="left")
        ttk.Spinbox(r2, from_=1, to=60, textvariable=self.v_step, width=5).pack(side="left", padx=(6, 18))
        ttk.Label(r2, text="Minimum dəqiqlik (%):").pack(side="left")
        ttk.Spinbox(r2, from_=30, to=99, textvariable=self.v_conf, width=5).pack(side="left", padx=(6, 18))
        ttk.Checkbutton(r2, text="Nömrə şəkillərini saxla", variable=self.v_save).pack(side="left")
        ttk.Label(t, text="1 = hər kadr (ən dəqiq, amma yavaş); 3 = hər üçüncü kadr (sürətli və adətən kifayətdir).",
                  foreground=DK_MUTED).pack(anchor="w")

        r3 = ttk.Frame(t)
        r3.pack(fill="x", pady=10)
        self.v_btn_start = ttk.Button(r3, text="Analizə başla", command=self.video_start)
        self.v_btn_start.pack(side="left", padx=(0, 6))
        self.v_btn_stop = ttk.Button(r3, text="Dayandır", command=lambda: self.v_stop.set(), state="disabled")
        self.v_btn_stop.pack(side="left", padx=(0, 6))
        ttk.Button(r3, text="Excel-ə ixrac", command=self.video_export).pack(side="left")

        self.v_bar = ttk.Progressbar(t, mode="determinate", maximum=100)
        self.v_bar.pack(fill="x")
        self.v_label = ttk.Label(t, text="Video seçin və 'Analizə başla' düyməsini basın.")
        self.v_label.pack(anchor="w", pady=6)

        cols = ("№", "Nömrə", "Ölkə", "Videoda vaxt", "Dəqiqlik", "Kadr sayı", "Şəkil")
        frame = ttk.Frame(t)
        frame.pack(fill="both", expand=True)
        self.v_tree = ttk.Treeview(frame, columns=cols, show="headings")
        for c, w in zip(cols, (50, 140, 90, 110, 80, 80, 400)):
            self.v_tree.heading(c, text=c)
            self.v_tree.column(c, width=w, anchor="w")
        sb = ttk.Scrollbar(frame, orient="vertical", command=self.v_tree.yview)
        self.v_tree.configure(yscrollcommand=sb.set)
        self.v_tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.v_tree.bind("<Double-1>", self.video_open_image)
        ttk.Label(t, text="Şəkli açmaq üçün sətrə iki dəfə klikləyin.", foreground=DK_MUTED).pack(anchor="w")
        self.after(200, self.poll_video)

    def video_pick(self):
        path = filedialog.askopenfilename(
            title="Video seçin",
            filetypes=[("Video", "*.mp4 *.avi *.mkv *.mov *.wmv *.ts *.m4v"), ("Hamısı", "*.*")])
        if path:
            self.v_path.set(path)

    def video_start(self):
        path = self.v_path.get()
        if not path or not os.path.exists(path):
            messagebox.showinfo(APP_TITLE, "Əvvəlcə video faylı seçin.")
            return
        try:
            step = max(1, int(self.v_step.get()))
            conf = max(1, min(99, int(self.v_conf.get()))) / 100.0
        except (ValueError, tk.TclError):
            messagebox.showwarning(APP_TITLE, "Kadr addımı və dəqiqlik rəqəm olmalıdır.")
            return
        self.v_rows = []
        self.v_tree.delete(*self.v_tree.get_children())
        self.v_bar["value"] = 0
        self.v_stop = threading.Event()
        save_dir = None
        if self.v_save.get():
            stem = os.path.splitext(os.path.basename(path))[0]
            save_dir = os.path.join(DATA_DIR, "video_sekiller",
                                    f"{stem}_{datetime.now():%Y%m%d_%H%M%S}")
        self.v_btn_start.config(state="disabled")
        self.v_btn_stop.config(state="normal")
        self.v_label.config(text="Başlayır...")
        self.v_thread = threading.Thread(
            target=analyze_video, args=(path, step, conf, save_dir, self.v_stop, self.vq), daemon=True)
        self.v_thread.start()

    def poll_video(self):
        try:
            while True:
                msg = self.vq.get_nowait()
                kind = msg[0]
                if kind == "status":
                    self.v_label.config(text=msg[1])
                elif kind == "progress":
                    _, idx, total, found, eta = msg
                    if total:
                        self.v_bar["value"] = min(100, idx * 100.0 / total)
                        left = f", qalan ≈ {int(eta // 60)} dəq {int(eta % 60)} san" if eta else ""
                        self.v_label.config(text=f"Kadr {idx} / {total} ({idx * 100 // total}%), "
                                                 f"tapıldı: {found}{left}")
                    else:
                        self.v_label.config(text=f"Kadr {idx}, tapıldı: {found}")
                elif kind == "plate":
                    self.v_rows.append(msg[1])
                    self.v_tree.insert("", "end", values=msg[1])
                    self.v_tree.yview_moveto(1)
                elif kind in ("done", "error"):
                    self.v_btn_start.config(state="normal")
                    self.v_btn_stop.config(state="disabled")
                    if kind == "done":
                        self.v_bar["value"] = 100 if not self.v_stop.is_set() else self.v_bar["value"]
                        self.v_label.config(text=msg[1])
                    else:
                        self.v_label.config(text=msg[1])
                        messagebox.showerror(APP_TITLE, msg[1])
        except queue.Empty:
            pass
        self.after(200, self.poll_video)

    def video_open_image(self, _event=None):
        sel = self.v_tree.selection()
        if not sel:
            return
        path = self.v_tree.item(sel[0], "values")[6]
        if path and os.path.exists(path) and hasattr(os, "startfile"):
            os.startfile(path)

    def video_export(self):
        if not self.v_rows:
            messagebox.showinfo(APP_TITLE, "İxrac üçün nəticə yoxdur.")
            return
        stem = os.path.splitext(os.path.basename(self.v_path.get() or "video"))[0]
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
                                            initialfile=f"video_{stem}.xlsx")
        if not path:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "Video nömrələri"
        ws.append(["№", "Nömrə", "Ölkə", "Videoda vaxt", "Dəqiqlik", "Kadr sayı", "Şəkil"])
        for r in self.v_rows:
            ws.append(list(r))
        for col, w in zip("ABCDEFG", (6, 16, 12, 14, 10, 10, 70)):
            ws.column_dimensions[col].width = w
        try:
            wb.save(path)
            messagebox.showinfo(APP_TITLE, f"Saxlanıldı:\n{path}")
        except PermissionError:
            messagebox.showerror(APP_TITLE, "Fayl açıqdır. Excel-də bağlayıb yenidən cəhd edin.")

    # ---------- Veb giriş ----------
    def build_web(self):
        t = self.tab_web
        ttk.Label(t, text="Digər kompüterlərdən brauzerlə daxil olub nömrələri axtarmaq üçün",
                  font=("Segoe UI", 10, "bold")).pack(anchor="w")
        self.w_enabled = tk.BooleanVar(value=bool(self.cfg.get("web_enabled", True)))
        self.w_port = tk.IntVar(value=int(self.cfg.get("web_port", 8080)))
        row = ttk.Frame(t)
        row.pack(anchor="w", pady=(10, 4))
        ttk.Checkbutton(row, text="Veb giriş aktiv olsun", variable=self.w_enabled).pack(side="left")
        ttk.Label(row, text="   Port:").pack(side="left")
        ttk.Spinbox(row, from_=1024, to=65535, textvariable=self.w_port, width=7).pack(side="left", padx=6)
        ttk.Button(row, text="Saxla və tətbiq et", command=self.apply_web).pack(side="left", padx=10)
        self.w_bl_edit = tk.BooleanVar(value=bool(self.cfg.get("web_bl_edit", True)))
        ttk.Checkbutton(t, text="Veb istifadəçilər qara siyahını dəyişə bilsin (maşın əlavə etmək / silmək)",
                        variable=self.w_bl_edit, command=self.web_bl_edit_save).pack(anchor="w", pady=(0, 4))
        self.web_status = ttk.Label(t, text="", wraplength=900, justify="left")
        self.web_status.pack(anchor="w", pady=4)

        ttk.Label(t, text="İstifadəçilər (login / parol)", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(14, 4))
        self.web_users_tree = ttk.Treeview(t, columns=("u",), show="headings", height=6)
        self.web_users_tree.heading("u", text="İstifadəçi adı")
        self.web_users_tree.column("u", width=300, anchor="w")
        self.web_users_tree.pack(anchor="w")
        bf = ttk.Frame(t)
        bf.pack(anchor="w", pady=6)
        ttk.Button(bf, text="İstifadəçi əlavə et", command=self.web_user_add).pack(side="left", padx=(0, 6))
        ttk.Button(bf, text="Parolu dəyiş", command=self.web_user_pw).pack(side="left", padx=(0, 6))
        ttk.Button(bf, text="Sil", command=self.web_user_del).pack(side="left")
        if hasattr(os, "startfile"):
            ttk.Button(t, text="Windows Firewall-da portu aç (admin icazəsi istəyir)",
                       command=self.web_firewall).pack(anchor="w", pady=(10, 0))
        ttk.Label(t, foreground=DK_MUTED, wraplength=900, justify="left", text=(
            "Qeyd: digər kompüterin qoşula bilməsi üçün hər iki kompüter eyni şəbəkədə olmalı və bu kompüterdə "
            "Windows Firewall həmin portu açmalıdır. Giriş yalnız daxili şəbəkə üçündür; proqramı birbaşa "
            "internetə açmayın (parollar şifrələnməmiş HTTP ilə ötürülür).")).pack(anchor="w", pady=(10, 0))
        self.refresh_web_users()

    def refresh_web_users(self):
        self.web_users_tree.delete(*self.web_users_tree.get_children())
        for name in sorted(self.cfg.get("web_users", {})):
            self.web_users_tree.insert("", "end", iid=name, values=(name,))

    def restart_web(self):
        self.web.stop()
        if not self.cfg.get("web_enabled", True):
            self.web_status.config(text="Veb giriş söndürülüb.")
            return
        port = int(self.cfg.get("web_port", 8080))
        if self.web.start(port):
            urls = ", ".join(f"http://{ip}:{port}" for ip in lan_ips()) or f"http://localhost:{port}"
            note = "" if self.cfg.get("web_users") else "\nDiqqət: hələ istifadəçi yoxdur, giriş mümkün deyil."
            self.web_status.config(text=f"İşləyir. Digər kompüterdən bu ünvanlardan birini açın: {urls}{note}")
        else:
            self.web_status.config(text=f"Server başlamadı: {self.web.error}")

    def apply_web(self):
        try:
            port = int(self.w_port.get())
            assert 1024 <= port <= 65535
        except (ValueError, AssertionError, tk.TclError):
            messagebox.showwarning(APP_TITLE, "Port 1024-65535 aralığında rəqəm olmalıdır.")
            return
        self.cfg["web_enabled"] = bool(self.w_enabled.get())
        self.cfg["web_port"] = port
        save_config(self.cfg)
        self.restart_web()

    def _ask_password(self):
        pw = simpledialog.askstring(APP_TITLE, "Parol (ən azı 6 simvol):", show="*", parent=self)
        if pw is None:
            return None
        if len(pw) < 6:
            messagebox.showwarning(APP_TITLE, "Parol ən azı 6 simvol olmalıdır.")
            return None
        if simpledialog.askstring(APP_TITLE, "Parolu təkrar yazın:", show="*", parent=self) != pw:
            messagebox.showwarning(APP_TITLE, "Parollar eyni deyil.")
            return None
        return pw

    def web_bl_edit_save(self):
        self.cfg["web_bl_edit"] = bool(self.w_bl_edit.get())
        save_config(self.cfg)

    def web_user_add(self):
        name = simpledialog.askstring(APP_TITLE, "İstifadəçi adı:", parent=self)
        if not name:
            return
        name = name.strip()
        if not re.fullmatch(r"[A-Za-z0-9_.-]{3,32}", name):
            messagebox.showwarning(APP_TITLE, "İstifadəçi adı 3-32 simvol olmalıdır (hərf, rəqəm, _ . -).")
            return
        users = self.cfg.setdefault("web_users", {})
        if name in users:
            messagebox.showwarning(APP_TITLE, "Bu istifadəçi artıq var. Parolu dəyişmək üçün 'Parolu dəyiş' düyməsini istifadə edin.")
            return
        pw = self._ask_password()
        if pw:
            users[name] = hash_password(pw)
            save_config(self.cfg)
            self.refresh_web_users()
            self.restart_web()

    def web_user_pw(self):
        sel = self.web_users_tree.selection()
        if not sel:
            messagebox.showinfo(APP_TITLE, "Siyahıdan istifadəçini seçin.")
            return
        pw = self._ask_password()
        if pw:
            self.cfg["web_users"][sel[0]] = hash_password(pw)
            save_config(self.cfg)
            with self.web.lock:
                self.web.sessions.clear()       # köhnə parolla açılmış sessiyalar bağlansın
            messagebox.showinfo(APP_TITLE, "Parol dəyişdirildi.")

    def web_user_del(self):
        sel = self.web_users_tree.selection()
        if sel and messagebox.askyesno(APP_TITLE, f"'{sel[0]}' istifadəçisi silinsin?"):
            self.cfg["web_users"].pop(sel[0], None)
            save_config(self.cfg)
            self.refresh_web_users()
            self.restart_web()

    def web_firewall(self):
        port = int(self.cfg.get("web_port", 8080))
        args = (f'advfirewall firewall add rule name="AQ Parking Web {port}" '
                f'dir=in action=allow protocol=TCP localport={port}')
        try:
            import ctypes
            r = ctypes.windll.shell32.ShellExecuteW(None, "runas", "netsh", args, None, 0)
            if r <= 32:
                raise OSError(r)
            messagebox.showinfo(APP_TITLE, "Windows icazə pəncərəsində 'Bəli' seçin. Qayda əlavə olunandan sonra digər kompüterdən yoxlayın.")
        except Exception:
            messagebox.showinfo(APP_TITLE, "Avtomatik alınmadı. Administrator cmd-də bu əmri yazın:\nnetsh " + args)

    # ---------- Ayarlar ----------
    def build_settings(self):
        ttk.Label(self.tab_set, text="Kameralar", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        self.set_tree = ttk.Treeview(self.tab_set, columns=("name", "lane", "pos", "dir", "ip", "port", "user"),
                                     show="headings", height=7)
        for c, t, w in (("name", "Ad", 170), ("lane", "Yol", 110), ("pos", "Mövqe", 70), ("dir", "İstiqamət", 90),
                        ("ip", "IP", 140), ("port", "Port", 60), ("user", "İstifadəçi", 120)):
            self.set_tree.heading(c, text=t)
            self.set_tree.column(c, width=w, anchor="w")
        self.set_tree.pack(fill="x", pady=6)
        bf = ttk.Frame(self.tab_set)
        bf.pack(anchor="w")
        ttk.Button(bf, text="Əlavə et", command=self.cam_add).pack(side="left", padx=(0, 6))
        ttk.Button(bf, text="Redaktə", command=self.cam_edit).pack(side="left", padx=(0, 6))
        ttk.Button(bf, text="Sil", command=self.cam_del).pack(side="left")

        opt = ttk.LabelFrame(self.tab_set, text="Ümumi", padding=10)
        opt.pack(fill="x", pady=14)
        self.v_cool = tk.IntVar(value=int(self.cfg.get("cooldown", 10)))
        self.v_auto = tk.BooleanVar(value=bool(self.cfg.get("auto_excel", True)))
        row = ttk.Frame(opt)
        row.pack(anchor="w")
        ttk.Label(row, text="Eyni nömrə təkrar yazılmasın (saniyə):").pack(side="left")
        ttk.Spinbox(row, from_=0, to=600, textvariable=self.v_cool, width=6).pack(side="left", padx=8)
        ttk.Checkbutton(opt, text="Hər gün üçün avtomatik Excel faylı da yazılsın",
                        variable=self.v_auto).pack(anchor="w", pady=(8, 0))
        self.v_threads = tk.IntVar(value=int(self.cfg.get("cpu_threads", 2)))
        self.v_motion = tk.BooleanVar(value=bool(self.cfg.get("motion_gate", True)))
        self.v_hw = tk.BooleanVar(value=bool(self.cfg.get("hw_decode", True)))
        ttk.Checkbutton(opt, text="Kadrda hərəkət olmayanda OCR yavaşlasın (CPU qənaəti, keyfiyyət dəyişmir)",
                        variable=self.v_motion).pack(anchor="w", pady=(8, 0))
        ttk.Checkbutton(opt, text="Videokart ilə dekodlama (mümkündürsə, prosessoru xeyli azaldır)",
                        variable=self.v_hw).pack(anchor="w", pady=(4, 0))
        rowt = ttk.Frame(opt)
        rowt.pack(anchor="w", pady=(8, 0))
        ttk.Label(rowt, text="OCR üçün maksimum prosessor nüvəsi:").pack(side="left")
        ttk.Spinbox(rowt, from_=1, to=16, textvariable=self.v_threads, width=5).pack(side="left", padx=8)
        ttk.Label(rowt, text="(dəyişiklik proqram yenidən açılandan sonra tətbiq olunur)",
                  foreground=DK_MUTED).pack(side="left")
        self.v_fps = tk.IntVar(value=int(self.cfg.get("ocr_fps", 6)))
        rowf = ttk.Frame(opt)
        rowf.pack(anchor="w", pady=(6, 0))
        ttk.Label(rowf, text="OCR-ın maksimum sürəti (kadr/san; az = prosessora yüngül):").pack(side="left")
        ttk.Spinbox(rowf, from_=1, to=15, textvariable=self.v_fps, width=5).pack(side="left", padx=8)
        total = os.cpu_count() or 4
        self.v_cores = tk.IntVar(value=int(self.cfg.get("cpu_cores", max(2, total - 2))))
        rowc = ttk.Frame(opt)
        rowc.pack(anchor="w", pady=(6, 0))
        ttk.Label(rowc, text=f"Proqramın maksimum nüvə sayı (kompüterdə {total} məntiqi nüvə var; "
                             "qalanları Windows-a və digər proqramlara qalır):").pack(side="left")
        ttk.Spinbox(rowc, from_=1, to=total, textvariable=self.v_cores, width=5).pack(side="left", padx=8)
        ttk.Label(opt, text=f"Məlumatların saxlandığı qovluq: {DATA_DIR}",
                  foreground=DK_MUTED).pack(anchor="w", pady=(8, 0))
        if hasattr(os, "startfile"):
            ttk.Button(opt, text="Qovluğu aç", command=lambda: os.startfile(DATA_DIR)
                       ).pack(anchor="w", pady=(6, 0))
        hw = ttk.LabelFrame(self.tab_set, text="Bu kompüter", padding=10)
        hw.pack(fill="x", before=opt)
        self.hw_label = ttk.Label(hw, text="")
        self.hw_label.pack(anchor="w")
        self.hw_ocr = ttk.Label(hw, text="", font=("Segoe UI", 10, "bold"))
        self.hw_ocr.pack(anchor="w", pady=(4, 0))
        self.hw_hint = ttk.Label(hw, text="", foreground=DK_MUTED, wraplength=980, justify="left")
        self.hw_hint.pack(anchor="w", pady=(4, 0))
        self.v_gpu = tk.BooleanVar(value=bool(self.cfg.get("gpu_ocr", True)))
        ttk.Checkbutton(hw, text="OCR üçün videokartdan (CUDA) istifadə et (mümkündürsə)",
                        variable=self.v_gpu).pack(anchor="w", pady=(8, 0))
        ttk.Button(hw, text="Bu kompüter üçün optimal ayarlar", command=self.apply_recommended
                   ).pack(anchor="w", pady=(8, 0))
        self.hw_tick()
        ttk.Button(self.tab_set, text="Ayarları yadda saxla və tətbiq et",
                   command=self.apply_settings).pack(anchor="w")
        self.refresh_set_tree()

    def hw_tick(self):
        h = hw_info()
        self.hw_label.config(text=f"{h['cpu']} • {h['physical']} fiziki / {h['logical']} məntiqi nüvə • "
                                  f"{h['ram']:.0f} GB RAM")
        self.hw_ocr.config(text=ocr_status())
        self.hw_hint.config(text=("onnxruntime-gpu quraşdırılıb: videokart OCR üçün hazırdır." if h["cuda"]
                                  else GPU_HINT))
        self.after(5000, self.hw_tick)

    def apply_recommended(self):
        r = recommend_perf()
        self.v_cores.set(r["cpu_cores"])
        self.v_threads.set(r["cpu_threads"])
        self.v_fps.set(r["ocr_fps"])
        self.v_motion.set(r["motion_gate"])
        self.v_hw.set(r["hw_decode"])
        self.v_gpu.set(r["gpu_ocr"])
        self.apply_settings(quiet=True)
        messagebox.showinfo(APP_TITLE, "Optimal ayarlar tətbiq olundu. OCR və videokart ayarlarının qüvvəyə minməsi "
                                       "üçün proqramı bağlayıb yenidən açın.")

    def refresh_set_tree(self):
        self.set_tree.delete(*self.set_tree.get_children())
        for i, c in enumerate(self.cfg["cameras"]):
            self.set_tree.insert("", "end", iid=str(i),
                                 values=(c["name"], c.get("lane", ""), tr(POS_LABELS.get(c.get("pos", "front"), "Ön")),
                                         tr(c["direction"]), c["ip"], c.get("port", 80), c["user"]))

    def names(self):
        return [c["name"] for c in self.cfg["cameras"]]

    def cam_add(self):
        d = CameraDialog(self, existing_names=self.names())
        self.wait_window(d)
        if d.result:
            self.cfg["cameras"].append(d.result)
            self.refresh_set_tree()

    def cam_edit(self):
        sel = self.set_tree.selection()
        if not sel:
            return
        i = int(sel[0])
        d = CameraDialog(self, self.cfg["cameras"][i], self.names())
        self.wait_window(d)
        if d.result:
            self.cfg["cameras"][i] = d.result
            self.refresh_set_tree()

    def cam_del(self):
        sel = self.set_tree.selection()
        if sel and messagebox.askyesno(APP_TITLE, "Seçilmiş kamera silinsin?"):
            del self.cfg["cameras"][int(sel[0])]
            self.refresh_set_tree()

    def apply_settings(self, quiet=False):
        try:
            self.cfg["cooldown"] = int(self.v_cool.get())
        except (ValueError, tk.TclError):
            messagebox.showwarning(APP_TITLE, "Saniyə rəqəm olmalıdır.")
            return
        self.cfg["auto_excel"] = bool(self.v_auto.get())
        self.cfg["motion_gate"] = bool(self.v_motion.get())
        self.cfg["hw_decode"] = bool(self.v_hw.get())
        self.cfg["gpu_ocr"] = bool(self.v_gpu.get())
        try:
            self.cfg["cpu_threads"] = max(1, int(self.v_threads.get()))
        except (ValueError, tk.TclError):
            self.cfg["cpu_threads"] = 2
        try:
            self.cfg["ocr_fps"] = max(1, min(15, int(self.v_fps.get())))
        except (ValueError, tk.TclError):
            self.cfg["ocr_fps"] = 6
        try:
            self.cfg["cpu_cores"] = max(1, int(self.v_cores.get()))
        except (ValueError, tk.TclError):
            self.cfg["cpu_cores"] = max(2, (os.cpu_count() or 4) - 2)
        apply_perf(self.cfg)
        save_config(self.cfg)
        self.refresh_panel()
        self.start_monitoring() if self.cfg["cameras"] else self.stop_monitoring()
        self.refresh_cam_tree()
        if not quiet:
            messagebox.showinfo(APP_TITLE, "Ayarlar saxlanıldı.")

    def on_close(self):
        if messagebox.askokcancel(APP_TITLE, "Proqram bağlansın? Bağlananda nömrələr yazılmayacaq."):
            self.stop_event.set()
            self.v_stop.set()
            self.stop_alarm()
            self.tg.halt.set()
            self.web.stop()
            self.destroy()


if __name__ == "__main__":
    try:  # Windows-da kəskin görüntü üçün
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    lower_priority()
    App().mainloop()
