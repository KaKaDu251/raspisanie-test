"""Скачивает свежие файлы расписания из облака Иркутского филиала МГТУ ГА.

Облако: https://cloud.if-mstuca.ru/s/Raspisanie (Nextcloud, публичная папка).
Список файлов берётся запросом WebDAV PROPFIND, логин не нужен.

В одной папке специальности иногда лежат две версии файла одного курса
(«... Изм. 03.09.2026.xls» и «... Изм. 10.12.2026.xls»). Для каждой пары
«папка + курс» берётся файл с самой поздней датой изменения в облаке.

Запуск: python3 skripty/zagruzka.py <папка для .xls>
Результат: файлы .xls в папке и spisok.json с описанием каждого файла.
"""
import email.utils
import json
import os
import re
import sys
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET

HOST = "https://cloud.if-mstuca.ru"
ROOT = "/public.php/dav/files/Raspisanie"
BODY = (b'<?xml version="1.0"?><d:propfind xmlns:d="DAV:"><d:prop>'
        b'<d:getlastmodified/><d:getcontentlength/></d:prop></d:propfind>')
NS = {"d": "DAV:"}
MAKS = 20 * 1024 * 1024  # больше 20 МБ таблица расписания не бывает


def spisok():
    req = urllib.request.Request(HOST + ROOT + "/", data=BODY, method="PROPFIND",
                                 headers={"Depth": "infinity", "Content-Type": "application/xml"})
    with urllib.request.urlopen(req, timeout=120) as r:
        tree = ET.fromstring(r.read())
    out = []
    for resp in tree.findall("d:response", NS):
        href = urllib.parse.unquote(resp.findtext("d:href", namespaces=NS) or "")
        if not href.lower().endswith((".xls", ".xlsx")):
            continue
        # только файлы внутри папки расписания, без «..» и обратных слешей
        if not href.startswith(ROOT + "/") or ".." in href or "\\" in href:
            print("пропущен подозрительный путь:", href)
            continue
        put = href[len(ROOT) + 1:]
        lm = resp.findtext(".//d:getlastmodified", namespaces=NS)
        out.append({
            "put": put,
            "izmenen": email.utils.parsedate_to_datetime(lm).isoformat(),
            "razmer": int(resp.findtext(".//d:getcontentlength", namespaces=NS) or 0),
        })
    return out


def kluch(f):
    papka, imya = f["put"].rsplit("/", 1)
    m = re.match(r"\s*(\d+)\s*к", imya)
    return papka + "|" + (m.group(1) if m else imya)


def main():
    dest = sys.argv[1]
    os.makedirs(dest, exist_ok=True)
    vse = spisok()
    luchshie = {}
    for f in vse:
        k = kluch(f)
        if k not in luchshie or f["izmenen"] > luchshie[k]["izmenen"]:
            luchshie[k] = f
    vybor = sorted(luchshie.values(), key=lambda f: f["put"])
    nuzhnye = set()
    for f in vybor:
        # имя файла на диске: путь в облаке, «/» заменён на « __ »
        local = f["put"].replace("/", " __ ")
        f["fajl"] = local
        nuzhnye.add(local)
        path = os.path.join(dest, local)
        if os.path.exists(path) and os.path.getsize(path) == f["razmer"]:
            continue
        url = HOST + ROOT + "/" + urllib.parse.quote(f["put"])
        if f["razmer"] > MAKS:
            print("пропущен слишком большой файл:", f["put"])
            continue
        with urllib.request.urlopen(url, timeout=120) as r:
            data = r.read(MAKS + 1)
        if len(data) > MAKS:
            print("пропущен слишком большой файл:", f["put"])
            continue
        with open(path, "wb") as fh:
            fh.write(data)
        print("скачан:", f["put"])
    for name in os.listdir(dest):
        if name.lower().endswith((".xls", ".xlsx")) and name not in nuzhnye:
            os.remove(os.path.join(dest, name))
            print("удалён устаревший:", name)
    with open(os.path.join(dest, "spisok.json"), "w", encoding="utf-8") as fh:
        json.dump(vybor, fh, ensure_ascii=False, indent=1)
    print("в облаке файлов: %d, выбрано свежих: %d" % (len(vse), len(vybor)))


if __name__ == "__main__":
    main()
