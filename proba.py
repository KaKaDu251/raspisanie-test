"""Проба: пускает ли облако филиала сервер, на котором запущен скрипт.
Получает список файлов расписания и скачивает один файл."""
import sys, urllib.request, urllib.parse, xml.etree.ElementTree as ET

BASE = "https://cloud.if-mstuca.ru/public.php/dav/files/Raspisanie"
BODY = b'<?xml version="1.0"?><d:propfind xmlns:d="DAV:"><d:prop><d:getlastmodified/><d:getcontentlength/></d:prop></d:propfind>'

req = urllib.request.Request(BASE + "/", data=BODY, method="PROPFIND",
                             headers={"Depth": "infinity", "Content-Type": "application/xml"})
try:
    with urllib.request.urlopen(req, timeout=60) as r:
        xml = r.read()
        print("Список: HTTP", r.status, len(xml), "байт")
except Exception as e:
    print("Список: ОШИБКА", repr(e)); sys.exit(1)

ns = {"d": "DAV:"}
files = []
for resp in ET.fromstring(xml).findall("d:response", ns):
    href = urllib.parse.unquote(resp.findtext("d:href", namespaces=ns))
    if href.lower().endswith(".xls"):
        files.append(href)
print("Файлов .xls:", len(files))
for f in files[:5]:
    print("  ", f)
if not files:
    sys.exit(1)

url = "https://cloud.if-mstuca.ru" + urllib.parse.quote(files[0])
try:
    with urllib.request.urlopen(url, timeout=60) as r:
        data = r.read()
        print("Файл: HTTP", r.status, len(data), "байт, начало", data[:4].hex())
except Exception as e:
    print("Файл: ОШИБКА", repr(e)); sys.exit(1)
