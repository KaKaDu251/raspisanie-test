# Навигатор студента: автоматическое расписание

Пока закрытый репозиторий для проверки автоматического обновления расписания.

- `navigator.html` — сайт (один файл). Данные расписания встроены между `/*RASP_START*/` и `/*RASP_END*/`.
- `skripty/zagruzka.py` — скачивает свежие файлы из облака филиала (https://cloud.if-mstuca.ru/s/Raspisanie) в папку `xls/`.
- `skripty/konverter.py` — переводит все `.xls` в `raspisanie.json` (расписание групп и преподаватели с листа «Закрепление преподавателей») и вставляет данные в `navigator.html`.
- `emblema.png` (жёлтая) и `emblema-temnaya.png` — одноцветная эмблема МГТУ ГА, восстановлена из логотипа сайта mstuca.ru (upload/medialibrary/6fa/…jpg, 68×98 px) и перекрашена; в сайт вставлена внутрь HTML.
- `.github/workflows/raspisanie.yml` — запускается каждый день в 06:00 по Иркутску (и вручную на вкладке Actions), сохраняет изменения коммитом.

Локальный запуск:

    pip install xlrd==2.0.1
    python3 skripty/zagruzka.py xls
    python3 skripty/konverter.py xls -o raspisanie.json --html navigator.html
