# Навигатор студента: автоматическое расписание

Сайт публикуется через GitHub Pages: страница — это `navigator.html` (на сайте она же `index.html`).

- `navigator.html` — сайт (один файл). Данные расписания встроены между `/*RASP_START*/` и `/*RASP_END*/`.
- `skripty/zagruzka.py` — скачивает свежие файлы из облака филиала (https://cloud.if-mstuca.ru/s/Raspisanie) в папку `xls/`.
- `skripty/konverter.py` — переводит все `.xls` в `raspisanie.json` (расписание групп и преподаватели с листа «Закрепление преподавателей») и вставляет данные в `navigator.html`.
- `emblema.png` (жёлтая) и `emblema-temnaya.png` — одноцветная эмблема МГТУ ГА, восстановлена из логотипа сайта mstuca.ru (upload/medialibrary/6fa/…jpg, 68×98 px) и перекрашена; в сайт вставлена внутрь HTML.
- `.github/workflows/raspisanie.yml` — запускается каждый день в 06:00 по Иркутску, после каждого изменения в ветке main и вручную на вкладке Actions. Шаг «obnovit» обновляет расписание и сохраняет изменения коммитом, шаг «vylozhit» выкладывает сайт на GitHub Pages.

Включение GitHub Pages (один раз): Settings → Pages → Build and deployment → Source: **GitHub Actions**.

Локальный запуск:

    pip install xlrd==2.0.1
    python3 skripty/zagruzka.py xls
    python3 skripty/konverter.py xls -o raspisanie.json --html navigator.html
