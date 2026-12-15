"""Переводит файлы расписания филиала (.xls) в данные для сайта.

Основа — xls_to_json.py из макета, расширенная под все виды таблиц из облака:
ВО и СПО, очная и заочная форма, одна или несколько групп в файле, 6 или 7 пар.

Запуск:
    python3 skripty/konverter.py <папка с .xls и spisok.json> -o raspisanie.json [--html сайт.html]

Устройство листа:
- шапка: «учебных занятий N курс(а) ...», «N семестр 2026 / 2027», «... форма обучения»;
- строка заголовка блока начинается с «уч. пары» / «уч пары»; в ней столбцы «Дата»
  и столбцы групп («Учебная группа X», «Уч. группа X», «Уч.гр X»);
- под каждой группой два столбца: подгруппа 1 и подгруппа 2; занятие на обе
  подгруппы — объединённая ячейка на два столбца, на две пары подряд — на две строки;
- день начинается со строки, где во втором столбце стоит день недели, а в столбце
  «Дата» — дата; номер пары — в первом столбце.
Время пар и адреса корпусов берутся из примечания на втором листе.
"""
import argparse
import json
import os
import re
import sys

import xlrd

DAYS = ['понедельник', 'вторник', 'среда', 'четверг', 'пятница', 'суббота', 'воскресенье']
ROOM_RE = re.compile(r'([ГСДБ])\s*-\s*(\d+[а-яa-z]?)')
GROUP_RE = re.compile(r'(?:группа|гр\.?|УГ)\s*([А-ЯЁA-Z][А-ЯЁA-Zа-яёa-z]*\d*[а-яё]?-\d+)')
KINDS = [
    (re.compile(r'Диф\.?\s*зач[её]т'), 'Дифференцированный зачёт'),
    (re.compile(r'Экзамен'), 'Экзамен'),
    (re.compile(r'Зач[её]т'), 'Зачёт'),
    (re.compile(r'Конс(ульт)?\.'), 'Консультация'),
    (re.compile(r'Лекция'), 'Лекция'),
    (re.compile(r'\bЛр\b'), 'Лабораторная работа'),
    (re.compile(r'\bПз\b'), 'Практическое занятие'),
    (re.compile(r'\bУрок\b'), 'Урок'),
    (re.compile(r'(?<![А-Яа-я])С(?![А-Яа-я-])'), 'Семинар'),
]
# Сокращения -> полные названия (сопоставлены вручную по листу «Закрепление»).
SUBJECTS = [
    (re.compile(r'^ВМ\b'), 'Высшая математика'),
    (re.compile(r'^Высшая\s+математика'), 'Высшая математика'),
    (re.compile(r'^ЭРМ\b'), 'Электрорадиоматериаловедение'),
    (re.compile(r'^РТЦ\s*и\s*С'), 'Радиотехнические цепи и сигналы'),
    (re.compile(r'^Основы\s+АМ'), 'Основы авиационной метеорологии'),
    (re.compile(r'^Теор\.\s*мех'), 'Теоретическая механика'),
    (re.compile(r'^Ин\.\s*язык'), 'Иностранный язык'),
    (re.compile(r'^Эл\.\s*курсы\s+по\s+ФКиС'), 'Элективные курсы по ФКиС'),
    (re.compile(r'^ОП\s*"Обучение'), 'Общественный проект «Обучение служением»'),
    (re.compile(r'^Философия'), 'Философия'),
    (re.compile(r'^Экономика'), 'Экономика'),
    (re.compile(r'^Час\s+наставника'), 'Час наставника'),
]
KIND_WORDS = re.compile(r'\b(Лекция|Лр|Пз|Урок|Экзамен|Диф\.?\s*зач[её]т|Зач[её]т|Конс(ульт)?\.)|(?<![А-Яа-я])С(?![А-Яа-я-])')


def clean(v):
    return re.sub(r'\s+', ' ', str(v).replace('\n', ' ')).strip()


def parse_entry(text):
    raw = clean(text)
    rooms = [{'b': m.group(1), 'n': m.group(2)} for m in ROOM_RE.finditer(raw)]
    no_rooms = ROOM_RE.sub('', raw)
    kind = ''
    for rx, name in KINDS:
        if rx.search(no_rooms):
            kind = name
            break
    subj_src = re.sub(r'^\d+\s+', '', raw)  # в некоторых ячейках перед названием стоит число, смысл неизвестен
    subject = ''
    for rx, name in SUBJECTS:
        if rx.search(subj_src):
            subject = name
            break
    if not subject:
        # без словаря: название как в таблице, без вида занятия и аудиторий
        subject = re.sub(r'^\d+\s+', '', no_rooms)
        subject = re.sub(r'\s+[А-ЯЁA-Z]-\d+[а-я]?\b', '', subject)  # прочие аудитории («М-104»)
        subject = re.sub(r'\s*\((КР|КП)\)', '', subject)  # курсовая работа / проект
        while True:  # вид занятия стоит в конце ячейки
            new = re.sub(r'[\s,]+(Лекция|Лр|Пз|Урок|С|Экзамен|Диф\.?\s*зач[её]т|Зач[её]т|Конс(ульт(ация)?)?\.?)\s*[,.]?\s*$', '', subject)
            if new == subject:
                break
            subject = new
        subject = re.sub(r'\s*,\s*(,\s*)*', ', ', subject).strip(' ,')
    return {'raw': raw, 'subject': subject, 'kind': kind, 'rooms': rooms}


def is_header(sh, r):
    t = clean(sh.cell_value(r, 0)).lower()
    return t.startswith('уч') and 'пар' in t


def day_name(sh, r):
    t = clean(sh.cell_value(r, 1)).lower()
    return t if t in DAYS else ''


def pair_no(sh, r):
    v = sh.cell_value(r, 0)
    try:
        n = int(float(v))
        return n if 1 <= n <= 9 else None
    except (TypeError, ValueError):
        return None


def parse_file(path, info, warnings):
    wb = xlrd.open_workbook(path, formatting_info=True)
    sh = wb.sheet_by_index(0)
    name = os.path.basename(path)
    merged = {}
    for r0, r1, c0, c1 in sh.merged_cells:
        merged[(r0, c0)] = (r1 - r0, c1 - c0)
        for r in range(r0, r1):
            for c in range(c0, c1):
                if (r, c) != (r0, c0):
                    merged[(r, c)] = None

    # общие сведения о файле: из пути в облаке и шапки листа
    put = info.get('put', name)
    parts = put.split('/')
    base = {'file': put.rsplit('/', 1)[-1], 'izmenen': info.get('izmenen', '')}
    base['level'] = 'СПО' if put.startswith('СПО') else 'ВО'
    base['form'] = 'заочная' if 'заочн' in parts[0].lower() else 'очная'
    m = re.search(r'(\d{2}\.\d{2}\.\d{2})', put)
    if m:
        base['spec'] = m.group(1)
    # вариант программы: подпапка («М», «М Уск») или хвост имени папки («АКС», «МС»)
    var = ''
    if len(parts) >= 4:
        var = parts[2]
    elif len(parts) == 3:
        mm = re.search(r'\d{2}\.\d{2}\.\d{2}\s+(.+)$', parts[1])
        var = mm.group(1) if mm else ''
    if var:
        base['variant'] = var
    m = re.match(r'\s*(\d+)\s*к', base['file'])
    if m:
        base['course'] = int(m.group(1))
    for r in range(min(sh.nrows, 8)):
        for c in range(min(sh.ncols, 6)):
            t = clean(sh.cell_value(r, c))
            m = re.search(r'(\d+)\s*курс', t)
            if m and 'учебных' in t:
                base['course'] = int(m.group(1))
            m = re.search(r'(\d+)\s*семестр\D*(\d{4})\s*/\s*(\d{2,4})', t)
            if m:
                base['semester'] = int(m.group(1))
                y2 = m.group(3) if len(m.group(3)) == 4 else m.group(2)[:2] + m.group(3)
                base['year'] = m.group(2) + '/' + y2

    if wb.nsheets > 1:
        sh2 = wb.sheet_by_index(1)
        for r in range(sh2.nrows):
            for c in range(sh2.ncols):
                t = clean(sh2.cell_value(r, c))
                times = re.findall(r'(\d)\s*пара\s+(\d{1,2}[.:]\d{2})\s*-\s*(\d{1,2}[.:]\d{2})', t)
                if times:
                    base['times'] = {int(n): [a.replace('.', ':'), b.replace('.', ':')] for n, a, b in times}
                addr = re.findall(r'"([ГСДБ])"\s*-\s*([^,]+?(?:\d+\s*[А-Яа-я]?))(?=,|$)', t)
                if addr:
                    base['addresses'] = {k: v.strip() for k, v in addr}

    headers = [r for r in range(sh.nrows) if is_header(sh, r)]
    groups = {}  # имя группы -> {дата: [занятия]}
    order = []
    for hi, h in enumerate(headers):
        end = headers[hi + 1] if hi + 1 < len(headers) else sh.nrows
        hdr = [clean(sh.cell_value(h, c)) for c in range(sh.ncols)]
        date_cols = [c for c, t in enumerate(hdr) if t == 'Дата']
        gcols = []
        for c, t in enumerate(hdr):
            m = GROUP_RE.search(t)
            if m:
                dcs = [d for d in date_cols if d < c]
                if dcs:
                    gcols.append((m.group(1), dcs[-1], c))
        # дни: строки с названием дня недели
        starts = [r for r in range(h + 1, end) if day_name(sh, r)]
        for si, r0 in enumerate(starts):
            r1 = starts[si + 1] if si + 1 < len(starts) else end
            # строки дня: до следующего дня, не больше 7 (столько пар бывает у заочников).
            # Номер пары берётся по положению строки: в некоторых таблицах номер в
            # первом столбце пропущен или сдвинут (например, «1, 2, 3, пусто, 4, 5»).
            rows = []
            for r in range(r0, min(r1, r0 + 7)):
                lab = clean(sh.cell_value(r, 0))
                if r > r0 and lab and pair_no(sh, r) is None:
                    break
                rows.append(r)
            labels = [pair_no(sh, r) for r in rows]
            if any(n is not None and n != k + 1 for k, n in enumerate(labels)) or None in labels:
                warnings.append('%s: %s, строка %d: номера пар в таблице %s, по положению строк взяты 1–%d'
                                % (put, day_name(sh, r0), r0 + 1, [n or '' for n in labels], len(rows)))
            for g, dc, gc in gcols:
                cell = sh.cell(r0, dc)
                if cell.ctype != xlrd.XL_CELL_DATE:
                    continue
                date = xlrd.xldate_as_datetime(cell.value, wb.datemode).strftime('%Y-%m-%d')
                if g not in groups:
                    groups[g] = {}
                    order.append(g)
                items = []
                for k, row in enumerate(rows):
                    pn = k + 1
                    for sub, col in ((1, gc), (2, gc + 1)):
                        if col >= sh.ncols or merged.get((row, col), (1, 1)) is None:
                            continue
                        text = clean(sh.cell_value(row, col))
                        if not text:
                            continue
                        hgt, wid = merged.get((row, col)) or (1, 1)
                        e = parse_entry(text)
                        e['pair'] = pn
                        e['pairs'] = max(1, min(hgt, len(rows) - k))
                        e['sub'] = 0 if (sub == 1 and wid >= 2) else sub
                        items.append(e)
                if items:
                    groups[g].setdefault(date, []).extend(items)
    out = []
    for g in order:
        days = groups[g]
        for d in days:
            days[d].sort(key=lambda e: (e['pair'], e['sub']))
        meta = dict(base)
        meta['group'] = g
        # подпись для выбора на сайте: код, вариант программы, уровень и форма обучения
        prog = meta.get('spec', '')
        if meta.get('variant'):
            prog += ' ' + meta['variant']
        if meta['level'] == 'СПО':
            prog += ' (СПО)'
        if meta['form'] == 'заочная':
            prog += ', заочно'
        meta['prog'] = prog
        # проверка: год набора в номере группы («-251» = 2025) против курса в файле
        m = re.search(r'-(\d)(\d)\d$', g)
        if m and meta.get('year') and meta.get('course'):
            by_group = int(meta['year'][:4]) - (2000 + int(m.group(1) + m.group(2))) + 1
            if by_group != meta['course']:
                warnings.append('%s: группа %s, по году набора это %d курс, а файл — %d курса'
                                % (put, g, by_group, meta['course']))
        out.append({'meta': meta, 'days': days})
    if not out or not any(s['days'] for s in out):
        warnings.append('%s: занятия не найдены' % put)
    return out


# ---------- преподаватели и кафедры (второй лист «Закрепление преподавателей») ----------
POS_RE = r'(зав\.?\s*каф\w*\.?|заф\.?\s*каф\.?|за\.\s*каф\.?|ст\.\s*п[ре]{1,2}\w*\.?|прее?п?\.?|доц\w*|профессор|декан|восп\.?)?\s*'
FIO_RE = r'([А-ЯЁ][а-яё]+(?:-[А-ЯЁ][а-яё]+)?)\s+([А-ЯЁа-яё][а-яё]+)\s+([А-ЯЁа-яё][а-яё]+(?:вич|вна|чна|ична|вч|мч|ич))\b'
DEG_RE = r'(?:\s*,\s*([кд][а-яё]{1,4}н)\b)?'
TEACHER_RE = re.compile(POS_RE + FIO_RE + DEG_RE)
POSITIONS = [
    (re.compile(r'^за[вф]?\.?\s*каф'), 'заведующий кафедрой'),
    (re.compile(r'^ст\.'), 'старший преподаватель'),
    (re.compile(r'^пре'), 'преподаватель'),
    (re.compile(r'^доц'), 'доцент'),
    (re.compile(r'^профессор'), 'профессор'),
    (re.compile(r'^декан'), 'декан'),
    (re.compile(r'^восп'), 'воспитатель'),
]
# Полные названия кафедр: страница https://if-mstuca.ru/sveden/struct (проверено 15.12.2026).
KAFEDRY = {
    'ЕНиГД': 'Кафедра естественнонаучных и гуманитарных дисциплин',
    'ЛАиД': 'Кафедра летательных аппаратов и двигателей',
    'АРЭО': 'Кафедра авиационного радиоэлектронного оборудования',
    'АЭСиПНК': 'Кафедра авиационных электросистем и пилотажно-навигационных комплексов',
    'ОПиУТ': 'Кафедра организации перевозок и управления на транспорте',
}


def cap(w):
    return w[:1].upper() + w[1:].lower()


def parse_teachers(path, meta, acc):
    wb = xlrd.open_workbook(path)
    if wb.nsheets < 2:
        return
    sh = wb.sheet_by_index(1)
    hdr = None
    unit = 'кафедра'
    for r in range(sh.nrows):
        a = clean(sh.cell_value(r, 0))
        b = clean(sh.cell_value(r, 1)) if sh.ncols > 1 else ''
        if 'Наимено' in a:
            hdr = r
            unit = 'ЦК' if 'ЦК' in a else 'кафедра'
            continue
        if 'ПРИМЕЧ' in a + b:
            break
        if hdr is None or r <= hdr + 1 or sh.ncols < 3:
            continue
        kaf = a.replace(' ', '')
        subj = b.lstrip('*').strip()
        for m in TEACHER_RE.finditer(clean(sh.cell_value(r, 2))):
            pos_raw, fam, nam, otch, deg = m.groups()
            key = (cap(fam) + ' ' + cap(nam)).replace('ё', 'е')
            t = acc.setdefault(key, {'fam': cap(fam), 'nam': cap(nam), 'otch': {}, 'pos': {}, 'deg': {},
                                     'kaf': {}, 'subj': {}})
            t['otch'][cap(otch)] = t['otch'].get(cap(otch), 0) + 1
            if pos_raw:
                for rx, name in POSITIONS:
                    if rx.search(pos_raw.lower()):
                        t['pos'][name] = t['pos'].get(name, 0) + 1
                        break
            if deg:
                t['deg'][deg] = t['deg'].get(deg, 0) + 1
            if kaf:
                t['kaf'].setdefault(kaf, unit)
            if subj:
                t['subj'].setdefault(subj, set()).add(meta.get('prog', meta.get('spec', '')))


def _close(a, b):
    # похожие имена (опечатки в таблицах): отличие не больше чем в 2 буквы
    if abs(len(a) - len(b)) > 2:
        return False
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1] <= 2


def merge_typos(acc):
    keys = sorted(acc, key=lambda k: -sum(acc[k]['otch'].values()))
    for i, k in enumerate(keys):
        if k not in acc:
            continue
        for k2 in keys[i + 1:]:
            if k2 not in acc:
                continue
            a, b = acc[k], acc[k2]
            if a['fam'] == b['fam'] and a['nam'] != b['nam'] and _close(a['nam'], b['nam']) \
                    and set(a['otch']) & set(b['otch']):
                for f in ('otch', 'pos', 'deg'):
                    for x, n in b[f].items():
                        a[f][x] = a[f].get(x, 0) + n
                for x, u in b['kaf'].items():
                    a['kaf'].setdefault(x, u)
                for x, ps in b['subj'].items():
                    a['subj'].setdefault(x, set()).update(ps)
                del acc[k2]


def teachers_list(acc):
    merge_typos(acc)
    out = []
    for t in acc.values():
        top = lambda d: max(d, key=d.get) if d else ''
        out.append({
            'name': t['fam'] + ' ' + t['nam'] + ' ' + top(t['otch']),
            'pos': top(t['pos']),
            'deg': top(t['deg']),
            'kaf': [{'id': k, 'unit': u, 'full': KAFEDRY.get(k, '')} for k, u in sorted(t['kaf'].items())],
            'subj': [{'n': n, 'p': sorted(ps)} for n, ps in sorted(t['subj'].items())],
        })
    out.sort(key=lambda x: x['name'])
    return out


# ---------- преподаватель для каждой пары ----------
STOP = {'и', 'в', 'на', 'по', 'с', 'для', 'к', 'о', 'об', 'от', 'при', 'за', 'из'}


def _norm(t):
    return re.sub(r'\s+', ' ', re.sub(r'[^0-9a-zа-яё]+', ' ', t.lower().replace('ё', 'е'))).strip()


def _tokens(raw):
    # «РТЦиС» -> «РТЦ», «С»; «Теор.мех» -> «Теор», «мех»
    raw = re.sub(r'([А-ЯЁ]+)и(?=[А-ЯЁ])', r'\1 ', raw)
    raw = re.sub(r'-[а-яё]{1,3}\b', '', raw)  # «Мех-ка», «Матер-е»
    return [t for t in _norm(raw).split() if t]


def _match(tok, words):
    """Каждое сокращение — начало следующего слова или первые буквы нескольких слов подряд."""
    if not tok:
        return True
    if not words:
        return False
    t = tok[0]
    w = words[0]
    if len(t) >= 2 and w.startswith(t) and _match(tok[1:], words[1:]):
        return True
    if len(t) == 1 and w.startswith(t) and _match(tok[1:], words[1:]):
        return True
    # инициалы: «ам» = «авиационной метеорологии»
    ws = [x for x in words if x not in STOP]
    if len(t) >= 2 and len(ws) >= len(t) and all(ws[i].startswith(t[i]) for i in range(len(t))):
        rest = words[words.index(ws[len(t) - 1]) + 1:]
        if _match(tok[1:], rest):
            return True
    if w in STOP:
        return _match(tok, words[1:])
    return False


def subj_matches(raw_subj, full):
    f = _norm(full)
    abbr = re.findall(r'\(([^)]+)\)', full)
    r = _norm(raw_subj)
    if not r:
        return False
    if r == f or f.startswith(r) or any(_norm(a) == r for a in abbr):
        return True
    base = _norm(re.sub(r'\([^)]*\)', '', full))
    return _match(_tokens(raw_subj), base.split())


def short_name(t):
    f, n, o = t.split()[:3]
    return '%s %s. %s.' % (f, n[0], o[0])


def group_in(text, g):
    """Есть ли группа g в строке закрепления («М2-251-254», «РС5-251 МС», «М2-251(1)»)."""
    m = re.match(r'(.*-)(\d+)$', g)
    if not m:
        return g in text
    pref, num = m.group(1), int(m.group(2))
    for x in re.finditer(re.escape(pref) + r'(\d+)(?:-(\d+))?', text):
        a = int(x.group(1)); b = int(x.group(2) or a)
        if a <= num <= b:
            return True
    return False


def attach_teachers(path, schedules):
    wb = xlrd.open_workbook(path)
    if wb.nsheets < 2:
        return 0, 0
    sh = wb.sheet_by_index(1)
    rows, hdr = [], None
    for r in range(sh.nrows):
        a = clean(sh.cell_value(r, 0))
        b = clean(sh.cell_value(r, 1)) if sh.ncols > 1 else ''
        if 'Наимено' in a:
            hdr = r
            continue
        if 'ПРИМЕЧ' in a + b:
            break
        if hdr is None or r <= hdr + 1 or sh.ncols < 3 or not b:
            continue
        names = []
        for m in TEACHER_RE.finditer(clean(sh.cell_value(r, 2))):
            nm = '%s %s %s' % (cap(m.group(2)), cap(m.group(3)), cap(m.group(4)))
            if nm not in names:
                names.append(nm)
        groups = ' '.join(clean(sh.cell_value(r, c)) for c in range(3, sh.ncols))
        if names:
            rows.append((b.lstrip('*').strip(), names, groups))
    hit = total = 0
    for sc in schedules:
        g = sc['meta'].get('group', '')
        cache = {}
        for items in sc['days'].values():
            for e in items:
                key = e['subject']
                if not key:
                    continue
                total += 1
                if key not in cache:
                    who = re.findall(r'\(([А-ЯЁ][а-яё]+)\)', key)  # «Химия (Волков)»
                    raw = re.sub(r'\([^)]*\)', '', key).strip()
                    cand = [r for r in rows if subj_matches(raw, r[0])]
                    if len(cand) > 1:
                        byg = [r for r in cand if group_in(r[2], g)]
                        cand = byg or cand
                    names = []
                    if who:
                        cand = [(r[0], [n for n in r[1] if n.split()[0] in who] or r[1], r[2]) for r in cand]
                    for r in cand:
                        for n in r[1]:
                            if n not in names:
                                names.append(n)
                    cache[key] = [short_name(n) for n in names]
                if cache[key]:
                    e['teachers'] = cache[key]
                    hit += 1
    return hit, total


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('folder')
    ap.add_argument('-o', '--out', default='raspisanie.json')
    ap.add_argument('--html')
    a = ap.parse_args()
    spisok = json.load(open(os.path.join(a.folder, 'spisok.json'), encoding='utf-8'))
    warnings = []
    schedules = []
    acc = {}
    hits = [0, 0]
    for info in spisok:
        path = os.path.join(a.folder, info['fajl'])
        try:
            got = parse_file(path, info, warnings)
            schedules.extend(got)
            parse_teachers(path, got[0]['meta'] if got else {}, acc)
            h, t = attach_teachers(path, got)
            hits[0] += h
            hits[1] += t
        except Exception as ex:  # один сломанный файл не должен останавливать остальные
            warnings.append('%s: ошибка чтения: %r' % (info['put'], ex))
    schedules = [s for s in schedules if s['days']]
    schedules.sort(key=lambda s: (s['meta'].get('level', ''), s['meta'].get('form', '') != 'очная', s['meta'].get('spec', ''),
                                  s['meta'].get('variant', ''), s['meta'].get('course', 0), s['meta'].get('group', '')))
    data = {'schedules': schedules, 'teachers': teachers_list(acc), 'warnings': warnings}
    with open(a.out, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    if a.html:
        html = open(a.html, encoding='utf-8').read()
        # «<» и «>» как \u003c / \u003e: текст из таблиц не может закрыть <script> или открыть комментарий
        blob = json.dumps(data, ensure_ascii=False, separators=(',', ':')).replace('<', '\\u003c').replace('>', '\\u003e').replace('\u2028', '\\u2028').replace('\u2029', '\\u2029')
        new, n = re.subn(r'/\*RASP_START\*/.*?/\*RASP_END\*/', lambda m: '/*RASP_START*/' + blob + '/*RASP_END*/', html, flags=re.S)
        if n != 1:
            sys.exit('в HTML не найдены метки /*RASP_START*/ ... /*RASP_END*/')
        open(a.html, 'w', encoding='utf-8').write(new)
    total = sum(len(v) for s in schedules for v in s['days'].values())
    print('файлов: %d, расписаний групп: %d, занятий: %d, преподавателей: %d' % (len(spisok), len(schedules), total, len(data['teachers'])))
    print('пар с преподавателем: %d из %d' % tuple(hits))
    for w in warnings:
        print('внимание:', w)


if __name__ == '__main__':
    main()
