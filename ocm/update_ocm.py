"""Builds the compatibility history from Lenovo's public Option Compatibility Matrix files.

    python update_ocm.py          add new OCMs, if Lenovo has published any
    python update_ocm.py --full   rebuild everything from Lenovo's files

Cell values in data/devices/<machine type>.json:
    "x" compatible, "" not compatible, "-" accessory not in that OCM, else footnote code(s).
Each history is a list of [version index, value] change points, oldest first.
"""
import collections, datetime, difflib, io, json, pathlib, re, sys, urllib.error, urllib.request

BASE = 'https://download.lenovo.com/pccbbs/options_iso/'
DATA = pathlib.Path(__file__).resolve().parent / 'data'
MONTHS = ['january', 'february', 'march', 'april', 'may', 'june', 'july',
          'august', 'september', 'october', 'november', 'december']
ARCHIVES = [('ocm_before_2016', 'Before 2016'), ('ocm_2017_2018', '2017\u20132018'),
            ('ocm_2019_2020', '2019\u20132020'), ('ocm_2021_2022_2023', '2021\u20132023'),
            ('ocm_2024', '2024')]
FIRST_MONTH = (2025, 1)


# -- Lenovo's links -----------------------------------------------------------
def month_names(year, month):
    """Spellings to try. Lenovo uses ocm_dec_2026, but also ocm_june_2025."""
    full = MONTHS[month - 1]
    words = [full[:3], full] + (['sept'] if month == 9 else [])
    names = [f'ocm_{w}_{year}' for w in words] + [f'ocm_{w}{year}' for w in words]
    names += [f'ocm_{w.capitalize()}_{year}' for w in words] + [f'ocm_{year}_{month:02d}']
    return list(dict.fromkeys(names))


def request(name, method='GET'):
    req = urllib.request.Request(BASE + name + '.xlsx', method=method,
                                 headers={'User-Agent': 'Mozilla/5.0'})
    try:
        return urllib.request.urlopen(req, timeout=180)
    except urllib.error.HTTPError as e:
        if e.code in (403, 404):
            return None
        raise


def stamp(resp):
    parts = resp.headers.get('Last-Modified'), resp.headers.get('Content-Length')
    return ' / '.join(parts) if all(parts) else ''


# -- Reading one workbook -----------------------------------------------------
def load_sheets(data):
    import openpyxl
    book = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    out = {}
    for ws in book:
        if hasattr(ws, 'reset_dimensions'):
            ws.reset_dimensions()
            out[ws.title] = [[clean(c) for c in r] for r in ws.iter_rows(values_only=True)]
    return out


def clean(cell):
    return '' if cell is None else str(cell).replace('\xa0', ' ').strip()


def one_line(text):
    return re.sub(r'\s+', ' ', re.sub('[\u200e\u200f\u200b\ufeff]', '', text)).strip()


PART_HEADER = re.compile(r'^(part|lc pn|li pn|(lenovo )?part number|lenovo (china|international).*part number)$', re.I)


def find_header(rows):
    """(row number, description column, part number columns) or None."""
    for i, row in enumerate(rows[:6]):
        pns = [j for j, c in enumerate(row[:4]) if PART_HEADER.match(one_line(c))]
        if pns and pns[0] > 0 and len(row) > pns[-1] + 1:
            return i, pns[0] - 1, pns
    return None


def machine_types(header):
    """'X280(#20KE\uff0c20KF)' -> ['20KE', '20KF']"""
    if '#' in header:
        tail = header[header.index('#'):]
        return list(dict.fromkeys(re.findall(r'(?<![0-9A-Z])(?=[A-Z]*\d)[0-9A-Z]{4}(?![0-9A-Z])', tail)))
    # Oldest sheets: 'A57 Desktop 9169/9189', 'B460 (14.0", 65W) 0875'. Skip years.
    return [t for t in dict.fromkeys(re.findall(r'(?<![\w.])\d{4}(?![\w.])', header))
            if not 1990 <= int(t) <= 2030]


def device_name(header):
    name = re.split(r'[(\uff08]?\s*#', one_line(header))[0]
    return name.strip(' -(\uff08')


FOOT_ROW = re.compile(r'^\W*([A-Z]?\d+[A-Z0-9]*)(?:\s*[.:\uff1a]+\s*|\s+)(.+)$', re.S | re.I)


def read_footnotes(sheets):
    """-> notes {code: text}, renamed {sheet: {code: own code}}"""
    notes, renamed = {}, {}
    for title, rows in sheets.items():
        if title.strip().lower().startswith('footnote'):
            for r in rows[1:]:
                if len(r) > 1 and r[0] and r[1]:
                    notes.setdefault(r[0].lower(), note_text(r[0], r[1]))
    if notes:
        return notes, renamed
    # Before 2016: each sheet lists its own notes, and a few numbers are reused
    # with another meaning. Those become '4~2', '4~3' and so on.
    for title, rows in sheets.items():
        on = False
        for r in rows:
            text = one_line(next((c for c in r[:2] if c), ''))
            on = on or text.lower().startswith('footnotes')
            m = on and FOOT_ROW.match(text)
            if not m:
                continue
            code, text, n = m[1].lower(), m[2].strip(' .:'), 1
            key = code
            while key in notes and not same_note(notes[key], text):
                n += 1
                key = f'{code}~{n}'
            notes.setdefault(key, text)
            if key != code:
                renamed.setdefault(title, {})[code] = key
    return notes, renamed


def same_note(a, b):
    a, b = (re.sub(r'\W', '', t).lower()[:200] for t in (a, b))
    return difflib.SequenceMatcher(None, a, b).ratio() >= 0.6


def note_text(code, text):
    text = one_line(text)
    return re.sub(r'^\W*' + re.escape(code) + r'\s*[.:]+\s*', '', text, flags=re.I).strip(' .:')


# First match wins. None keeps the group the heading sits under.
GROUPS = [(re.compile(p, re.I), g) for p, g in [
    (r'^(others?|gaming|kit|accessories|tiny accessories|adapters?)$', None),
    (r'power|charg|batter|slim tip|round tip|usb-c tip|\bac\b|psu', 'Chargers & Batteries'),
    (r'dock|thunderbolt|replicator|ultrabase', 'Docking'),
    (r'protective keyboard|privacy|filter|film|protect|shield', 'Privacy & Protection'),
    (r'backpack|topload|sleeve|carrying|\bcases?\b|bags?\b|messenger|roller|covers?\b', 'Cases & Bags'),
    (r'mouse|mice|keyboard|keypad|combo|input|trackpoint|\bpens?\b|stylus|pointer', 'Keyboards, Mice & Pens'),
    (r'headset|headphone|earbud|audio|speaker|microphone|sbb', 'Audio'),
    (r'webcam|camera|video', 'Webcams & Video'),
    (r'memory|dimm|storage|ssd|hdd|drive|dvd|optical', 'Memory & Storage'),
    (r'wireless|network|wwan|wlan|wired|modem|broadband', 'Wireless & Networking'),
    (r'lock|security|saver', 'Computer Locks & Security'),
    (r'\bhubs?\b', 'Hubs'),
    (r'stand|mount|\barms?\b|rail', 'Stands, Arms & Mounts'),
    (r'cable|adapter|dongle', 'Cables & Adapters'),
    (r'graphic|cpu|processor|pcie', 'Graphics & Processors'),
    (r'tablet', 'Tablet Accessories'),
    (r'glasses|\bvr\b', 'Glasses & VR'),
    (r'monitor|display', 'Monitors'),
]]


def group_for(heading, current):
    for rx, g in GROUPS:
        if rx.search(heading):
            return g or current
    return 'Others'


CODE = re.compile(r'^([a-z]?\d{1,3}[a-z]?|[pwm]\d[a-z0-9]{1,7})$')


def merge(values):
    """One device in several columns: keep every distinct mark."""
    marks = []
    for v, own in values:
        for m in re.split(r'[\s,;/()]+', v.lower()):
            m = 'x' if m in ('\u25cf', '\u221a') else m
            # Skips '--' and the odd stray word or part number in old files
            if m == 'x' or CODE.match(m):
                marks.append(own.get(m, m))
    notes = [m for m in dict.fromkeys(marks) if m != 'x']
    return ' '.join(notes) if notes else ('x' if marks else '')


def read_workbook(sheets):
    """-> devices {mt: {part: value}}, names {mt: name}, parts {pn: [name, group]}, notes"""
    cells = collections.defaultdict(lambda: collections.defaultdict(list))
    names, parts = {}, {}
    notes, renamed = read_footnotes(sheets)
    for title, rows in sheets.items():
        head = find_header(rows)
        if not head:
            continue
        top, desc, pns = head
        cols = [(j, mt) for j, h in enumerate(rows[top]) if j > pns[-1] for mt in machine_types(h)]
        for j, mt in cols:
            names.setdefault(mt, device_name(rows[top][j]) or mt)
        group = 'Others'
        for r in rows[top + 1:]:
            r = r + [''] * (pns[-1] + 1 - len(r))
            label = one_line(r[desc])
            if label.lower().startswith(('#end', 'footnotes')):
                break
            found = [p.upper() for j in pns for p in re.split(r'[\s,;/]+', r[j])
                     if re.fullmatch(r'(?=.*\d)[0-9A-Za-z\-]{5,16}', p)]
            if not found:
                if label and not any(r[j] for j in pns):
                    group = group_for(label, group)
                continue
            for pn in dict.fromkeys(found):
                if pn not in parts and label:
                    parts[pn] = [label, group]
                for j, mt in cols:
                    cells[mt][pn].append((r[j] if j < len(r) else '', renamed.get(title, {})))
    devices = {mt: {pn: merge(v) for pn, v in row.items()} for mt, row in cells.items()}
    return devices, names, parts, notes


# -- The history --------------------------------------------------------------
class History:
    def __init__(self):
        self.versions, self.parts, self.notes, self.devices = [], {}, {}, {}

    @classmethod
    def load(cls):
        h = cls()
        read = lambda p: json.loads(p.read_text('utf-8'))
        h.versions = read(DATA / 'index.json')['versions']
        h.parts, h.notes = read(DATA / 'parts.json'), read(DATA / 'footnotes.json')
        h.devices = {d['mt']: d for d in map(read, (DATA / 'devices').glob('*.json'))}
        return h

    def drop_last(self):
        """Forget the newest OCM, so a reissued file can be added again."""
        n = len(self.versions) - 1
        self.versions.pop()
        cut = lambda runs: [r for r in runs if r[0] < n]
        self.notes = {c: t for c, t in ((c, cut(t)) for c, t in self.notes.items()) if t}
        for d in self.devices.values():
            d['listed'] = cut(d['listed'])
            d['parts'] = {p: r for p, r in ((p, cut(r)) for p, r in d['parts'].items()) if r}
        self.devices = {m: d for m, d in self.devices.items() if d['listed']}

    def add(self, version, sheets):
        devices, names, parts, notes = read_workbook(sheets)
        before = sum(1 for d in self.devices.values() if d['listed'][-1][1])
        if version.get('month') and before and len(devices) < before * 0.6:
            raise SystemExit(f"{version['id']}: only {len(devices)} devices (had {before}). "
                             'Lenovo may have changed the file layout. Nothing was changed.')
        n = len(self.versions)
        self.versions.append(version)
        self.parts.update(parts)
        for code, text in notes.items():
            runs = self.notes.setdefault(code, [])
            if not runs or runs[-1][1] != text:
                runs.append([n, text])
        for mt, d in self.devices.items():
            if mt not in devices and d['listed'][-1][1]:
                d['listed'].append([n, 0])
        for mt, row in devices.items():
            d = self.devices.setdefault(mt, {'mt': mt, 'name': '', 'listed': [], 'parts': {}})
            d['name'] = names[mt]
            if not d['listed'] or not d['listed'][-1][1]:
                d['listed'].append([n, 1])
            for pn in set(d['parts']) | {p for p, v in row.items() if v}:
                v, runs = row.get(pn, '-'), d['parts'].setdefault(pn, [])
                if not runs or runs[-1][1] != v:
                    runs.append([n, v])
        return devices, notes

    def save(self):
        (DATA / 'devices').mkdir(parents=True, exist_ok=True)

        def write(path, obj):
            text = json.dumps(obj, ensure_ascii=False, separators=(',', ':'), sort_keys=True)
            if not path.exists() or path.read_text('utf-8') != text:
                path.write_text(text, 'utf-8', newline='')

        used = {p for d in self.devices.values() for p in d['parts']}
        write(DATA / 'parts.json', {p: v for p, v in self.parts.items() if p in used})
        write(DATA / 'footnotes.json', self.notes)
        for mt, d in self.devices.items():
            write(DATA / 'devices' / f'{mt}.json', d)
        for old in (DATA / 'devices').glob('*.json'):
            if old.stem not in self.devices:
                old.unlink()
        write(DATA / 'index.json', {'schema': 1, 'updated': datetime.date.today().isoformat(),
                                    'versions': self.versions})


def version_for(name, label, year=0, month=0, tag=''):
    return {'id': name, 'label': label, 'year': year, 'month': month, 'tag': tag}


def month_label(year, month):
    return f'{MONTHS[month - 1][:3].capitalize()} {year}'


def fetch(name):
    resp = request(name)
    if resp is None:
        return None
    with resp:
        return load_sheets(resp.read()), stamp(resp)


def find_month(year, month):
    for name in month_names(year, month):
        resp = request(name, 'HEAD')
        if resp is not None:
            resp.close()
            return name
    return None


def update(history, today):
    """Add every monthly OCM after the newest one we have. Returns the labels added."""
    done = []
    last = history.versions[-1]
    if last.get('month'):
        resp = request(last['id'], 'HEAD')
        if resp is not None:
            resp.close()
            if stamp(resp) and last.get('tag') and stamp(resp) != last['tag']:
                sheets, tag = fetch(last['id'])
                history.drop_last()
                history.add({**last, 'tag': tag}, sheets)
                done.append(last['label'] + ' (reissued)')
        year, month = last['year'], last['month'] + 1
    else:
        year, month = FIRST_MONTH
    # Lenovo publishes a month's file up to a few days early.
    while (year, month) <= ((today.year, today.month + 1) if today.month < 12 else (today.year + 1, 1)):
        if month > 12:
            year, month = year + 1, 1
            continue
        name = find_month(year, month)
        if name:
            sheets, tag = fetch(name)
            history.add(version_for(name, month_label(year, month), year, month, tag), sheets)
            done.append(month_label(year, month))
        month += 1
    return done


def main():
    if '--ref' in sys.argv:  # used by publish.sh
        path = DATA / 'index.json'
        index = json.loads(path.read_text('utf-8'))
        index['ref'] = sys.argv[sys.argv.index('--ref') + 1]
        path.write_text(json.dumps(index, ensure_ascii=False, separators=(',', ':')), 'utf-8', newline='')
        return
    if '--full' in sys.argv:
        history = History()
        for name, label in ARCHIVES:
            sheets, tag = fetch(name)
            history.add(version_for(name, label, tag=tag), sheets)
    else:
        history = History.load()
    done = update(history, datetime.date.today())
    if done or '--full' in sys.argv:
        history.save()
    print('Added: ' + ', '.join(done) if done else 'No new OCM.')


if __name__ == '__main__':
    main()
