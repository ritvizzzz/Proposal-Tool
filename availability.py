"""Live office availability, pulled weekly from each operator's own source.

Priority (per operator): the operator's availability sheet/portal first; for
operators without one, the platforms (OfficeHub, then Hubble, then Instant
Offices -- not wired yet). An operator listed in OPERATOR_SOURCES relies on
its sheet alone, even when that sheet shows nothing available.

Each fetcher returns raw units: {building, unit, desks, desks_max, sqft,
price_month, status, available_from, product}. `building` is any text that
identifies the building (name, address, tab title) -- units are matched to
centres by postcode first, then by name words, within that operator's
centres only. Units that don't match are kept with centre_id NULL so they
can be reviewed at /admin/availability/unmatched.

Never store operators' internal comments (tenant names, deal notes): only
the fields above are kept.
"""
import io, os, re, csv, json, time, html as _html
from datetime import datetime, timezone
import requests
import openpyxl

UA = {'User-Agent': 'Mozilla/5.0'}

# Source links and passwords live in the AVAILABILITY_CONFIG environment
# variable (JSON), not here -- this repo is public and these are operators'
# broker-only sheets and portals. Keys: <operator>_sheet (Google Sheet id),
# mindspace_url, rivvia_url, workspace_password.
def _cfg(key):
    raw = (os.environ.get('AVAILABILITY_CONFIG') or '{}').strip()
    try:
        val = json.loads(raw).get(key)
    except (ValueError, AttributeError):
        raise RuntimeError('AVAILABILITY_CONFIG is not valid JSON -- the value must start with { and end '
                           'with }, with no quotes around it')
    if not val:
        raise RuntimeError(f'{key} not set in AVAILABILITY_CONFIG')
    return val
_POSTCODE = re.compile(r'\b([A-Z]{1,2}\d[A-Z\d]?)\s*(\d[A-Z]{2})\b')
_OUTWARD = re.compile(r'\b([A-Z]{1,2}\d[A-Z\d]?)\b')


# ── Helpers ─────────────────────────────────────────────────────────────────

def _num(v):
    """First number in a cell: '£1,234.50' -> 1234.5, '16 - 24 + MTRs' -> 16."""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    m = re.search(r'(\d[\d,]*\.?\d*)\s*(k\b)?', str(v), re.I)
    if not m:
        return None
    n = float(m.group(1).replace(',', ''))
    return n * 1000 if m.group(2) else n  # "5.5k" = 5,500

def _desk_range(v):
    nums = [float(x) for x in re.findall(r'\d+(?:\.\d+)?', str(v or ''))[:2]]
    if not nums:
        return None, None
    lo = int(round(nums[0]))
    hi = int(round(nums[1])) if len(nums) > 1 and nums[1] > nums[0] and ('-' in str(v) or '–' in str(v) or 'to' in str(v)) else None
    return lo, hi

_GONE = ('occupied', 'under offer', 'not available', 'let ', 'reserved', 'taken', 'no -', 'sold', 'unavailable')
_NOW = ('now', 'immediate', 'available now', 'yes', 'vacant', 'available')

_WHEN = re.compile(r'\b\d{1,2}[./-]\d{1,2}[./-]\d{2,4}\b'
                   r'|\b(?:\d{1,2}(?:st|nd|rd|th)?\s+)?(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?'
                   r'(?:\s+\d{4}|\s+\d{2}\b)?|\bq[1-4](?:\s+\d{4})?\b|\btbc\b', re.I)

def _short_when(text):
    """'February 2027 earliest - recurring bookings (names...)' -> 'February 2027'."""
    m = _WHEN.search(str(text or ''))
    return m.group(0).strip() if m else None

def _status(v):
    """('available' | 'soon' | None-for-not-available, available_from text)."""
    t = str(v or '').strip()
    low = t.lower().strip('* ')
    if not low:
        return None, None
    if any(g in low + ' ' for g in _GONE) and 'soon' not in low:
        return None, None
    if 'soon' in low:
        return 'soon', _short_when(re.sub(r'(?i)available\s*soon', '', t))
    if low in _NOW or low.startswith(('now', 'immediate', 'yes', 'available')):
        return 'available', None
    if isinstance(v, datetime):
        return 'soon', v.strftime('%d %b %Y')
    # A date or month ("March 2027", "16.04.27", "Jan 2027") = available from then
    if _short_when(t):
        return 'soon', _short_when(t)
    return None, None

def _unit(building, unit, desks, sqft, price, avail, product=None):
    status, avail_from = _status(avail)
    price_v = _num(price)
    if not status or not price_v:
        return None
    lo, hi = _desk_range(desks)
    if isinstance(unit, float) and unit.is_integer():
        unit = int(unit)
    unit = re.sub(r'^(\d+)\.0$', r'\1', str(unit or '').strip())
    return {'building': str(building or '').strip(), 'unit': unit[:80],
            'desks': lo, 'desks_max': hi, 'sqft': int(_num(sqft)) if _num(sqft) else None,
            'price_month': int(round(price_v)), 'status': status,
            'available_from': avail_from, 'product': (str(product).strip()[:40] if product else None)}

def _gsheet_xlsx(sheet_id):
    r = requests.get(f'https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx', headers=UA, timeout=60)
    r.raise_for_status()
    return openpyxl.load_workbook(io.BytesIO(r.content), data_only=True)

# Column keywords, tried in order; first header cell containing one wins
_COLS = {
    'unit': ['office number', 'room number', 'resource name', 'office*', 'office', 'suite', 'space', 'ref', 'unit', 'name'],
    'desks': ['desk count', 'maximum capacity', 'desks', 'capacity', 'workstation', 'ws'],
    'sqft': ['size (sq ft)', 'sq. ft', 'sq ft', 'sqft', 'size (m2)', 'size'],
    'price': ['price per month', 'price/mo', 'price pm', 'price ex vat', 'monthly fee', 'price'],
    # 'avail' is the yes/no/when column; 'avail_date' a separate date column
    # (Oru has both: "YES - AVAILABLE NOW" and "DATE AVAILABLE")
    'avail_date': ['available from', 'date available'],
    'avail': ['availability', 'available', 'status'],
    'building': ['building', 'location'],
    'address': ['address'],
    'product': ['serviced or managed', 'product'],
    'floor': ['floor'],
}

def _header_map(row):
    cells = [str(c or '').strip().lower() for c in row]
    out = {}
    for key, words in _COLS.items():
        for w in words:
            hit = next((i for i, c in enumerate(cells) if c and w in c and i not in out.values()), None)
            if hit is not None:
                out[key] = hit
                break
    return out

_COWORKING_WORDS = ('hot desk', 'hotdesk', 'day pass', 'dedicated desk', 'fixed desk', 'coworking',
                    'co-working', 'virtual office', 'membership')

def _parse_table_sheet(ws, context=''):
    """Generic: find the header row (has a price and an availability column),
    read units beneath it. `context` is extra building text (e.g. tab title)."""
    rows = list(ws.iter_rows(values_only=True))
    units, hdr, start = [], None, 0
    top_text = ' '.join(str(c) for r in rows[:12] for c in r if c)
    for i, r in enumerate(rows):
        h = _header_map(r)
        if 'avail' not in h and 'avail_date' in h:
            h['avail'] = h.pop('avail_date')  # the date column is the only availability signal
        if 'price' in h and 'avail' in h:
            hdr, start = h, i + 1
            break
    if not hdr:
        return units
    last_building, last_address, last_floor = '', '', ''
    # Sheets without a building/address column describe the building in the
    # title rows above the table (Spacemade: address + tab title)
    if 'building' in hdr or 'address' in hdr:
        top_text = ''
    for r in rows[start:]:
        get = lambda k: r[hdr[k]] if k in hdr and hdr[k] < len(r) else None
        if get('building'):
            last_building = str(get('building'))
            last_address = ''
        if get('address'):
            last_address = str(get('address'))
        if get('floor'):
            last_floor = str(get('floor'))
        unit = get('unit')
        if unit and 'sum of' in str(unit).lower():
            continue
        # Coworking products some sheets list alongside offices (Oru: "Hot
        # Desk", "Day Pass") -- not offices, and priced per person/day
        row_text = ' '.join(str(c) for c in r if c).lower()
        if any(w in row_text for w in _COWORKING_WORDS):
            continue
        sqft = get('sqft')
        if 'sqft' in hdr and 'm2' in str(rows[start - 1][hdr['sqft']] or '').lower() and _num(sqft):
            sqft = _num(sqft) * 10.764
        label = ' '.join(x for x in (str(unit or '').strip(), '' if unit else last_floor) if x) or last_floor
        u = _unit(' '.join(x for x in (last_building, last_address, context, top_text) if x), label,
                  get('desks'), sqft, get('price'), get('avail'), get('product'))
        if u:
            when = get('avail_date')
            if when and not re.search(r'(?i)part', str(when)):
                st, txt = _status(when)
                if st == 'soon':
                    u['status'], u['available_from'] = 'soon', txt
            units.append(u)
    return units

def _parse_gsheet(sheet_id, tab_context=True):
    wb = _gsheet_xlsx(sheet_id)
    units = []
    for ws in wb.worksheets:
        if ws.sheet_state != 'visible':
            continue
        units += _parse_table_sheet(ws, ws.title if tab_context else '')
    return units


# ── Operator fetchers ───────────────────────────────────────────────────────

def fetch_oneder():
    return _parse_gsheet(_cfg('oneder_sheet'))

def fetch_oru():
    return _parse_gsheet(_cfg('oru_sheet'))

def fetch_spacemade():
    return _parse_gsheet(_cfg('spacemade_sheet'))

def fetch_vallist():
    return _parse_gsheet(_cfg('vallist_sheet'))

def fetch_workpad():
    # Only the first visible tab is the live schedule; it's renamed each week
    # ("18th November") and older ones are hidden.
    wb = _gsheet_xlsx(_cfg('workpad_sheet'))
    ws = next(w for w in wb.worksheets if w.sheet_state == 'visible')
    return _parse_table_sheet(ws)

# Buildings Workspace's own availability site leaves out (its EXCLUDED_BUILDINGS)
WORKSPACE_EXCLUDED = ('One Castle Lane', '338 Goswell Road', 'Havelock Terrace', 'Peer House')

def fetch_workspace():
    pw = _cfg('workspace_password')
    s = requests.Session()
    s.headers.update(UA)
    s.post('https://workspaceavailability.netlify.app/', data={'password': pw}, timeout=30, allow_redirects=False)
    r = s.get('https://workspaceavailability.netlify.app/availability-data.xlsx', timeout=60)
    if r.status_code != 200 or not r.content.startswith(b'PK'):
        raise RuntimeError(f'Workspace login/download failed ({r.status_code})')
    ws = openpyxl.load_workbook(io.BytesIO(r.content), read_only=True, data_only=True).worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    h = [str(c or '') for c in rows[0]]
    col = {name: h.index(name) for name in h}
    # Their site's hand-set £/sq ft and gross prices for a few units (kept in
    # the page's code, not the spreadsheet)
    page = s.get('https://workspaceavailability.netlify.app/', timeout=30).text
    def _table(name):
        m = re.search(r'const ' + name + r'\s*=\s*\{(.*?)\}', page, re.S)
        return {k.upper(): float(v) for k, v in re.findall(r"'([^']+)'\s*:\s*([\d.]+)", m.group(1))} if m else {}
    psf = {**_table('FURNISHED_PSF_RATES'), **_table('FIXED_SQFT_RATES')}
    gross = _table('UNFURNISHED_GROSS_PCM')
    units = []
    for r in rows[1:]:
        g = lambda name: r[col[name]] if name in col else None
        if any(x in str(g('Property') or '') for x in WORKSPACE_EXCLUDED):
            continue
        utype = str(g('Unit Types') or '').lower()
        if not any(t in utype for t in ('office', 'studio', 'managed')):
            continue  # storage, workshops etc.
        # List price exactly as Workspace's site shows it: rent plus monthly
        # business rates for Unfurnished ("Fixed") units; £/sq ft units at
        # their agreed rate; Furnished (managed) units are "on application"
        ref = str(g('Reference') or '').strip().upper()
        scheme = str(g('Pricing Scheme') or '').strip()
        sqft, rates = _num(g('Sq. Ft.')) or 0, _num(g('Rates Payable')) or 0
        if ref in psf:
            price = round(psf[ref] * sqft / 12)
        elif ref in gross:
            price = gross[ref]
        elif any(re.search('managed', str(v or ''), re.I) for v in (scheme, g('Unit Types'))) \
                or re.search(r'reserved\s+for\s+managed\s+solution', str(g('Comments') or ''), re.I):
            continue
        else:
            price = _num(g('ASK NetRSC PCM')) or 0
            fixed = re.search(r'\bfixed\b', scheme, re.I) and 'short term office space' not in utype
            if price > 0 and rates > 0 and (fixed or re.search(r'\bspace\b|report\s*pricing', scheme, re.I) or not scheme):
                price = round(price + rates / 12)
        u = _unit(' '.join(str(x) for x in (g('Property'), g('Address 1 (Property) (Property)'),
                                            g('Postal Code (Property) (Property)')) if x),
                  g('Reference'), None, g('Sq. Ft.'), price,
                  str(g('Available Text') or '').replace('***', '').strip(), g('Unit Types'))
        if u:
            if u['sqft']:
                # Workspace's own site estimates desks as sq ft / 60 to sq ft / 40
                u['desks'], u['desks_max'] = max(1, round(u['sqft'] / 60)), max(1, round(u['sqft'] / 40))
            units.append(u)
    return units

def fetch_mindspace():
    s = requests.get(_cfg('mindspace_url'), headers=UA, timeout=30).text
    names = dict(re.findall(r'data-location-id="(\d+)"[^>]*>.*?location-name[^>]*>([^<]+)<', s, re.S))
    if not names:
        names = {str(i + 1): n for i, n in enumerate(re.findall(r'class="location-name[^"]*">([^<]+)<', s))}
    units = []
    for bid, body in re.findall(r'id="branch-(\d+)"(.*?)(?=id="branch-\d+"|$)', s, re.S):
        loc = re.sub(r'[^\w\s&-]', '', names.get(bid, '')).strip()
        for card in re.findall(r'class="product-card"(.*?)(?=class="product-card"|$)', body, re.S):
            clean = lambda x: re.sub(r'\s+', ' ', _html.unescape(re.sub(r'<[^>]+>', ' ', x or ''))).strip()
            name = re.search(r'class="product-name"[^>]*>(.*?)</h3>', card, re.S)
            avail = re.search(r'class="availability-tag[^"]*"[^>]*>(.*?)</div>', card, re.S)
            text = clean(card)
            price = re.search(r'Price\s*£\s*([\d,]+)', text)
            sqft = re.search(r'Size\s*([\d,]+)\s*Sq', text, re.I)
            desks = re.search(r'(\d+)\s*(?:Workstations?|Desks)', clean(name.group(1)) if name else text)
            if name and price:
                u = _unit('Mindspace ' + loc, clean(name.group(1)), desks and desks.group(1),
                          sqft and sqft.group(1), price.group(1), clean(avail.group(1)) if avail else '')
                if u:
                    units.append(u)
    return units

def fetch_rivvia():
    s = requests.get(_cfg('rivvia_url'), headers=UA, timeout=30).text
    units = []
    for m in re.finditer(r'<table.*?</table>', s, re.S):
        table = m.group(0)
        if '£' not in table:  # Amsterdam tables are in euros
            continue
        # The location's address sits in the card header above its table
        before = re.sub(r'\s+', ' ', _html.unescape(re.sub(r'<[^>]+>', ' ', s[max(0, m.start() - 12000):m.start()])))
        pcs = _POSTCODE.findall(before.upper())
        before = ' '.join(pcs[-1]) if pcs else before[-1500:]
        for tr in re.findall(r'<tr.*?</tr>', table, re.S)[1:]:
            cells = [re.sub(r'\s+', ' ', _html.unescape(re.sub(r'<[^>]+>', ' ', c))).strip()
                     for c in re.findall(r'<t[dh].*?</t[dh]>', tr, re.S)]
            if len(cells) < 5:
                continue
            ref, desks, fee, status = cells[0], cells[1], cells[3], cells[-1]
            if 'occupied' in status.lower():
                continue
            u = _unit('Rivvia ' + before, ref.replace('★', '').strip(), desks, None, fee,
                      'Now' if 'available' in status.lower() or 'offer' in status.lower() else status)
            if u:
                units.append(u)
    return units


# Operator key -> (fetcher, brand prefixes of its centres in the tool)
OPERATOR_SOURCES = {
    'workspace': (fetch_workspace, ['workspace -']),
    'oneder': (fetch_oneder, ['oneder']),
    'oru': (fetch_oru, ['oru space']),
    'spacemade': (fetch_spacemade, ['spacemade']),
    'vallist': (fetch_vallist, ['vallist']),
    'workpad': (fetch_workpad, ['workpad']),
    'mindspace': (fetch_mindspace, ['mindspace']),
    'rivvia': (fetch_rivvia, ['rivvia']),
}


# ── Platform fallback ───────────────────────────────────────────────────────
# For centres whose operator isn't in SHEET_OPERATOR_PREFIXES. Priority is
# OfficeHub, Hubble, Instant Offices -- but OfficeHub (Vercel bot checkpoint)
# and Instant Offices (Incapsula) refuse scripted requests, so Hubble is the
# only platform read today.

# Every operator that has its own availability source -- connected or not
# (LABS, Purpose, x+why: SharePoint login; Techspace, Uncommon: password /
# bot walls). Their centres never use platform data.
SHEET_OPERATOR_PREFIXES = ['workspace -', 'oneder', 'oru space', 'spacemade', 'vallist', 'workpad', 'mindspace',
                           'rivvia', 'our space', 'the trampery', 'labs', 'purpose', 'x+why', 'techspace', 'uncommon']

def _hubble_units(hubble_id):
    """Published price plans on a live Hubble listing; [] if it's gone."""
    r = requests.get(f'https://hubblehq.com/office-space/{hubble_id}/', headers=UA, timeout=30)
    if r.status_code != 200:
        return []
    m = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', r.text, re.S)
    if not m:
        return []
    building = (json.loads(m.group(1)).get('props', {}).get('pageProps', {}).get('building') or {})
    if str(building.get('id', hubble_id)) != str(hubble_id):
        return []  # redirected to a different listing
    units = []
    today = datetime.now(timezone.utc).strftime('%Y-%m-%d')
    for pp in building.get('pricePlans') or []:
        # Hubble's own page lists published plans even when they carry an
        # archivedAt date (Hackney Downs: 35 offices shown, 33 'archived'),
        # so only deleted or unpublished ones are left out.
        if pp.get('status') != 'published' or pp.get('deletedAt') or not pp.get('price'):
            continue
        desks = pp.get('desksAvailable') or pp.get('capacity')
        when = (pp.get('availableFrom') or '')[:10]
        later = bool(when) and when > today
        term = pp.get('minMonthsTerm')
        units.append({'unit': f"{desks}-desk {str(pp.get('seatingConfig') or 'office').replace('-', ' ')}",
                      'desks': int(desks) if desks else None, 'desks_max': None,
                      'sqft': int(pp['sqft']) if pp.get('sqft') else None,
                      'price_month': int(round(float(pp['price']))),
                      'status': 'soon' if later else 'available',
                      'available_from': datetime.strptime(when, '%Y-%m-%d').strftime('%d %b %Y') if later else None,
                      'product': f'min {term} months' if term else None})
    return units

def refresh_hubble(get_db, pause=1.0):
    """Hubble listings for every centre not covered by an operator source."""
    now = datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M:%S')
    with get_db() as conn:
        covered = {r[0] for r in conn.execute("SELECT DISTINCT centre_id FROM centre_availability "
                                              "WHERE source IN ('operator', 'manual') AND centre_id IS NOT NULL")}
        todo = []
        for r in conn.execute('SELECT id, name, hubble_id, website FROM centres').fetchall():
            if r['id'] in covered or any((r['name'] or '').lower().startswith(p) for p in SHEET_OPERATOR_PREFIXES):
                continue
            hid = (r['hubble_id'] or '').strip()
            if not hid:
                m = re.search(r'hubblehq\.com/office-space/(\d+)', r['website'] or '')
                hid = m.group(1) if m else ''
            if hid.isdigit():
                todo.append((r['id'], hid))
    rows, failed = [], 0
    for cid, hid in todo:
        try:
            for u in _hubble_units(hid):
                rows.append((cid, hid, u))
        except Exception:
            failed += 1
        time.sleep(pause)
    if todo and failed > len(todo) / 2:
        raise RuntimeError(f"Hubble failed for {failed} of {len(todo)} listings -- keeping last week's data")
    with get_db() as conn:
        conn.execute("DELETE FROM centre_availability WHERE operator='hubble'")
        for cid, hid, u in rows:
            conn.execute("""INSERT INTO centre_availability (operator, centre_id, building, unit, desks, desks_max,
                            sqft, price_month, status, available_from, product, source, fetched_at)
                            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                         ('hubble', cid, f'hubble:{hid}', u['unit'], u['desks'], u['desks_max'], u['sqft'],
                          u['price_month'], u['status'], u['available_from'], u['product'], 'hubble', now))
    return {'listings_checked': len(todo), 'units': len(rows), 'centres': len({r[0] for r in rows}), 'failed': failed}

# ── Matching units to centres ───────────────────────────────────────────────

_STOP = {'london', 'the', 'and', 'street', 'road', 'st', 'rd', 'house', 'floor', 'of', 'uk', 'office', 'offices',
         'city', 'old', 'place', 'square', 'park', 'lane', 'court', 'building', 'campus', 'east', 'west',
         'north', 'south', 'high', 'new', 'ground', 'first', 'second', 'unit', 'suite'}

def _words(s):
    return {w for w in re.findall(r'[a-z0-9]+', (s or '').lower()) if w not in _STOP and len(w) > 1}

def _postcodes(s):
    return {a + b for a, b in _POSTCODE.findall((s or '').upper())}

def _outwards(s):
    return set(_OUTWARD.findall((s or '').upper()))

# Operator's own name for a building -> our centre name, where neither the
# postcode nor the words line up
ALIASES = {
    'mindspace': {'shoreditch': 'Mindspace - Liverpool Street', 'old street': 'Mindspace - Churchill House'},
    'spacemade': {'hale house 76': 'Spacemade - Hale House 76 Portland Place',
                  'hale house 42': 'Spacemade - Hale House 42 Portland Place'},
    # Our address for Canalot has no street/postcode, so it ties with its W10 neighbours
    'workspace': {'canalot': 'Workspace - Canalot Studios', 'evergreen studios': 'Evergreen Studios'},
}

def match_centre(building, candidates, brand_words=(), aliases=None):
    """Best centre for a unit's building text among one operator's centres:
    alias, then a shared full postcode, then a postcode district only one
    centre has, then most shared name/address words (>=2, brand words
    ignored). Ties between centres with the same name pick the first."""
    low = (building or '').lower()
    for key, name in (aliases or {}).items():
        if key in low:
            hit = next((c for c in candidates if c['name'] == name), None)
            if hit:
                return hit['id']
    pcs = _postcodes(building)
    if pcs:
        hits = [c for c in candidates if pcs & _postcodes(c['address'])]
        if len(hits) > 1:
            # Same building listed twice ("Pill Box" and "Pill Box (9-Seater
            # Office)") -- the units belong on the main listing
            plain = [c for c in hits if '(' not in c['name']]
            if len(plain) == 1:
                return plain[0]['id']
        if len(hits) == 1:
            return hits[0]['id']
        if hits:
            candidates = hits
    bw = _words(building) - set(brand_words)
    def score(c):
        return len(bw & (_words(c['name'] + ' ' + (c['address'] or '')) - set(brand_words)))
    scored = sorted(((score(c), c['id'], c['name'].lower()) for c in candidates), key=lambda t: (-t[0], t[1]))
    # One shared word is enough when no other centre of this operator has
    # any ("Sutton", "Finlaison", "Hammersmith")
    if scored and scored[0][0] == 1 and (len(scored) == 1 or scored[1][0] == 0):
        return scored[0][1]
    if scored and scored[0][0] >= 2:
        top = [t for t in scored if t[0] == scored[0][0]]
        if len(top) == 1 or len({t[2] for t in top}) == 1:
            return top[0][1]
        plain = [t for t in top if '(' not in t[2]]  # main listing over "(7-Seater Office)" duplicates
        if len(plain) == 1:
            return plain[0][1]
        candidates = [c for c in candidates if c['id'] in {t[1] for t in top}]
    outs = _outwards(building)
    if outs:
        hits = [c for c in candidates if outs & _outwards(c['address'])]
        if len(hits) == 1:
            return hits[0]['id']
    return None


# ── Storage & runs ──────────────────────────────────────────────────────────

SCHEMA = """
CREATE TABLE IF NOT EXISTS centre_availability (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    operator TEXT NOT NULL,
    centre_id INTEGER,
    building TEXT,
    unit TEXT,
    desks INTEGER,
    desks_max INTEGER,
    sqft INTEGER,
    price_month INTEGER,
    status TEXT,
    available_from TEXT,
    product TEXT,
    source TEXT,
    fetched_at TEXT
);
CREATE INDEX IF NOT EXISTS idx_avail_centre ON centre_availability(centre_id);
CREATE TABLE IF NOT EXISTS availability_runs (
    operator TEXT PRIMARY KEY,
    last_run TEXT,
    ok INTEGER,
    units INTEGER,
    matched INTEGER,
    error TEXT
);
"""

def init_schema(conn):
    conn.executescript(SCHEMA)

def refresh_operator(get_db, key):
    """Re-fetch one operator; replaces its rows only if the fetch succeeded,
    so a broken source keeps last week's data instead of going blank."""
    now = datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M:%S')
    if key == 'hubble':
        try:
            res = refresh_hubble(get_db)
        except Exception as e:
            with get_db() as conn:
                conn.execute("INSERT OR REPLACE INTO availability_runs (operator, last_run, ok, units, matched, error) "
                             "VALUES ('hubble', ?, 0, COALESCE((SELECT units FROM availability_runs WHERE operator='hubble'), 0), "
                             "COALESCE((SELECT matched FROM availability_runs WHERE operator='hubble'), 0), ?)", (now, str(e)[:500]))
            return {'operator': 'hubble', 'ok': False, 'error': str(e)}
        with get_db() as conn:
            conn.execute("INSERT OR REPLACE INTO availability_runs (operator, last_run, ok, units, matched, error) "
                         "VALUES ('hubble', ?, 1, ?, ?, ?)", (now, res['units'], res['units'],
                         f"info: {res['centres']} centres from {res['listings_checked']} listings checked"))
        return {'operator': 'hubble', 'ok': True, **res}
    fetcher, prefixes = OPERATOR_SOURCES[key]
    try:
        units = fetcher()
    except Exception as e:
        with get_db() as conn:
            conn.execute('INSERT OR REPLACE INTO availability_runs (operator, last_run, ok, units, matched, error) '
                         'VALUES (?,?,0,COALESCE((SELECT units FROM availability_runs WHERE operator=?),0),'
                         'COALESCE((SELECT matched FROM availability_runs WHERE operator=?),0),?)',
                         (key, now, key, key, str(e)[:500]))
        return {'operator': key, 'ok': False, 'error': str(e)}
    with get_db() as conn:
        cands = [dict(r) for r in conn.execute('SELECT id, name, address FROM centres').fetchall()
                 if any((r['name'] or '').lower().startswith(p) for p in prefixes)]
        alias_names = set((ALIASES.get(key) or {}).values())
        cands += [dict(r) for r in conn.execute('SELECT id, name, address FROM centres').fetchall()
                  if r['name'] in alias_names and r['id'] not in {c['id'] for c in cands}]
        brand_words = {w for p in prefixes for w in _words(p)}
        conn.execute('DELETE FROM centre_availability WHERE operator=?', (key,))
        matched = 0
        for u in units:
            cid = match_centre(u['building'], cands, brand_words, ALIASES.get(key))
            matched += cid is not None
            conn.execute('''INSERT INTO centre_availability (operator, centre_id, building, unit, desks, desks_max,
                            sqft, price_month, status, available_from, product, source, fetched_at)
                            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)''',
                         (key, cid, u['building'][:300], u['unit'], u['desks'], u['desks_max'], u['sqft'],
                          u['price_month'], u['status'], u['available_from'], u['product'], 'operator', now))
        conn.execute('INSERT OR REPLACE INTO availability_runs (operator, last_run, ok, units, matched, error) '
                     'VALUES (?,?,1,?,?,NULL)', (key, now, len(units), matched))
    return {'operator': key, 'ok': True, 'units': len(units), 'matched': matched}

def _due_operators(get_db, ok_age_days=7, failed_age_days=1):
    """Operators to refresh now: last success over a week ago, or last
    attempt failed over a day ago (retried daily rather than weekly)."""
    with get_db() as conn:
        rows = {r['operator']: dict(r) for r in conn.execute('SELECT * FROM availability_runs').fetchall()}
    now = datetime.now(timezone.utc).timestamp()
    due = []
    # Platforms run after the operators, since they skip centres an operator covers
    for key in list(OPERATOR_SOURCES) + ['hubble']:
        r = rows.get(key)
        if not r:
            due.append(key)
            continue
        age = now - datetime.strptime(r['last_run'], '%Y-%m-%d %H:%M:%S').replace(tzinfo=timezone.utc).timestamp()
        # Hubble listings change often, so it's checked daily; operators weekly
        ok_days = 1 if key == 'hubble' else ok_age_days
        # a little slack so a run that finished slightly later than yesterday's
        # still counts as due on the next 6-hourly check
        if age > (ok_days if r['ok'] else failed_age_days) * 86400 - 3 * 3600:
            due.append(key)
    return due

def refresh_due(get_db):
    out = []
    for key in _due_operators(get_db):
        out.append(refresh_operator(get_db, key))
        time.sleep(1)
    return out

def refresh_all(get_db):
    out = []
    for key in list(OPERATOR_SOURCES) + ['hubble']:
        out.append(refresh_operator(get_db, key))
        time.sleep(1)
    return out

def store_manual(get_db, operator, prefixes, units, aliases=None):
    """One-off load of an operator's availability from files they sent (PDFs,
    screenshots) rather than a live source. Replaces that operator's previous
    manual rows; not touched by the weekly refresh, so it goes stale until the
    next load -- fetched_at shows how old it is."""
    now = datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M:%S')
    matched = 0
    with get_db() as conn:
        rows = conn.execute('SELECT id, name, address FROM centres').fetchall()
        alias_names = set((aliases or {}).values())
        cands = [dict(r) for r in rows if any((r['name'] or '').lower().startswith(p) for p in prefixes)
                 or r['name'] in alias_names]
        brand_words = {w for p in prefixes for w in _words(p)}
        conn.execute("DELETE FROM centre_availability WHERE operator=? AND source='manual'", (operator,))
        for u in units:
            cid = match_centre(u['building'], cands, brand_words, aliases)
            matched += cid is not None
            conn.execute('''INSERT INTO centre_availability (operator, centre_id, building, unit, desks, desks_max,
                            sqft, price_month, status, available_from, product, source, fetched_at)
                            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)''',
                         (operator, cid, u['building'][:300], u['unit'], u.get('desks'), u.get('desks_max'),
                          u.get('sqft'), int(round(u['price_month'])), u.get('status') or 'available',
                          u.get('available_from'), u.get('product'), 'manual', now))
        conn.execute('INSERT OR REPLACE INTO availability_runs (operator, last_run, ok, units, matched, error) '
                     "VALUES (?,?,1,?,?,'manual load -- not refreshed automatically')",
                     (operator, now, len(units), matched))
    return {'operator': operator, 'units': len(units), 'matched': matched}

# Operators loaded by hand via store_manual (operator key -> centre name prefixes)
MANUAL_OPERATORS = {'ourspace': ['our space'], 'trampery': ['the trampery']}

_SOURCE_LABELS = {'workspace': 'Workspace', 'oneder': 'Oneder', 'oru': 'Oru Space', 'spacemade': 'Spacemade',
                  'vallist': 'Vallist', 'workpad': 'WorkPad', 'mindspace': 'Mindspace', 'rivvia': 'Rivvia',
                  'ourspace': 'Our Space', 'trampery': 'The Trampery', 'hubble': 'Hubble'}

def summaries(conn):
    """Per centre, for the team choosing buildings (never shown to clients):
    state 'available' (with counts/desks/from-price), 'none' (its source was
    checked and lists nothing free) or 'unknown' (no readable source)."""
    runs = {r['operator']: dict(r) for r in conn.execute('SELECT * FROM availability_runs').fetchall()}
    agg = {}
    for r in conn.execute('''SELECT centre_id, operator, desks, desks_max, price_month, status, fetched_at
                             FROM centre_availability WHERE centre_id IS NOT NULL''').fetchall():
        a = agg.setdefault(r['centre_id'], {'now': 0, 'soon': 0, 'desks': [], 'prices': [], 'op': r['operator'],
                                            'checked': r['fetched_at']})
        a['now' if r['status'] == 'available' else 'soon'] += 1
        if r['desks']:
            a['desks'] += [r['desks'], r['desks_max'] or r['desks']]
        if r['price_month']:
            a['prices'].append(r['price_month'])
    connected = {k: p for k, (_, p) in OPERATOR_SOURCES.items()}
    connected.update(MANUAL_OPERATORS)
    out = {}
    for c in conn.execute('SELECT id, name, hubble_id, website FROM centres').fetchall():
        name = (c['name'] or '').lower()
        a = agg.get(c['id'])
        if a:
            out[c['id']] = {'state': 'available', 'now': a['now'], 'soon': a['soon'],
                            'desks_min': min(a['desks']) if a['desks'] else None,
                            'desks_max': max(a['desks']) if a['desks'] else None,
                            'price_from': min(a['prices']) if a['prices'] else None,
                            'source': _SOURCE_LABELS.get(a['op'], a['op']), 'checked': a['checked'][:10]}
            continue
        op = next((k for k, prefs in connected.items() if any(name.startswith(p) for p in prefs)), None)
        if op and runs.get(op, {}).get('ok'):
            out[c['id']] = {'state': 'none', 'source': _SOURCE_LABELS.get(op, op), 'checked': runs[op]['last_run'][:10]}
        elif op:
            out[c['id']] = {'state': 'unknown', 'note': "operator's availability source failed to refresh"}
        elif any(name.startswith(p) for p in SHEET_OPERATOR_PREFIXES):
            out[c['id']] = {'state': 'unknown', 'note': "operator's availability sheet isn't connected yet"}
        elif (c['hubble_id'] or 'hubblehq.com/office-space/' in (c['website'] or '')) and runs.get('hubble', {}).get('ok'):
            out[c['id']] = {'state': 'none', 'source': 'Hubble', 'checked': runs['hubble']['last_run'][:10]}
        else:
            out[c['id']] = {'state': 'unknown', 'note': 'no availability source for this centre'}
    return out

def map_units(conn):
    """Per centre, the offices free now or soon as [desks_min, desks_max,
    price_month, now(1/0)] -- what the map's desk-size filter and office
    prices use (team view only)."""
    out = {}
    for r in conn.execute('''SELECT centre_id, desks, desks_max, price_month, status FROM centre_availability
                             WHERE centre_id IS NOT NULL AND desks IS NOT NULL AND price_month IS NOT NULL''').fetchall():
        out.setdefault(r['centre_id'], []).append(
            [r['desks'], r['desks_max'] or r['desks'], r['price_month'], 1 if r['status'] == 'available' else 0])
    return out
