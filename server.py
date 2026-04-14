#!/usr/bin/env python3
"""
Liidikoneisto CRM
==================
Paikallinen käyttö:  python server.py
Selaimessa:          http://localhost:8765
Pysäytys:            Ctrl+C

Railway / tuotanto:  PORT-ympäristömuuttuja asettaa portin automaattisesti.
"""

import http.server
import urllib.parse
import json
import sqlite3
import os
import io
import base64
import threading
import webbrowser
from datetime import datetime

# Railway asettaa PORT-ympäristömuuttujan automaattisesti
PORT     = int(os.environ.get('PORT', 8765))
# Paikallisesti DB on samassa kansiossa; Railwaylla /data-hakemistossa (volume)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
_db_dir  = os.environ.get('DB_DIR', BASE_DIR)
DB_PATH  = os.path.join(_db_dir, 'crm.db')


# ──────────────────────────────────────────────────────────────
# TIETOKANTA
# ──────────────────────────────────────────────────────────────

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute('PRAGMA foreign_keys = ON')
    return conn


def init_db():
    conn = get_db()
    conn.executescript('''
        CREATE TABLE IF NOT EXISTS liidit (
            id            INTEGER PRIMARY KEY AUTOINCREMENT,
            datakori      TEXT DEFAULT '',
            mika_case     TEXT DEFAULT '',
            aikataulu     TEXT DEFAULT '',
            koko_m2       REAL DEFAULT 0,
            arvo_eur      REAL DEFAULT 0,
            yritys        TEXT DEFAULT '',
            y_tunnus      TEXT DEFAULT '',
            katuosoite    TEXT DEFAULT '',
            postinumero   TEXT DEFAULT '',
            kaupunki      TEXT DEFAULT '',
            yhteyshenkilo TEXT DEFAULT '',
            sahkoposti    TEXT DEFAULT '',
            puhelinnumero TEXT DEFAULT '',
            aktiivinen    TEXT DEFAULT 'Kyllä',
            paivitetty    TEXT DEFAULT ''
        );

        CREATE TABLE IF NOT EXISTS kanavat (
            id            INTEGER PRIMARY KEY AUTOINCREMENT,
            toimija       TEXT DEFAULT '',
            yritys        TEXT DEFAULT '',
            y_tunnus      TEXT DEFAULT '',
            katuosoite    TEXT DEFAULT '',
            postinumero   TEXT DEFAULT '',
            kaupunki      TEXT DEFAULT '',
            yhteyshenkilo TEXT DEFAULT '',
            sahkoposti    TEXT DEFAULT '',
            puhelinnumero TEXT DEFAULT ''
        );

        CREATE TABLE IF NOT EXISTS allokoinnit (
            id         INTEGER PRIMARY KEY AUTOINCREMENT,
            liidi_id   INTEGER NOT NULL,
            kanava_id  INTEGER NOT NULL,
            created_at TEXT    DEFAULT (strftime('%d.%m.%Y', 'now')),
            UNIQUE(liidi_id, kanava_id),
            FOREIGN KEY (liidi_id)  REFERENCES liidit(id)  ON DELETE CASCADE,
            FOREIGN KEY (kanava_id) REFERENCES kanavat(id) ON DELETE CASCADE
        );
    ''')
    conn.commit()
    conn.close()


def seed_from_excel():
    """Tuo Excel-tiedostot tietokantaan jos tietokanta on tyhjä."""
    conn = get_db()
    liidi_count = conn.execute('SELECT COUNT(*) FROM liidit').fetchone()[0]
    conn.close()
    if liidi_count > 0:
        return  # Jo alustettu

    try:
        import openpyxl
    except ImportError:
        print('⚠️  openpyxl ei asennettu – Excel-import ohitettu')
        return

    def _import_sheet(path, sheet_name, field_map, insert_sql):
        if not os.path.exists(path):
            return 0
        wb  = openpyxl.load_workbook(path)
        ws  = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return 0
        header = [str(c).strip() if c else '' for c in rows[0]]
        conn   = get_db()
        count  = 0
        for row in rows[1:]:
            if not any(v for v in row):
                continue
            item = {}
            for i, col in enumerate(header):
                db_field = field_map.get(col)
                if db_field and i < len(row):
                    item[db_field] = str(row[i]) if row[i] is not None else ''
            conn.execute(insert_sql, item)
            count += 1
        conn.commit()
        conn.close()
        return count

    liidit_map = {
        'Datakori': 'datakori', 'Mikä case': 'mika_case', 'Aikataulu': 'aikataulu',
        'Koko (m2)': 'koko_m2', 'Arvo (€)': 'arvo_eur', 'Yritys': 'yritys',
        'Y-tunnus': 'y_tunnus', 'Katuosoite': 'katuosoite', 'Postinumero': 'postinumero',
        'Kaupunki': 'kaupunki', 'Yhteyshenkilö': 'yhteyshenkilo', 'Sähköposti': 'sahkoposti',
        'Puhelinnumero': 'puhelinnumero', 'Aktiivinen': 'aktiivinen', 'Päivitetty': 'paivitetty',
    }
    liidit_sql = '''INSERT OR IGNORE INTO liidit
        (datakori,mika_case,aikataulu,koko_m2,arvo_eur,yritys,y_tunnus,katuosoite,
         postinumero,kaupunki,yhteyshenkilo,sahkoposti,puhelinnumero,aktiivinen,paivitetty)
        VALUES
        (:datakori,:mika_case,:aikataulu,:koko_m2,:arvo_eur,:yritys,:y_tunnus,:katuosoite,
         :postinumero,:kaupunki,:yhteyshenkilo,:sahkoposti,:puhelinnumero,:aktiivinen,:paivitetty)'''

    kanavat_map = {
        'Toimija': 'toimija', 'Yritys': 'yritys', 'Y-tunnus': 'y_tunnus',
        'Katuosoite': 'katuosoite', 'Postinumero': 'postinumero', 'Kaupunki': 'kaupunki',
        'Yhteyshenkilö': 'yhteyshenkilo', 'Sähköposti': 'sahkoposti', 'Puhelinnumero': 'puhelinnumero',
    }
    kanavat_sql = '''INSERT OR IGNORE INTO kanavat
        (toimija,yritys,y_tunnus,katuosoite,postinumero,kaupunki,yhteyshenkilo,sahkoposti,puhelinnumero)
        VALUES
        (:toimija,:yritys,:y_tunnus,:katuosoite,:postinumero,:kaupunki,:yhteyshenkilo,:sahkoposti,:puhelinnumero)'''

    n_l = _import_sheet(
        os.path.join(BASE_DIR, 'Tietomalli_Liidit.xlsx'),
        'Liidit', liidit_map, liidit_sql)
    n_k = _import_sheet(
        os.path.join(BASE_DIR, 'Tietomalli_Kanavat.xlsx'),
        'Kanava', kanavat_map, kanavat_sql)

    print(f'✅ Excel-tuonti: {n_l} liidiä, {n_k} kanavaa')


# ──────────────────────────────────────────────────────────────
# HTTP-KÄSITTELIJÄ
# ──────────────────────────────────────────────────────────────

class CRMHandler(http.server.BaseHTTPRequestHandler):

    def log_message(self, fmt, *args):
        pass  # hiljainen loki

    # ── apufunktiot ────────────────────────────────────────────

    def _cors(self):
        self.send_header('Access-Control-Allow-Origin',  '*')
        self.send_header('Access-Control-Allow-Methods', 'GET,POST,PUT,DELETE,OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type')

    def send_json(self, data, status=200):
        body = json.dumps(data, ensure_ascii=False, default=str).encode('utf-8')
        self.send_response(status)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Content-Length', len(body))
        self._cors()
        self.end_headers()
        self.wfile.write(body)

    def send_file_bytes(self, data: bytes, filename: str, ct: str):
        self.send_response(200)
        self.send_header('Content-Type', ct)
        self.send_header('Content-Disposition', f'attachment; filename="{filename}"')
        self.send_header('Content-Length', len(data))
        self._cors()
        self.end_headers()
        self.wfile.write(data)

    def err(self, msg, status=400):
        self.send_json({'error': msg}, status)

    def body_json(self):
        length = int(self.headers.get('Content-Length', 0))
        return json.loads(self.rfile.read(length))

    def path_id(self, prefix):
        try:
            return int(self.parsed_path.lstrip(prefix).strip('/').split('/')[0])
        except Exception:
            return None

    # ── reititys ───────────────────────────────────────────────

    def do_OPTIONS(self):
        self.send_response(204)
        self._cors()
        self.end_headers()

    def _dispatch(self, method):
        parsed = urllib.parse.urlparse(self.path)
        self.parsed_path = parsed.path
        p = parsed.path

        routes = {
            'GET': {
                '/':                   self.serve_index,
                '/index.html':         self.serve_index,
                '/api/liidit':         self.api_liidit_list,
                '/api/kanavat':        self.api_kanavat_list,
                '/api/allokoinnit':    self.api_allokoinnit_list,
                '/api/export/liidit':  self.api_export_liidit,
                '/api/export/kanavat': self.api_export_kanavat,
                '/api/export/kaikki':  self.api_export_kaikki,
            },
            'POST': {
                '/api/liidit':          self.api_liidit_create,
                '/api/kanavat':         self.api_kanavat_create,
                '/api/allokoinnit':     self.api_allokoinnit_create,
                '/api/import/liidit':  self.api_import_liidit,
                '/api/import/kanavat': self.api_import_kanavat,
            },
        }

        if method in routes and p in routes[method]:
            routes[method][p]()
            return

        if method == 'PUT':
            if p.startswith('/api/liidit/'):
                self.api_liidit_update(self.path_id('/api/liidit/'))
            elif p.startswith('/api/kanavat/'):
                self.api_kanavat_update(self.path_id('/api/kanavat/'))
            else:
                self.err('Not found', 404)
            return

        if method == 'DELETE':
            if p.startswith('/api/allokoinnit/'):
                parts = p[len('/api/allokoinnit/'):].strip('/').split('/')
                if len(parts) == 2:
                    self.api_allokoinnit_delete(int(parts[0]), int(parts[1]))
                else:
                    self.err('Virheellinen polku')
            elif p.startswith('/api/liidit/'):
                self.api_liidit_delete(self.path_id('/api/liidit/'))
            elif p.startswith('/api/kanavat/'):
                self.api_kanavat_delete(self.path_id('/api/kanavat/'))
            else:
                self.err('Not found', 404)
            return

        self.err('Not found', 404)

    def do_GET(self):    self._dispatch('GET')
    def do_POST(self):   self._dispatch('POST')
    def do_PUT(self):    self._dispatch('PUT')
    def do_DELETE(self): self._dispatch('DELETE')

    # ── staattiset tiedostot ───────────────────────────────────

    def serve_index(self):
        path = os.path.join(BASE_DIR, 'index.html')
        if not os.path.exists(path):
            self.err('index.html ei löydy', 404); return
        with open(path, 'rb') as f:
            data = f.read()
        self.send_response(200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Content-Length', len(data))
        self.end_headers()
        self.wfile.write(data)

    # ── LIIDIT ────────────────────────────────────────────────

    def api_liidit_list(self):
        conn = get_db()
        rows = conn.execute('SELECT * FROM liidit ORDER BY id').fetchall()
        conn.close()
        self.send_json([dict(r) for r in rows])

    def api_liidit_create(self):
        d = self.body_json()
        d['paivitetty'] = datetime.now().strftime('%d.%m.%Y')
        d.setdefault('aktiivinen', 'Kyllä')
        for k in ('datakori','mika_case','aikataulu','yritys','y_tunnus','katuosoite',
                  'postinumero','kaupunki','yhteyshenkilo','sahkoposti','puhelinnumero'):
            d.setdefault(k, '')
        d['koko_m2']  = float(d.get('koko_m2') or 0)
        d['arvo_eur'] = float(d.get('arvo_eur') or 0)
        conn = get_db()
        cur = conn.execute(
            '''INSERT INTO liidit (datakori,mika_case,aikataulu,koko_m2,arvo_eur,yritys,y_tunnus,
               katuosoite,postinumero,kaupunki,yhteyshenkilo,sahkoposti,puhelinnumero,aktiivinen,paivitetty)
               VALUES (:datakori,:mika_case,:aikataulu,:koko_m2,:arvo_eur,:yritys,:y_tunnus,
               :katuosoite,:postinumero,:kaupunki,:yhteyshenkilo,:sahkoposti,:puhelinnumero,:aktiivinen,:paivitetty)''', d)
        conn.commit()
        row = conn.execute('SELECT * FROM liidit WHERE id=?', (cur.lastrowid,)).fetchone()
        conn.close()
        self.send_json(dict(row), 201)

    def api_liidit_update(self, id):
        d = self.body_json()
        d['id']         = id
        d['paivitetty'] = datetime.now().strftime('%d.%m.%Y')
        d['koko_m2']    = float(d.get('koko_m2') or 0)
        d['arvo_eur']   = float(d.get('arvo_eur') or 0)
        for k in ('datakori','mika_case','aikataulu','yritys','y_tunnus','katuosoite',
                  'postinumero','kaupunki','yhteyshenkilo','sahkoposti','puhelinnumero','aktiivinen'):
            d.setdefault(k, '')
        conn = get_db()
        conn.execute(
            '''UPDATE liidit SET datakori=:datakori,mika_case=:mika_case,aikataulu=:aikataulu,
               koko_m2=:koko_m2,arvo_eur=:arvo_eur,yritys=:yritys,y_tunnus=:y_tunnus,
               katuosoite=:katuosoite,postinumero=:postinumero,kaupunki=:kaupunki,
               yhteyshenkilo=:yhteyshenkilo,sahkoposti=:sahkoposti,puhelinnumero=:puhelinnumero,
               aktiivinen=:aktiivinen,paivitetty=:paivitetty WHERE id=:id''', d)
        conn.commit()
        row = conn.execute('SELECT * FROM liidit WHERE id=?', (id,)).fetchone()
        conn.close()
        self.send_json(dict(row) if row else {})

    def api_liidit_delete(self, id):
        conn = get_db()
        conn.execute('DELETE FROM liidit WHERE id=?', (id,))
        conn.commit()
        conn.close()
        self.send_json({'ok': True})

    # ── KANAVAT ───────────────────────────────────────────────

    def api_kanavat_list(self):
        conn = get_db()
        rows = conn.execute('SELECT * FROM kanavat ORDER BY id').fetchall()
        conn.close()
        self.send_json([dict(r) for r in rows])

    def api_kanavat_create(self):
        d = self.body_json()
        for k in ('toimija','yritys','y_tunnus','katuosoite','postinumero',
                  'kaupunki','yhteyshenkilo','sahkoposti','puhelinnumero'):
            d.setdefault(k, '')
        conn = get_db()
        cur = conn.execute(
            '''INSERT INTO kanavat (toimija,yritys,y_tunnus,katuosoite,postinumero,
               kaupunki,yhteyshenkilo,sahkoposti,puhelinnumero)
               VALUES (:toimija,:yritys,:y_tunnus,:katuosoite,:postinumero,
               :kaupunki,:yhteyshenkilo,:sahkoposti,:puhelinnumero)''', d)
        conn.commit()
        row = conn.execute('SELECT * FROM kanavat WHERE id=?', (cur.lastrowid,)).fetchone()
        conn.close()
        self.send_json(dict(row), 201)

    def api_kanavat_update(self, id):
        d = self.body_json()
        d['id'] = id
        for k in ('toimija','yritys','y_tunnus','katuosoite','postinumero',
                  'kaupunki','yhteyshenkilo','sahkoposti','puhelinnumero'):
            d.setdefault(k, '')
        conn = get_db()
        conn.execute(
            '''UPDATE kanavat SET toimija=:toimija,yritys=:yritys,y_tunnus=:y_tunnus,
               katuosoite=:katuosoite,postinumero=:postinumero,kaupunki=:kaupunki,
               yhteyshenkilo=:yhteyshenkilo,sahkoposti=:sahkoposti,puhelinnumero=:puhelinnumero
               WHERE id=:id''', d)
        conn.commit()
        row = conn.execute('SELECT * FROM kanavat WHERE id=?', (id,)).fetchone()
        conn.close()
        self.send_json(dict(row) if row else {})

    def api_kanavat_delete(self, id):
        conn = get_db()
        conn.execute('DELETE FROM kanavat WHERE id=?', (id,))
        conn.commit()
        conn.close()
        self.send_json({'ok': True})

    # ── ALLOKOINNIT ───────────────────────────────────────────

    def api_allokoinnit_list(self):
        conn = get_db()
        rows = conn.execute('SELECT * FROM allokoinnit ORDER BY id').fetchall()
        conn.close()
        self.send_json([dict(r) for r in rows])

    def api_allokoinnit_create(self):
        d = self.body_json()
        conn = get_db()
        try:
            cur = conn.execute(
                'INSERT OR IGNORE INTO allokoinnit (liidi_id,kanava_id) VALUES (?,?)',
                (d['liidi_id'], d['kanava_id']))
            conn.commit()
            self.send_json({'ok': True, 'id': cur.lastrowid}, 201)
        except Exception as e:
            self.err(str(e))
        finally:
            conn.close()

    def api_allokoinnit_delete(self, liidi_id, kanava_id):
        conn = get_db()
        conn.execute('DELETE FROM allokoinnit WHERE liidi_id=? AND kanava_id=?',
                     (liidi_id, kanava_id))
        conn.commit()
        conn.close()
        self.send_json({'ok': True})

    # ── IMPORT ────────────────────────────────────────────────

    def _parse_excel_import(self, field_map, insert_sql, table):
        try:
            import openpyxl
        except ImportError:
            self.err('openpyxl ei asennettu'); return

        d         = self.body_json()
        file_b64  = d.get('file', '')
        mode      = d.get('mode', 'append')   # 'append' | 'replace'
        raw       = base64.b64decode(file_b64)

        wb   = openpyxl.load_workbook(io.BytesIO(raw))
        ws   = wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            self.send_json({'ok': True, 'imported': 0}); return

        header = [str(c).strip() if c else '' for c in rows[0]]
        conn   = get_db()
        if mode == 'replace':
            conn.execute(f'DELETE FROM {table}')
        count = 0
        for row in rows[1:]:
            if not any(v for v in row):
                continue
            item = {}
            for i, col in enumerate(header):
                db_field = field_map.get(col)
                if db_field and i < len(row):
                    item[db_field] = str(row[i]) if row[i] is not None else ''
            conn.execute(insert_sql, item)
            count += 1
        conn.commit()
        conn.close()
        self.send_json({'ok': True, 'imported': count})

    def api_import_liidit(self):
        self._parse_excel_import(
            field_map={
                'Datakori':'datakori','Mikä case':'mika_case','Aikataulu':'aikataulu',
                'Koko (m2)':'koko_m2','Arvo (€)':'arvo_eur','Yritys':'yritys',
                'Y-tunnus':'y_tunnus','Katuosoite':'katuosoite','Postinumero':'postinumero',
                'Kaupunki':'kaupunki','Yhteyshenkilö':'yhteyshenkilo','Sähköposti':'sahkoposti',
                'Puhelinnumero':'puhelinnumero','Aktiivinen':'aktiivinen','Päivitetty':'paivitetty',
            },
            insert_sql='''INSERT OR IGNORE INTO liidit
                (datakori,mika_case,aikataulu,koko_m2,arvo_eur,yritys,y_tunnus,katuosoite,
                 postinumero,kaupunki,yhteyshenkilo,sahkoposti,puhelinnumero,aktiivinen,paivitetty)
                VALUES
                (:datakori,:mika_case,:aikataulu,:koko_m2,:arvo_eur,:yritys,:y_tunnus,:katuosoite,
                 :postinumero,:kaupunki,:yhteyshenkilo,:sahkoposti,:puhelinnumero,:aktiivinen,:paivitetty)''',
            table='liidit')

    def api_import_kanavat(self):
        self._parse_excel_import(
            field_map={
                'Toimija':'toimija','Yritys':'yritys','Y-tunnus':'y_tunnus',
                'Katuosoite':'katuosoite','Postinumero':'postinumero','Kaupunki':'kaupunki',
                'Yhteyshenkilö':'yhteyshenkilo','Sähköposti':'sahkoposti','Puhelinnumero':'puhelinnumero',
            },
            insert_sql='''INSERT OR IGNORE INTO kanavat
                (toimija,yritys,y_tunnus,katuosoite,postinumero,kaupunki,yhteyshenkilo,sahkoposti,puhelinnumero)
                VALUES
                (:toimija,:yritys,:y_tunnus,:katuosoite,:postinumero,:kaupunki,
                 :yhteyshenkilo,:sahkoposti,:puhelinnumero)''',
            table='kanavat')

    # ── EXPORT ────────────────────────────────────────────────

    def _make_workbook_liidit(self, wb, rows):
        try:
            from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        except ImportError:
            pass

        ws = wb.active
        ws.title = 'Liidit'
        headers = ['ID','Datakori','Mikä case','Aikataulu','Koko (m2)','Arvo (€)',
                   'Yritys','Y-tunnus','Katuosoite','Postinumero','Kaupunki',
                   'Yhteyshenkilö','Sähköposti','Puhelinnumero','Aktiivinen','Päivitetty']
        ws.append(headers)
        try:
            for cell in ws[1]:
                cell.font = Font(bold=True, color='FFFFFF')
                cell.fill = PatternFill('solid', fgColor='1E40AF')
        except Exception:
            pass
        for r in rows:
            ws.append([r['id'],r['datakori'],r['mika_case'],r['aikataulu'],
                        r['koko_m2'],r['arvo_eur'],r['yritys'],r['y_tunnus'],
                        r['katuosoite'],r['postinumero'],r['kaupunki'],r['yhteyshenkilo'],
                        r['sahkoposti'],r['puhelinnumero'],r['aktiivinen'],r['paivitetty']])
        # Sarakkeiden leveys
        widths = [6,18,22,18,10,14,32,14,24,12,14,20,34,16,10,12]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[ws.cell(1,i).column_letter].width = w

    def api_export_liidit(self):
        try:
            import openpyxl
        except ImportError:
            self.err('openpyxl ei asennettu'); return
        conn = get_db()
        rows = conn.execute('SELECT * FROM liidit ORDER BY id').fetchall()
        conn.close()
        wb = openpyxl.Workbook()
        self._make_workbook_liidit(wb, rows)
        buf = io.BytesIO(); wb.save(buf)
        self.send_file_bytes(buf.getvalue(), 'liidit_export.xlsx',
                             'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

    def api_export_kanavat(self):
        try:
            import openpyxl
            from openpyxl.styles import Font, PatternFill
        except ImportError:
            self.err('openpyxl ei asennettu'); return
        conn = get_db()
        rows = conn.execute('SELECT * FROM kanavat ORDER BY id').fetchall()
        conn.close()
        wb = openpyxl.Workbook()
        ws = wb.active; ws.title = 'Kanavat'
        headers = ['ID','Toimija','Yritys','Y-tunnus','Katuosoite','Postinumero',
                   'Kaupunki','Yhteyshenkilö','Sähköposti','Puhelinnumero']
        ws.append(headers)
        try:
            for cell in ws[1]:
                cell.font = Font(bold=True, color='FFFFFF')
                cell.fill = PatternFill('solid', fgColor='065F46')
        except Exception:
            pass
        for r in rows:
            ws.append([r['id'],r['toimija'],r['yritys'],r['y_tunnus'],r['katuosoite'],
                        r['postinumero'],r['kaupunki'],r['yhteyshenkilo'],r['sahkoposti'],r['puhelinnumero']])
        widths = [6,20,28,14,24,12,14,22,34,16]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[ws.cell(1,i).column_letter].width = w
        buf = io.BytesIO(); wb.save(buf)
        self.send_file_bytes(buf.getvalue(), 'kanavat_export.xlsx',
                             'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

    def api_export_kaikki(self):
        try:
            import openpyxl
            from openpyxl.styles import Font, PatternFill
        except ImportError:
            self.err('openpyxl ei asennettu'); return
        conn  = get_db()
        liidit   = conn.execute('SELECT * FROM liidit ORDER BY id').fetchall()
        kanavat  = conn.execute('SELECT * FROM kanavat ORDER BY id').fetchall()
        alloc    = conn.execute('''
            SELECT l.yritys   AS liidi_yritys,
                   l.datakori AS datakori,
                   l.kaupunki AS liidi_kaupunki,
                   l.koko_m2  AS koko_m2,
                   l.arvo_eur AS arvo_eur,
                   k.yritys   AS kanava_yritys,
                   k.toimija  AS toimija,
                   k.yhteyshenkilo AS yhteyshenkilo,
                   k.kaupunki AS kanava_kaupunki,
                   a.created_at
            FROM allokoinnit a
            JOIN liidit  l ON l.id = a.liidi_id
            JOIN kanavat k ON k.id = a.kanava_id
            ORDER BY l.yritys, k.yritys
        ''').fetchall()
        conn.close()

        wb = openpyxl.Workbook()
        self._make_workbook_liidit(wb, liidit)

        ws2 = wb.create_sheet('Kanavat')
        h2  = ['ID','Toimija','Yritys','Y-tunnus','Katuosoite','Postinumero',
               'Kaupunki','Yhteyshenkilö','Sähköposti','Puhelinnumero']
        ws2.append(h2)
        try:
            for cell in ws2[1]:
                cell.font = Font(bold=True, color='FFFFFF')
                cell.fill = PatternFill('solid', fgColor='065F46')
        except Exception:
            pass
        for r in kanavat:
            ws2.append([r['id'],r['toimija'],r['yritys'],r['y_tunnus'],r['katuosoite'],
                         r['postinumero'],r['kaupunki'],r['yhteyshenkilo'],r['sahkoposti'],r['puhelinnumero']])

        ws3 = wb.create_sheet('Allokoinnit')
        h3  = ['Liidi (Yritys)','Datakori','Liidin kaupunki','Koko m²','Arvo €',
               'Kanava (Yritys)','Toimija','Yhteyshenkilö (kanava)','Kanavan kaupunki','Allokoitu pvm']
        ws3.append(h3)
        try:
            for cell in ws3[1]:
                cell.font = Font(bold=True, color='FFFFFF')
                cell.fill = PatternFill('solid', fgColor='92400E')
        except Exception:
            pass
        for r in alloc:
            ws3.append([r['liidi_yritys'],r['datakori'],r['liidi_kaupunki'],
                         r['koko_m2'],r['arvo_eur'],r['kanava_yritys'],
                         r['toimija'],r['yhteyshenkilo'],r['kanava_kaupunki'],r['created_at']])
        widths3 = [32,18,16,10,14,28,20,24,16,14]
        for i, w in enumerate(widths3, 1):
            ws3.column_dimensions[ws3.cell(1,i).column_letter].width = w

        buf = io.BytesIO(); wb.save(buf)
        ts  = datetime.now().strftime('%Y%m%d_%H%M')
        self.send_file_bytes(buf.getvalue(), f'crm_export_{ts}.xlsx',
                             'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


# ──────────────────────────────────────────────────────────────
# KÄYNNISTYS
# ──────────────────────────────────────────────────────────────

if __name__ == '__main__':
    print()
    print('  ┌─────────────────────────────────────┐')
    print('  │   🏢  Liidikoneisto CRM  v2.0        │')
    print('  └─────────────────────────────────────┘')
    print()

    init_db()
    seed_from_excel()

    url = f'http://localhost:{PORT}'
    print(f'  🚀  Palvelin käynnissä: {url}')
    print(f'  🛑  Pysäytys: Ctrl+C')
    print()

    # Avaa selain vain paikallisesti (ei Railwaylla)
    if not os.environ.get('RAILWAY_ENVIRONMENT'):
        threading.Timer(1.2, lambda: webbrowser.open(url)).start()

    server = http.server.ThreadingHTTPServer(('0.0.0.0', PORT), CRMHandler)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print('\n  👋  Palvelin sammutettu. Näkemiin!')
