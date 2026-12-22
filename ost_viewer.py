#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
OST Mail Viewer – Read and browse OST/PST mailboxes
Copyright (c) 2025

Requires Python 3.11 with:
    pip install PyQt5 PyQtWebEngine
    pip install https://github.com/Sygmei/wheels/raw/main/libpff_python-20211114-cp311-cp311-win_amd64.whl

Three modes:
  * Extract   – run pffexport CLI or pypff, then scan the resulting folder
  * Browse    – open an already-extracted folder
  * Direct    – read an OST/PST in-place via pypff (metadata-only index,
                bodies and attachments read on demand)

v7.4.2 changes (compact header, no more oversized window)
---------------------------------------------------------
* Message header is now two lines (subject + one summary line); the full
  From/To/Cc/Date list opens with the Details button (remembered)
* Slimmer toolbar and buttons, thinner gaps between panels
* The window can no longer grow wider than the screen: long attachment names
  no longer force a huge minimum width, and the list/preview/sidebar can shrink
* Search row adapts to a narrow list (hides the count / sort box when needed)

v7.4.1 changes (tighter spacing)
--------------------------------
* Slimmer toolbar and buttons, less padding in headers, search row, tab bar
  and list rows, and narrower gaps between the panels

v7.4 changes (collapsible sidebar)
----------------------------------
* The whole left column (folders + message files) hides like a sidebar:
  toolbar button, View menu or Ctrl+B. A thin icon rail stays; click an icon
  to peek at that section, it closes again after you pick something.
* Folders and Message files can also be folded away one by one.
* Sidebar state is remembered.

v7.3 changes (phase 3: export, message files panel, usability)
-------------------------------------------------------------
* Save as .eml / PDF, save all attachments (one message or many selected)
* Message files panel lists every file of the message (body, headers,
  recipients, attachments); click to read it in the preview pane
* Preview switch: Message / Plain text / Headers; find in message (F3)
* Two-line message rows with friendly dates, search highlight and counts
* Right-click menu, open in own window, column chooser, folder breadcrumb
* Reading pane below or beside the list, A-/A+ buttons, Open recent
* Window size, panels, columns and last folder are remembered
* The welcome screen is gone; the app opens straight to the main view

v7.2 changes (phase 2: new look)
--------------------------------
* Light and dark themes (View > Switch theme, Ctrl+T; choice is remembered)
* Modern flat style, rounded panels, icon toolbar, icons drawn in code
* Message header card above the preview (subject, From, To, Cc, Date,
  clickable attachment chips)
* Search box above the message list; paperclip icon column
* Welcome screen when nothing is open; progress bar in the status bar

v7.1 changes (phase 1: performance and fixes)
---------------------------------------------
* Message list uses a real table model (fast with 100k+ messages, correct
  sorting of size and date, no per-cell widgets)
* Message bodies and attachments load on a background thread (no freezing)
* Arrow keys now move between messages
* Search waits 250 ms after typing instead of querying on every key
* Direct indexing writes each message in one statement, in batches
* Folder tree built from one query and shows message counts
* Big HTML bodies (over 2 MB) no longer fail to show
* Safer preview: scripts off, remote content blocked by default
  (View > Load remote images), links open in the system browser
"""

import sys
import os
import re
import shutil
import hashlib
import sqlite3
import datetime
import subprocess

from PyQt5.QtCore import *
from PyQt5.QtGui import *
from PyQt5.QtWidgets import *
from PyQt5.QtWebEngineWidgets import (
    QWebEngineView, QWebEnginePage, QWebEngineSettings)
from PyQt5.QtWebEngineCore import QWebEngineUrlRequestInterceptor
import queue
import tempfile
import json
import itertools
import mimetypes
from html import escape as html_escape
from email import message_from_string
from email.message import EmailMessage
from email.utils import format_datetime, formataddr
from collections import OrderedDict

# ----------------------------------------------------------------------
# pypff (libpff-python) – only available on Python 3.11 with the wheel
try:
    import pypff
    HAS_PYPFF = True
except ImportError:
    pypff = None
    HAS_PYPFF = False

# ----------------------------------------------------------------------
# Global font scaling factor (1.0 = normal)
SCALE_FACTOR = 1.0
APP_VERSION = '7.4.2'

# ----------------------------------------------------------------------

def resource_path(rel_path):
    """Resolve a bundled resource in both source-run and PyInstaller builds."""
    base = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, rel_path)


# Direct-mode cache root.
#
# Preferred location: next to the OST/PST file, in <stem>.viewer/
# Fallback: %LOCALAPPDATA%\OSTMailViewer\direct\ (used only if the source
# folder is not writable, e.g. read-only network share).
APP_CACHE_ROOT = os.path.join(
    os.environ.get('LOCALAPPDATA') or os.path.expanduser('~/.cache'),
    'OSTMailViewer', 'direct')


class OstLockedError(Exception):
    """Raised when the OST/PST cannot be opened because another process
    (typically Outlook) holds a byte-range lock on it."""


# ----------------------------------------------------------------------
# Utility: find pffexport / pffinfo executables
def find_pff_tool(tool_name):
    exe_name = tool_name + '.exe' if sys.platform == 'win32' else tool_name
    app_dir = os.path.dirname(os.path.abspath(__file__))
    candidate = os.path.join(app_dir, exe_name)
    if os.path.isfile(candidate):
        return candidate
    candidate = os.path.join(app_dir, 'tools', exe_name)
    if os.path.isfile(candidate):
        return candidate
    from shutil import which
    found = which(exe_name)
    if found:
        return found
    return None


def direct_cache_dir(ost_path):
    """
    Return the cache directory for an OST/PST.

    Tries <ost_dir>/<stem>.viewer/ first (portable, same drive as source).
    Falls back to %LOCALAPPDATA%\\OSTMailViewer\\direct\\<stem>_<hash>\\ if
    the source folder isn't writable.
    """
    ost_path = os.path.abspath(ost_path)
    stem = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_',
                  os.path.splitext(os.path.basename(ost_path))[0]) or 'mailbox'

    candidate = os.path.join(os.path.dirname(ost_path), f'{stem}.viewer')
    try:
        os.makedirs(candidate, exist_ok=True)
        probe = os.path.join(candidate, '.writable')
        with open(probe, 'w') as fh:
            fh.write('1')
        os.remove(probe)
        return candidate
    except OSError:
        pass

    os.makedirs(APP_CACHE_ROOT, exist_ok=True)
    h = hashlib.md5(ost_path.encode('utf-8')).hexdigest()[:12]
    return os.path.join(APP_CACHE_ROOT, f'{stem}_{h}')


def open_ost_locked_safe(ost_path, log=print):
    """
    Open an OST/PST with pypff.

    If another process (typically Outlook) holds a byte-range lock, copy
    the file once to %TEMP%\\OSTMailViewer\\locked\\<hash>.ost and open the
    copy. The copy is reused while the source mtime hasn't advanced.

    Returns (pypff_file, effective_path).
    Raises OstLockedError if even the copy fails.
    """
    ost_path = os.path.normpath(os.path.abspath(ost_path))

    # Attempt 1 – direct open
    try:
        f = pypff.file()
        f.open(ost_path)
        return f, ost_path
    except OSError as e:
        msg = str(e).lower()
        if 'locked' not in msg and 'cannot access' not in msg:
            raise   # some other error – surface it as-is
        log('  ! OST/PST is locked by another process; copying to TEMP.')

    # Attempt 2 – copy to TEMP and open the copy
    temp_root = os.path.join(
        os.environ.get('TEMP') or os.path.expanduser('~/.cache'),
        'OSTMailViewer', 'locked')
    os.makedirs(temp_root, exist_ok=True)
    h = hashlib.md5(ost_path.encode('utf-8')).hexdigest()[:12]
    ext = os.path.splitext(ost_path)[1].lower() or '.ost'
    temp_copy = os.path.join(temp_root, f'{h}{ext}')

    need_copy = True
    if os.path.exists(temp_copy):
        try:
            if os.path.getmtime(temp_copy) >= os.path.getmtime(ost_path):
                need_copy = False
        except OSError:
            pass

    if need_copy:
        log(f'  Copying {ost_path}')
        log(f'      -> {temp_copy}')
        try:
            shutil.copy2(ost_path, temp_copy)
        except OSError as e:
            raise OstLockedError(
                "The file is currently in use by another process "
                "(most likely Microsoft Outlook).\n\n"
                "Please close Outlook (or any other application that has "
                "this OST/PST open) and try again.\n\n"
                f"File: {ost_path}\n\nDetails: {e}")

    try:
        f = pypff.file()
        f.open(temp_copy)
    except OSError as e:
        raise OstLockedError(
            "Could not open the OST/PST even after copying it to TEMP.\n\n"
            f"File: {ost_path}\n\nDetails: {e}")
    log(f'  Opened a locked-OST copy: {temp_copy}')
    return f, temp_copy


# ----------------------------------------------------------------------
# Database helper – stores relative paths
class MailDB:
    def __init__(self, db_path):
        self.db_path = os.path.abspath(db_path)
        self.base_dir = os.path.dirname(self.db_path)
        self.conn = None
        self.init_db()

    def _to_relative(self, abs_path):
        if not abs_path:
            return abs_path
        try:
            return os.path.relpath(abs_path, self.base_dir)
        except ValueError:
            return abs_path

    def _to_absolute(self, rel_path):
        if not rel_path:
            return rel_path
        if os.path.isabs(rel_path):
            return rel_path
        return os.path.normpath(os.path.join(self.base_dir, rel_path))

    def init_db(self):
        self.conn = sqlite3.connect(self.db_path)
        self.conn.row_factory = sqlite3.Row
        self.conn.execute('PRAGMA foreign_keys = ON;')
        self.conn.execute('PRAGMA cache_size = -32768;')   # 32 MB page cache
        self.conn.execute('PRAGMA temp_store = MEMORY;')
        self.conn.execute('''
            CREATE TABLE IF NOT EXISTS folders (
                id INTEGER PRIMARY KEY,
                name TEXT,
                parent_id INTEGER,
                full_path TEXT UNIQUE
            )
        ''')
        self.conn.execute('''
            CREATE TABLE IF NOT EXISTS messages (
                id INTEGER PRIMARY KEY,
                folder_id INTEGER,
                subject TEXT,
                sender_name TEXT,
                sender_email TEXT,
                date_utc DATETIME,
                size INTEGER,
                has_attachments BOOLEAN,
                message_html_path TEXT,
                outlook_headers_path TEXT,
                internet_headers_path TEXT,
                conversation_topic TEXT,
                to_emails TEXT,
                cc_emails TEXT,
                pff_folder_path TEXT,
                pff_msg_idx INTEGER,
                FOREIGN KEY(folder_id) REFERENCES folders(id)
            )
        ''')
        self.conn.execute('''
            CREATE TABLE IF NOT EXISTS attachments (
                id INTEGER PRIMARY KEY,
                message_id INTEGER,
                filename TEXT,
                filepath TEXT,
                size INTEGER,
                FOREIGN KEY(message_id) REFERENCES messages(id)
            )
        ''')
        self.conn.execute('''
            CREATE TABLE IF NOT EXISTS meta (
                key TEXT PRIMARY KEY,
                value TEXT
            )
        ''')
        cur = self.conn.execute('PRAGMA table_info(messages)')
        cols = [r[1] for r in cur.fetchall()]
        if 'pff_folder_path' not in cols:
            self.conn.execute(
                'ALTER TABLE messages ADD COLUMN pff_folder_path TEXT')
        if 'pff_msg_idx' not in cols:
            self.conn.execute(
                'ALTER TABLE messages ADD COLUMN pff_msg_idx INTEGER')

        self.conn.execute('CREATE INDEX IF NOT EXISTS idx_messages_folder ON messages(folder_id)')
        self.conn.execute('CREATE INDEX IF NOT EXISTS idx_messages_subject ON messages(subject)')
        self.conn.execute('CREATE INDEX IF NOT EXISTS idx_messages_sender ON messages(sender_email)')
        self.conn.execute('CREATE INDEX IF NOT EXISTS idx_messages_date ON messages(date_utc)')
        self.conn.execute('CREATE INDEX IF NOT EXISTS idx_messages_folder_date '
                          'ON messages(folder_id, date_utc)')
        self.conn.execute('CREATE INDEX IF NOT EXISTS idx_attachments_message ON attachments(message_id)')
        self.conn.commit()

    def begin_bulk(self):
        """Faster writes while indexing. Safe: the index is rebuilt if
        the app dies mid-scan (the scan only counts as done once the
        'mode' meta row is written at the very end)."""
        self.conn.execute('PRAGMA synchronous = OFF;')
        self.conn.execute('PRAGMA journal_mode = MEMORY;')

    def end_bulk(self):
        self.conn.commit()
        self.conn.execute('PRAGMA synchronous = FULL;')

    def set_meta(self, key, value):
        self.conn.execute('INSERT OR REPLACE INTO meta (key, value) VALUES (?, ?)',
                          (key, str(value) if value is not None else ''))

    def get_meta(self, key, default=None):
        cur = self.conn.execute('SELECT value FROM meta WHERE key = ?', (key,))
        row = cur.fetchone()
        return row['value'] if row else default

    def close(self):
        if self.conn:
            self.conn.close()

    def clear_all(self):
        self.conn.execute('DELETE FROM attachments')
        self.conn.execute('DELETE FROM messages')
        self.conn.execute('DELETE FROM folders')
        self.conn.commit()

    def insert_folder(self, name, parent_id, full_path):
        rel_path = self._to_relative(full_path)
        cur = self.conn.cursor()
        cur.execute('INSERT OR IGNORE INTO folders (name, parent_id, full_path) VALUES (?, ?, ?)',
                    (name, parent_id, rel_path))
        if cur.lastrowid:
            return cur.lastrowid
        # INSERT OR IGNORE skipped — look up the existing row.
        cur.execute('SELECT id FROM folders WHERE full_path = ?', (rel_path,))
        row = cur.fetchone()
        return row['id'] if row else None

    def insert_message(self, folder_id, subject, sender_name, sender_email, date_utc,
                       size, has_attachments, html_path, outlook_path, internet_path,
                       conversation_topic, to_emails, cc_emails,
                       pff_folder_path=None, pff_msg_idx=None):
        rel_html = self._to_relative(html_path)
        rel_outlook = self._to_relative(outlook_path)
        rel_internet = self._to_relative(internet_path)
        cur = self.conn.cursor()
        cur.execute('''
            INSERT INTO messages
            (folder_id, subject, sender_name, sender_email, date_utc, size,
             has_attachments, message_html_path, outlook_headers_path,
             internet_headers_path, conversation_topic, to_emails, cc_emails,
             pff_folder_path, pff_msg_idx)
            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        ''', (folder_id, subject, sender_name, sender_email, date_utc,
              size, has_attachments, rel_html, rel_outlook, rel_internet,
              conversation_topic, to_emails, cc_emails,
              pff_folder_path, pff_msg_idx))
        return cur.lastrowid

    def insert_attachment(self, message_id, filename, filepath, size):
        rel_path = self._to_relative(filepath)
        self.conn.execute('''
            INSERT INTO attachments (message_id, filename, filepath, size)
            VALUES (?,?,?,?)
        ''', (message_id, filename, rel_path, size))

    def get_folders(self, parent_id=None):
        cur = self.conn.cursor()
        if parent_id is None:
            cur.execute('SELECT * FROM folders WHERE parent_id IS NULL ORDER BY name')
        else:
            cur.execute('SELECT * FROM folders WHERE parent_id = ? ORDER BY name', (parent_id,))
        return cur.fetchall()

    def get_messages_for_folder(self, folder_id, search_text='', only_attachments=False):
        query = '''
            SELECT * FROM messages
            WHERE folder_id = ?
        '''
        params = [folder_id]
        if search_text:
            query += ' AND (subject LIKE ? OR sender_email LIKE ? OR sender_name LIKE ?)'
            like = f'%{search_text}%'
            params.extend([like, like, like])
        if only_attachments:
            query += ' AND has_attachments = 1'
        query += ' ORDER BY date_utc DESC'
        cur = self.conn.cursor()
        cur.execute(query, params)
        return cur.fetchall()

    def get_all_folders(self):
        """Every folder in one query (used to build the tree)."""
        cur = self.conn.execute(
            'SELECT id, name, parent_id, full_path FROM folders ORDER BY id')
        return [dict(r) for r in cur.fetchall()]

    def get_folder_counts(self):
        """{folder_id: number of messages} in one query."""
        cur = self.conn.execute(
            'SELECT folder_id, COUNT(*) FROM messages GROUP BY folder_id')
        return {r[0]: r[1] for r in cur.fetchall()}

    def get_message_rows(self, folder_id, search_text='', only_attachments=False):
        """Light rows for the message list: only the columns the table shows.
        Returns tuples (id, subject, sender, date_iso, size, has_att)."""
        query = ("SELECT id, subject, "
                 "COALESCE(NULLIF(sender_name, ''), sender_email, ''), "
                 "date_utc, size, has_attachments FROM messages WHERE folder_id = ?")
        params = [folder_id]
        if search_text:
            query += ' AND (subject LIKE ? OR sender_email LIKE ? OR sender_name LIKE ?)'
            like = f'%{search_text}%'
            params.extend([like, like, like])
        if only_attachments:
            query += ' AND has_attachments = 1'
        query += ' ORDER BY date_utc DESC'
        return self.conn.execute(query, params).fetchall()

    def get_attachment_by_id(self, att_id):
        cur = self.conn.cursor()
        cur.execute('SELECT * FROM attachments WHERE id = ?', (att_id,))
        row = cur.fetchone()
        if row:
            d = dict(row)
            d['filepath'] = self._to_absolute(d['filepath'])
            return d
        return None

    def get_attachments_for_message(self, message_id):
        cur = self.conn.cursor()
        cur.execute('SELECT * FROM attachments WHERE message_id = ? ORDER BY id',
                    (message_id,))
        rows = cur.fetchall()
        result = []
        for row in rows:
            d = dict(row)
            d['filepath'] = self._to_absolute(d['filepath'])
            result.append(d)
        return result

    def get_all_attachments(self, search_text=''):
        query = '''
            SELECT a.id, a.filename, a.filepath, a.size,
                   m.subject AS msg_subject, m.sender_name, m.date_utc, f.name AS folder_name
            FROM attachments a
            JOIN messages m ON a.message_id = m.id
            JOIN folders f ON m.folder_id = f.id
        '''
        params = []
        if search_text:
            query += ' WHERE a.filename LIKE ? OR m.subject LIKE ?'
            like = f'%{search_text}%'
            params = [like, like]
        query += ' ORDER BY a.filename'
        cur = self.conn.cursor()
        cur.execute(query, params)
        rows = cur.fetchall()
        result = []
        for row in rows:
            d = dict(row)
            d['filepath'] = self._to_absolute(d['filepath'])
            result.append(d)
        return result

    def get_folder_by_id(self, folder_id):
        cur = self.conn.cursor()
        cur.execute('SELECT * FROM folders WHERE id = ?', (folder_id,))
        row = cur.fetchone()
        if row:
            d = dict(row)
            d['full_path'] = self._to_absolute(d['full_path'])
            return d
        return None

    def get_message_by_id(self, msg_id):
        cur = self.conn.cursor()
        cur.execute('SELECT * FROM messages WHERE id = ?', (msg_id,))
        row = cur.fetchone()
        if row:
            d = dict(row)
            for key in ('message_html_path', 'outlook_headers_path', 'internet_headers_path'):
                if d.get(key):
                    d[key] = self._to_absolute(d[key])
            return d
        return None

# ----------------------------------------------------------------------
# PFF Export Dialog
class PFFExportDialog(QDialog):
    """Dialog for extracting OST/PST files using pffexport / pffinfo."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle('Extract OST/PST using libpff')
        self.setMinimumWidth(650)
        self.result_root = None
        self._build_ui()
        self._auto_detect_tools()
        self._on_backend_changed()

    def _build_ui(self):
        layout = QVBoxLayout(self)

        backend_group = QGroupBox('Extraction Backend')
        backend_layout = QVBoxLayout(backend_group)

        self.backend_combo = QComboBox()
        self.backend_combo.addItem(
            'Auto — pffexport CLI if available, otherwise pypff', 0)
        self.backend_combo.addItem('pffexport CLI (external executable)', 1)
        self.backend_combo.addItem('pypff (in-process, no external tools)', 2)
        if not HAS_PYPFF:
            item = self.backend_combo.model().item(0)
            item.setEnabled(False)
            item = self.backend_combo.model().item(2)
            item.setEnabled(False)
        self.backend_combo.currentIndexChanged.connect(self._on_backend_changed)
        backend_layout.addWidget(self.backend_combo)

        self.backend_hint = QLabel('')
        self.backend_hint.setStyleSheet('color: #666; font-style: italic;')
        backend_layout.addWidget(self.backend_hint)
        layout.addWidget(backend_group)

        tool_group = QGroupBox('libpff Tools')
        tool_layout = QGridLayout(tool_group)

        tool_layout.addWidget(QLabel('pffexport:'), 0, 0)
        self.export_path_edit = QLineEdit()
        self.export_path_edit.setPlaceholderText('Path to pffexport executable...')
        tool_layout.addWidget(self.export_path_edit, 0, 1)
        export_browse = QPushButton('Browse...')
        export_browse.clicked.connect(self._browse_export)
        tool_layout.addWidget(export_browse, 0, 2)

        tool_layout.addWidget(QLabel('pffinfo:'), 1, 0)
        self.info_path_edit = QLineEdit()
        self.info_path_edit.setPlaceholderText('Path to pffinfo executable...')
        tool_layout.addWidget(self.info_path_edit, 1, 1)
        info_browse = QPushButton('Browse...')
        info_browse.clicked.connect(self._browse_info)
        tool_layout.addWidget(info_browse, 1, 2)

        layout.addWidget(tool_group)

        io_group = QGroupBox('Input / Output')
        io_layout = QGridLayout(io_group)

        io_layout.addWidget(QLabel('Input file (OST/PST):'), 0, 0)
        self.input_edit = QLineEdit()
        self.input_edit.setPlaceholderText('Select OST or PST file...')
        io_layout.addWidget(self.input_edit, 0, 1)
        input_browse = QPushButton('Browse...')
        input_browse.clicked.connect(self._browse_input)
        io_layout.addWidget(input_browse, 0, 2)

        io_layout.addWidget(QLabel('Output folder:'), 1, 0)
        self.output_edit = QLineEdit()
        self.output_edit.setPlaceholderText('Select output folder...')
        io_layout.addWidget(self.output_edit, 1, 1)
        output_browse = QPushButton('Browse...')
        output_browse.clicked.connect(self._browse_output)
        io_layout.addWidget(output_browse, 1, 2)

        io_layout.addWidget(QLabel('Target basename (-t):'), 2, 0)
        self.target_edit = QLineEdit()
        self.target_edit.setPlaceholderText('Optional – defaults to source filename')
        io_layout.addWidget(self.target_edit, 2, 1, 1, 2)

        layout.addWidget(io_group)

        exp_group = QGroupBox('pffexport Options')
        exp_layout = QGridLayout(exp_group)

        exp_layout.addWidget(QLabel('Codepage (-c):'), 0, 0)
        self.exp_codepage = QComboBox()
        self.exp_codepage.addItems([
            'windows-1252', 'ascii', 'windows-874', 'windows-932', 'windows-936',
            'windows-949', 'windows-950', 'windows-1250', 'windows-1251',
            'windows-1253', 'windows-1254', 'windows-1255', 'windows-1256',
            'windows-1257', 'windows-1258'
        ])
        exp_layout.addWidget(self.exp_codepage, 0, 1)

        exp_layout.addWidget(QLabel('Format (-f):'), 1, 0)
        self.exp_format = QComboBox()
        self.exp_format.addItems(['text', 'all', 'html', 'rtf'])
        exp_layout.addWidget(self.exp_format, 1, 1)

        exp_layout.addWidget(QLabel('Mode (-m):'), 2, 0)
        self.exp_mode = QComboBox()
        self.exp_mode.addItems(['items', 'all', 'debug', 'recovered'])
        exp_layout.addWidget(self.exp_mode, 2, 1)

        exp_layout.addWidget(QLabel('Log file (-l):'), 3, 0)
        self.exp_logfile = QLineEdit()
        self.exp_logfile.setPlaceholderText('Optional log file path...')
        exp_layout.addWidget(self.exp_logfile, 3, 1)

        self.chk_dump_values = QCheckBox('Dump item values (-d)')
        exp_layout.addWidget(self.chk_dump_values, 4, 0, 1, 2)

        self.chk_quiet = QCheckBox('Quiet mode (-q)')
        exp_layout.addWidget(self.chk_quiet, 5, 0, 1, 2)

        self.chk_verbose = QCheckBox('Verbose output (-v)')
        exp_layout.addWidget(self.chk_verbose, 6, 0, 1, 2)

        layout.addWidget(exp_group)

        inf_group = QGroupBox('pffinfo Options (run before export)')
        inf_layout = QVBoxLayout(inf_group)

        self.chk_run_info = QCheckBox('Run pffinfo first')
        self.chk_run_info.setChecked(True)
        inf_layout.addWidget(self.chk_run_info)

        self.chk_info_alloc = QCheckBox('Show allocation information (-a)')
        inf_layout.addWidget(self.chk_info_alloc)

        self.chk_info_verbose = QCheckBox('Verbose output (-v)')
        inf_layout.addWidget(self.chk_info_verbose)

        layout.addWidget(inf_group)

        btn_layout = QHBoxLayout()
        self.btn_extract = QPushButton('Extract')
        self.btn_extract.setDefault(True)
        self.btn_extract.clicked.connect(self._start_extract)
        btn_layout.addStretch()
        btn_layout.addWidget(self.btn_extract)

        cancel_btn = QPushButton('Cancel')
        cancel_btn.clicked.connect(self.reject)
        btn_layout.addWidget(cancel_btn)

        layout.addLayout(btn_layout)

    def _auto_detect_tools(self):
        exp = find_pff_tool('pffexport')
        if exp:
            self.export_path_edit.setText(exp)
        inf = find_pff_tool('pffinfo')
        if inf:
            self.info_path_edit.setText(inf)

    def _current_backend(self):
        choice = self.backend_combo.currentData()
        if choice == 1:
            return 'pffexport'
        if choice == 2:
            return 'pypff'
        path = self.export_path_edit.text().strip()
        if path and os.path.isfile(path):
            return 'pffexport'
        if HAS_PYPFF:
            return 'pypff'
        return 'pffexport'

    def _on_backend_changed(self):
        backend = self._current_backend()
        if backend == 'pffexport':
            self.backend_hint.setText(
                'pffexport.exe will be launched as a subprocess.')
        else:
            self.backend_hint.setText(
                'pypff will extract in-process (no external binaries).')

    def _browse_export(self):
        path, _ = QFileDialog.getOpenFileName(
            self, 'Select pffexport executable', '',
            'Executables (*.exe);;All files (*)')
        if path:
            self.export_path_edit.setText(path)

    def _browse_info(self):
        path, _ = QFileDialog.getOpenFileName(
            self, 'Select pffinfo executable', '',
            'Executables (*.exe);;All files (*)')
        if path:
            self.info_path_edit.setText(path)

    def _browse_input(self):
        path, _ = QFileDialog.getOpenFileName(
            self, 'Select OST/PST file', '',
            'Outlook files (*.ost *.pst);;All files (*)')
        if path:
            self.input_edit.setText(path)
            if not self.target_edit.text():
                base = os.path.splitext(os.path.basename(path))[0]
                self.target_edit.setText(base)

    def _browse_output(self):
        folder = QFileDialog.getExistingDirectory(self, 'Select output folder')
        if folder:
            self.output_edit.setText(folder)

    def _build_command(self, tool_path, is_export=True):
        args = [tool_path]
        if is_export:
            args.extend(['-c', self.exp_codepage.currentText()])
            args.extend(['-f', self.exp_format.currentText()])
            args.extend(['-m', self.exp_mode.currentText()])
            logfile = self.exp_logfile.text().strip()
            if logfile:
                args.extend(['-l', logfile])
            target = self.target_edit.text().strip()
            if target:
                args.extend(['-t', target])
            if self.chk_dump_values.isChecked():
                args.append('-d')
            if self.chk_quiet.isChecked():
                args.append('-q')
            if self.chk_verbose.isChecked():
                args.append('-v')
            args.append(self.input_edit.text().strip())
        else:
            if self.chk_info_alloc.isChecked():
                args.append('-a')
            if self.chk_info_verbose.isChecked():
                args.append('-v')
            args.append(self.input_edit.text().strip())
        return args

    def _start_extract(self):
        input_file = self.input_edit.text().strip()
        output_dir = self.output_edit.text().strip()

        if not input_file or not os.path.isfile(input_file):
            QMessageBox.warning(self, 'Error',
                                'Please select a valid input OST/PST file.')
            return
        if not output_dir or not os.path.isdir(output_dir):
            QMessageBox.warning(self, 'Error',
                                'Please select a valid output folder.')
            return

        backend = self._current_backend()

        if backend == 'pypff':
            if not HAS_PYPFF:
                QMessageBox.critical(
                    self, 'Error',
                    'pypff is not installed in this Python.\n\n'
                    'Install with:\n'
                    '    pip install https://github.com/Sygmei/wheels/raw/main/'
                    'libpff_python-20211114-cp311-cp311-win_amd64.whl')
                return
            self._run_pypff_extract(input_file, output_dir)
        else:
            export_path = self.export_path_edit.text().strip()
            if not export_path or not os.path.isfile(export_path):
                QMessageBox.warning(
                    self, 'Error',
                    'No valid pffexport executable selected.\n\n'
                    'Either pick one via Browse... or switch the backend '
                    'to "pypff (in-process)".')
                return
            self._run_pffexport(input_file, output_dir, export_path)

    def _run_pffexport(self, input_file, output_dir, export_path):
        if self.chk_run_info.isChecked():
            info_path = self.info_path_edit.text().strip()
            if info_path and os.path.isfile(info_path):
                info_args = self._build_command(info_path, is_export=False)
                try:
                    result = subprocess.run(
                        info_args, capture_output=True, text=True, timeout=120)
                    info_text = result.stdout + result.stderr
                    QMessageBox.information(
                        self, 'pffinfo Output',
                        f'Command: {" ".join(info_args)}\n\n'
                        f'{info_text[:3000]}')
                except Exception as e:
                    QMessageBox.warning(self, 'pffinfo Error', str(e))

        export_args = self._build_command(export_path, is_export=True)
        try:
            result = subprocess.run(
                export_args, capture_output=True, text=True,
                cwd=output_dir, timeout=600)
            if result.returncode == 0:
                QMessageBox.information(
                    self, 'Extraction Complete',
                    f'pffexport finished successfully.\n\n'
                    f'{result.stdout[:2000]}')
                self.result_root = self._effective_result_root(output_dir)
                self.accept()
            else:
                QMessageBox.critical(
                    self, 'Extraction Failed',
                    f'pffexport returned code {result.returncode}.\n\n'
                    f'STDOUT:\n{result.stdout[:2000]}\n\n'
                    f'STDERR:\n{result.stderr[:2000]}')
        except subprocess.TimeoutExpired:
            QMessageBox.critical(self, 'Timeout',
                                 'pffexport timed out after 600 seconds.')
        except Exception as e:
            QMessageBox.critical(self, 'Error', str(e))

    def _effective_result_root(self, output_dir):
        target = self.target_edit.text().strip()
        if not target:
            target = os.path.splitext(
                os.path.basename(self.input_edit.text().strip()))[0]
        candidate = os.path.join(output_dir, target)
        return candidate if os.path.isdir(candidate) else output_dir

    def _run_pypff_extract(self, input_file, output_dir):
        target = self.target_edit.text().strip() or None
        thread = PypffExtractThread(input_file, output_dir,
                                    target_basename=target)

        progress_dlg = QProgressDialog(
            'Extracting with pypff...', 'Cancel', 0, 100, self)
        progress_dlg.setWindowModality(Qt.WindowModal)
        progress_dlg.setMinimumDuration(0)
        progress_dlg.setAutoClose(False)
        progress_dlg.setAutoReset(False)
        progress_dlg.setValue(0)

        state = {'ok': False}

        def on_progress(done, total):
            if total > 0:
                progress_dlg.setValue(int(done * 100 / total))
                progress_dlg.setLabelText(f'Extracting {done}/{total}...')

        def on_status(msg):
            progress_dlg.setLabelText(msg)

        def on_done(ok):
            state['ok'] = ok
            progress_dlg.reset()
            progress_dlg.close()

        def on_error(msg):
            QMessageBox.critical(self, 'Extraction Error', msg)

        thread.progress.connect(on_progress)
        thread.status.connect(on_status)
        thread.finished.connect(on_done)
        thread.error_message.connect(on_error)
        progress_dlg.canceled.connect(thread.requestInterruption)

        thread.start()
        progress_dlg.exec_()
        thread.wait(5000)

        if state['ok']:
            QMessageBox.information(
                self, 'Extraction Complete',
                'pypff extraction finished successfully.')
            self.result_root = self._effective_result_root(output_dir)
            self.accept()
        else:
            # error_message dialog already shown if it fired
            pass

# ----------------------------------------------------------------------
# Parser helpers
def parse_outlook_headers(path):
    data = {
        'subject': '', 'sender_name': '', 'date_utc': None,
        'size': 0, 'has_attachments': False, 'conversation_topic': ''
    }
    try:
        with open(path, 'r', encoding='utf-8', errors='ignore') as f:
            for line in f:
                line = line.strip()
                if not line:
                    continue
                if line.startswith('Subject:'):
                    data['subject'] = line.split(':', 1)[1].strip()
                elif line.startswith('Sender name:'):
                    data['sender_name'] = line.split(':', 1)[1].strip()
                elif line.startswith('Client submit time:'):
                    time_str = line.split(':', 1)[1].strip()
                    try:
                        dt_str = time_str.replace(' UTC', '').split('.')[0]
                        dt = datetime.datetime.strptime(dt_str, '%b %d, %Y %H:%M:%S')
                        data['date_utc'] = dt.isoformat()
                    except:
                        pass
                elif line.startswith('Size:'):
                    size_str = line.split(':', 1)[1].strip()
                    try:
                        data['size'] = int(size_str)
                    except:
                        pass
                elif line.startswith('Flags:'):
                    if 'Has attachments' in line:
                        data['has_attachments'] = True
                elif line.startswith('Conversation topic:'):
                    data['conversation_topic'] = line.split(':', 1)[1].strip()
    except:
        pass
    return data

def parse_internet_headers(path):
    data = {'from_email': '', 'to_emails': '', 'cc_emails': ''}
    try:
        with open(path, 'r', encoding='utf-8', errors='ignore') as f:
            content = f.read()
        from_match = re.search(r'^From:\s*(.+?)(?:\r?\n\s+.*?)*?(?=\r?\n\S+:)', content, re.MULTILINE | re.DOTALL)
        if from_match:
            from_line = from_match.group(1).replace('\r\n', ' ').replace('\n', ' ').strip()
            email_match = re.search(r'<([^>]+)>', from_line)
            if email_match:
                data['from_email'] = email_match.group(1)
            else:
                email_match2 = re.search(r'[\w\.-]+@[\w\.-]+', from_line)
                if email_match2:
                    data['from_email'] = email_match2.group(0)
        to_match = re.search(r'^To:\s*(.+?)(?:\r?\n\s+.*?)*?(?=\r?\n\S+:)', content, re.MULTILINE | re.DOTALL)
        if to_match:
            to_line = to_match.group(1).replace('\r\n', ' ').replace('\n', ' ').strip()
            emails = re.findall(r'[\w\.-]+@[\w\.-]+', to_line)
            data['to_emails'] = '; '.join(emails)
        cc_match = re.search(r'^Cc:\s*(.+?)(?:\r?\n\s+.*?)*?(?=\r?\n\S+:)', content, re.MULTILINE | re.DOTALL)
        if cc_match:
            cc_line = cc_match.group(1).replace('\r\n', ' ').replace('\n', ' ').strip()
            emails = re.findall(r'[\w\.-]+@[\w\.-]+', cc_line)
            data['cc_emails'] = '; '.join(emails)
    except:
        pass
    return data

# ----------------------------------------------------------------------
# Scanner thread for extracted folders.
#
# Walks the entire selected root directory and rebuilds the folder tree
# from the directory layout. Any directory that contains OutlookHeaders.txt
# (or Message.html) is treated as a message folder.
class ScannerThread(QThread):
    progress = pyqtSignal(int, int)
    status = pyqtSignal(str)
    finished = pyqtSignal(bool)

    def __init__(self, root_path, db_path):
        super().__init__()
        self.root_path = os.path.normpath(os.path.abspath(root_path))
        self.db_path = db_path
        self.db = None

    def run(self):
        try:
            self.db = MailDB(self.db_path)
            self.db.clear_all()
            self.status.emit('Scanning folders...')

            # -------- 1. Find every message folder beneath the root --------
            message_folders = []
            for dirpath, dirnames, filenames in os.walk(self.root_path):
                # Skip the cache directory itself
                if os.path.normpath(dirpath) == os.path.normpath(
                        os.path.dirname(self.db_path)):
                    # Only skip if it's exactly the cache dir, not a
                    # legitimate folder that happens to contain the DB
                    if 'mail_cache.db' in filenames:
                        continue
                if 'OutlookHeaders.txt' in filenames or \
                        ('Message.html' in filenames and
                         'InternetHeaders.txt' in filenames):
                    message_folders.append(dirpath)

            if not message_folders:
                self.status.emit('No messages found in this folder.')
                self.finished.emit(False)
                return

            # -------- 2. Collect every directory on the path to a message --
            folder_paths = set()
            for msg_path in message_folders:
                p = os.path.dirname(msg_path)
                while p and len(p) >= len(self.root_path) and \
                        p.startswith(self.root_path):
                    folder_paths.add(p)
                    parent = os.path.dirname(p)
                    if parent == p:
                        break
                    p = parent

            self.status.emit('Building folder tree...')

            # -------- 3. Insert the root folder --------
            root_name = os.path.basename(self.root_path) or self.root_path
            root_id = self.db.insert_folder(root_name, None, self.root_path)
            folder_id_map = {self.root_path: root_id}

            # -------- 4. Insert intermediate folders from shallow to deep --
            sorted_dirs = sorted(folder_paths,
                                 key=lambda x: x.count(os.sep))
            for folder_path in sorted_dirs:
                parent_path = os.path.dirname(folder_path)
                parent_id = folder_id_map.get(parent_path)
                if parent_id is None:
                    # Parent wasn't recorded — attach to root
                    parent_id = root_id
                folder_name = os.path.basename(folder_path) or folder_path
                fid = self.db.insert_folder(folder_name, parent_id, folder_path)
                if fid is not None:
                    folder_id_map[folder_path] = fid

            # -------- 5. Insert messages --------
            total = len(message_folders)
            self.status.emit(f'Processing {total} messages...')
            for idx, msg_folder in enumerate(message_folders):
                self.progress.emit(idx + 1, total)
                parent_dir = os.path.dirname(msg_folder)
                folder_id = folder_id_map.get(parent_dir)
                if folder_id is None:
                    folder_id = root_id

                outlook_path = os.path.join(msg_folder, 'OutlookHeaders.txt')
                outlook_data = parse_outlook_headers(outlook_path)
                internet_path = os.path.join(msg_folder, 'InternetHeaders.txt')
                internet_data = parse_internet_headers(internet_path) \
                    if os.path.exists(internet_path) else {}
                html_path = os.path.join(msg_folder, 'Message.html')
                if not os.path.exists(html_path):
                    html_path = ''

                msg_id = self.db.insert_message(
                    folder_id,
                    outlook_data['subject'],
                    outlook_data['sender_name'],
                    internet_data.get('from_email', ''),
                    outlook_data['date_utc'],
                    outlook_data['size'],
                    outlook_data['has_attachments'],
                    html_path,
                    outlook_path,
                    internet_path if os.path.exists(internet_path) else '',
                    outlook_data['conversation_topic'],
                    internet_data.get('to_emails', ''),
                    internet_data.get('cc_emails', '')
                )
                att_dir = os.path.join(msg_folder, 'Attachments')
                if os.path.isdir(att_dir):
                    for fname in os.listdir(att_dir):
                        full = os.path.join(att_dir, fname)
                        if os.path.isfile(full):
                            size = os.path.getsize(full)
                            self.db.insert_attachment(msg_id, fname, full, size)

            self.db.set_meta('mode', 'extracted')
            self.db.conn.commit()
            self.status.emit('Scan complete.')
            self.finished.emit(True)
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.status.emit(f'Error: {str(e)}')
            self.finished.emit(False)
        finally:
            if self.db:
                self.db.close()

# ----------------------------------------------------------------------
# Direct scanner – metadata-only index of an OST/PST via pypff
class DirectScannerThread(QThread):
    """Fast metadata-only scanner. Does NOT read bodies or attachments."""
    progress = pyqtSignal(int, int)
    status = pyqtSignal(str)
    finished = pyqtSignal(bool)
    error_message = pyqtSignal(str)

    def __init__(self, ost_path, cache_dir):
        super().__init__()
        self.ost_path = ost_path
        self.cache_dir = cache_dir
        self.db = None
        self.pff = None
        self._att_name_method = None
        self._att_size_method = None
        self._counter = {'done': 0, 'total': 1, 'failed': 0}

    # ---------- helpers ----------
    @staticmethod
    def _safe_name(name, fallback='unnamed'):
        if name is None:
            return fallback
        try:
            s = str(name)
        except Exception:
            return fallback
        s = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', s).strip(' .')
        return s[:180] or fallback

    def _probe_att_name(self, att, idx):
        fallback = f'attachment_{idx}'
        if self._att_name_method is None:
            for name in ('get_name', 'name', 'get_filename', 'filename',
                         'get_long_filename', 'long_filename'):
                try:
                    v = getattr(att, name)
                    val = v() if callable(v) else v
                    if val:
                        self._att_name_method = name
                        return self._safe_name(val, fallback)
                except Exception:
                    continue
            self._att_name_method = ''
            return fallback
        if self._att_name_method == '':
            return fallback
        try:
            v = getattr(att, self._att_name_method)
            val = v() if callable(v) else v
            return self._safe_name(val, fallback)
        except Exception:
            return fallback

    def _probe_att_size(self, att):
        if self._att_size_method is None:
            for name in ('get_size', 'size'):
                try:
                    v = getattr(att, name)
                    val = v() if callable(v) else v
                    self._att_size_method = name
                    try:
                        return int(val or 0)
                    except (TypeError, ValueError):
                        return 0
                except Exception:
                    continue
            self._att_size_method = ''
            return 0
        if self._att_size_method == '':
            return 0
        try:
            v = getattr(att, self._att_size_method)
            val = v() if callable(v) else v
            return int(val or 0)
        except Exception:
            return 0

    @staticmethod
    def _email_first(raw, field):
        if not raw:
            return ''
        try:
            if isinstance(raw, str):
                raw = raw.encode('utf-8', errors='replace')
            m = re.search(rb'^' + field.encode() + rb':\s*(.+?)(?:\r?\n(?![ \t])|\Z)',
                          raw, re.MULTILINE | re.DOTALL | re.IGNORECASE)
            if not m:
                return ''
            line = m.group(1).decode('utf-8', errors='ignore')
            line = line.replace('\r', ' ').replace('\n', ' ')
            em = re.search(r'[\w\.\-\+]+@[\w\.\-]+', line)
            return em.group(0) if em else ''
        except Exception:
            return ''

    @staticmethod
    def _emails_all(raw, field):
        if not raw:
            return ''
        try:
            if isinstance(raw, str):
                raw = raw.encode('utf-8', errors='replace')
            m = re.search(rb'^' + field.encode() + rb':\s*(.+?)(?:\r?\n(?![ \t])|\Z)',
                          raw, re.MULTILINE | re.DOTALL | re.IGNORECASE)
            if not m:
                return ''
            line = m.group(1).decode('utf-8', errors='ignore')
            line = line.replace('\r', ' ').replace('\n', ' ')
            return '; '.join(re.findall(r'[\w\.\-\+]+@[\w\.\-]+', line))
        except Exception:
            return ''

    def _count_messages(self, folder):
        total = 0
        try:
            total += folder.get_number_of_sub_messages()
        except Exception:
            pass
        try:
            n = folder.get_number_of_sub_folders()
        except Exception:
            n = 0
        for i in range(n):
            try:
                total += self._count_messages(folder.get_sub_folder(i))
            except Exception:
                pass
        return total

    # ---------- run ----------
    def run(self):
        if not HAS_PYPFF:
            self.status.emit('pypff is not installed.')
            self.finished.emit(False)
            return
        try:
            os.makedirs(self.cache_dir, exist_ok=True)
            db_path = os.path.join(self.cache_dir, 'mail_cache.db')
            self.db = MailDB(db_path)
            self.db.clear_all()
            self.db.begin_bulk()

            self.status.emit('Opening OST/PST...')
            try:
                self.pff, _effective = open_ost_locked_safe(self.ost_path, print)
            except OstLockedError as e:
                self.error_message.emit(str(e))
                self.finished.emit(False)
                return

            self.status.emit('Counting messages...')
            root = self.pff.get_root_folder()
            total = self._count_messages(root) or 1
            self._counter = {'done': 0, 'total': total, 'failed': 0}
            self.status.emit(f'Indexing {total} messages (metadata only)...')

            root_name = os.path.splitext(os.path.basename(self.ost_path))[0] or 'Mailbox'
            root_id = self.db.insert_folder(root_name, None, self.cache_dir)
            self._walk(root, root_id, '')

            self.db.set_meta('source_path', os.path.abspath(self.ost_path))
            try:
                st = os.stat(self.ost_path)
                self.db.set_meta('source_mtime', str(st.st_mtime))
                self.db.set_meta('source_size', str(st.st_size))
            except OSError:
                pass
            self.db.set_meta('mode', 'direct')
            self.db.end_bulk()
            self.progress.emit(self._counter['total'], self._counter['total'])
            self.status.emit('Index complete.')
            self.finished.emit(True)
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.status.emit(f'Error: {e}')
            self.finished.emit(False)
        finally:
            if self.pff:
                try:
                    self.pff.close()
                except Exception:
                    pass
            if self.db:
                self.db.close()

    def _walk(self, folder, parent_id, pff_path):
        try:
            n_msg = folder.get_number_of_sub_messages()
        except Exception:
            n_msg = 0
        for i in range(n_msg):
            try:
                self._index_message(folder.get_sub_message(i), parent_id,
                                    pff_path, i)
            except Exception as e:
                self._counter['failed'] += 1
                print(f'  ! message {i}: {e}')
            self._counter['done'] += 1
            done = self._counter['done']
            if done % 200 == 0:      # don't flood the UI thread
                self.progress.emit(done, self._counter['total'])
            if done % 2000 == 0:
                try:
                    self.db.conn.commit()
                except Exception:
                    pass

        try:
            n_sub = folder.get_number_of_sub_folders()
        except Exception:
            n_sub = 0
        for i in range(n_sub):
            try:
                sub = folder.get_sub_folder(i)
                sub_name = sub.get_name() or f'Folder {i}'
            except Exception:
                continue
            child_pff = f'{pff_path}.{i}' if pff_path else str(i)
            vpath = os.path.join(self.cache_dir, 'virtual',
                                 child_pff.replace('.', '_'))
            sub_id = self.db.insert_folder(sub_name, parent_id, vpath)
            if sub_id is None:
                continue
            self._walk(sub, sub_id, child_pff)

    def _index_message(self, msg, folder_id, pff_path, msg_idx):
        def get(fn_name, default=''):
            try:
                fn = getattr(msg, fn_name)
                v = fn() if callable(fn) else fn
                return v if v is not None else default
            except Exception:
                return default

        subject = str(get('get_subject', '') or '').strip()
        sender_name = str(get('get_sender_name', '') or '').strip()
        conversation_topic = str(get('get_conversation_topic', '') or '')

        date_utc = None
        try:
            dt = msg.get_client_submit_time() or msg.get_delivery_time()
            if dt:
                date_utc = dt.isoformat()
        except Exception:
            pass

        try:
            msg_size = int(msg.get_size() or 0)
        except Exception:
            msg_size = 0

        sender_email = ''
        to_emails = ''
        cc_emails = ''
        try:
            headers_raw = msg.get_transport_headers()
            if headers_raw:
                sender_email = self._email_first(headers_raw, 'From')
                to_emails = self._emails_all(headers_raw, 'To')
                cc_emails = self._emails_all(headers_raw, 'Cc')
        except Exception:
            pass

        try:
            n_att = int(msg.get_number_of_attachments() or 0)
        except Exception:
            n_att = 0
        has_att = n_att > 0

        msg_id = self.db.insert_message(
            folder_id, subject, sender_name, sender_email, date_utc,
            msg_size, has_att, '', '', '', conversation_topic, to_emails, cc_emails,
            pff_folder_path=pff_path, pff_msg_idx=msg_idx)

        att_rows = []
        for j in range(n_att):
            try:
                att = msg.get_attachment(j)
                att_rows.append((msg_id, self._probe_att_name(att, j), '',
                                 self._probe_att_size(att)))
            except Exception as e:
                print(f'  ! attachment meta {j} of msg {msg_id}: {e}')
        if att_rows:
            self.db.conn.executemany(
                'INSERT INTO attachments (message_id, filename, filepath, size) '
                'VALUES (?,?,?,?)', att_rows)

# ----------------------------------------------------------------------
# pypff-based extractor – writes a pffexport-compatible folder tree
class PypffExtractThread(QThread):
    """
    Walks the whole pypff tree and writes an on-disk layout that mirrors
    the source mailbox exactly (Root - Mailbox, Root - Public, …).

    Layout:
        <out_dir>/<target>/<pff structure>/
            <Folder>/
                Message NNNNNNNN/
                    Message.html
                    OutlookHeaders.txt
                    InternetHeaders.txt
                    Attachments/
    """
    progress = pyqtSignal(int, int)
    status = pyqtSignal(str)
    finished = pyqtSignal(bool)
    error_message = pyqtSignal(str)

    def __init__(self, ost_path, out_dir, target_basename=None):
        super().__init__()
        self.ost_path = ost_path
        self.out_dir = out_dir
        self.target = target_basename or \
            os.path.splitext(os.path.basename(ost_path))[0] or 'mailbox'
        self.result_root = None
        self._done = 0
        self._total = 1

    # ---------------- helpers ----------------
    @staticmethod
    def _safe(name, fallback='unnamed'):
        if name is None:
            return fallback
        try:
            s = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', str(name)).strip(' .')
        except Exception:
            return fallback
        return s[:180] or fallback

    @staticmethod
    def _to_bytes(raw):
        if raw is None:
            return b''
        if isinstance(raw, bytes):
            return raw
        if isinstance(raw, str):
            return raw.encode('utf-8', errors='replace')
        try:
            return bytes(raw)
        except Exception:
            return b''

    @staticmethod
    def _decode(b):
        if b is None:
            return ''
        if isinstance(b, str):
            return b
        try:
            return b.decode('utf-8')
        except UnicodeDecodeError:
            return b.decode('latin-1', errors='replace')

    @staticmethod
    def _strip_mime_preamble(text):
        if not text:
            return ''
        m = re.match(r'^.*?\r?\n\r?\n', text, re.DOTALL)
        if m and ':' in text[:m.end()] and '<' not in text[:m.end()]:
            return text[m.end():]
        return text

    def _count(self, folder):
        n = 0
        try:
            n += folder.get_number_of_sub_messages()
        except Exception:
            pass
        try:
            ns = folder.get_number_of_sub_folders()
        except Exception:
            ns = 0
        for i in range(ns):
            try:
                n += self._count(folder.get_sub_folder(i))
            except Exception:
                pass
        return n

    # ---------------- run ----------------
    def run(self):
        if not HAS_PYPFF:
            self.status.emit('pypff is not installed.')
            self.finished.emit(False)
            return
        pff = None
        try:
            self.status.emit('Opening OST/PST (pypff)...')
            try:
                pff, _effective = open_ost_locked_safe(self.ost_path, print)
            except OstLockedError as e:
                self.error_message.emit(str(e))
                self.finished.emit(False)
                return

            root = pff.get_root_folder()

            self.status.emit('Counting messages...')
            self._total = self._count(root) or 1
            self._done = 0

            target_root = os.path.join(self.out_dir, self.target)
            os.makedirs(target_root, exist_ok=True)

            self.status.emit(
                f'Extracting {self._total} messages to {target_root}...')
            self._walk(root, target_root)

            if self.isInterruptionRequested():
                self.status.emit('Cancelled.')
                self.finished.emit(False)
                return

            self.result_root = target_root
            self.status.emit('Extraction complete.')
            self.finished.emit(True)
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.status.emit(f'Error: {e}')
            self.finished.emit(False)
        finally:
            if pff:
                try:
                    pff.close()
                except Exception:
                    pass

    def _walk(self, folder, out_dir):
        try:
            n_msg = folder.get_number_of_sub_messages()
        except Exception:
            n_msg = 0
        for i in range(n_msg):
            if self.isInterruptionRequested():
                return
            try:
                self._extract_message(folder.get_sub_message(i), out_dir, i + 1)
            except Exception as e:
                print(f'  ! message {i}: {e}')
            self._done += 1
            self.progress.emit(self._done, self._total)

        try:
            n_sub = folder.get_number_of_sub_folders()
        except Exception:
            n_sub = 0
        for i in range(n_sub):
            if self.isInterruptionRequested():
                return
            try:
                sub = folder.get_sub_folder(i)
                sub_name = self._safe(sub.get_name(), f'Folder {i}')
            except Exception:
                continue
            sub_dir = os.path.join(out_dir, sub_name)
            base = sub_dir
            j = 1
            while os.path.exists(sub_dir):
                sub_dir = f'{base}_{j}'
                j += 1
            try:
                os.makedirs(sub_dir, exist_ok=True)
            except OSError as e:
                print(f'  ! could not create {sub_dir}: {e}')
                continue
            self._walk(sub, sub_dir)

    def _extract_message(self, msg, out_dir, idx):
        msg_dir = os.path.join(out_dir, f'Message {idx:08d}')
        os.makedirs(msg_dir, exist_ok=True)

        subject = ''
        try:
            subject = (msg.get_subject() or '').strip()
        except Exception:
            pass
        sender = ''
        try:
            sender = (msg.get_sender_name() or '').strip()
        except Exception:
            pass
        topic = ''
        try:
            topic = msg.get_conversation_topic() or ''
        except Exception:
            pass

        html_text = ''
        try:
            raw = msg.get_html_body()
            if raw:
                html_text = self._strip_mime_preamble(self._decode(raw))
        except Exception:
            pass
        if not html_text:
            try:
                raw = msg.get_plain_text_body()
                if raw:
                    plain = self._decode(raw)
                    esc = (plain.replace('&', '&amp;')
                                .replace('<', '&lt;')
                                .replace('>', '&gt;'))
                    html_text = f'<pre>{esc}</pre>'
            except Exception:
                pass
        if html_text:
            try:
                with open(os.path.join(msg_dir, 'Message.html'), 'w',
                          encoding='utf-8', errors='replace') as fh:
                    fh.write(html_text)
            except OSError:
                pass

        try:
            with open(os.path.join(msg_dir, 'OutlookHeaders.txt'), 'w',
                      encoding='utf-8', errors='replace') as fh:
                fh.write(f'Subject: {subject}\n')
                fh.write(f'Sender name: {sender}\n')
                if topic:
                    fh.write(f'Conversation topic: {topic}\n')
                try:
                    dt = msg.get_client_submit_time() or msg.get_delivery_time()
                    if dt:
                        fh.write(f'Client submit time: {dt.isoformat()}\n')
                except Exception:
                    pass
                try:
                    size = int(msg.get_size() or 0)
                    if size:
                        fh.write(f'Size: {size}\n')
                except Exception:
                    pass
                try:
                    if int(msg.get_number_of_attachments() or 0) > 0:
                        fh.write('Flags: Has attachments\n')
                except Exception:
                    pass
        except OSError:
            pass

        try:
            headers = msg.get_transport_headers()
            if headers:
                with open(os.path.join(msg_dir, 'InternetHeaders.txt'),
                          'wb') as fh:
                    fh.write(self._to_bytes(headers))
        except Exception:
            pass

        try:
            n_att = int(msg.get_number_of_attachments() or 0)
        except Exception:
            n_att = 0
        if n_att:
            att_dir = os.path.join(msg_dir, 'Attachments')
            os.makedirs(att_dir, exist_ok=True)
            for j in range(n_att):
                try:
                    att = msg.get_attachment(j)
                    fname = None
                    for name in ('get_name', 'name', 'get_filename',
                                 'filename', 'get_long_filename',
                                 'long_filename'):
                        try:
                            v = getattr(att, name)
                            val = v() if callable(v) else v
                            if val:
                                fname = self._safe(val, f'attachment_{j}')
                                break
                        except Exception:
                            continue
                    if not fname:
                        fname = f'attachment_{j}'
                    base, ext = os.path.splitext(fname)
                    target = os.path.join(att_dir, fname)
                    k = 1
                    while os.path.exists(target):
                        target = os.path.join(att_dir, f'{base}_{k}{ext}')
                        k += 1
                    data = b''
                    try:
                        size = int(att.get_size() or 0)
                        data = self._to_bytes(att.read_buffer(size))
                    except Exception:
                        for mname in ('read_buffer', 'get_data', 'read',
                                      'get_contents', 'get_buffer', 'read_data'):
                            try:
                                fn = getattr(att, mname)
                                data = self._to_bytes(
                                    fn() if callable(fn) else fn)
                                if data:
                                    break
                            except Exception:
                                continue
                    with open(target, 'wb') as fh:
                        fh.write(data)
                except Exception as e:
                    print(f'  ! attachment {j}: {e}')

# ----------------------------------------------------------------------
# On-demand body/attachment reader for direct mode
class PffBodyLoader:
    """Holds one open pypff handle; serves bodies and attachment bytes."""

    def __init__(self, ost_path):
        self.ost_path = ost_path
        self.pff = None

    def open(self):
        if self.pff is not None:
            return True
        try:
            self.pff, _effective = open_ost_locked_safe(self.ost_path, print)
            return True
        except OstLockedError as e:
            print(f'PffBodyLoader.open: {e}')
            self.pff = None
            return False
        except Exception as e:
            print(f'PffBodyLoader.open failed: {e}')
            self.pff = None
            return False

    def close(self):
        if self.pff is not None:
            try:
                self.pff.close()
            except Exception:
                pass
            self.pff = None

    @staticmethod
    def _decode(b):
        if b is None:
            return ''
        if isinstance(b, str):
            return b
        try:
            return b.decode('utf-8')
        except UnicodeDecodeError:
            return b.decode('latin-1', errors='replace')

    @staticmethod
    def _strip_preamble(text):
        if not text:
            return ''
        m = re.match(r'^.*?\r?\n\r?\n', text, re.DOTALL)
        if m and ':' in text[:m.end()] and '<' not in text[:m.end()]:
            return text[m.end():]
        return text

    def _navigate(self, folder_path, msg_idx):
        folder = self.pff.get_root_folder()
        if folder_path:
            for seg in folder_path.split('.'):
                if not seg:
                    continue
                folder = folder.get_sub_folder(int(seg))
        return folder.get_sub_message(int(msg_idx))

    def get_html(self, folder_path, msg_idx):
        if self.pff is None and not self.open():
            return '<p><i>Could not open OST/PST.</i></p>'
        try:
            msg = self._navigate(folder_path, msg_idx)
        except Exception as e:
            return f'<p><i>Cannot locate message: {e}</i></p>'
        try:
            raw = msg.get_html_body()
            if raw:
                return self._strip_preamble(self._decode(raw))
        except Exception:
            pass
        try:
            raw = msg.get_plain_text_body()
            if raw:
                plain = self._decode(raw)
                esc = (plain.replace('&', '&amp;')
                            .replace('<', '&lt;')
                            .replace('>', '&gt;'))
                return f'<pre>{esc}</pre>'
        except Exception:
            pass
        return '<p><i>No body content.</i></p>'

    def get_parts(self, folder_path, msg_idx, with_attachments=False):
        """Everything we can read from one message: html, text, headers and
        (optionally) the bytes of every attachment, in attachment order."""
        if self.pff is None and not self.open():
            raise RuntimeError('OST/PST not open')
        msg = self._navigate(folder_path, msg_idx)
        parts = {'html': '', 'text': '', 'headers': '', 'attachments': []}
        for key, getter in (('html', 'get_html_body'),
                            ('text', 'get_plain_text_body'),
                            ('headers', 'get_transport_headers')):
            try:
                raw = getattr(msg, getter)()
                if raw:
                    txt = self._decode(raw)
                    parts[key] = self._strip_preamble(txt) if key == 'html' else txt
            except Exception:
                pass
        if with_attachments:
            try:
                n = int(msg.get_number_of_attachments())
            except Exception:
                n = 0
            for j in range(n):
                try:
                    parts['attachments'].append(self._att_bytes(msg.get_attachment(j)))
                except Exception:
                    parts['attachments'].append(None)
        return parts

    def get_attachment_bytes(self, folder_path, msg_idx, att_idx):
        if self.pff is None and not self.open():
            raise RuntimeError('OST/PST not open')
        msg = self._navigate(folder_path, msg_idx)
        return self._att_bytes(msg.get_attachment(int(att_idx)))

    def _att_bytes(self, att):
        for takes_size in (True, False):
            try:
                data = att.read_buffer(att.get_size()) if takes_size else att.read_buffer()
                if data is not None:
                    if isinstance(data, str):
                        return data.encode('latin-1')
                    return bytes(data)
            except Exception:
                continue
        for name in ('get_data', 'read', 'get_contents', 'get_buffer', 'read_data'):
            try:
                fn = getattr(att, name)
                data = fn() if callable(fn) else fn
                if data is not None:
                    if isinstance(data, str):
                        return data.encode('latin-1')
                    return bytes(data)
            except Exception:
                continue
        return b''


# ----------------------------------------------------------------------
# Helpers for the message list
def human_size(n):
    """12345 -> '12.1 KB'. Empty string for 0 / None."""
    if not n:
        return ''
    n = float(n)
    for unit in ('B', 'KB', 'MB', 'GB'):
        if n < 1024:
            return f'{n:.0f} {unit}' if unit == 'B' else f'{n:.1f} {unit}'
        n /= 1024
    return f'{n:.1f} TB'


def format_date(iso):
    """'2024-05-01T10:30:00+00:00' -> '2024-05-01 10:30' (no parsing needed)."""
    if not iso:
        return ''
    if len(iso) >= 16 and iso[10] in 'T ':
        return iso[:10] + ' ' + iso[11:16]
    return iso[:16]


ROW_ROLE = Qt.UserRole + 5


class MessageTableModel(QAbstractTableModel):
    """Read-only model over plain tuples (id, subject, sender, date, size,
    has_att). Far lighter than a QStandardItemModel: no per-cell objects,
    and sorting uses the real values (size is a number, date is ISO text)."""

    HEADERS = ['Subject', 'Sender', 'Date', 'Size', 'Attachments']
    _SORT_KEYS = {
        0: lambda r: (r[1] or '').casefold(),
        1: lambda r: (r[2] or '').casefold(),
        2: lambda r: r[3] or '',
        3: lambda r: r[4] or 0,
        4: lambda r: r[5] or 0,
    }

    def __init__(self, parent=None):
        super().__init__(parent)
        self._rows = []
        self.attach_icon = QIcon()

    def set_attach_icon(self, icon):
        self.attach_icon = icon
        if self._rows:
            self.dataChanged.emit(self.index(0, 4),
                                  self.index(len(self._rows) - 1, 4),
                                  [Qt.DecorationRole])
        self.headerDataChanged.emit(Qt.Horizontal, 4, 4)

    def set_rows(self, rows):
        self.beginResetModel()
        self._rows = [tuple(r) for r in rows]
        self.endResetModel()

    def message_id(self, row):
        if 0 <= row < len(self._rows):
            return self._rows[row][0]
        return None

    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self._rows)

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.HEADERS)

    def headerData(self, section, orientation, role=Qt.DisplayRole):
        if orientation != Qt.Horizontal:
            return None
        if section == 4:                      # icon-only column
            if role == Qt.DecorationRole:
                return self.attach_icon
            if role == Qt.ToolTipRole:
                return 'Has attachments'
            return None
        if role == Qt.DisplayRole:
            return self.HEADERS[section]
        return None

    def data(self, index, role=Qt.DisplayRole):
        if not index.isValid():
            return None
        r = self._rows[index.row()]
        col = index.column()
        if role == Qt.DisplayRole:
            if col == 0:
                return r[1] or '(no subject)'
            if col == 1:
                return r[2] or ''
            if col == 2:
                return format_date(r[3])
            if col == 3:
                return human_size(r[4])
        elif role == Qt.DecorationRole and col == 4:
            return self.attach_icon if r[5] else None
        elif role == Qt.TextAlignmentRole and col == 3:
            return int(Qt.AlignRight | Qt.AlignVCenter)
        elif role == Qt.ToolTipRole:
            if col == 2:
                return nice_date(r[3]) or None
            if col in (0, 1):
                return (r[1] if col == 0 else r[2]) or None
        elif role == Qt.UserRole:
            return r[0]
        elif role == ROW_ROLE:
            return (r[2] or '', r[3] or '', r[1] or '', bool(r[5]))
        return None

    def sort(self, column, order=Qt.AscendingOrder):
        key = self._SORT_KEYS.get(column)
        if key is None or not self._rows:
            return
        persist = self.persistentIndexList()
        kept = [(self._rows[i.row()][0], i.column()) for i in persist]
        self.layoutAboutToBeChanged.emit()
        self._rows.sort(key=key, reverse=(order == Qt.DescendingOrder))
        pos = {r[0]: n for n, r in enumerate(self._rows)}
        self.changePersistentIndexList(
            persist, [self.index(pos[mid], col) for mid, col in kept])
        self.layoutChanged.emit()


# ----------------------------------------------------------------------
# Background reader: owns its own pypff handle so the UI never waits
class PffWorker(QThread):
    """Reads message bodies and attachment bytes off the UI thread.
    Only the newest body request is served; older ones are skipped, so
    holding an arrow key never builds a backlog."""
    body_ready = pyqtSignal(int, str)            # msg_id, html
    attachment_ready = pyqtSignal(str, str)      # target path, error ('' = ok)
    parts_ready = pyqtSignal(int, object)        # token, parts dict

    def __init__(self, ost_path, parent=None):
        super().__init__(parent)
        self.ost_path = ost_path
        self._q = queue.Queue()
        self._latest_body = None

    def request_body(self, msg_id, folder_path, msg_idx):
        self._latest_body = msg_id
        self._q.put(('body', msg_id, folder_path, msg_idx))

    def request_attachment(self, target, folder_path, msg_idx, att_idx):
        self._q.put(('att', target, folder_path, msg_idx, att_idx))

    def request_parts(self, token, folder_path, msg_idx, with_attachments=False):
        self._q.put(('parts', token, folder_path, msg_idx, with_attachments))

    def stop(self):
        self._q.put(None)
        self.wait(5000)

    def run(self):
        loader = PffBodyLoader(self.ost_path)
        try:
            while True:
                job = self._q.get()
                if job is None:
                    break
                if job[0] == 'body':
                    _, msg_id, folder_path, msg_idx = job
                    if msg_id != self._latest_body:
                        continue                     # superseded
                    try:
                        html = loader.get_html(folder_path, msg_idx)
                    except Exception as e:
                        html = f'<p><i>Could not read message: {e}</i></p>'
                    self.body_ready.emit(msg_id, html)
                elif job[0] == 'parts':
                    _, token, folder_path, msg_idx, with_att = job
                    try:
                        parts = loader.get_parts(folder_path, msg_idx, with_att)
                    except Exception as e:
                        parts = {'html': '', 'text': '', 'headers': '',
                                 'attachments': [], 'error': str(e)}
                    self.parts_ready.emit(token, parts)
                else:
                    _, target, folder_path, msg_idx, att_idx = job
                    try:
                        if not os.path.exists(target):
                            data = loader.get_attachment_bytes(
                                folder_path, msg_idx, att_idx)
                            os.makedirs(os.path.dirname(target), exist_ok=True)
                            part = target + '.part'
                            with open(part, 'wb') as fh:
                                fh.write(data)
                            os.replace(part, target)
                        self.attachment_ready.emit(target, '')
                    except Exception as e:
                        self.attachment_ready.emit(target, str(e))
        finally:
            loader.close()


# ----------------------------------------------------------------------
# Safer mail preview
class RemoteContentBlocker(QWebEngineUrlRequestInterceptor):
    """Blocks web requests (tracking pixels, remote images) unless allowed."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.allow_remote = False

    def interceptRequest(self, info):
        if (not self.allow_remote
                and info.requestUrl().scheme() in ('http', 'https', 'ftp')):
            info.block(True)


class MailPage(QWebEnginePage):
    """Clicked links open in the system browser instead of replacing the mail."""

    def acceptNavigationRequest(self, url, nav_type, is_main_frame):
        if nav_type == QWebEnginePage.NavigationTypeLinkClicked:
            if url.scheme() in ('http', 'https', 'mailto'):
                QDesktopServices.openUrl(url)
            return False
        return True


# setHtml() silently fails above ~2 MB, so larger bodies go through a file
LARGE_HTML_BYTES = 1500000

# ----------------------------------------------------------------------
# Look and feel: themes, stylesheet and icons (all drawn in code, so there
# are no image files to ship with the exe)
PALETTES = {
    'light': dict(
        bg='#f3f4f6', surface='#ffffff', alt='#f8f9fb', border='#e1e4ea',
        text='#1f2937', muted='#6b7280', accent='#2563eb',
        accent_hover='#1d4ed8', accent_text='#ffffff', hover='#eaeef5',
        sel='#dbe7ff', sel_text='#0f172a', header='#f3f4f6', card='#ffffff',
        scroll='#c5cad3', scroll_hover='#a3aab8', hl='#fde68a'),
    'dark': dict(
        bg='#16181d', surface='#1e2128', alt='#232730', border='#2f343f',
        text='#e5e7eb', muted='#9aa3b2', accent='#5b9dff',
        accent_hover='#7bb0ff', accent_text='#0b1220', hover='#2a2f3a',
        sel='#2b4a7d', sel_text='#ffffff', header='#1a1d23', card='#232730',
        scroll='#3a404c', scroll_hover='#505869', hl='#6b5200'),
}

QSS_TEMPLATE = """
QMainWindow, QDialog { background: @bg@; }
QWidget#Central, QWidget#Welcome { background: @bg@; }
QFrame#Panel { background: @surface@; border: 1px solid @border@; border-radius: 8px; }
QFrame#HeaderCard { background: @card@; border: none; border-bottom: 1px solid @border@;
                    border-top-left-radius: 8px; border-top-right-radius: 8px; }
QLabel#Muted { color: @muted@; }
QLabel#Subject { color: @text@; font-size: @subject_pt@pt; font-weight: bold; }
QLabel#WelcomeTitle { color: @text@; font-size: @title_pt@pt; font-weight: bold; }

QLabel#Avatar { background: @sel@; color: @accent@; border-radius: 14px;
                font-weight: bold; }
QLabel#Crumb { color: @muted@; padding: 3px 10px 0px 10px; }
QFrame#ViewBar { background: @header@; border: none; border-bottom: 1px solid @border@; }
QPushButton#seg { background: transparent; border: 1px solid transparent;
                  border-radius: 5px; padding: 0px 8px; color: @muted@; }
QPushButton#seg:hover { background: @hover@; }
QPushButton#seg:checked { background: @sel@; color: @sel_text@; }
QToolButton#cardbtn, QPushButton#cardbtn { background: @surface@; color: @text@;
    border: 1px solid @border@; border-radius: 5px; padding: 1px 8px; }
QToolButton#cardbtn:hover, QPushButton#cardbtn:hover { background: @hover@; }
QToolButton#cardbtn::menu-indicator { width: 0px; }

QSplitter#Sidebar { background: @bg@; border: 1px solid @border@; border-radius: 10px; }
QFrame#Rail { background: @surface@; border: 1px solid @border@; border-radius: 8px; }
QToolButton#linkbtn { background: transparent; border: none; border-radius: 4px;
                      color: @muted@; padding: 0px 4px; }
QToolButton#linkbtn:hover { color: @accent@; background: @hover@; }
QToolButton#railbtn { background: transparent; border: none; border-radius: 6px; padding: 5px; }
QToolButton#railbtn:hover { background: @hover@; }
QToolButton#railbtn:checked { background: @sel@; }
QPushButton#sechdr { background: transparent; border: none; border-bottom: 1px solid @border@;
                     border-radius: 0px; padding: 2px 8px; color: @muted@;
                     font-weight: bold; text-align: left; }
QPushButton#sechdr:hover { color: @text@; background: @hover@; }

QCheckBox { spacing: 8px; }
QCheckBox::indicator { width: 16px; height: 16px; border: 1px solid @muted@;
                       border-radius: 4px; background: @surface@; }
QCheckBox::indicator:hover { border-color: @accent@; }
QCheckBox::indicator:checked { background: @accent@; border-color: @accent@;
                               image: url(@check@); }

QToolBar { background: @surface@; border: none; border-bottom: 1px solid @border@;
           padding: 0px 4px; spacing: 1px; }
QToolButton { background: transparent; border: 1px solid transparent;
              border-radius: 5px; padding: 1px 6px; color: @text@; }
QToolButton:hover { background: @hover@; }
QToolButton:pressed { background: @sel@; }
QToolButton:disabled { color: @muted@; }

QMenuBar { background: @surface@; color: @text@; border-bottom: 1px solid @border@; }
QMenuBar::item { padding: 2px 8px; background: transparent; border-radius: 4px; }
QMenuBar::item:selected { background: @hover@; }
QMenu { background: @surface@; color: @text@; border: 1px solid @border@; padding: 4px; }
QMenu::item { padding: 4px 24px 4px 12px; border-radius: 4px; }
QMenu::item:selected { background: @sel@; color: @sel_text@; }
QMenu::item:disabled { color: @muted@; }
QMenu::separator { height: 1px; background: @border@; margin: 4px 8px; }

QLineEdit { background: @surface@; color: @text@; border: 1px solid @border@;
            border-radius: 6px; padding: 2px 8px;
            selection-background-color: @accent@; selection-color: @accent_text@; }
QLineEdit:focus { border: 1px solid @accent@; }

QPushButton { background: @surface@; color: @text@; border: 1px solid @border@;
              border-radius: 5px; padding: 2px 9px; }
QPushButton:hover { background: @hover@; }
QPushButton:disabled { color: @muted@; }
QPushButton#primary { background: @accent@; color: @accent_text@;
                      border: 1px solid @accent@; font-weight: 600; }
QPushButton#primary:hover { background: @accent_hover@; }
QPushButton#primary:disabled { background: @border@; border-color: @border@; color: @muted@; }
QPushButton#chip { background: @alt@; border: 1px solid @border@;
                   border-radius: 10px; padding: 1px 8px; }
QPushButton#chip:hover { border-color: @accent@; background: @hover@; }

QTreeView, QTableView, QTreeWidget, QListView {
    background: @surface@; alternate-background-color: @alt@; color: @text@;
    border: none; outline: 0; gridline-color: @border@; }
QTreeView::item, QTreeWidget::item { padding: 1px 2px; }
QTableView::item { padding: 0px 8px; border: none; }
QTableView::item:hover { background: @hover@; padding: 0px 8px; border: none; }
QTableView::item:selected { background: @sel@; color: @sel_text@;
                            padding: 0px 8px; border: none; }
QTreeView::item:hover, QTreeWidget::item:hover { background: @hover@; }
QTreeView::item:selected, QTreeWidget::item:selected {
    background: @sel@; color: @sel_text@; }
QHeaderView::section { background: @header@; color: @muted@; border: none;
                       border-bottom: 1px solid @border@; padding: 3px 6px;
                       font-weight: 600; }
QTableCornerButton::section { background: @header@; border: none; }

QSplitter::handle { background: @bg@; }
QSplitter::handle:horizontal { width: 3px; }
QSplitter::handle:vertical { height: 3px; }

QScrollBar:vertical { background: transparent; width: 12px; margin: 2px; }
QScrollBar::handle:vertical { background: @scroll@; border-radius: 4px; min-height: 28px; }
QScrollBar::handle:vertical:hover { background: @scroll_hover@; }
QScrollBar:horizontal { background: transparent; height: 12px; margin: 2px; }
QScrollBar::handle:horizontal { background: @scroll@; border-radius: 4px; min-width: 28px; }
QScrollBar::handle:horizontal:hover { background: @scroll_hover@; }
QScrollBar::add-line, QScrollBar::sub-line { height: 0; width: 0; }
QScrollBar::add-page, QScrollBar::sub-page { background: transparent; }

QStatusBar { background: @surface@; color: @muted@; border-top: 1px solid @border@; }
QStatusBar::item { border: none; }
QProgressBar { background: @border@; border: none; border-radius: 4px;
               max-height: 8px; min-height: 8px; }
QProgressBar::chunk { background: @accent@; border-radius: 4px; }

QDockWidget::title { background: @header@; padding: 4px 8px;
                     border-bottom: 1px solid @border@; }
QToolTip { background: @surface@; color: @text@; border: 1px solid @border@; padding: 4px; }
"""


def _check_icon_path(color):
    """Draws the tick used inside ticked checkboxes (generated at run time)."""
    folder = os.path.join(tempfile.gettempdir(), 'OSTMailViewer', 'icons')
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, 'check_%s.png' % color.lstrip('#'))
    if not os.path.exists(path):
        draw_icon('check', color, 32).save(path)
    return path.replace('\\', '/')


def build_qss(p, scale=1.0):
    vals = dict(p)
    vals['subject_pt'] = max(8, int(round(12 * scale)))
    vals['title_pt'] = max(10, int(round(21 * scale)))
    vals['check'] = _check_icon_path(p['accent_text'])
    return re.sub(r'@(\w+)@', lambda m: str(vals[m.group(1)]), QSS_TEMPLATE)


def apply_theme(app, name, scale=1.0):
    """Fusion style + palette (so native pieces follow the theme) + stylesheet."""
    p = PALETTES[name]
    if app.style().objectName().lower() != 'fusion':
        app.setStyle('Fusion')
    pal = QPalette()
    pal.setColor(QPalette.Window, QColor(p['bg']))
    pal.setColor(QPalette.WindowText, QColor(p['text']))
    pal.setColor(QPalette.Base, QColor(p['surface']))
    pal.setColor(QPalette.AlternateBase, QColor(p['alt']))
    pal.setColor(QPalette.Text, QColor(p['text']))
    pal.setColor(QPalette.Button, QColor(p['surface']))
    pal.setColor(QPalette.ButtonText, QColor(p['text']))
    pal.setColor(QPalette.BrightText, QColor('#ffffff'))
    pal.setColor(QPalette.Highlight, QColor(p['sel']))
    pal.setColor(QPalette.HighlightedText, QColor(p['sel_text']))
    pal.setColor(QPalette.ToolTipBase, QColor(p['surface']))
    pal.setColor(QPalette.ToolTipText, QColor(p['text']))
    pal.setColor(QPalette.Link, QColor(p['accent']))
    if hasattr(QPalette, 'PlaceholderText'):
        pal.setColor(QPalette.PlaceholderText, QColor(p['muted']))
    for role in (QPalette.WindowText, QPalette.Text, QPalette.ButtonText):
        pal.setColor(QPalette.Disabled, role, QColor(p['muted']))
    app.setPalette(pal)
    app.setStyleSheet(build_qss(p, scale))


def draw_icon(kind, color, size=64):
    """Simple line icons painted on a 64x64 grid."""
    pm = QPixmap(size, size)
    pm.fill(Qt.transparent)
    pt = QPainter(pm)
    pt.setRenderHint(QPainter.Antialiasing)
    pt.scale(size / 64.0, size / 64.0)
    pt.setPen(QPen(QColor(color), 4.5, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
    pt.setBrush(Qt.NoBrush)
    path = QPainterPath()

    def poly(*pts, close=False):
        path.moveTo(*pts[0])
        for x, y in pts[1:]:
            path.lineTo(x, y)
        if close:
            path.closeSubpath()

    if kind == 'folder':
        path.addRoundedRect(QRectF(8, 22, 48, 32), 5, 5)
        poly((8, 22), (8, 15), (24, 15), (30, 22))
    elif kind == 'inbox':
        path.addRoundedRect(QRectF(8, 36, 48, 18), 5, 5)
        poly((8, 36), (16, 14), (48, 14), (56, 36))
        poly((8, 36), (22, 36), (26, 43), (38, 43), (42, 36), (56, 36))
    elif kind == 'sent':
        poly((8, 30), (56, 10), (36, 54), (28, 36), close=True)
        poly((28, 36), (56, 10))
    elif kind == 'drafts':
        poly((10, 54), (14, 40), (42, 12), (52, 22), (24, 50), close=True)
        poly((36, 18), (46, 28))
    elif kind == 'trash':
        poly((12, 18), (52, 18))
        poly((24, 18), (24, 12), (40, 12), (40, 18))
        poly((16, 18), (19, 54), (45, 54), (48, 18))
        poly((28, 26), (28, 46))
        poly((36, 26), (36, 46))
    elif kind == 'mail':
        path.addRoundedRect(QRectF(8, 14, 48, 36), 6, 6)
        poly((8, 19), (32, 37), (56, 19))
    elif kind == 'attach':
        pt.translate(32, 32)
        pt.rotate(30)
        pt.translate(-32, -32)
        path.moveTo(44, 24)
        path.lineTo(44, 44)
        path.arcTo(QRectF(28, 36, 16, 16), 0, -180)
        path.lineTo(28, 20)
        path.arcTo(QRectF(28, 16, 8, 8), 180, -180)
        path.lineTo(36, 40)
    elif kind == 'doc':
        poly((16, 8), (38, 8), (50, 20), (50, 56), (16, 56), close=True)
        poly((38, 8), (38, 20), (50, 20))
        poly((24, 33), (42, 33))
        poly((24, 43), (42, 43))
    elif kind == 'image':
        path.addRoundedRect(QRectF(8, 12, 48, 40), 5, 5)
        path.addEllipse(QPointF(23, 26), 4, 4)
        poly((8, 44), (24, 30), (36, 42), (44, 34), (56, 46))
    elif kind == 'sidebar':
        path.addRoundedRect(QRectF(8, 12, 48, 40), 5, 5)
        poly((24, 12), (24, 52))
    elif kind == 'chev_down':
        poly((18, 26), (32, 40), (46, 26))
    elif kind == 'chev_right':
        poly((26, 18), (40, 32), (26, 46))
    elif kind == 'pane_bottom':
        path.addRoundedRect(QRectF(8, 10, 48, 44), 5, 5)
        poly((8, 34), (56, 34))
    elif kind == 'pane_right':
        path.addRoundedRect(QRectF(8, 10, 48, 44), 5, 5)
        poly((34, 10), (34, 54))
    elif kind == 'check':
        pt.setPen(QPen(QColor(color), 7, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
        poly((14, 34), (27, 46), (50, 18))
    elif kind == 'search':
        path.addEllipse(QPointF(28, 28), 16, 16)
        poly((40, 40), (54, 54))
    elif kind == 'download':
        poly((32, 10), (32, 38))
        poly((20, 27), (32, 39), (44, 27))
        poly((12, 46), (12, 54), (52, 54), (52, 46))
    elif kind == 'refresh':
        rect = QRectF(12, 12, 40, 40)
        path.arcMoveTo(rect, 40)
        path.arcTo(rect, 40, 270)
        poly((49, 7), (47.3, 19.1), (35, 17))
    elif kind == 'theme':
        path.addEllipse(QPointF(32, 32), 20, 20)
        pt.drawPath(path)
        pt.setBrush(QColor(color))
        pt.drawPie(QRectF(12, 12, 40, 40), 90 * 16, 180 * 16)
        pt.end()
        return pm
    pt.drawPath(path)
    pt.end()
    return pm


def make_icon(kind, color):
    return QIcon(draw_icon(kind, color))


def folder_kind(name, depth):
    """Pick an icon for a folder from its name."""
    n = (name or '').casefold()
    if depth == 0:
        return 'mail'
    if n.startswith('inbox'):
        return 'inbox'
    if 'sent' in n:
        return 'sent'
    if 'draft' in n:
        return 'drafts'
    if 'deleted' in n or 'trash' in n or 'recycle' in n or n == 'bin':
        return 'trash'
    return 'folder'


def nice_date(iso):
    """'2024-05-01T10:30:00' -> 'Wed 01 May 2024, 10:30'."""
    if not iso:
        return ''
    try:
        return datetime.datetime.fromisoformat(iso).strftime('%a %d %b %Y, %H:%M')
    except ValueError:
        return format_date(iso)



# ----------------------------------------------------------------------
# Helpers: dates, names, text
def friendly_date(iso):
    """'Today 10:30', 'Yesterday', 'Mon', '12 Mar', '12 Mar 2024'."""
    if not iso:
        return ''
    try:
        dt = datetime.datetime.fromisoformat(iso)
    except ValueError:
        return format_date(iso)
    dt = dt.replace(tzinfo=None)               # shown as stored in the file
    now = datetime.datetime.now()
    days = (now.date() - dt.date()).days
    if days == 0:
        return 'Today ' + dt.strftime('%H:%M')
    if days == 1:
        return 'Yesterday'
    if 1 < days < 7:
        return dt.strftime('%a')
    if dt.year == now.year:
        return dt.strftime('%d %b').lstrip('0')
    return dt.strftime('%d %b %Y').lstrip('0')


def initials(name, email_addr):
    parts = [w for w in re.split(r'[\s._@-]+', (name or '').strip())
             if w and w[0].isalnum()]
    if len(parts) >= 2:
        return (parts[0][0] + parts[1][0]).upper()
    if parts:
        return parts[0][:2].upper()
    return ((email_addr or '').strip()[:1] or '?').upper()


def safe_filename(name, fallback='file', maxlen=90):
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', name or '').strip(' .')
    return cleaned[:maxlen].rstrip(' .') or fallback


def unique_path(folder, name):
    base, ext = os.path.splitext(name)
    path = os.path.join(folder, name)
    n = 1
    while os.path.exists(path):
        path = os.path.join(folder, f'{base} ({n}){ext}')
        n += 1
    return path


TEXT_EXTS = {'.txt', '.log', '.csv', '.json', '.xml', '.ini', '.cfg', '.md',
             '.eml', '.vcf', '.ics', '.yml', '.yaml', '.tsv'}
IMAGE_EXTS = {'.png', '.jpg', '.jpeg', '.gif', '.bmp', '.webp'}


def text_from_html(html):
    doc = QTextDocument()
    doc.setHtml(html or '')
    return doc.toPlainText()


def split_addresses(raw):
    return [a.strip() for a in re.split(r'[;,]+', raw or '') if a.strip()]


def message_text(parts):
    return parts.get('text') or text_from_html(parts.get('html', ''))


def build_eml(row, parts, attachments):
    """Rebuild a standard .eml from what we can read of the message.
    (Outlook files do not keep the original raw email, so this is a faithful
    rebuild, not a byte-for-byte copy.)"""
    msg = EmailMessage()
    msg['Subject'] = row.get('subject') or ''
    name = (row.get('sender_name') or '').strip()
    addr = (row.get('sender_email') or '').strip()
    if addr:
        msg['From'] = formataddr((name, addr)) if name and name != addr else addr
    elif name:
        msg['From'] = name

    raw_headers = {}
    if parts.get('headers'):
        try:
            hdr = message_from_string(parts['headers'])
            for key in ('To', 'Cc', 'Message-ID', 'Reply-To',
                        'In-Reply-To', 'References'):
                if hdr.get(key):
                    raw_headers[key] = ' '.join(str(hdr.get(key)).split())
        except Exception:
            raw_headers = {}
    for key, db_key in (('To', 'to_emails'), ('Cc', 'cc_emails')):
        try:
            value = raw_headers.get(key) or ', '.join(split_addresses(row.get(db_key)))
            if value:
                msg[key] = value
        except Exception:
            pass
    for key in ('Message-ID', 'Reply-To', 'In-Reply-To', 'References'):
        if raw_headers.get(key):
            try:
                msg[key] = raw_headers[key]
            except Exception:
                pass
    if row.get('date_utc'):
        try:
            dt = datetime.datetime.fromisoformat(row['date_utc'])
            if dt.tzinfo is None:
                dt = dt.replace(tzinfo=datetime.timezone.utc)
            msg['Date'] = format_datetime(dt)
        except Exception:
            pass
    msg['X-Exported-By'] = f'OST/PST Mail Viewer {APP_VERSION} (rebuilt from the Outlook file)'

    text = message_text(parts)
    html_body = parts.get('html') or ''
    if html_body:
        msg.set_content(text or '(see HTML version)')
        msg.add_alternative(html_body, subtype='html')
    else:
        msg.set_content(text or '')
    for fname, data in attachments:
        ctype = mimetypes.guess_type(fname)[0] or 'application/octet-stream'
        maintype, subtype = ctype.split('/', 1)
        msg.add_attachment(data, maintype=maintype, subtype=subtype,
                           filename=fname)
    return msg.as_bytes()


def pdf_document(row, parts):
    """HTML used to print a message to PDF: a small header block + the body."""
    def esc(v):
        return html_escape(v or '')
    sender = row.get('sender_name') or ''
    if row.get('sender_email'):
        sender = f'{sender} <{row["sender_email"]}>'.strip()
    rows = [('From', sender), ('To', row.get('to_emails')),
            ('Cc', row.get('cc_emails')), ('Date', nice_date(row.get('date_utc')))]
    table = ''.join(
        f'<tr><td style="color:#666;padding-right:12px;vertical-align:top">{k}</td>'
        f'<td>{esc(v)}</td></tr>' for k, v in rows if v)
    head = ('<div style="font-family:Segoe UI,Arial,sans-serif;border-bottom:1px solid #bbb;'
            'padding-bottom:8px;margin-bottom:14px">'
            f'<h2 style="margin:0 0 6px">{esc(row.get("subject") or "(no subject)")}</h2>'
            f'<table style="font-size:12px;color:#222">{table}</table></div>')
    if parts.get('html'):
        body = parts['html']
    else:
        body = ('<pre style="white-space:pre-wrap;font-family:Consolas,monospace">'
                + esc(message_text(parts)) + '</pre>')
    return '<!DOCTYPE html><meta charset="utf-8">' + head + body


def read_parts_extracted(row, with_attachments, db):
    """Same shape as PffBodyLoader.get_parts, but from an extracted folder."""
    def read(path):
        try:
            with open(path, 'r', encoding='utf-8', errors='replace') as fh:
                return fh.read()
        except OSError:
            return ''
    parts = {'html': '', 'text': '', 'headers': '', 'attachments': []}
    base = ''
    for key in ('outlook_headers_path', 'internet_headers_path', 'message_html_path'):
        if row.get(key):
            base = os.path.dirname(row[key])
            break
    parts['base_dir'] = base
    if row.get('message_html_path') and os.path.exists(row['message_html_path']):
        parts['html'] = read(row['message_html_path'])
    if base:
        parts['text'] = read(os.path.join(base, 'Message.txt'))
        parts['headers'] = (read(os.path.join(base, 'InternetHeaders.txt'))
                            or read(os.path.join(base, 'OutlookHeaders.txt')))
    if with_attachments:
        for att in db.get_attachments_for_message(row['id']):
            try:
                with open(att['filepath'], 'rb') as fh:
                    parts['attachments'].append(fh.read())
            except OSError:
                parts['attachments'].append(None)
    return parts


def load_html_into(view, html, key=0, base_dir=None):
    """Show HTML in a web view. setHtml() cannot take more than ~2 MB, so big
    bodies are written to a temp file and loaded from there."""
    if len(html.encode('utf-8', errors='replace')) <= LARGE_HTML_BYTES:
        base = QUrl.fromLocalFile(base_dir + os.sep) if base_dir else QUrl()
        view.setHtml(html, base)
        return
    folder = os.path.join(tempfile.gettempdir(), 'OSTMailViewer', 'preview')
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, f'preview_{key}.html')
    head = '<meta charset="utf-8">'
    if base_dir:
        head += f'<base href="{QUrl.fromLocalFile(base_dir + os.sep).toString()}">'
    with open(path, 'w', encoding='utf-8', errors='replace') as fh:
        fh.write(head + html)
    view.load(QUrl.fromLocalFile(path))


def make_mail_view(parent=None):
    """A web view that is safe for mail: no scripts, plugins or popups."""
    view = QWebEngineView(parent)
    page = MailPage(view)
    page.setBackgroundColor(QColor('#ffffff'))          # mails expect white
    view.setPage(page)
    st = page.settings()
    st.setAttribute(QWebEngineSettings.JavascriptEnabled, False)
    st.setAttribute(QWebEngineSettings.PluginsEnabled, False)
    st.setAttribute(QWebEngineSettings.JavascriptCanOpenWindows, False)
    st.setAttribute(QWebEngineSettings.LocalContentCanAccessRemoteUrls, False)
    return view


class ElidedLabel(QLabel):
    """One-line label that cuts long text with '...' instead of forcing the
    window wider (the full text is in the tooltip)."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        self.setTextFormat(Qt.PlainText)
        self.setTextInteractionFlags(Qt.NoTextInteraction)

    def setText(self, text):
        super().setText(text)
        self.setToolTip(text)

    def minimumSizeHint(self):
        return QSize(0, super().minimumSizeHint().height())

    def paintEvent(self, ev):
        p = QPainter(self)
        p.setFont(self.font())
        p.setPen(self.palette().color(QPalette.WindowText))
        p.drawText(self.rect(), Qt.AlignLeft | Qt.AlignVCenter,
                   self.fontMetrics().elidedText(self.text(), Qt.ElideRight,
                                                 max(self.width(), 1)))

# ----------------------------------------------------------------------
# Message list painting: two-line rows and search highlight
def draw_text_highlight(painter, rect, text, term, fm, color, hl_color):
    elided = fm.elidedText(text, Qt.ElideRight, max(rect.width(), 1))
    if term:
        low, needle, pos = elided.lower(), term.lower(), 0
        while needle:
            i = low.find(needle, pos)
            if i < 0:
                break
            x = rect.left() + fm.horizontalAdvance(elided[:i])
            w = fm.horizontalAdvance(elided[i:i + len(needle)])
            painter.fillRect(QRect(x, rect.top() + 2, w, rect.height() - 4), hl_color)
            pos = i + len(needle)
    painter.setPen(color)
    painter.drawText(rect, Qt.AlignLeft | Qt.AlignVCenter, elided)


class MessageDelegate(QStyledItemDelegate):
    """mode 'two': sender + date on line 1, subject on line 2 (column 0 only).
    mode 'cols': normal columns, but matches of the search text are marked."""

    def __init__(self, get_palette, parent=None):
        super().__init__(parent)
        self.get_palette = get_palette
        self.mode = 'two'
        self.term = ''
        self.attach_icon = QIcon()

    def sizeHint(self, option, index):
        h = option.fontMetrics.height()
        return QSize(100, int(h * (2.4 if self.mode == 'two' else 1.55)))

    def _background(self, painter, option, index):
        opt = QStyleOptionViewItem(option)
        self.initStyleOption(opt, index)
        opt.text = ''
        opt.icon = QIcon()
        widget = option.widget
        style = widget.style() if widget else QApplication.style()
        style.drawControl(QStyle.CE_ItemViewItem, opt, painter, widget)
        return opt

    def paint(self, painter, option, index):
        col = index.column()
        if self.mode == 'two' and col == 0:
            self._paint_two(painter, option, index)
        elif self.mode == 'cols' and self.term and col in (0, 1):
            self._paint_cell(painter, option, index)
        else:
            super().paint(painter, option, index)

    def _colors(self, option):
        pal = self.get_palette()
        selected = bool(option.state & QStyle.State_Selected)
        main = option.palette.color(QPalette.HighlightedText if selected else QPalette.Text)
        muted = main if selected else QColor(pal['muted'])
        return main, muted, QColor(pal['hl'])

    def _paint_cell(self, painter, option, index):
        self._background(painter, option, index)
        main, _muted, hl = self._colors(option)
        painter.save()
        painter.setFont(option.font)
        rect = option.rect.adjusted(8, 0, -8, 0)
        draw_text_highlight(painter, rect, index.data(Qt.DisplayRole) or '',
                            self.term, option.fontMetrics, main, hl)
        painter.restore()

    def _paint_two(self, painter, option, index):
        self._background(painter, option, index)
        sender, date_iso, subject, has_att = index.data(ROW_ROLE) or ('', '', '', False)
        main, muted, hl = self._colors(option)
        painter.save()
        fm = option.fontMetrics
        r = option.rect.adjusted(10, 0, -10, 0)
        line_h = fm.height()
        top = r.top() + (r.height() - 2 * line_h - 1) // 2
        line1 = QRect(r.left(), top, r.width(), line_h)
        line2 = QRect(r.left(), top + line_h + 1, r.width(), line_h)

        date_txt = friendly_date(date_iso)
        date_w = fm.horizontalAdvance(date_txt)
        painter.setFont(option.font)
        painter.setPen(muted)
        painter.drawText(QRect(line1.right() - date_w, line1.top(), date_w, line_h),
                         Qt.AlignRight | Qt.AlignVCenter, date_txt)

        bold = QFont(option.font)
        bold.setBold(True)
        bfm = QFontMetrics(bold)
        icon_w = 20 if has_att else 0
        sender_rect = QRect(line1.left(), line1.top(),
                            line1.width() - date_w - 12 - icon_w, line_h)
        painter.setFont(bold)
        draw_text_highlight(painter, sender_rect, sender or '(unknown sender)',
                            self.term, bfm, main, hl)
        if has_att and not self.attach_icon.isNull():
            shown = min(bfm.horizontalAdvance(sender or '(unknown sender)'),
                        sender_rect.width())
            self.attach_icon.paint(painter, QRect(line1.left() + shown + 4,
                                                  line1.top() + (line_h - 14) // 2, 14, 14))
        painter.setFont(option.font)
        draw_text_highlight(painter, line2, subject or '(no subject)',
                            self.term, fm, main if subject else muted, hl)
        painter.restore()


# ----------------------------------------------------------------------
# Saving messages: .eml, PDF, attachments (one message or many)
class Exporter(QObject):
    done = pyqtSignal(int, int, str)          # saved, failed, folder

    def __init__(self, win, kind, msg_ids, target, single=False):
        super().__init__(win)
        self.win, self.kind, self.target, self.single = win, kind, target, single
        self.ids = list(msg_ids)
        self.total = len(self.ids)
        self.ok = self.bad = self.files = 0
        self.cancelled = False
        self.dlg = None
        self._page = None
        self._pdf_path = ''
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.timeout.connect(self._pdf_timeout)

    def start(self):
        if self.total > 1:
            self.dlg = QProgressDialog('Saving...', 'Cancel', 0, self.total, self.win)
            self.dlg.setWindowModality(Qt.WindowModal)
            self.dlg.setMinimumDuration(0)
            self.dlg.canceled.connect(self._cancel)
        self._next()

    def _cancel(self):
        self.cancelled = True

    def _advance(self, ok):
        if ok:
            self.ok += 1
        else:
            self.bad += 1
        QTimer.singleShot(0, self._next)

    def _finish(self):
        if self.dlg:
            self.dlg.close()
        folder = self.target if os.path.isdir(self.target) else os.path.dirname(self.target)
        self.done.emit(self.ok, self.bad, folder)

    def _next(self):
        if self.cancelled or not self.ids:
            self._finish()
            return
        if self.dlg:
            self.dlg.setValue(self.ok + self.bad)
            self.dlg.setLabelText(f'Saving {self.ok + self.bad + 1} of {self.total}...')
        row = self.win.db.get_message_by_id(self.ids.pop(0))
        if not row:
            self._advance(False)
            return
        self.win.get_parts_async(
            row, lambda parts, r=row: self._on_parts(r, parts),
            with_att=(self.kind != 'pdf'))

    def _on_parts(self, row, parts):
        if parts.get('error'):
            self._advance(False)
            return
        try:
            if self.kind == 'pdf':
                self._start_pdf(row, parts)
                return
            atts = self.win.db.get_attachments_for_message(row['id'])
            blobs = parts.get('attachments') or []
            items = [(a['filename'] or f'attachment{i + 1}', blobs[i])
                     for i, a in enumerate(atts)
                     if i < len(blobs) and blobs[i] is not None]
            if self.kind == 'eml':
                data = build_eml(row, parts, items)
                if self.single:
                    path = self.target
                else:
                    stamp = (row.get('date_utc') or '')[:10]
                    name = safe_filename(f"{stamp} {row.get('subject') or 'message'}")
                    path = unique_path(self.target, name + '.eml')
                with open(path, 'wb') as fh:
                    fh.write(data)
            else:                                   # attachments
                folder = self.target
                if not self.single:
                    folder = os.path.join(self.target, safe_filename(
                        f"{row['id']} {row.get('subject') or 'message'}"))
                if items:
                    os.makedirs(folder, exist_ok=True)
                for fname, data in items:
                    with open(unique_path(folder, safe_filename(fname, 'attachment')), 'wb') as fh:
                        fh.write(data)
                    self.files += 1
            self._advance(True)
        except Exception as e:
            print(f'export failed for message {row.get("id")}: {e}')
            self._advance(False)

    # ---- PDF (printed by the web engine) ----
    def _start_pdf(self, row, parts):
        if self.single:
            path = self.target
        else:
            stamp = (row.get('date_utc') or '')[:10]
            name = safe_filename(f"{stamp} {row.get('subject') or 'message'}")
            path = unique_path(self.target, name + '.pdf')
        self._pdf_path = path
        page = MailPage(self)
        page.setBackgroundColor(QColor('#ffffff'))
        st = page.settings()
        st.setAttribute(QWebEngineSettings.JavascriptEnabled, False)
        st.setAttribute(QWebEngineSettings.PluginsEnabled, False)
        page.loadFinished.connect(lambda ok, pg=page: self._printed(pg, ok))
        page.pdfPrintingFinished.connect(self._pdf_finished)
        self._page = page
        self._timer.start(90000)
        load_html_into(_PageAdapter(page), pdf_document(row, parts),
                       key=f'pdf_{row["id"]}', base_dir=parts.get('base_dir') or None)

    def _printed(self, page, ok):
        if page is not self._page:
            return
        if not ok:
            self._pdf_cleanup(False)
            return
        layout = QPageLayout(QPageSize(QPageSize.A4), QPageLayout.Portrait,
                             QMarginsF(15, 15, 15, 15), QPageLayout.Millimeter)
        page.printToPdf(self._pdf_path, layout)

    def _pdf_finished(self, path, ok):
        if path == self._pdf_path:
            self._pdf_cleanup(ok)

    def _pdf_timeout(self):
        self._pdf_cleanup(False)

    def _pdf_cleanup(self, ok):
        self._timer.stop()
        page, self._page = self._page, None
        if page is None:
            return
        page.deleteLater()
        self._advance(ok)


class _PageAdapter:
    """Lets load_html_into() work with a bare QWebEnginePage."""

    def __init__(self, page):
        self.page = page

    def setHtml(self, html, base):
        self.page.setHtml(html, base)

    def load(self, url):
        self.page.load(url)


class MessageWindow(QWidget):
    """A message in its own window (compare two mails side by side)."""

    def __init__(self, parent, row):
        super().__init__(parent, Qt.Window)
        self.setAttribute(Qt.WA_DeleteOnClose)
        subject = (row.get('subject') or '').strip() or '(no subject)'
        self.setWindowTitle(subject)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        card = QFrame()
        card.setObjectName('HeaderCard')
        cl = QVBoxLayout(card)
        cl.setContentsMargins(16, 12, 16, 10)
        title = QLabel(subject)
        title.setObjectName('Subject')
        title.setTextFormat(Qt.PlainText)
        title.setWordWrap(True)
        title.setTextInteractionFlags(Qt.TextSelectableByMouse)
        cl.addWidget(title)
        sender = row.get('sender_name') or ''
        if row.get('sender_email'):
            sender = f'{sender} <{row["sender_email"]}>'.strip()
        for label, value in (('From', sender), ('To', row.get('to_emails')),
                             ('Cc', row.get('cc_emails')),
                             ('Date', nice_date(row.get('date_utc')))):
            if value:
                meta = QLabel(f'{label}:  {value}')
                meta.setObjectName('Muted')
                meta.setTextFormat(Qt.PlainText)
                meta.setWordWrap(True)
                meta.setTextInteractionFlags(Qt.TextSelectableByMouse)
                cl.addWidget(meta)
        lay.addWidget(card)
        self.view = make_mail_view(self)
        lay.addWidget(self.view, 1)
        self.resize(920, 720)
        self.key = f'win_{row["id"]}_{id(self)}'

    def set_parts(self, parts):
        if parts.get('error'):
            html = f'<p><i>Could not read message: {html_escape(parts["error"])}</i></p>'
        elif parts.get('html'):
            html = parts['html']
        else:
            html = ('<pre style="white-space:pre-wrap;font-family:Consolas,monospace">'
                    + html_escape(message_text(parts) or '(no body)') + '</pre>')
        load_html_into(self.view, html, self.key, parts.get('base_dir') or None)

# ----------------------------------------------------------------------
# Main Window
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.db = None
        self.current_folder_id = None
        self.current_message_id = None
        self.root_path = None
        self.source_ost = None
        self.mode = 'extracted'
        self.pff_worker = None
        self._body_cache = OrderedDict()
        self.current_row = None
        self.view_mode = 'message'
        self.file_view = None
        self.list_layout = 'two'
        self.pane_bottom = True
        self.hide_empty = False
        self.col_visible = {1: True, 2: True, 3: True, 4: True}
        self._folder_counts = {}
        self._parts_cache = OrderedDict()
        self._callbacks = {}
        self._tok = itertools.count(1)
        self._att_intent = {}
        self._preview_target = None
        self._msg_windows = []
        self._exporter = None
        self._empty_text = ''
        self.scale = SCALE_FACTOR
        self.icons = {}
        self._hdr_state = None
        self.theme_name = self._initial_theme()
        self.init_ui()
        self.load_settings()

    SORT_CHOICES = [('Newest first', 2, 1), ('Oldest first', 2, 0),
                    ('Sender A-Z', 1, 0), ('Subject A-Z', 0, 0),
                    ('Largest first', 3, 1)]

    def init_ui(self):
        self.setWindowTitle('OST Mail Viewer')
        self.setGeometry(100, 100, 1400, 900)

        # ---------------- Toolbar ----------------
        self.toolbar = QToolBar('Main')
        self.toolbar.setObjectName('MainToolBar')
        self.toolbar.setMovable(False)
        self.toolbar.setFloatable(False)
        self.toolbar.setIconSize(QSize(16, 16))
        self.toolbar.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self.addToolBar(Qt.TopToolBarArea, self.toolbar)

        self.act_open_direct = QAction('Open OST/PST', self)
        self.act_open_direct.setToolTip('Browse an OST/PST in place (metadata only)')
        self.act_open_direct.triggered.connect(self.open_ost_direct)
        if not HAS_PYPFF:
            self.act_open_direct.setEnabled(False)
            self.act_open_direct.setToolTip('pypff not installed')
        self.act_open_folder = QAction('Open extracted folder', self)
        self.act_open_folder.setToolTip('Open an already-extracted pffexport output folder')
        self.act_open_folder.triggered.connect(self.select_root_folder)
        self.act_extract = QAction('Extract...', self)
        self.act_extract.setToolTip('Extract to disk with pypff or pffexport')
        self.act_extract.triggered.connect(self.open_extract_dialog)
        self.act_rescan = QAction('Rescan', self)
        self.act_rescan.setToolTip('Re-read the mailbox and rebuild the index (F5)')
        self.act_rescan.triggered.connect(self.rescan)
        self.act_theme = QAction('Dark mode', self)
        self.act_theme.setShortcut('Ctrl+T')
        self.act_theme.triggered.connect(self.toggle_theme)
        self.act_pane = QAction('', self)
        self.act_pane.triggered.connect(self.toggle_pane)
        self.act_zoom_out = QAction('A\u2212', self)
        self.act_zoom_out.setToolTip('Smaller text')
        self.act_zoom_out.triggered.connect(lambda: self.change_scale(0.9))
        self.act_zoom_in = QAction('A+', self)
        self.act_zoom_in.setToolTip('Larger text')
        self.act_zoom_in.triggered.connect(lambda: self.change_scale(1.1))

        self.act_sidebar = QAction('', self)
        self.act_sidebar.setCheckable(True)
        self.act_sidebar.setChecked(True)
        self.act_sidebar.setShortcut('Ctrl+B')
        self.act_sidebar.setToolTip('Show or hide the sidebar (Ctrl+B)')
        self.act_sidebar.triggered.connect(
            lambda checked: self.set_sidebar_collapsed(not checked))

        self.toolbar.addAction(self.act_sidebar)
        self.toolbar.addSeparator()
        for act in (self.act_open_direct, self.act_open_folder, self.act_extract):
            self.toolbar.addAction(act)
        self.toolbar.addSeparator()
        self.toolbar.addAction(self.act_rescan)
        spacer = QWidget()
        spacer.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
        self.toolbar.addWidget(spacer)
        self.toolbar.addAction(self.act_pane)
        self.toolbar.addAction(self.act_zoom_out)
        self.toolbar.addAction(self.act_zoom_in)
        self.toolbar.addAction(self.act_theme)

        # shared message actions (menu, right-click menu, shortcuts)
        self.act_open_window = QAction('Open in new window', self)
        self.act_open_window.triggered.connect(lambda: self.open_in_window())
        self.act_save_eml = QAction('Save as .eml...', self)
        self.act_save_eml.setShortcut('Ctrl+S')
        self.act_save_eml.triggered.connect(lambda: self.save_selected('eml'))
        self.act_save_pdf = QAction('Save as PDF...', self)
        self.act_save_pdf.setShortcut('Ctrl+P')
        self.act_save_pdf.triggered.connect(lambda: self.save_selected('pdf'))
        self.act_save_atts = QAction('Save all attachments...', self)
        self.act_save_atts.triggered.connect(lambda: self.save_selected('att'))
        self.act_copy_sender = QAction('Copy sender', self)
        self.act_copy_sender.triggered.connect(self.copy_sender)
        self.act_copy_subject = QAction('Copy subject', self)
        self.act_copy_subject.triggered.connect(self.copy_subject)

        # ---------------- Central area ----------------
        main_widget = QWidget()
        main_widget.setObjectName('Central')
        self.setCentralWidget(main_widget)
        main_layout = QHBoxLayout(main_widget)
        main_layout.setContentsMargins(4, 3, 4, 3)
        main_layout.setSpacing(3)

        # icon rail, shown only while the sidebar is hidden
        self.sidebar_collapsed = False
        self._peek_mode = None
        self._sidebar_width = 300
        self.rail = QFrame()
        self.rail.setObjectName('Rail')
        self.rail.setFixedWidth(40)
        rl = QVBoxLayout(self.rail)
        rl.setContentsMargins(4, 4, 4, 4)
        rl.setSpacing(4)
        self.rail_btns = {}
        for key, tip in (('folders', 'Folders'), ('files', 'Message files')):
            b = QToolButton()
            b.setObjectName('railbtn')
            b.setCheckable(True)
            b.setIconSize(QSize(20, 20))
            b.setToolTip(tip + ' (click to peek, Ctrl+B to keep the sidebar open)')
            b.clicked.connect(lambda _c=False, k=key: self._peek(k))
            rl.addWidget(b)
            self.rail_btns[key] = b
        rl.addStretch(1)
        self.rail.hide()
        main_layout.addWidget(self.rail)

        self.h_splitter = QSplitter(Qt.Horizontal)
        self.h_splitter.setChildrenCollapsible(False)

        # ----- left: folder tree + message files -----
        self.left_splitter = QSplitter(Qt.Vertical)
        self.left_splitter.setObjectName('Sidebar')
        self.left_splitter.setAttribute(Qt.WA_StyledBackground, True)
        self.left_splitter.setChildrenCollapsible(False)

        self.folder_tree = QTreeView()
        self.folder_tree.setHeaderHidden(True)
        self.folder_tree.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.folder_tree.setIconSize(QSize(18, 18))
        self.folder_tree.setIndentation(16)
        self.folder_tree.setContextMenuPolicy(Qt.CustomContextMenu)
        self.folder_tree.customContextMenuRequested.connect(self.folder_context_menu)
        self.folders_panel = self._section('FOLDERS', self.folder_tree, 'folders')
        self.left_splitter.addWidget(self.folders_panel)

        self.msg_folder_view = QTreeWidget()
        self.msg_folder_view.setHeaderLabels(['Name', 'Size'])
        self.msg_folder_view.setIndentation(12)
        self.msg_folder_view.setIconSize(QSize(16, 16))
        self.msg_folder_view.setRootIsDecorated(False)
        self.msg_folder_view.header().setStretchLastSection(False)
        self.msg_folder_view.header().setSectionResizeMode(0, QHeaderView.Stretch)
        self.msg_folder_view.header().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.msg_folder_view.setContextMenuPolicy(Qt.CustomContextMenu)
        self.msg_folder_view.customContextMenuRequested.connect(self.msg_folder_context_menu)
        self.msg_folder_view.itemDoubleClicked.connect(self.open_msg_folder_item)
        self.msg_folder_view.currentItemChanged.connect(self.on_subfile_selected)
        self.files_panel = self._section('MESSAGE FILES', self.msg_folder_view, 'files')
        self.left_splitter.addWidget(self.files_panel)
        self.left_splitter.setMinimumWidth(150)
        self.left_splitter.setSizes([380, 320])
        self.h_splitter.addWidget(self.left_splitter)

        # ----- right: message list + preview -----
        self.right_splitter = QSplitter(Qt.Vertical)
        self.right_splitter.setChildrenCollapsible(False)

        list_panel = QFrame()
        list_panel.setObjectName('Panel')
        list_layout = QVBoxLayout(list_panel)
        list_layout.setContentsMargins(1, 1, 1, 1)
        list_layout.setSpacing(0)

        self.crumb = QLabel('')
        self.crumb.setObjectName('Crumb')
        self.crumb.setTextFormat(Qt.PlainText)
        list_layout.addWidget(self.crumb)

        search_row = QWidget()
        self._search_row = search_row
        search_row.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Fixed)
        search_row.installEventFilter(self)
        search_layout = QHBoxLayout(search_row)
        search_layout.setContentsMargins(8, 3, 8, 4)
        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText('Search subject or sender in this folder  (Ctrl+F)')
        self.search_input.setClearButtonEnabled(True)
        self._search_icon_action = self.search_input.addAction(
            QIcon(), QLineEdit.LeadingPosition)
        self._search_timer = QTimer(self)
        self._search_timer.setSingleShot(True)
        self._search_timer.setInterval(250)
        self._search_timer.timeout.connect(self.on_search)
        self.search_input.textChanged.connect(lambda _t: self._search_timer.start())
        search_layout.addWidget(self.search_input, 1)
        self.search_count = QLabel('')
        self.search_count.setObjectName('Muted')
        search_layout.addWidget(self.search_count)
        self.sort_combo = QComboBox()
        for label, _c, _o in self.SORT_CHOICES:
            self.sort_combo.addItem(label)
        self.sort_combo.currentIndexChanged.connect(self.on_sort_combo)
        search_layout.addWidget(self.sort_combo)
        self.attach_check = QCheckBox('Only with attachments')
        self.attach_check.stateChanged.connect(self.on_search)
        search_layout.addWidget(self.attach_check)
        list_layout.addWidget(search_row)

        self.message_table = QTableView()
        self.message_table.setSortingEnabled(True)
        self.message_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.message_table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.message_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.message_table.setAlternatingRowColors(True)
        self.message_table.setShowGrid(False)
        self.message_table.setWordWrap(False)
        self.message_table.setIconSize(QSize(16, 16))
        self.message_table.verticalHeader().setVisible(False)
        self.message_table.verticalHeader().setSectionResizeMode(QHeaderView.Fixed)
        self.message_table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.message_table.customContextMenuRequested.connect(self.message_context_menu)
        self.message_table.doubleClicked.connect(lambda _i: self.open_in_window())
        self.delegate = MessageDelegate(lambda: PALETTES[self.theme_name], self)
        self.message_table.setItemDelegate(self.delegate)
        list_layout.addWidget(self.message_table, 1)

        self.empty_label = QLabel(self.message_table.viewport())
        self.empty_label.setObjectName('Muted')
        self.empty_label.setAlignment(Qt.AlignCenter)
        self.empty_label.setWordWrap(True)
        self.empty_label.setAttribute(Qt.WA_TransparentForMouseEvents)
        self.message_table.viewport().installEventFilter(self)
        list_panel.setMinimumWidth(280)
        list_panel.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Expanding)
        self.right_splitter.addWidget(list_panel)

        # preview: header card, view bar, web view
        preview_panel = QFrame()
        preview_panel.setObjectName('Panel')
        preview_layout = QVBoxLayout(preview_panel)
        preview_layout.setContentsMargins(1, 1, 1, 1)
        preview_layout.setSpacing(0)
        preview_layout.addWidget(self._build_header_card())
        preview_layout.addWidget(self._build_view_bar())

        self.webview = make_mail_view()
        self.mail_page = self.webview.page()
        self.blocker = RemoteContentBlocker(self)
        profile = self.mail_page.profile()
        try:
            profile.setUrlRequestInterceptor(self.blocker)
        except AttributeError:               # very old PyQtWebEngine
            profile.setRequestInterceptor(self.blocker)
        preview_layout.addWidget(self.webview, 1)

        preview_panel.setMinimumWidth(300)
        preview_panel.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Expanding)
        self.right_splitter.addWidget(preview_panel)
        self.right_splitter.setSizes([400, 500])
        self.h_splitter.addWidget(self.right_splitter)
        self.h_splitter.setSizes([300, 1100])
        main_layout.addWidget(self.h_splitter, 1)

        # ---------------- Menus ----------------
        menubar = self.menuBar()
        file_menu = menubar.addMenu('File')
        open_action = QAction('Open Extracted Folder', self)
        open_action.triggered.connect(self.select_root_folder)
        file_menu.addAction(open_action)

        direct_action = QAction('Open OST/PST (direct)...', self)
        direct_action.triggered.connect(self.open_ost_direct)
        if not HAS_PYPFF:
            direct_action.setEnabled(False)
        file_menu.addAction(direct_action)

        extract_action = QAction('Extract OST/PST...', self)
        extract_action.triggered.connect(self.open_extract_dialog)
        file_menu.addAction(extract_action)

        self.recent_menu = file_menu.addMenu('Open recent')
        self.recent_menu.aboutToShow.connect(self.rebuild_recent_menu)

        rescan_action = QAction('Rescan', self)
        rescan_action.setShortcut('F5')
        rescan_action.triggered.connect(self.rescan)
        file_menu.addAction(rescan_action)

        file_menu.addSeparator()
        exit_action = QAction('Exit', self)
        exit_action.triggered.connect(self.close)
        file_menu.addAction(exit_action)

        msg_menu = menubar.addMenu('Message')
        msg_menu.addAction(self.act_open_window)
        msg_menu.addSeparator()
        msg_menu.addAction(self.act_save_eml)
        msg_menu.addAction(self.act_save_pdf)
        msg_menu.addAction(self.act_save_atts)
        msg_menu.addSeparator()
        msg_menu.addAction(self.act_copy_sender)
        msg_menu.addAction(self.act_copy_subject)

        view_menu = menubar.addMenu('View')
        view_menu.addAction(self.act_sidebar)
        view_menu.addSeparator()
        zoom_in = QAction('Zoom In', self)
        zoom_in.triggered.connect(lambda: self.change_scale(1.1))
        view_menu.addAction(zoom_in)
        zoom_out = QAction('Zoom Out', self)
        zoom_out.triggered.connect(lambda: self.change_scale(0.9))
        view_menu.addAction(zoom_out)
        reset_zoom = QAction('Reset Zoom', self)
        reset_zoom.triggered.connect(lambda: self.set_scale(1.0))
        view_menu.addAction(reset_zoom)
        view_menu.addSeparator()
        view_menu.addAction(self.act_theme)
        self.act_theme.setToolTip('Switch between the light and dark theme')
        view_menu.addSeparator()

        layout_group = QActionGroup(self)
        self.act_layout_two = QAction('Message list: two-line rows', self)
        self.act_layout_two.setCheckable(True)
        self.act_layout_cols = QAction('Message list: columns', self)
        self.act_layout_cols.setCheckable(True)
        for act, mode in ((self.act_layout_two, 'two'), (self.act_layout_cols, 'cols')):
            layout_group.addAction(act)
            act.triggered.connect(lambda _c=False, m=mode: self.set_list_layout(m))
            view_menu.addAction(act)
        self.act_pane_menu = QAction('Move reading pane (below / right)', self)
        self.act_pane_menu.triggered.connect(self.toggle_pane)
        view_menu.addAction(self.act_pane_menu)

        folders_menu = view_menu.addMenu('Folders')
        self.act_hide_empty = self._build_folder_actions(folders_menu)
        view_menu.addSeparator()
        self.remote_action = QAction('Load remote images', self)
        self.remote_action.setCheckable(True)
        self.remote_action.setToolTip(
            'Off by default: remote images can tell the sender you opened the mail')
        self.remote_action.toggled.connect(self.toggle_remote_images)
        view_menu.addAction(self.remote_action)

        self.attachments_dock = QDockWidget('All Attachments', self)
        self.attachments_dock.setAllowedAreas(Qt.RightDockWidgetArea | Qt.BottomDockWidgetArea)
        dock_widget = QWidget()
        dock_layout = QVBoxLayout(dock_widget)
        self.att_search = QLineEdit()
        self.att_search.setPlaceholderText('Search attachments...')
        self.att_search.textChanged.connect(self.refresh_all_attachments)
        dock_layout.addWidget(self.att_search)
        self.att_table = QTableView()
        self.att_table.setSortingEnabled(True)
        self.att_table.doubleClicked.connect(self.open_attachment_from_table)
        self.att_table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.att_table.customContextMenuRequested.connect(self.att_context_menu)
        dock_layout.addWidget(self.att_table)
        self.attachments_dock.setWidget(dock_widget)
        self.addDockWidget(Qt.RightDockWidgetArea, self.attachments_dock)
        self.attachments_dock.hide()

        view_menu.addSeparator()
        show_att_action = QAction('Show All Attachments', self)
        show_att_action.setCheckable(True)
        show_att_action.toggled.connect(self.toggle_attachments_dock)
        view_menu.addAction(show_att_action)

        help_menu = menubar.addMenu('Help')
        about_action = QAction('About', self)
        about_action.triggered.connect(self.show_about)
        help_menu.addAction(about_action)

        self.statusBar().setSizeGripEnabled(False)
        self.progress_bar = QProgressBar()
        self.progress_bar.setFixedWidth(200)
        self.progress_bar.setTextVisible(False)
        self.progress_bar.hide()
        self.statusBar().addPermanentWidget(self.progress_bar)
        self.statusBar().showMessage('Ready')

        # ---------------- Models ----------------
        self.folder_model = QStandardItemModel()
        self.folder_tree.setModel(self.folder_model)
        self.folder_tree.selectionModel().currentChanged.connect(
            self.on_folder_current_changed)

        self.message_model = MessageTableModel(self)
        self.message_table.setModel(self.message_model)
        self.message_table.selectionModel().currentRowChanged.connect(
            self.on_current_row_changed)
        header = self.message_table.horizontalHeader()
        header.setDefaultAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        header.setStretchLastSection(False)
        header.setSectionResizeMode(0, QHeaderView.Stretch)
        for col in (1, 2, 3):
            header.setSectionResizeMode(col, QHeaderView.Interactive)
        header.setSectionResizeMode(4, QHeaderView.Fixed)
        for col, width in ((1, 150), (2, 140), (3, 70), (4, 40)):
            self.message_table.setColumnWidth(col, width)
        header.setSortIndicator(2, Qt.DescendingOrder)
        header.sortIndicatorChanged.connect(self.on_sort_indicator)
        header.setContextMenuPolicy(Qt.CustomContextMenu)
        header.customContextMenuRequested.connect(self.header_context_menu)

        self.att_model = QStandardItemModel()
        self.att_model.setHorizontalHeaderLabels(
            ['Filename', 'Message Subject', 'Sender', 'Date', 'Folder', 'Size'])
        self.att_table.setModel(self.att_model)

        # ---------------- Shortcuts ----------------
        QShortcut(QKeySequence('Ctrl+F'), self, self.focus_search)
        QShortcut(QKeySequence('Esc'), self, self.on_escape)
        QShortcut(QKeySequence('F3'), self, self.toggle_find)

        self.set_theme(self.theme_name, save=False)
        self.restore_ui_settings()
        self.apply_scale()
        self.apply_list_layout()
        self.apply_pane(resize=False)
        self.set_sidebar_collapsed(self.sidebar_collapsed)
        self._update_empty_label()
        self.show_placeholder('Open a mailbox from the toolbar to start')

    # ------------------------------------------------------------------
    # Look and feel helpers
    def _panel(self, widget):
        """Wrap a widget in a rounded panel."""
        frame = QFrame()
        frame.setObjectName('Panel')
        lay = QVBoxLayout(frame)
        lay.setContentsMargins(1, 1, 1, 1)
        lay.addWidget(widget)
        return frame

    def _build_header_card(self):
        card = QFrame()
        card.setObjectName('HeaderCard')
        lay = QVBoxLayout(card)
        lay.setContentsMargins(10, 5, 10, 4)
        lay.setSpacing(2)

        top = QHBoxLayout()
        top.setSpacing(8)
        self.hdr_avatar = QLabel('?')
        self.hdr_avatar.setObjectName('Avatar')
        self.hdr_avatar.setFixedSize(28, 28)
        self.hdr_avatar.setAlignment(Qt.AlignCenter)
        top.addWidget(self.hdr_avatar, 0, Qt.AlignTop)

        info = QVBoxLayout()
        info.setSpacing(0)
        line1 = QHBoxLayout()
        line1.setSpacing(6)
        self.hdr_subject = ElidedLabel()
        self.hdr_subject.setObjectName('Subject')
        line1.addWidget(self.hdr_subject, 1)

        self.btn_saveall = QPushButton('Save all')
        self.btn_saveall.setObjectName('cardbtn')
        self.btn_saveall.setToolTip('Save all attachments of this message')
        self.btn_saveall.clicked.connect(
            lambda: self.save_messages('att', self._current_ids()))
        line1.addWidget(self.btn_saveall)

        self.btn_saveas = QToolButton()
        self.btn_saveas.setObjectName('cardbtn')
        self.btn_saveas.setText('Save as  \u25be')
        self.btn_saveas.setPopupMode(QToolButton.InstantPopup)
        save_menu = QMenu(self.btn_saveas)
        save_menu.addAction('Save as .eml...').triggered.connect(
            lambda: self.save_messages('eml', self._current_ids()))
        save_menu.addAction('Save as PDF...').triggered.connect(
            lambda: self.save_messages('pdf', self._current_ids()))
        self.btn_saveas.setMenu(save_menu)
        line1.addWidget(self.btn_saveas)
        info.addLayout(line1)

        line2 = QHBoxLayout()
        line2.setSpacing(6)
        self.hdr_summary = ElidedLabel()
        self.hdr_summary.setObjectName('Muted')
        line2.addWidget(self.hdr_summary, 1)
        self.btn_details = QToolButton()
        self.btn_details.setObjectName('linkbtn')
        self.btn_details.setText('Details')
        self.btn_details.setCheckable(True)
        self.btn_details.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self.btn_details.setToolTip('Show or hide the full From / To / Cc / Date list')
        self.btn_details.toggled.connect(self.set_header_details)
        line2.addWidget(self.btn_details)
        info.addLayout(line2)
        top.addLayout(info, 1)
        lay.addLayout(top)

        self.hdr_details = QWidget()
        grid = QGridLayout(self.hdr_details)
        grid.setContentsMargins(36, 2, 0, 2)
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(0)
        grid.setColumnStretch(1, 1)
        self.hdr_rows = {}
        for r, key in enumerate(('Subject', 'From', 'To', 'Cc', 'Date')):
            k = QLabel(key)
            k.setObjectName('Muted')
            v = QLabel()
            v.setTextFormat(Qt.PlainText)
            v.setWordWrap(True)
            v.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
            v.setTextInteractionFlags(Qt.TextSelectableByMouse)
            grid.addWidget(k, r, 0, Qt.AlignTop)
            grid.addWidget(v, r, 1)
            self.hdr_rows[key] = (k, v)
        self.hdr_details.hide()
        lay.addWidget(self.hdr_details)

        self.chip_row = QWidget()
        self.chip_row.installEventFilter(self)
        self.chip_row.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        self.chip_layout = QHBoxLayout(self.chip_row)
        self.chip_layout.setContentsMargins(36, 2, 0, 0)
        self.chip_layout.setSpacing(6)
        lay.addWidget(self.chip_row)

        card.hide()
        self.header_card = card
        return card

    def _fit_chips(self):
        """Show only the whole chips that fit the width, then '+N more'."""
        chips = getattr(self, '_chips', None)
        if not chips:
            return
        sp = self.chip_layout.spacing()
        avail = self.chip_row.width() - self.chip_layout.contentsMargins().left() - 6
        widths = [c.sizeHint().width() + sp for c in chips]
        extra = getattr(self, '_extra_atts', 0)

        def fit(reserve):
            used, k = 0, 0
            for wd in widths:
                if used + wd + reserve > avail:
                    break
                used += wd
                k += 1
            return k

        k = fit(70 if extra else 0)
        if k < len(chips):
            k = fit(70)
        for i, c in enumerate(chips):
            c.setVisible(i < k)
        hidden = (len(chips) - k) + extra
        self._more_lbl.setText(f'+{hidden} more')
        self._more_lbl.setVisible(hidden > 0)

    def set_header_details(self, on):
        self.hdr_details.setVisible(bool(on))
        icon = self.icons.get('chev_down' if on else 'chev_right')
        if icon:
            self.btn_details.setIcon(icon)
        QSettings('OSTMailViewer', 'Settings').setValue('hdr_details', bool(on))

    def update_header(self, row, atts):
        self._hdr_state = (row, atts)

        def txt(v):
            return (v or '').strip()

        def short(items):
            return items[0] if len(items) == 1 else f'{items[0]} +{len(items) - 1}'

        name, addr = txt(row.get('sender_name')), txt(row.get('sender_email'))
        sender = (f'{name} <{addr}>' if name and addr and name != addr
                  else (name or addr))
        subject = txt(row.get('subject')) or '(no subject)'
        to_list = split_addresses(row.get('to_emails'))
        cc_list = split_addresses(row.get('cc_emails'))
        date = nice_date(row.get('date_utc'))

        self.hdr_avatar.setText(initials(name, addr))
        self.hdr_subject.setText(subject)
        bits = []
        if sender:
            bits.append(f'From {name or addr}')
        if to_list:
            bits.append('To ' + short(to_list))
        if cc_list:
            bits.append(f'Cc {len(cc_list)}')
        if date:
            bits.append(date)
        self.hdr_summary.setText('  \u00b7  '.join(bits))

        vals = {'Subject': subject, 'From': sender, 'To': txt(row.get('to_emails')),
                'Cc': txt(row.get('cc_emails')), 'Date': date}
        for key, (k, v) in self.hdr_rows.items():
            val = vals[key]
            shown = val if len(val) <= 400 else val[:397] + '...'
            v.setText(shown)
            v.setToolTip(val if shown != val else '')
            k.setVisible(bool(val))
            v.setVisible(bool(val))

        while self.chip_layout.count():
            item = self.chip_layout.takeAt(0)
            if item.widget():
                item.widget().deleteLater()
        self._chips = []
        for a in atts[:12]:
            fname = a['filename'] or 'attachment'
            label = fname if len(fname) <= 24 else fname[:21] + '...'
            chip = QPushButton(f"{label}  {human_size(a['size'])}".strip())
            chip.setObjectName('chip')
            chip.setIcon(self.icons.get('attach', QIcon()))
            chip.setToolTip(fname)
            chip.setCursor(Qt.PointingHandCursor)
            chip.clicked.connect(
                lambda _checked=False, aid=a['id']: self.open_attachment_by_id(aid))
            self.chip_layout.addWidget(chip)
            self._chips.append(chip)
        self._extra_atts = max(0, len(atts) - 12)
        self._more_lbl = QLabel('')
        self._more_lbl.setObjectName('Muted')
        self._more_lbl.setToolTip('All attachments are listed under Message files')
        self.chip_layout.addWidget(self._more_lbl)
        self.chip_layout.addStretch(1)
        self.chip_row.setVisible(bool(atts))
        self._fit_chips()
        self.btn_saveall.setVisible(bool(atts))
        self.header_card.show()

    def _build_view_bar(self):
        bar = QFrame()
        bar.setObjectName('ViewBar')
        lay = QHBoxLayout(bar)
        lay.setContentsMargins(8, 1, 8, 1)
        lay.setSpacing(2)
        self.seg = {}
        group = QButtonGroup(self)
        group.setExclusive(True)
        for mode, label in (('message', 'Message'), ('text', 'Plain text'),
                            ('headers', 'Headers'), ('file', '')):
            btn = QPushButton(label)
            btn.setObjectName('seg')
            btn.setCheckable(True)
            btn.clicked.connect(lambda _c=False, m=mode: self._on_seg(m))
            group.addButton(btn)
            lay.addWidget(btn)
            self.seg[mode] = btn
        self.seg['message'].setChecked(True)
        self.seg['file'].hide()
        lay.addStretch(1)

        self.find_box = QWidget()
        fl = QHBoxLayout(self.find_box)
        fl.setContentsMargins(0, 0, 0, 0)
        fl.setSpacing(4)
        self.find_input = QLineEdit()
        self.find_input.setPlaceholderText('Find in message')
        self.find_input.setMaximumWidth(220)
        self.find_input.textChanged.connect(lambda _t: self.find_text(True, restart=True))
        self.find_input.returnPressed.connect(lambda: self.find_text(True))
        fl.addWidget(self.find_input)
        for label, fwd in (('\u25b2', False), ('\u25bc', True)):
            b = QToolButton()
            b.setText(label)
            b.clicked.connect(lambda _c=False, f=fwd: self.find_text(f))
            fl.addWidget(b)
        close = QToolButton()
        close.setText('\u2715')
        close.clicked.connect(self.close_find)
        fl.addWidget(close)
        self.find_box.hide()
        lay.addWidget(self.find_box)
        return bar

    def show_placeholder(self, text='Select a message to read it', hide_header=True):
        p = PALETTES[self.theme_name]
        if hide_header:
            self.header_card.hide()
        self.webview.setHtml(
            f'<body style="margin:0;background:{p["surface"]};'
            f'font-family:Segoe UI,Arial,sans-serif;">'
            f'<div style="height:100vh;display:flex;align-items:center;'
            f'justify-content:center;color:{p["muted"]};font-size:15px">'
            f'{text}</div></body>')

    def _initial_theme(self):
        saved = QSettings('OSTMailViewer', 'Settings').value('theme', '')
        if saved in PALETTES:
            return saved
        dark = QApplication.palette().window().color().lightness() < 128
        return 'dark' if dark else 'light'

    def set_theme(self, name, save=True):
        self.theme_name = name
        apply_theme(QApplication.instance(), name, SCALE_FACTOR)
        self.refresh_icons()
        self.act_theme.setText('Light mode' if name == 'dark' else 'Dark mode')
        if save:
            QSettings('OSTMailViewer', 'Settings').setValue('theme', name)
            if self.current_row:
                self.render_preview()
            else:
                self.show_placeholder(self._idle_text())

    def toggle_theme(self):
        self.set_theme('light' if self.theme_name == 'dark' else 'dark')

    def refresh_icons(self):
        p = PALETTES[self.theme_name]
        kinds = ('mail', 'folder', 'inbox', 'sent', 'drafts', 'trash',
                 'download', 'refresh', 'theme', 'doc', 'image',
                 'pane_bottom', 'pane_right')
        kinds = kinds + ('sidebar',)
        self.icons = {k: make_icon(k, p['text']) for k in kinds}
        self.icons['chev_down'] = make_icon('chev_down', p['muted'])
        self.icons['chev_right'] = make_icon('chev_right', p['muted'])
        self.icons['attach'] = make_icon('attach', p['muted'])
        self.icons['search'] = make_icon('search', p['muted'])

        self.act_open_direct.setIcon(self.icons['mail'])
        self.act_open_folder.setIcon(self.icons['folder'])
        self.act_extract.setIcon(self.icons['download'])
        self.act_rescan.setIcon(self.icons['refresh'])
        self.act_theme.setIcon(self.icons['theme'])
        self.act_sidebar.setIcon(self.icons['sidebar'])
        self.rail_btns['folders'].setIcon(self.icons['folder'])
        self.rail_btns['files'].setIcon(self.icons['doc'])
        self._update_section_icons()
        self._update_pane_icon()
        self._search_icon_action.setIcon(self.icons['search'])
        self.message_model.set_attach_icon(self.icons['attach'])
        self.delegate.attach_icon = self.icons['attach']
        self.message_table.viewport().update()
        self.btn_saveall.setIcon(self.icons['download'])
        self.btn_details.setIcon(self.icons['chev_down' if self.btn_details.isChecked()
                                            else 'chev_right'])

        def walk(item):
            for r in range(item.rowCount()):
                child = item.child(r)
                kind = child.data(Qt.UserRole + 3)
                if kind in self.icons:
                    child.setIcon(self.icons[kind])
                walk(child)
        walk(self.folder_model.invisibleRootItem())

        if self.current_row:
            self.populate_message_folder(self.current_row)
        if self._hdr_state and not self.header_card.isHidden():
            self.update_header(*self._hdr_state)

    def show_about(self):
        QMessageBox.about(
            self, 'About OST/PST Mail Viewer',
            f'OST/PST Mail Viewer {APP_VERSION}\n\n'
            'Browse and extract OST/PST mailboxes using libpff.\n'
            'Licensed under GPL-3.0.')

    # ------------------------------------------------------------------
    # Background reader
    def _stop_worker(self):
        if self.pff_worker is not None:
            self.pff_worker.stop()
            self.pff_worker = None
        self._body_cache.clear()
        self._parts_cache.clear()
        pending = list(self._callbacks.values())
        self._callbacks.clear()
        for cb in pending:                       # let waiting jobs fail cleanly
            cb({'html': '', 'text': '', 'headers': '', 'attachments': [],
                'error': 'The mailbox was closed.'})

    def _start_worker(self, ost_path):
        self._stop_worker()
        self.pff_worker = PffWorker(ost_path, self)
        self.pff_worker.body_ready.connect(self.on_body_ready)
        self.pff_worker.attachment_ready.connect(self.on_attachment_ready)
        self.pff_worker.parts_ready.connect(self.on_parts_ready)
        self.pff_worker.start()

    def on_body_ready(self, msg_id, html):
        self._body_cache[msg_id] = html
        while len(self._body_cache) > 40:
            self._body_cache.popitem(last=False)
        if msg_id == self.current_message_id and self.view_mode == 'message':
            self.show_html(html, msg_id)

    def on_attachment_ready(self, target, error):
        intent = self._att_intent.pop(target, 'open')
        if error:
            self.statusBar().showMessage('Attachment failed.')
            QMessageBox.warning(self, 'Error', f'Could not extract attachment: {error}')
            return
        self.statusBar().showMessage('Ready')
        if intent == 'open':
            QDesktopServices.openUrl(QUrl.fromLocalFile(target))
        elif intent == 'preview':
            if self.view_mode == 'file' and self._preview_target == target:
                self._show_file_path(target)
        elif isinstance(intent, tuple) and intent[0] == 'save':
            try:
                shutil.copyfile(target, intent[1])
                self.statusBar().showMessage(f'Saved {intent[1]}')
            except OSError as e:
                QMessageBox.warning(self, 'Error', f'Could not save the file: {e}')

    def toggle_remote_images(self, checked):
        self.blocker.allow_remote = checked
        if self.current_message_id is not None:
            self.show_message(self.current_message_id)

    # ------------------------------------------------------------------
    # Direct OST/PST mode
    def open_ost_direct(self):
        if not self._require_pypff():
            return
        ost_path, _ = QFileDialog.getOpenFileName(
            self, 'Open OST/PST directly (no extraction)',
            '', 'Outlook files (*.ost *.pst);;All files (*)')
        if ost_path:
            self.open_ost_path(ost_path)

    def _require_pypff(self):
        if HAS_PYPFF:
            return True
        QMessageBox.critical(
            self, 'pypff missing',
            'pypff is not installed in this Python.\n\n'
            'Install with:\n'
            '    pip install https://github.com/Sygmei/wheels/raw/main/'
            'libpff_python-20211114-cp311-cp311-win_amd64.whl\n'
            'And run with Python 3.11.')
        return False

    def open_ost_path(self, ost_path):
        if not self._require_pypff():
            return
        ost_path = os.path.normpath(os.path.abspath(ost_path))

        self.mode = 'direct'
        self.source_ost = ost_path
        self.root_path = direct_cache_dir(ost_path)
        self.save_settings()
        self.update_window_title()
        self.add_recent('direct', ost_path)

        self._stop_worker()

        db_path = os.path.join(self.root_path, 'mail_cache.db')
        use_cache = False
        if os.path.exists(db_path):
            try:
                probe = MailDB(db_path)
                cached_mtime = probe.get_meta('source_mtime')
                cached_size = probe.get_meta('source_size')
                cached_mode = probe.get_meta('mode')
                probe.close()
                try:
                    st = os.stat(ost_path)
                    if (cached_mode == 'direct'
                            and cached_mtime == str(st.st_mtime)
                            and cached_size == str(st.st_size)):
                        use_cache = True
                except OSError:
                    pass
            except Exception:
                use_cache = False

        if use_cache:
            self.db = MailDB(db_path)
            self.populate_tree()
            self._start_worker(ost_path)
            self.statusBar().showMessage(f'Index loaded: {db_path}')
        else:
            if os.path.exists(db_path):
                try:
                    os.remove(db_path)
                except OSError:
                    pass
            self.start_direct_scan(ost_path, self.root_path)

    def start_direct_scan(self, ost_path, cache_dir):
        self.scanner = DirectScannerThread(ost_path, cache_dir)
        self.scanner.progress.connect(self.update_progress)
        self.scanner.status.connect(self.statusBar().showMessage)
        self.scanner.finished.connect(self.on_scan_finished)
        self.scanner.error_message.connect(self._show_error)
        self.scanner.start()
        self.statusBar().showMessage('Reading OST/PST directly...')

    def _show_error(self, message):
        QMessageBox.critical(self, 'Error', message)

    # ------------------------------------------------------------------
    # Extract dialog
    def open_extract_dialog(self):
        dlg = PFFExportDialog(self)
        if dlg.exec_() == QDialog.Accepted:
            reply = QMessageBox.question(
                self, 'Extraction Complete',
                'Extraction finished successfully.\n\n'
                'Would you like to open the extracted folder now?',
                QMessageBox.Yes | QMessageBox.No
            )
            if reply == QMessageBox.Yes:
                self.open_extracted_path(dlg.result_root)

    # ------------------------------------------------------------------
    # Settings / DB loading
    def load_settings(self):
        settings = QSettings('OSTMailViewer', 'Settings')
        last_root = settings.value('last_root', '')
        self.mode = settings.value('mode', 'extracted')
        self.source_ost = settings.value('source_ost', '') or None
        if last_root and os.path.isdir(last_root):
            self.root_path = last_root
            self.load_db()
        else:
            self.statusBar().showMessage(
                'Ready — use the toolbar or File menu to open an OST/PST '
                'or an extracted folder.')

    def save_settings(self):
        settings = QSettings('OSTMailViewer', 'Settings')
        settings.setValue('last_root', self.root_path or '')
        settings.setValue('mode', self.mode)
        settings.setValue('source_ost', self.source_ost or '')

    def update_window_title(self):
        if self.mode == 'direct' and self.source_ost:
            self.setWindowTitle(
                f'OST Mail Viewer  –  [Direct] {os.path.basename(self.source_ost)}')
        elif self.root_path:
            self.setWindowTitle(
                f'OST Mail Viewer  –  [Extracted] {self.root_path}')
        else:
            self.setWindowTitle('OST Mail Viewer')

    def select_root_folder(self):
        folder = QFileDialog.getExistingDirectory(
            self, 'Select root folder (containing Root - Mailbox)')
        if folder:
            self.open_extracted_path(folder)

    def open_extracted_path(self, folder):
        self.mode = 'extracted'
        self.source_ost = None
        self._stop_worker()
        self.root_path = folder
        self.save_settings()
        self.add_recent('extracted', folder)
        self.load_db()

    def load_db(self):
        db_path = os.path.join(self.root_path, 'mail_cache.db')
        if os.path.exists(db_path):
            self.db = MailDB(db_path)
            self.populate_tree()
            self.update_window_title()
            if self.mode == 'direct' and self.source_ost:
                self._start_worker(self.source_ost)
            self.statusBar().showMessage(f'Loaded from cache: {db_path}')
        else:
            self.scan_and_load()

    def scan_and_load(self):
        db_path = os.path.join(self.root_path, 'mail_cache.db')
        self.scanner = ScannerThread(self.root_path, db_path)
        self.scanner.progress.connect(self.update_progress)
        self.scanner.status.connect(self.statusBar().showMessage)
        self.scanner.finished.connect(self.on_scan_finished)
        self.scanner.start()
        self.statusBar().showMessage('Scanning...')

    def on_scan_finished(self, success):
        self.progress_bar.hide()
        if success:
            self.db = MailDB(os.path.join(self.root_path, 'mail_cache.db'))
            self.populate_tree()
            if self.mode == 'direct' and self.source_ost:
                self._start_worker(self.source_ost)
            self.update_window_title()
            self.statusBar().showMessage('Scan complete.')
        else:
            self.statusBar().showMessage('Scan failed.')

    def update_progress(self, current, total):
        self.progress_bar.setRange(0, max(total, 1))
        self.progress_bar.setValue(min(current, max(total, 1)))
        self.progress_bar.show()
        self.statusBar().showMessage(f'Processing {current:,}/{total:,}...')

    def rescan(self):
        if not self.root_path:
            return
        answer = QMessageBox.question(
            self, 'Rescan',
            'Rebuild the index of this mailbox?\nThis can take a while for large files.',
            QMessageBox.Yes | QMessageBox.No)
        if answer != QMessageBox.Yes:
            return
        db_path = os.path.join(self.root_path, 'mail_cache.db')
        if self.db:
            self.db.close()
            self.db = None
        if os.path.exists(db_path):
            try:
                os.remove(db_path)
            except OSError:
                pass
        if self.mode == 'direct' and self.source_ost and os.path.isfile(self.source_ost):
            self.start_direct_scan(self.source_ost, self.root_path)
        else:
            self.scan_and_load()

    # ------------------------------------------------------------------
    # Tree / messages
    def populate_tree(self):
        self.folder_model.clear()
        folders = self.db.get_all_folders()
        counts = self.db.get_folder_counts()
        self._folder_counts = counts
        if self.mode != 'direct':
            folders.sort(key=lambda f: (f['name'] or '').casefold())
        children = {}
        for f in folders:
            children.setdefault(f['parent_id'], []).append(f)

        totals = {}

        def total(fid):
            if fid not in totals:
                totals[fid] = counts.get(fid, 0) + sum(
                    total(c['id']) for c in children.get(fid, []))
            return totals[fid]

        def build(parent_item, parent_id, depth):
            for f in children.get(parent_id, []):
                if self.hide_empty and depth > 0 and total(f['id']) == 0:
                    continue
                n = counts.get(f['id'], 0)
                label = f"{f['name']}  ({n:,})" if n else (f['name'] or '')
                item = QStandardItem(label)
                item.setEditable(False)
                item.setData(f['id'], Qt.UserRole)
                item.setData(f['full_path'], Qt.UserRole + 1)
                kind = folder_kind(f['name'], depth)
                item.setData(kind, Qt.UserRole + 3)
                item.setData(f['name'] or '', Qt.UserRole + 4)
                if kind in self.icons:
                    item.setIcon(self.icons[kind])
                parent_item.appendRow(item)
                build(item, f['id'], depth + 1)

        build(self.folder_model.invisibleRootItem(), None, 0)
        self.folder_tree.expandToDepth(1)
        self.current_folder_id = None
        self.current_row = None
        self.message_model.set_rows([])
        self.crumb.setText('')
        self.search_count.setText('')
        self.populate_message_folder(None)
        self.header_card.hide()
        self.show_placeholder('Select a message to read it')
        self._empty_text = 'Select a folder on the left.'
        self._update_empty_label()
        self._restore_last_folder()

    def on_folder_current_changed(self, current, previous):
        if current.isValid():
            self.on_folder_selected(current)

    def on_folder_selected(self, index):
        item = self.folder_model.itemFromIndex(index)
        if not item:
            return
        folder_id = item.data(Qt.UserRole)
        if folder_id is None:
            return
        self.current_folder_id = folder_id
        self._last_folder_path = item.data(Qt.UserRole + 1)
        chain = []
        it = item
        while it is not None:
            chain.append(it.data(Qt.UserRole + 4) or '')
            it = it.parent()
        self.crumb.setText('  \u203a  '.join(reversed(chain)))
        self.load_messages(folder_id, self.search_input.text(),
                           self.attach_check.isChecked())
        if self._peek_mode == 'folders':
            QTimer.singleShot(0, self._close_peek)

    def load_messages(self, folder_id, search='', only_attachments=False):
        rows = self.db.get_message_rows(folder_id, search, only_attachments)
        self.delegate.term = search or ''
        self.message_model.set_rows(rows)
        header = self.message_table.horizontalHeader()
        self.message_model.sort(header.sortIndicatorSection(),
                                header.sortIndicatorOrder())
        n = self.message_model.rowCount()
        total = self._folder_counts.get(folder_id, 0)
        filtered = bool(search) or only_attachments
        self.search_count.setText(f'{n:,} of {total:,}' if filtered else f'{n:,}')
        if search:
            self._empty_text = f'No results for \u201c{search}\u201d in this folder.'
        elif only_attachments:
            self._empty_text = 'No messages with attachments in this folder.'
        else:
            self._empty_text = 'No messages in this folder.'
        self._update_empty_label()
        self.statusBar().showMessage(f'{n:,} message(s)')

    def on_search(self):
        if self.current_folder_id is None:
            return
        search_text = self.search_input.text()
        only_attachments = self.attach_check.isChecked()
        self.load_messages(self.current_folder_id, search_text, only_attachments)

    def clear_search(self):
        self.search_input.clear()
        self.attach_check.setChecked(False)

    def on_current_row_changed(self, current, previous):
        if not current.isValid():
            return
        msg_id = self.message_model.message_id(current.row())
        if msg_id is not None:
            self.current_message_id = msg_id
            self.show_message(msg_id)

    def show_html(self, html, msg_id=0, base_dir=None):
        load_html_into(self.webview, html, msg_id, base_dir)

    def show_message(self, msg_id):
        row = self.db.get_message_by_id(msg_id)
        if not row:
            return
        self.current_row = row
        atts = self.db.get_attachments_for_message(msg_id)
        self.update_header(row, atts)
        if self.view_mode == 'file':          # a file belongs to one message
            self.set_view('message', render=False)
        self.populate_message_folder(row, atts)
        self.render_preview()

    # ------------------------------------------------------------------
    # Bottom-left message folder contents
    def populate_message_folder(self, msg_row):
        self.msg_folder_view.clear()

        outlook_item = QTreeWidgetItem(self.msg_folder_view)
        outlook_item.setText(0, 'Outlook Data')
        outlook_item.setExpanded(True)
        attachments_item = QTreeWidgetItem(self.msg_folder_view)
        attachments_item.setText(0, 'Attachments')
        attachments_item.setExpanded(True)

        if self.mode == 'direct':
            for label, key in (('Subject', 'subject'),
                               ('Sender', 'sender_name'),
                               ('From', 'sender_email'),
                               ('To', 'to_emails'),
                               ('Cc', 'cc_emails'),
                               ('Date', 'date_utc')):
                val = msg_row.get(key)
                if val:
                    it = QTreeWidgetItem(outlook_item)
                    it.setText(0, label)
                    it.setText(1, str(val)[:120])
        else:
            outlook_path = msg_row['outlook_headers_path']
            if outlook_path and os.path.exists(outlook_path):
                msg_dir = os.path.dirname(outlook_path)
                try:
                    entries = os.listdir(msg_dir)
                except OSError:
                    entries = []
                for fname in entries:
                    full_path = os.path.join(msg_dir, fname)
                    if os.path.isfile(full_path) and fname.lower() in (
                            'internetheaders.txt', 'outlookheaders.txt',
                            'conversationindex.txt', 'recipients.txt',
                            'message.html'):
                        it = QTreeWidgetItem(outlook_item)
                        it.setText(0, fname)
                        it.setText(1, f'{os.path.getsize(full_path):,}')
                        it.setData(0, Qt.UserRole, full_path)

        for att in self.db.get_attachments_for_message(msg_row['id']):
            it = QTreeWidgetItem(attachments_item)
            it.setText(0, att['filename'])
            it.setText(1, f'{att["size"]:,}')
            it.setData(0, Qt.UserRole, att['filepath'])
            it.setData(0, Qt.UserRole + 2, att['id'])

        self.msg_folder_view.resizeColumnToContents(0)
        self.msg_folder_view.resizeColumnToContents(1)

    def open_msg_folder_item(self, item, column):
        att_id = item.data(0, Qt.UserRole + 2)
        if att_id is not None:
            self.open_attachment_by_id(att_id)
            return
        filepath = item.data(0, Qt.UserRole)
        if filepath and os.path.exists(filepath):
            QDesktopServices.openUrl(QUrl.fromLocalFile(filepath))

    def msg_folder_context_menu(self, pos):
        item = self.msg_folder_view.itemAt(pos)
        if not item:
            return
        att_id = item.data(0, Qt.UserRole + 2)
        filepath = item.data(0, Qt.UserRole)
        if att_id is None and not filepath:
            return
        menu = QMenu()
        open_act = menu.addAction('Open')
        open_loc_act = menu.addAction('Open file location')
        copy_path_act = menu.addAction('Copy file path')
        action = menu.exec_(self.msg_folder_view.mapToGlobal(pos))

        if att_id is not None:
            att = self.db.get_attachment_by_id(att_id)
            path = att['filepath'] if att else ''
        else:
            path = filepath

        if action == open_act:
            if att_id is not None:
                self.open_attachment_by_id(att_id)
            elif path and os.path.exists(path):
                QDesktopServices.openUrl(QUrl.fromLocalFile(path))
        elif action == open_loc_act:
            if path and os.path.exists(path):
                if sys.platform == 'win32':
                    subprocess.Popen(['explorer', '/select,', path])
                else:
                    QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.dirname(path)))
        elif action == copy_path_act:
            QApplication.clipboard().setText(path or '')

    # ------------------------------------------------------------------
    # Attachment actions
    def open_attachment_by_id(self, att_id):
        att = self.db.get_attachment_by_id(att_id)
        if not att:
            return

        if self.mode != 'direct' and att.get('filepath') and os.path.exists(att['filepath']):
            QDesktopServices.openUrl(QUrl.fromLocalFile(att['filepath']))
            return

        if not self.pff_worker:
            QMessageBox.warning(self, 'Error', 'OST/PST is not open.')
            return

        row = self.db.get_message_by_id(att['message_id'])
        if not row or row.get('pff_msg_idx') is None:
            QMessageBox.warning(self, 'Error', 'No locator for this attachment.')
            return

        temp_dir = os.path.join(
            os.environ.get('TEMP') or os.path.expanduser('~/.cache'),
            'OSTMailViewer',
            hashlib.md5(os.path.abspath(self.source_ost or '').encode()).hexdigest()[:12],
            f'{row["id"]:08d}')
        os.makedirs(temp_dir, exist_ok=True)
        safe = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', att['filename']) or 'attachment'
        target = os.path.join(temp_dir, safe)

        if os.path.exists(target):
            QDesktopServices.openUrl(QUrl.fromLocalFile(target))
            return

        atts = self.db.get_attachments_for_message(row['id'])
        idx = next((i for i, a in enumerate(atts) if a['id'] == att_id), None)
        if idx is None:
            QMessageBox.warning(self, 'Error', 'Attachment index not found.')
            return
        self.statusBar().showMessage(f'Extracting {att["filename"]}...')
        self.pff_worker.request_attachment(
            target, row.get('pff_folder_path') or '', int(row['pff_msg_idx']), idx)

    def open_attachment_from_table(self, index):
        att_id = self.att_model.itemFromIndex(index.sibling(index.row(), 0)).data(Qt.UserRole)
        if att_id:
            self.open_attachment_by_id(att_id)

    def att_context_menu(self, pos):
        index = self.att_table.indexAt(pos)
        if not index.isValid():
            return
        att_id = self.att_model.itemFromIndex(index.sibling(index.row(), 0)).data(Qt.UserRole)
        if att_id is None:
            return
        att = self.db.get_attachment_by_id(att_id)
        if not att:
            return
        menu = QMenu()
        open_act = menu.addAction('Open')
        open_loc_act = menu.addAction('Open file location')
        copy_path_act = menu.addAction('Copy file path')
        action = menu.exec_(self.att_table.mapToGlobal(pos))
        if action == open_act:
            self.open_attachment_by_id(att_id)
        elif action == open_loc_act:
            path = att['filepath']
            if path and os.path.exists(path):
                if sys.platform == 'win32':
                    subprocess.Popen(['explorer', '/select,', path])
                else:
                    QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.dirname(path)))
        elif action == copy_path_act:
            QApplication.clipboard().setText(att['filepath'] or '')

    def refresh_all_attachments(self):
        search = self.att_search.text()
        rows = self.db.get_all_attachments(search)
        self.att_model.removeRows(0, self.att_model.rowCount())
        for r in rows:
            subject = r['msg_subject'] or ''
            sender = r['sender_name'] or ''
            date_str = ''
            if r['date_utc']:
                try:
                    dt = datetime.datetime.fromisoformat(r['date_utc'])
                    date_str = dt.strftime('%Y-%m-%d %H:%M')
                except:
                    date_str = r['date_utc'][:16] if r['date_utc'] else ''
            size_str = f"{r['size']:,}" if r['size'] else ''
            item_filename = QStandardItem(r['filename'])
            item_filename.setData(r['id'], Qt.UserRole)
            item_filename.setEditable(False)
            item_subject = QStandardItem(subject)
            item_subject.setEditable(False)
            item_sender = QStandardItem(sender)
            item_sender.setEditable(False)
            item_date = QStandardItem(date_str)
            item_date.setEditable(False)
            item_folder = QStandardItem(r['folder_name'] or '')
            item_folder.setEditable(False)
            item_size = QStandardItem(size_str)
            item_size.setEditable(False)
            self.att_model.appendRow(
                [item_filename, item_subject, item_sender, item_date, item_folder, item_size])
        self.att_table.resizeColumnsToContents()

    def toggle_attachments_dock(self, checked):
        if checked:
            self.attachments_dock.show()
            self.refresh_all_attachments()
        else:
            self.attachments_dock.hide()

    # ------------------------------------------------------------------
    # Zoom
    def change_scale(self, factor):
        self.set_scale(SCALE_FACTOR * factor)

    def set_scale(self, value):
        global SCALE_FACTOR
        SCALE_FACTOR = max(0.5, min(2.0, value))
        self.apply_scale()
        QSettings('OSTMailViewer', 'Settings').setValue('scale', SCALE_FACTOR)
        self.statusBar().showMessage(f'Zoom: {SCALE_FACTOR:.1f}x')

    def apply_scale(self):
        size = 9.5 * SCALE_FACTOR
        font = QFont('Segoe UI')
        font.setPointSizeF(size)
        QApplication.setFont(font)
        self.webview.setZoomFactor(SCALE_FACTOR)
        self.message_table.verticalHeader().setDefaultSectionSize(self._row_height())
        apply_theme(QApplication.instance(), self.theme_name, SCALE_FACTOR)

    # ------------------------------------------------------------------
    # Small helpers: empty message, event filter, shortcuts
    def eventFilter(self, obj, ev):
        if not hasattr(self, 'message_model'):          # still building the window
            return False
        if obj is self.message_table.viewport() and ev.type() == QEvent.Resize:
            self.empty_label.setGeometry(obj.rect())
        elif obj is self.chip_row and ev.type() == QEvent.Resize:
            self._fit_chips()
        elif obj is self._search_row and ev.type() == QEvent.Resize:
            self._adapt_search_row(obj.width())
        elif self._peek_mode and ev.type() == QEvent.MouseButtonPress:
            w = QApplication.widgetAt(ev.globalPos())
            inside = (w is not None and (
                w is self.left_splitter or self.left_splitter.isAncestorOf(w)
                or w is self.rail or self.rail.isAncestorOf(w)
                or isinstance(w.window(), QMenu)))
            if not inside:
                self._close_peek()
        return super().eventFilter(obj, ev)

    def _update_empty_label(self):
        if self.message_model.rowCount():
            self.empty_label.hide()
            return
        if self.db is None:
            self._empty_text = 'Open a mailbox from the toolbar to start.'
        self.empty_label.setText(self._empty_text)
        self.empty_label.setGeometry(self.message_table.viewport().rect())
        self.empty_label.show()

    def _idle_text(self):
        return ('Open a mailbox from the toolbar to start'
                if self.db is None else 'Select a message to read it')

    def focus_search(self):
        self.search_input.setFocus()
        self.search_input.selectAll()

    def on_escape(self):
        if self._peek_mode:
            self._close_peek()
        elif self.find_box.isVisible():
            self.close_find()
        elif self.search_input.text() or self.attach_check.isChecked():
            self.clear_search()

    def toggle_find(self):
        if self.find_box.isVisible() and self.find_input.text():
            self.find_text(True)
            return
        self.find_box.show()
        self.find_input.setFocus()
        self.find_input.selectAll()

    def find_text(self, forward=True, restart=False):
        flags = QWebEnginePage.FindFlags()
        if not forward:
            flags |= QWebEnginePage.FindBackward
        self.webview.findText(self.find_input.text(), flags)

    def close_find(self):
        self.webview.findText('')
        self.find_box.hide()

    def _adapt_search_row(self, width):
        """Narrow list: drop the count / sort box and shorten the tick box."""
        two = self.list_layout == 'two'
        self.search_count.setVisible(width >= 560)
        self.sort_combo.setVisible(two and width >= 440)
        self.attach_check.setText('Only with attachments' if width >= 660 else 'Attachments')
        self.attach_check.setToolTip('Only show messages that have attachments')

    def _fit_to_screen(self):
        """Never let the window be bigger than the screen it is on."""
        try:
            avail = self.screen().availableGeometry()
        except AttributeError:
            avail = QApplication.desktop().availableGeometry(self)
        w, h = min(self.width(), avail.width()), min(self.height(), avail.height())
        if (w, h) != (self.width(), self.height()):
            self.resize(w, h)
        frame = self.frameGeometry()
        x = min(max(frame.left(), avail.left()), max(avail.right() - frame.width(), avail.left()))
        y = min(max(frame.top(), avail.top()), max(avail.bottom() - frame.height(), avail.top()))
        if (x, y) != (frame.left(), frame.top()):
            self.move(x, y)

    def showEvent(self, ev):
        super().showEvent(ev)
        if not getattr(self, '_fitted', False):
            self._fitted = True
            QTimer.singleShot(0, self._fit_to_screen)

    # ------------------------------------------------------------------
    # List layout, sorting, columns
    def _row_height(self):
        factor = 2.4 if self.list_layout == 'two' else 1.55
        return int(QFontMetrics(QApplication.font()).height() * factor)

    def set_list_layout(self, mode):
        self.list_layout = mode
        self.apply_list_layout()

    def apply_list_layout(self):
        two = self.list_layout == 'two'
        self.delegate.mode = 'two' if two else 'cols'
        self.message_table.horizontalHeader().setVisible(not two)
        for col in (1, 2, 3, 4):
            self.message_table.setColumnHidden(
                col, two or not self.col_visible.get(col, True))
        self._adapt_search_row(self._search_row.width())
        self.message_table.verticalHeader().setDefaultSectionSize(self._row_height())
        self.act_layout_two.setChecked(two)
        self.act_layout_cols.setChecked(not two)
        self.message_table.viewport().update()

    def on_sort_combo(self, index):
        if index < 0:
            return
        _label, col, order = self.SORT_CHOICES[index]
        self.message_table.horizontalHeader().setSortIndicator(col, Qt.SortOrder(order))

    def on_sort_indicator(self, col, order):
        want = (col, int(order))
        match = [i for i, (_l, c, o) in enumerate(self.SORT_CHOICES) if (c, o) == want]
        self.sort_combo.blockSignals(True)
        self.sort_combo.setCurrentIndex(match[0] if match else -1)
        self.sort_combo.blockSignals(False)

    def header_context_menu(self, pos):
        if self.list_layout != 'cols':
            return
        menu = QMenu(self)
        names = {1: 'Sender', 2: 'Date', 3: 'Size', 4: 'Attachments'}
        for col, label in names.items():
            act = menu.addAction(label)
            act.setCheckable(True)
            act.setChecked(not self.message_table.isColumnHidden(col))
            act.setData(col)
        chosen = menu.exec_(self.message_table.horizontalHeader().mapToGlobal(pos))
        if chosen is not None:
            col = chosen.data()
            self.col_visible[col] = chosen.isChecked()
            self.message_table.setColumnHidden(col, not chosen.isChecked())

    # ------------------------------------------------------------------
    # Reading pane position, folder tools
    def toggle_pane(self):
        self.pane_bottom = not self.pane_bottom
        self.apply_pane(resize=True)

    def apply_pane(self, resize=True):
        self.right_splitter.setOrientation(
            Qt.Vertical if self.pane_bottom else Qt.Horizontal)
        self._update_pane_icon()
        QTimer.singleShot(0, self._fit_to_screen)
        if resize:
            total = sum(self.right_splitter.sizes()) or 900
            ratio = 0.45 if self.pane_bottom else 0.55
            self.right_splitter.setSizes([int(total * ratio), int(total * (1 - ratio))])

    def _update_pane_icon(self):
        icon = self.icons.get('pane_bottom' if self.pane_bottom else 'pane_right')
        if icon:
            self.act_pane.setIcon(icon)
        self.act_pane.setToolTip(
            'Reading pane is below the list. Click to move it to the right.'
            if self.pane_bottom else
            'Reading pane is on the right. Click to move it below the list.')

    def _build_folder_actions(self, menu):
        expand = menu.addAction('Expand all')
        expand.triggered.connect(lambda: self.folder_tree.expandAll())
        collapse = menu.addAction('Collapse all')
        collapse.triggered.connect(lambda: self.folder_tree.collapseAll())
        hide = menu.addAction('Hide empty folders')
        hide.setCheckable(True)
        hide.setChecked(self.hide_empty)
        hide.toggled.connect(self.set_hide_empty)
        return hide

    def set_hide_empty(self, checked):
        checked = bool(checked)
        if checked == self.hide_empty:
            return
        self.hide_empty = checked
        self.act_hide_empty.blockSignals(True)
        self.act_hide_empty.setChecked(checked)
        self.act_hide_empty.blockSignals(False)
        if self.db is not None:
            keep = getattr(self, '_last_folder_path', None)
            self.populate_tree()
            if keep:
                self._select_folder_path(keep)

    def folder_context_menu(self, pos):
        menu = QMenu(self)
        self._build_folder_actions(menu)
        menu.exec_(self.folder_tree.viewport().mapToGlobal(pos))

    def _select_folder_path(self, full_path):
        def walk(item):
            for r in range(item.rowCount()):
                child = item.child(r)
                if child.data(Qt.UserRole + 1) == full_path:
                    return child
                found = walk(child)
                if found is not None:
                    return found
            return None
        item = walk(self.folder_model.invisibleRootItem())
        if item is None:
            return False
        self.folder_tree.setCurrentIndex(self.folder_model.indexFromItem(item))
        return True

    def _restore_last_folder(self):
        qs = QSettings('OSTMailViewer', 'Settings')
        if qs.value('last_folder_root', '') == (self.root_path or '') and self.root_path:
            path = qs.value('last_folder', '')
            if path:
                self._select_folder_path(path)

    # ------------------------------------------------------------------
    # Remembering the layout
    def restore_ui_settings(self):
        global SCALE_FACTOR
        qs = QSettings('OSTMailViewer', 'Settings')

        def as_bool(v, default=False):
            if isinstance(v, bool):
                return v
            return str(v).lower() == 'true' if v not in (None, '') else default

        try:
            SCALE_FACTOR = max(0.5, min(2.0, float(qs.value('scale', 1.0))))
        except (TypeError, ValueError):
            SCALE_FACTOR = 1.0
        layout = qs.value('list_layout', 'two')
        self.list_layout = layout if layout in ('two', 'cols') else 'two'
        self.pane_bottom = str(qs.value('pane', 'bottom')) != 'right'
        self.hide_empty = as_bool(qs.value('hide_empty', False))
        try:
            vis = json.loads(qs.value('col_visible', '{}'))
            self.col_visible.update({int(k): bool(v) for k, v in vis.items()})
        except (ValueError, TypeError):
            pass
        self.apply_pane(resize=False)       # orientation first, sizes after
        self.sidebar_collapsed = as_bool(qs.value('sidebar_collapsed', False))
        try:
            self._sidebar_width = max(180, int(qs.value('sidebar_width', 300)))
        except (TypeError, ValueError):
            self._sidebar_width = 300
        geo = qs.value('geometry')
        if geo:
            self.restoreGeometry(geo)
        for key, splitter in (('split_h', self.h_splitter),
                              ('split_left', self.left_splitter),
                              ('split_right', self.right_splitter)):
            state = qs.value(key)
            if state:
                splitter.restoreState(state)
        try:
            widths = json.loads(qs.value('col_widths', '[]'))
            for col, w in enumerate(widths):
                if col in (1, 2, 3) and isinstance(w, int) and w > 20:
                    self.message_table.setColumnWidth(col, w)
            col, order = json.loads(qs.value('sort', '[2, 1]'))
            self.message_table.horizontalHeader().setSortIndicator(
                int(col), Qt.SortOrder(int(order)))
        except (ValueError, TypeError):
            pass
        self.act_hide_empty.blockSignals(True)
        self.act_hide_empty.setChecked(self.hide_empty)
        self.act_hide_empty.blockSignals(False)
        for key in ('folders', 'files'):
            self._sections[key]['btn'].setChecked(as_bool(qs.value('sec_' + key, True), True))
        self.btn_details.blockSignals(True)
        self.btn_details.setChecked(as_bool(qs.value('hdr_details', False)))
        self.btn_details.blockSignals(False)
        self.hdr_details.setVisible(self.btn_details.isChecked())

    def save_ui_settings(self):
        qs = QSettings('OSTMailViewer', 'Settings')
        qs.setValue('geometry', self.saveGeometry())
        self._close_peek()
        if not self.sidebar_collapsed:
            qs.setValue('split_h', self.h_splitter.saveState())
            sizes = self.h_splitter.sizes()
            if sizes and sizes[0] > 50:
                self._sidebar_width = sizes[0]
        qs.setValue('sidebar_collapsed', self.sidebar_collapsed)
        qs.setValue('sidebar_width', self._sidebar_width)
        for key in ('folders', 'files'):
            qs.setValue('sec_' + key, self._sections[key]['btn'].isChecked())
        qs.setValue('split_left', self.left_splitter.saveState())
        qs.setValue('split_right', self.right_splitter.saveState())
        qs.setValue('list_layout', self.list_layout)
        qs.setValue('pane', 'bottom' if self.pane_bottom else 'right')
        qs.setValue('hide_empty', self.hide_empty)
        qs.setValue('col_visible', json.dumps({str(k): v for k, v in self.col_visible.items()}))
        qs.setValue('col_widths', json.dumps(
            [self.message_table.columnWidth(c) for c in range(5)]))
        header = self.message_table.horizontalHeader()
        qs.setValue('sort', json.dumps([header.sortIndicatorSection(),
                                        int(header.sortIndicatorOrder())]))
        qs.setValue('scale', SCALE_FACTOR)
        if self.root_path and getattr(self, '_last_folder_path', None):
            qs.setValue('last_folder_root', self.root_path)
            qs.setValue('last_folder', self._last_folder_path)

    # ------------------------------------------------------------------
    # Collapsible sidebar
    def _section(self, title, body, key):
        """A panel with a fold-away header (used for Folders / Message files)."""
        panel = QFrame()
        panel.setObjectName('Panel')
        lay = QVBoxLayout(panel)
        lay.setContentsMargins(1, 1, 1, 1)
        lay.setSpacing(0)
        btn = QPushButton(title)
        btn.setObjectName('sechdr')
        btn.setCheckable(True)
        btn.setChecked(True)
        btn.setCursor(Qt.PointingHandCursor)
        btn.setIconSize(QSize(14, 14))
        btn.toggled.connect(lambda open_, k=key: self._toggle_section(k, open_))
        lay.addWidget(btn)
        lay.addWidget(body, 1)
        if not hasattr(self, '_sections'):
            self._sections = {}
        self._sections[key] = {'panel': panel, 'body': body, 'btn': btn}
        return panel

    def _toggle_section(self, key, open_):
        sec = self._sections[key]
        sec['body'].setVisible(open_)
        sec['panel'].setMaximumHeight(
            16777215 if open_ else sec['btn'].sizeHint().height() + 4)
        self._update_section_icons()

    def _update_section_icons(self):
        for sec in getattr(self, '_sections', {}).values():
            sec['btn'].setIcon(self.icons.get(
                'chev_down' if sec['btn'].isChecked() else 'chev_right', QIcon()))

    def toggle_sidebar(self):
        self.set_sidebar_collapsed(not self.sidebar_collapsed)

    def set_sidebar_collapsed(self, collapsed):
        self._close_peek()
        if collapsed and not self.sidebar_collapsed:
            sizes = self.h_splitter.sizes()
            if sizes and sizes[0] > 50:
                self._sidebar_width = sizes[0]
        self.sidebar_collapsed = bool(collapsed)
        QTimer.singleShot(0, self._fit_to_screen)
        self.left_splitter.setVisible(not collapsed)
        self.rail.setVisible(bool(collapsed))
        self.act_sidebar.blockSignals(True)
        self.act_sidebar.setChecked(not collapsed)
        self.act_sidebar.blockSignals(False)
        self.act_sidebar.setText('Show sidebar' if collapsed else 'Hide sidebar')
        if not collapsed:
            if self.isVisible():
                self._apply_sidebar_width()
            else:                       # window not laid out yet: do it right after it shows
                QTimer.singleShot(0, self._apply_sidebar_width)

    def _apply_sidebar_width(self):
        if self.sidebar_collapsed:
            return
        total = self.h_splitter.width()
        if total < 600:
            return
        width = min(self._sidebar_width, max(total - 300, 180))
        self.h_splitter.setSizes([width, total - width])

    def _peek(self, which):
        """Collapsed sidebar: show one section on top of the content."""
        if not self.sidebar_collapsed:
            return
        if self._peek_mode == which:
            self._close_peek()
            return
        self._close_peek()
        self._peek_mode = which
        self.folders_panel.setVisible(which == 'folders')
        self.files_panel.setVisible(which == 'files')
        central = self.centralWidget()
        top = self.h_splitter.mapTo(central, QPoint(0, 0)).y()
        left = self.rail.geometry().right() + 6
        width = max(260, min(self._sidebar_width, 420))
        self.left_splitter.setParent(central)
        self.left_splitter.setGeometry(left, top, width,
                                       min(self.h_splitter.height(), 560)
                                       if which == 'folders' else self.h_splitter.height())
        self.left_splitter.show()
        self.left_splitter.raise_()
        for key, btn in self.rail_btns.items():
            btn.setChecked(key == which)
        QApplication.instance().installEventFilter(self)

    def _close_peek(self):
        if not self._peek_mode:
            return
        self._peek_mode = None
        QApplication.instance().removeEventFilter(self)
        self.left_splitter.hide()
        self.h_splitter.insertWidget(0, self.left_splitter)
        self.left_splitter.hide()
        self.folders_panel.setVisible(True)
        self.files_panel.setVisible(True)
        for btn in self.rail_btns.values():
            btn.setChecked(False)

    # ------------------------------------------------------------------
    # Recent mailboxes
    def _recent_list(self):
        try:
            data = json.loads(QSettings('OSTMailViewer', 'Settings').value('recent', '[]'))
            return [e for e in data if isinstance(e, dict) and e.get('path')]
        except (ValueError, TypeError):
            return []

    def add_recent(self, mode, path):
        items = [e for e in self._recent_list() if e['path'] != path]
        items.insert(0, {'mode': mode, 'path': path})
        QSettings('OSTMailViewer', 'Settings').setValue('recent', json.dumps(items[:8]))

    def rebuild_recent_menu(self):
        self.recent_menu.clear()
        items = self._recent_list()
        if not items:
            self.recent_menu.addAction('No recent mailboxes').setEnabled(False)
            return
        for entry in items:
            tag = 'OST/PST' if entry['mode'] == 'direct' else 'Folder'
            act = self.recent_menu.addAction(f"{os.path.basename(entry['path'])}   [{tag}]")
            act.setToolTip(entry['path'])
            act.triggered.connect(lambda _c=False, e=entry: self.open_recent(e))
        self.recent_menu.addSeparator()
        self.recent_menu.addAction('Clear list').triggered.connect(
            lambda: QSettings('OSTMailViewer', 'Settings').setValue('recent', '[]'))

    def open_recent(self, entry):
        path = entry['path']
        if not os.path.exists(path):
            QMessageBox.warning(self, 'Not found', f'This item no longer exists:\n{path}')
            items = [e for e in self._recent_list() if e['path'] != path]
            QSettings('OSTMailViewer', 'Settings').setValue('recent', json.dumps(items))
            return
        if entry['mode'] == 'direct':
            self.open_ost_path(path)
        else:
            self.open_extracted_path(path)

    # ------------------------------------------------------------------
    # Getting message parts (html / text / headers / attachment bytes)
    def get_parts_async(self, row, callback, with_att=False):
        if self.mode == 'direct':
            if self.pff_worker is None or row.get('pff_msg_idx') is None:
                callback({'html': '', 'text': '', 'headers': '', 'attachments': [],
                          'error': 'The OST/PST is not open.'})
                return
            token = next(self._tok)
            self._callbacks[token] = callback
            self.pff_worker.request_parts(
                token, row.get('pff_folder_path') or '', int(row['pff_msg_idx']), with_att)
        else:
            callback(read_parts_extracted(row, with_att, self.db))

    def on_parts_ready(self, token, parts):
        cb = self._callbacks.pop(token, None)
        if cb:
            cb(parts)

    # ------------------------------------------------------------------
    # Preview: message / plain text / headers / a file
    def _on_seg(self, mode):
        if mode != 'file':
            self.msg_folder_view.blockSignals(True)
            self.msg_folder_view.setCurrentItem(None)
            self.msg_folder_view.clearSelection()
            self.msg_folder_view.blockSignals(False)
        self.set_view(mode)

    def set_view(self, mode, render=True):
        self.view_mode = mode
        if mode != 'file':
            self.file_view = None
            self.seg['file'].hide()
        self.seg[mode].setChecked(True)
        if render:
            self.render_preview()

    def render_preview(self):
        row = self.current_row
        if not row:
            self.show_placeholder(self._idle_text())
            return
        if self.view_mode == 'file' and self.file_view:
            self._render_file_view(row)
        elif self.view_mode == 'message':
            self._render_message(row)
        else:
            self._render_text_view(row, self.view_mode)

    def _render_message(self, row):
        msg_id = row['id']
        if self.mode == 'direct':
            idx = row.get('pff_msg_idx')
            if self.pff_worker is None or idx is None:
                self.show_html('<p><i>No locator for this message.</i></p>')
            elif msg_id in self._body_cache:
                self.show_html(self._body_cache[msg_id], msg_id)
            else:
                self.show_placeholder('Loading...', hide_header=False)
                self.pff_worker.request_body(
                    msg_id, row.get('pff_folder_path') or '', int(idx))
            return
        html_path = row.get('message_html_path')
        if html_path and os.path.exists(html_path):
            with open(html_path, 'r', encoding='utf-8', errors='ignore') as f:
                html = f.read()
            self.show_html(html, msg_id, os.path.dirname(html_path))
            return
        parts = read_parts_extracted(row, False, self.db)
        if parts['text']:
            self.show_pre(parts['text'])
        else:
            self.show_placeholder('This message has no stored body.', hide_header=False)

    def _render_text_view(self, row, mode):
        mid = row['id']
        cached = self._parts_cache.get(mid)
        if cached is not None:
            self._show_text_parts(mode, cached)
            return
        self.show_placeholder('Loading...', hide_header=False)

        def done(parts, mid=mid, mode=mode):
            if parts.get('error'):
                if self.current_message_id == mid and self.view_mode == mode:
                    self.show_placeholder(html_escape(parts['error']), hide_header=False)
                return
            self._parts_cache[mid] = parts
            while len(self._parts_cache) > 30:
                self._parts_cache.popitem(last=False)
            if self.current_message_id == mid and self.view_mode == mode:
                self._show_text_parts(mode, parts)
        self.get_parts_async(row, done)

    def _show_text_parts(self, mode, parts):
        if mode == 'text':
            self.show_pre(message_text(parts) or '(This message has no text body.)')
        else:
            self.show_pre(parts.get('headers') or
                          '(No internet headers are stored for this message.)')

    def show_pre(self, text, note=''):
        p = PALETTES[self.theme_name]
        if len(text) > 600000:
            text = text[:600000]
            note = 'Shown only partly (the file is large). Double-click it to open it fully.'
        foot = (f'<div style="padding:8px 16px;color:{p["muted"]};font-size:12px">'
                f'{html_escape(note)}</div>') if note else ''
        self.webview.setHtml(
            f'<body style="margin:0;background:{p["surface"]};color:{p["text"]}">'
            '<pre style="margin:0;padding:14px 16px;white-space:pre-wrap;'
            'word-break:break-word;font-family:Consolas,Menlo,monospace;'
            f'font-size:13px;line-height:1.45">{html_escape(text)}</pre>{foot}</body>')

    def _recipients_text(self, row):
        sender = row.get('sender_name') or ''
        if row.get('sender_email'):
            sender = f'{sender} <{row["sender_email"]}>'.strip()
        lines = [f'From: {sender}']
        for label, key in (('To', 'to_emails'), ('Cc', 'cc_emails')):
            if row.get(key):
                lines.append(f'{label}: {row[key]}')
        return '\n'.join(lines) + '\n'

    def _details_text(self, row):
        atts = self.db.get_attachments_for_message(row['id'])
        lines = [('Subject', row.get('subject')),
                 ('Sender name', row.get('sender_name')),
                 ('Sender email', row.get('sender_email')),
                 ('Date', row.get('date_utc')),
                 ('Size', human_size(row.get('size'))),
                 ('Attachments', len(atts)),
                 ('Conversation topic', row.get('conversation_topic'))]
        return '\n'.join(f'{k}: {v}' for k, v in lines if v not in (None, '')) + '\n'

    def _render_file_view(self, row):
        fv = self.file_view
        if fv['kind'] == 'virt':
            text = (self._recipients_text(row) if fv['key'] == 'recipients'
                    else self._details_text(row))
            self.show_pre(text)
        elif fv['kind'] == 'path':
            self._show_file_path(fv['path'])
        else:
            self._preview_attachment(fv['att_id'], row)

    def _preview_attachment(self, att_id, row):
        att = self.db.get_attachment_by_id(att_id)
        if not att:
            self.show_placeholder('Attachment not found.', hide_header=False)
            return
        if self.mode != 'direct':
            self._show_file_path(att.get('filepath') or '')
            return
        target = self.extract_attachment(att, row, 'preview')
        if target:
            self._show_file_path(target)
        else:
            self.show_placeholder('Extracting attachment...', hide_header=False)

    def _show_file_path(self, path):
        name = os.path.basename(path)
        if not path or not os.path.exists(path):
            self.show_placeholder(f'File not found: {html_escape(name)}', hide_header=False)
            return
        ext = os.path.splitext(path)[1].lower()
        base = os.path.dirname(path)
        if ext in TEXT_EXTS:
            with open(path, 'rb') as fh:
                raw = fh.read(400000)
            note = ''
            if os.path.getsize(path) > 400000:
                note = 'Shown only partly (the file is large). Double-click it to open it fully.'
            self.show_pre(raw.decode('utf-8', errors='replace'), note)
        elif ext in ('.html', '.htm') and os.path.getsize(path) < 3000000:
            with open(path, 'r', encoding='utf-8', errors='replace') as fh:
                self.show_html(fh.read(), f'file_{abs(hash(path))}', base)
        elif ext in IMAGE_EXTS:
            url = QUrl.fromLocalFile(path).toString()
            self.show_html(
                '<body style="margin:0;background:#fff"><div style="padding:12px">'
                f'<img src="{html_escape(url)}" style="max-width:100%"></div></body>',
                f'img_{abs(hash(path))}', base)
        else:
            self.show_placeholder(
                f'{html_escape(name)} ({human_size(os.path.getsize(path))})<br>'
                'No preview for this file type. Double-click it in the list to open it.',
                hide_header=False)

    # ------------------------------------------------------------------
    # Message files panel
    FRIENDLY_NAMES = {
        'message.html': 'Message body (HTML)', 'message.txt': 'Message body (plain text)',
        'internetheaders.txt': 'Internet headers (raw)',
        'outlookheaders.txt': 'Outlook properties', 'recipients.txt': 'Recipients',
        'conversationindex.txt': 'Conversation index', 'details.txt': 'Message details'}
    FILE_ORDER = ['message.html', 'message.txt', 'internetheaders.txt',
                  'outlookheaders.txt', 'recipients.txt', 'conversationindex.txt']

    def _msg_dir(self, row):
        for key in ('outlook_headers_path', 'internet_headers_path', 'message_html_path'):
            if row.get(key):
                return os.path.dirname(row[key])
        return ''

    def populate_message_folder(self, msg_row, atts=None):
        tree = self.msg_folder_view
        tree.blockSignals(True)
        tree.clear()
        if not msg_row:
            tree.blockSignals(False)
            return
        if atts is None:
            atts = self.db.get_attachments_for_message(msg_row['id'])
        bold = QFont(tree.font())
        bold.setBold(True)

        def group(title):
            it = QTreeWidgetItem(tree, [title])
            it.setFlags(Qt.ItemIsEnabled)
            it.setFont(0, bold)
            it.setIcon(0, self.icons.get('folder', QIcon()))
            return it

        def add(parent, name, size, payload, icon_key='doc'):
            it = QTreeWidgetItem(parent, [name, human_size(size) if size else ''])
            it.setIcon(0, self.icons.get(icon_key, QIcon()))
            it.setData(0, Qt.UserRole, payload)
            it.setToolTip(0, self.FRIENDLY_NAMES.get(name.lower(), name))
            it.setTextAlignment(1, int(Qt.AlignRight | Qt.AlignVCenter))
            return it

        files = group('Message')
        if self.mode == 'direct':
            rec = self._recipients_text(msg_row).encode('utf-8')
            det = self._details_text(msg_row).encode('utf-8')
            for name, key, size in (('Message.html', 'html', 0), ('Message.txt', 'text', 0),
                                    ('InternetHeaders.txt', 'headers', 0),
                                    ('Recipients.txt', 'recipients', len(rec)),
                                    ('Details.txt', 'details', len(det))):
                add(files, name, size, {'kind': 'virt', 'key': key, 'name': name})
        else:
            msg_dir = self._msg_dir(msg_row)
            names = []
            if msg_dir and os.path.isdir(msg_dir):
                names = [n for n in os.listdir(msg_dir)
                         if os.path.isfile(os.path.join(msg_dir, n))]
            names.sort(key=lambda n: (self.FILE_ORDER.index(n.lower())
                                      if n.lower() in self.FILE_ORDER else 99, n.lower()))
            for n in names:
                full = os.path.join(msg_dir, n)
                icon = 'image' if os.path.splitext(n)[1].lower() in IMAGE_EXTS else 'doc'
                add(files, n, os.path.getsize(full),
                    {'kind': 'path', 'path': full, 'name': n}, icon)
        if atts:
            grp = group(f'Attachments ({len(atts)})')
            for a in atts:
                fname = a['filename'] or 'attachment'
                icon = 'image' if os.path.splitext(fname)[1].lower() in IMAGE_EXTS else 'attach'
                add(grp, fname, a['size'],
                    {'kind': 'att', 'att_id': a['id'], 'name': fname}, icon)
        tree.expandAll()
        tree.blockSignals(False)

    def on_subfile_selected(self, item, previous):
        if item is None:
            return
        payload = item.data(0, Qt.UserRole)
        if not payload:
            return
        if payload['kind'] == 'virt' and payload['key'] in ('html', 'text', 'headers'):
            self.set_view({'html': 'message', 'text': 'text', 'headers': 'headers'}[payload['key']])
            return
        if payload['kind'] == 'path':
            mapped = {'message.html': 'message', 'message.txt': 'text',
                      'internetheaders.txt': 'headers'}.get(payload['name'].lower())
            if mapped:
                self.set_view(mapped)
                return
        self.file_view = payload
        fm = QFontMetrics(self.seg['file'].font())
        self.seg['file'].setText(fm.elidedText(payload['name'], Qt.ElideMiddle, 220))
        self.seg['file'].setToolTip(payload['name'])
        self.seg['file'].show()
        self.set_view('file')

    def open_msg_folder_item(self, item, column):
        payload = item.data(0, Qt.UserRole)
        if not payload or not self.current_row:
            return
        if payload['kind'] == 'att':
            self.open_attachment_by_id(payload['att_id'])
        elif payload['kind'] == 'path':
            if os.path.exists(payload['path']):
                QDesktopServices.openUrl(QUrl.fromLocalFile(payload['path']))
        else:
            self._virtual_content(payload, self._open_text_temp)

    def _virtual_content(self, payload, callback):
        """Gets the text of a virtual file and passes (name, text) on."""
        row = self.current_row
        key = payload['key']
        if key == 'recipients':
            callback(payload['name'], self._recipients_text(row))
        elif key == 'details':
            callback(payload['name'], self._details_text(row))
        else:
            def got(parts, name=payload['name']):
                if parts.get('error'):
                    QMessageBox.warning(self, 'Error', parts['error'])
                    return
                text = (parts.get('html') or message_text(parts)) if key == 'html' else (
                    message_text(parts) if key == 'text' else parts.get('headers', ''))
                callback(name, text)
            self.get_parts_async(row, got)

    def _open_text_temp(self, name, text):
        folder = os.path.join(tempfile.gettempdir(), 'OSTMailViewer', 'view',
                              str(self.current_row['id']))
        os.makedirs(folder, exist_ok=True)
        path = os.path.join(folder, safe_filename(name, 'file.txt'))
        with open(path, 'w', encoding='utf-8', errors='replace') as fh:
            fh.write(text)
        QDesktopServices.openUrl(QUrl.fromLocalFile(path))

    def _subfile_path(self, payload):
        if payload['kind'] == 'path':
            return payload['path']
        if payload['kind'] == 'att':
            att = self.db.get_attachment_by_id(payload['att_id'])
            if not att:
                return ''
            if self.mode != 'direct':
                return att.get('filepath') or ''
            target = self.attachment_target(att, self.current_row)
            return target if os.path.exists(target) else ''
        return ''

    def msg_folder_context_menu(self, pos):
        item = self.msg_folder_view.itemAt(pos)
        if not item or not self.current_row:
            return
        payload = item.data(0, Qt.UserRole)
        if not payload:
            return
        path = self._subfile_path(payload)
        menu = QMenu(self)
        open_act = menu.addAction('Open')
        loc_act = menu.addAction('Open file location')
        loc_act.setEnabled(bool(path))
        copy_act = menu.addAction('Copy file path')
        copy_act.setEnabled(bool(path))
        save_act = menu.addAction('Save a copy...')
        chosen = menu.exec_(self.msg_folder_view.mapToGlobal(pos))
        if chosen == open_act:
            self.open_msg_folder_item(item, 0)
        elif chosen == loc_act and path:
            if sys.platform == 'win32':
                subprocess.Popen(['explorer', '/select,', os.path.normpath(path)])
            else:
                QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.dirname(path)))
        elif chosen == copy_act and path:
            QApplication.clipboard().setText(path)
        elif chosen == save_act:
            self._save_copy(payload, path)

    def _save_copy(self, payload, path):
        start = os.path.join(self._export_dir(), safe_filename(payload['name']))
        dest, _ = QFileDialog.getSaveFileName(self, 'Save a copy', start)
        if not dest:
            return
        if payload['kind'] == 'virt':
            def write(name, text):
                with open(dest, 'w', encoding='utf-8', errors='replace') as fh:
                    fh.write(text)
                self.statusBar().showMessage(f'Saved {dest}')
            self._virtual_content(payload, write)
        elif path:
            shutil.copyfile(path, dest)
            self.statusBar().showMessage(f'Saved {dest}')
        elif payload['kind'] == 'att':
            att = self.db.get_attachment_by_id(payload['att_id'])
            self.extract_attachment(att, self.current_row, ('save', dest))

    # ------------------------------------------------------------------
    # Attachments
    def attachment_target(self, att, row):
        temp_dir = os.path.join(
            tempfile.gettempdir(), 'OSTMailViewer',
            hashlib.md5(os.path.abspath(self.source_ost or '').encode()).hexdigest()[:12],
            f'{row["id"]:08d}')
        os.makedirs(temp_dir, exist_ok=True)
        return os.path.join(temp_dir, safe_filename(att['filename'], 'attachment'))

    def extract_attachment(self, att, row, intent):
        """Returns the file path when it already exists, else asks the
        background reader to extract it (the intent says what to do after)."""
        target = self.attachment_target(att, row)
        if os.path.exists(target):
            return target
        if not self.pff_worker or row.get('pff_msg_idx') is None:
            QMessageBox.warning(self, 'Error', 'OST/PST is not open.')
            return None
        atts = self.db.get_attachments_for_message(row['id'])
        idx = next((i for i, a in enumerate(atts) if a['id'] == att['id']), None)
        if idx is None:
            QMessageBox.warning(self, 'Error', 'Attachment index not found.')
            return None
        self._att_intent[target] = intent
        self._preview_target = target
        self.statusBar().showMessage(f'Extracting {att["filename"]}...')
        self.pff_worker.request_attachment(
            target, row.get('pff_folder_path') or '', int(row['pff_msg_idx']), idx)
        return None

    def open_attachment_by_id(self, att_id):
        att = self.db.get_attachment_by_id(att_id)
        if not att:
            return
        if self.mode != 'direct':
            if att.get('filepath') and os.path.exists(att['filepath']):
                QDesktopServices.openUrl(QUrl.fromLocalFile(att['filepath']))
            return
        row = self.db.get_message_by_id(att['message_id'])
        if not row:
            return
        target = self.extract_attachment(att, row, 'open')
        if target:
            QDesktopServices.openUrl(QUrl.fromLocalFile(target))

    # ------------------------------------------------------------------
    # Saving, copying, separate window, right-click menu
    def selected_message_ids(self):
        rows = self.message_table.selectionModel().selectedRows()
        ids = [self.message_model.message_id(i.row())
               for i in sorted(rows, key=lambda x: x.row())]
        ids = [i for i in ids if i is not None]
        if not ids and self.current_message_id is not None:
            ids = [self.current_message_id]
        return ids

    def _current_ids(self):
        return [self.current_message_id] if self.current_message_id is not None else []

    def _export_dir(self):
        saved = QSettings('OSTMailViewer', 'Settings').value('export_dir', '')
        if saved and os.path.isdir(saved):
            return saved
        docs = QStandardPaths.writableLocation(QStandardPaths.DocumentsLocation)
        return docs or os.path.expanduser('~')

    def save_selected(self, kind):
        self.save_messages(kind, self.selected_message_ids())

    def save_messages(self, kind, ids):
        if self.db is None or not ids:
            self.statusBar().showMessage('Select a message first.')
            return
        start = self._export_dir()
        single = len(ids) == 1
        if kind in ('eml', 'pdf') and single:
            row = self.db.get_message_by_id(ids[0])
            ext = '.eml' if kind == 'eml' else '.pdf'
            name = safe_filename(f"{(row.get('date_utc') or '')[:10]} "
                                 f"{row.get('subject') or 'message'}") + ext
            flt = 'Email (*.eml)' if kind == 'eml' else 'PDF (*.pdf)'
            target, _ = QFileDialog.getSaveFileName(
                self, 'Save as ' + ext, os.path.join(start, name), flt)
            if not target:
                return
            if not target.lower().endswith(ext):
                target += ext
            QSettings('OSTMailViewer', 'Settings').setValue(
                'export_dir', os.path.dirname(target))
        else:
            if kind == 'att' and not any(
                    self.db.get_attachments_for_message(i) for i in ids):
                QMessageBox.information(self, 'No attachments',
                                        'The selected message(s) have no attachments.')
                return
            target = QFileDialog.getExistingDirectory(self, 'Choose a folder', start)
            if not target:
                return
            QSettings('OSTMailViewer', 'Settings').setValue('export_dir', target)
        self._exporter = Exporter(self, kind, ids, target, single=single)
        self._exporter.done.connect(self._on_export_done)
        self._exporter.start()

    def _on_export_done(self, ok, bad, folder):
        exp, self._exporter = self._exporter, None
        if exp.kind == 'att':
            text = f'Saved {exp.files} attachment(s) from {ok} message(s).'
        elif exp.kind == 'eml':
            text = f'Saved {ok} email(s) as .eml.'
        else:
            text = f'Saved {ok} message(s) as PDF.'
        if bad:
            text += f'\n{bad} could not be saved.'
        if exp.cancelled:
            text += '\nCancelled.'
        self.statusBar().showMessage(text.replace('\n', ' '))
        self._show_export_summary(text, folder)

    def _show_export_summary(self, text, folder):
        box = QMessageBox(self)
        box.setWindowTitle('Done')
        box.setText(text)
        open_btn = box.addButton('Open folder', QMessageBox.AcceptRole)
        box.addButton(QMessageBox.Close)
        box.exec_()
        if box.clickedButton() is open_btn:
            QDesktopServices.openUrl(QUrl.fromLocalFile(folder))

    def open_in_window(self, ids=None):
        ids = (ids or self.selected_message_ids())[:5]
        self._msg_windows = [w for w in self._msg_windows if w.isVisible()]
        for mid in ids:
            row = self.db.get_message_by_id(mid)
            if not row:
                continue
            win = MessageWindow(self, row)
            self._msg_windows.append(win)
            win.show()
            self.get_parts_async(row, win.set_parts)

    def copy_sender(self):
        row = self.current_row
        if row:
            name, addr = row.get('sender_name') or '', row.get('sender_email') or ''
            QApplication.clipboard().setText(
                f'{name} <{addr}>' if name and addr and name != addr else (addr or name))

    def copy_subject(self):
        if self.current_row:
            QApplication.clipboard().setText(self.current_row.get('subject') or '')

    def message_context_menu(self, pos):
        index = self.message_table.indexAt(pos)
        if not index.isValid():
            return
        if not self.message_table.selectionModel().isRowSelected(index.row(), QModelIndex()):
            self.message_table.selectRow(index.row())
        menu = QMenu(self)
        for act in (self.act_open_window, None, self.act_save_eml, self.act_save_pdf,
                    self.act_save_atts, None, self.act_copy_sender, self.act_copy_subject):
            if act is None:
                menu.addSeparator()
            else:
                menu.addAction(act)
        menu.exec_(self.message_table.viewport().mapToGlobal(pos))

    def closeEvent(self, event):
        self.save_ui_settings()
        for w in list(self._msg_windows):
            w.close()
        self._stop_worker()
        if self.db:
            self.db.close()
        super().closeEvent(event)

# ----------------------------------------------------------------------
def run_selftest():
    """Used by the build pipeline. Result goes to a text file because the
    exe has no console. The report is written step by step, so even if the
    web engine crashes the process, we still see how far it got.
    Exit code 0 = everything fine."""
    import faulthandler
    # CI runners have no GPU / desktop: keep Chromium simple.
    os.environ.setdefault('QTWEBENGINE_CHROMIUM_FLAGS',
                          '--no-sandbox --disable-gpu --disable-gpu-compositing')
    os.environ.setdefault('QT_OPENGL', 'software')

    path = os.path.join(tempfile.gettempdir(), 'ostviewer_selftest.txt')
    fh = open(path, 'w', buffering=1)

    def log(msg):
        fh.write(msg + '\n')
        fh.flush()
        os.fsync(fh.fileno())

    try:
        faulthandler.enable(file=fh)
    except Exception:
        pass

    log(f'version: {APP_VERSION}')
    log(f'pypff: {"ok" if HAS_PYPFF else "MISSING"}')

    # Static check: are the web engine files inside the package folder?
    base = os.path.dirname(os.path.abspath(sys.argv[0]))
    found = {}
    for root, _dirs, files in os.walk(base):
        for f in files:
            fl = f.lower()
            if fl == 'qtwebengineprocess.exe':
                found['QtWebEngineProcess.exe'] = True
            elif fl == 'icudtl.dat':
                found['icudtl.dat'] = True
            elif fl.endswith('.pak') and 'qtwebengine' in fl:
                found['qtwebengine*.pak'] = True
    need = ['QtWebEngineProcess.exe', 'icudtl.dat', 'qtwebengine*.pak']
    missing = [n for n in need if n not in found]
    for n in need:
        log(f'file {n}: {"ok" if n in found else "MISSING"}')
    static_ok = HAS_PYPFF and not missing
    log(f'static: {"ok" if static_ok else "FAILED"}')

    # Live check: actually load a page in the web engine.
    log('webengine: starting')
    app = QApplication(sys.argv[:1])
    state = {'loaded': False}
    view = QWebEngineView()

    def done(success):
        state['loaded'] = bool(success)
        app.quit()

    view.loadFinished.connect(done)
    QTimer.singleShot(60000, app.quit)
    view.setHtml('<p>selftest</p>')
    app.exec_()
    log(f'webengine: {"ok" if state["loaded"] else "FAILED"}')
    fh.close()
    return 0 if (static_ok and state['loaded']) else 1


if __name__ == '__main__':
    # WebEngine wants this set before the QApplication exists
    QCoreApplication.setAttribute(Qt.AA_ShareOpenGLContexts)
    if '--selftest' in sys.argv:
        sys.exit(run_selftest())

    app = QApplication(sys.argv)
    app.setOrganizationName('OST/PST Mail Viewer By Rakab Aman')
    app.setApplicationName('OST/PST Mail Viewer By Rakab Aman')
    app.setApplicationVersion(APP_VERSION)

    # Runtime icon - shows in the titlebar, taskbar and Alt-Tab.
    icon_path = resource_path('email.ico')
    if os.path.exists(icon_path):
        app.setWindowIcon(QIcon(icon_path))

    win = MainWindow()
    win.show()
    sys.exit(app.exec_())
