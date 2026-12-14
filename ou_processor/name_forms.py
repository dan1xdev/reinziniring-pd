"""Локальный справочник проверенных форм официальных названий."""

from contextlib import closing
from hashlib import sha256
from pathlib import Path
import sqlite3
import unicodedata

from .normalization import normalize
from .school_identity import address_key


def forms_store_path(decisions_store):
    return Path(decisions_store).with_suffix('.name_forms.sqlite')


def name_version(candidate):
    name = ' '.join((candidate.get('candidate_name') or '').split())
    return sha256(unicodedata.normalize('NFC', name).encode()).hexdigest() if name else ''


def source_recipient(candidate):
    # Код ОУ включает название. Номер лицензии и площадка позволяют заметить
    # переименование даже после смены кода, но по ним формы не переносятся.
    source = candidate.get('source')
    certificate = normalize(candidate.get('certificate_id'))
    address = address_key(candidate.get('address'))
    if source and certificate and address:
        return '\x1f'.join((source, certificate, address))
    return ''


def load_name_forms(path, identity):
    if path is None or not path.exists():
        return {}, set(), set()
    try:
        with closing(sqlite3.connect(path.resolve().as_uri() + '?mode=ro', uri=True)) as db:
            if db.execute("SELECT 1 FROM sqlite_master WHERE name = 'name_forms' AND type = 'table'").fetchone() is None:
                return {}, set(), set()
            rows = db.execute(
                'SELECT recipient, version, source_recipient, official_name, genitive_name '
                'FROM name_forms WHERE identity = ?', (identity,),
            ).fetchall()
    except sqlite3.Error as error:
        raise ValueError('Не удалось прочитать справочник форм названий.') from error
    forms = {(code, version): dict(official_name=official, genitive_name=genitive, verified=True)
             for code, version, _, official, genitive in rows}
    return forms, {row[0] for row in rows}, {row[2] for row in rows if row[2]}


def save_name_forms(path, identity, approvals):
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        with closing(sqlite3.connect(path)) as db, db:
            # Включаем CREATE в ту же транзакцию, что и запись.
            db.execute('BEGIN IMMEDIATE')
            db.execute("""
                CREATE TABLE IF NOT EXISTS name_forms (
                    identity TEXT NOT NULL, recipient TEXT NOT NULL, version TEXT NOT NULL,
                    source_recipient TEXT NOT NULL, official_name TEXT NOT NULL, genitive_name TEXT NOT NULL,
                    PRIMARY KEY (identity, recipient, version)
                )
            """)
            db.executemany("""
                INSERT INTO name_forms VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT (identity, recipient, version) DO UPDATE SET
                    source_recipient = excluded.source_recipient,
                    official_name = excluded.official_name, genitive_name = excluded.genitive_name
            """, [(identity, code, form['name_version'], form['source_recipient'],
                   form['official_name'], form['genitive_name']) for code, form in approvals.items()])
    except (OSError, sqlite3.Error) as error:
        raise ValueError('Не удалось сохранить справочник форм названий.') from error