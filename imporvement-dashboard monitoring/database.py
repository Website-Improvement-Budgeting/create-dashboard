import os
import time
import threading

import psycopg2
from psycopg2.extensions import TRANSACTION_STATUS_IDLE
from dotenv import load_dotenv
from pathlib import Path

ENV_PATH = Path(__file__).resolve().parent / ".env"
load_dotenv(ENV_PATH, override=True)

# ------------------------------------------------------------------
# Connection pool
# Membuka koneksi baru ke Supabase butuh ~1,5 detik. Pool menyimpan
# koneksi yang sudah terbuka supaya bisa dipakai ulang antar-request.
# Cara pakai tetap sama: conn = get_db_connection() ... conn.close().
# conn.close() sekarang mengembalikan koneksi ke pool, bukan memutusnya.
# ------------------------------------------------------------------
_IDLE = []                 # list of (raw_conn, waktu_dikembalikan)
_LOCK = threading.RLock()   # RLock: aman bila __del__ terpanggil saat lock dipegang
_MAX_IDLE_SECONDS = 240    # koneksi yang menganggur lebih lama dari ini dibuka ulang
_MAX_KEEP = 8              # maksimal koneksi yang disimpan


def _database_url():
    database_url = os.getenv("DATABASE_URL")
    if not database_url:
        raise ValueError("DATABASE_URL tidak ditemukan di file .env")
    return database_url


def _connect_kwargs():
    return dict(
        connect_timeout=10,
        sslmode="require",
        keepalives=1,
        keepalives_idle=30,
        keepalives_interval=10,
        keepalives_count=3,
    )


def _set_wib_timezone(raw):
    # Semua jam ditampilkan dalam WIB. Kolom waktu bertipe timestamptz,
    # jadi data tersimpan tidak berubah; hanya zona waktu sesi yang diatur
    # sehingga nilai dikembalikan sebagai +07:00 (bukan UTC).
    with raw.cursor() as cursor:
        cursor.execute("SET TIME ZONE 'Asia/Jakarta'")
    raw.commit()


def _new_raw_connection():
    raw = psycopg2.connect(_database_url(), **_connect_kwargs())
    _set_wib_timezone(raw)
    return raw


def _discard(raw):
    try:
        raw.close()
    except Exception:
        pass


class PooledConnection:
    """Pembungkus tipis koneksi psycopg2; close() mengembalikan ke pool."""

    def __init__(self, raw):
        object.__setattr__(self, "_raw", raw)
        object.__setattr__(self, "_returned", False)

    def __getattr__(self, name):
        return getattr(self._raw, name)

    def __setattr__(self, name, value):
        setattr(self._raw, name, value)

    def __enter__(self):
        self._raw.__enter__()
        return self

    def __exit__(self, *exc):
        return self._raw.__exit__(*exc)

    def close(self):
        if self._returned:
            return
        object.__setattr__(self, "_returned", True)
        raw = self._raw
        if raw.closed:
            return
        try:
            if raw.get_transaction_status() != TRANSACTION_STATUS_IDLE:
                raw.rollback()
            # Kembalikan pengaturan sesi ke default bila sempat diubah.
            if raw.autocommit or raw.readonly or raw.isolation_level is not None or raw.deferrable:
                raw.reset()
                # reset() menjalankan RESET ALL, jadi zona waktu WIB dipasang lagi.
                _set_wib_timezone(raw)
        except Exception:
            _discard(raw)
            return
        with _LOCK:
            if len(_IDLE) < _MAX_KEEP:
                _IDLE.append((raw, time.monotonic()))
                return
        _discard(raw)

    def __del__(self):
        # Pengaman bila ada kode yang lupa close().
        try:
            self.close()
        except Exception:
            pass


def get_db_connection():
    now = time.monotonic()
    while True:
        with _LOCK:
            item = _IDLE.pop() if _IDLE else None
        if item is None:
            break
        raw, returned_at = item
        if raw.closed or now - returned_at > _MAX_IDLE_SECONDS:
            _discard(raw)
            continue
        return PooledConnection(raw)
    return PooledConnection(_new_raw_connection())
