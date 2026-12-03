import os
import psycopg2
from dotenv import load_dotenv
from pathlib import Path

ENV_PATH = Path(__file__).resolve().parent / ".env"
load_dotenv(ENV_PATH, override=True)

def get_db_connection():
    database_url = os.getenv("DATABASE_URL")

    if not database_url:
        raise ValueError("DATABASE_URL tidak ditemukan di file .env")

    connection = psycopg2.connect(
        database_url,
        connect_timeout=10,
        sslmode="require"
    )

    return connection