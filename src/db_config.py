"""
PostgreSQL connection shared by all scripts.

Settings come from the standard PostgreSQL environment variables (PGHOST, PGPORT, PGUSER,
PGPASSWORD, PGDATABASE). Without them it connects to localhost:5432 as the current OS user,
database mtc_project. The password is never stored in the code.
"""

import getpass
import os

from sqlalchemy import create_engine

DB_HOST = os.getenv("PGHOST", "localhost")
DB_PORT = os.getenv("PGPORT", "5432")
DB_USER = os.getenv("PGUSER", getpass.getuser())
DB_PASSWORD = os.getenv("PGPASSWORD", "")
DB_NAME = os.getenv("PGDATABASE", "mtc_project")


def get_engine(db_name=DB_NAME):
    url = f"postgresql+psycopg2://{DB_USER}:{DB_PASSWORD}@{DB_HOST}:{DB_PORT}/{db_name}"
    return create_engine(url)
