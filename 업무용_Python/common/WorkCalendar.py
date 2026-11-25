"""공유 근무일 달력: 주말은 기본 휴일이고 명시적인 예외가 우선한다."""
import sqlite3
from datetime import date, timedelta
from pathlib import Path

DB_PATH = Path(__file__).resolve().parent.parent / 'DB' / 'core_calendar.db'


def connect(path=DB_PATH):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    db = sqlite3.connect(path)
    db.execute("CREATE TABLE IF NOT EXISTS calendar (day TEXT PRIMARY KEY, working INTEGER NOT NULL CHECK(working IN (0,1)), note TEXT NOT NULL DEFAULT '')")
    db.execute('CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT NOT NULL)')
    db.commit()
    return db


def read_overrides(db):
    return {date.fromisoformat(day): bool(working) for day, working in db.execute('SELECT day, working FROM calendar')}


def next_workday(day, overrides):
    day += timedelta(days=1)
    while not overrides.get(day, day.weekday() < 5):
        day += timedelta(days=1)
    return day
