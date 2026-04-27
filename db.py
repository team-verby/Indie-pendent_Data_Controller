# 
# db.py
from __future__ import annotations

import re, os, sys
from datetime import date

from pathlib import Path

from PySide6.QtCore import QStandardPaths
from PySide6.QtSql import QSqlDatabase, QSqlQuery
from PySide6.QtWidgets import QMessageBox

_PROMO_RANGE_RE = re.compile(
    r"(?P<start>\d{2,4}[./-]\d{1,2}[./-]\d{1,2})\s*~\s*(?P<end>\d{2,4}[./-]\d{1,2}[./-]\d{1,2})"
)

def _app_db_path(filename: str = "verby.sqlite3") -> str:
    """
    기본값: 앱(스크립트/실행파일)이 위치한 디렉토리에 DB 파일을 둠.

    - 개발(파이썬 실행): 이 파일(db.py)이 위치한 디렉토리 기준
    - exe(예: PyInstaller 등으로 frozen): 실행파일(.exe)이 위치한 디렉토리 기준

    주의:
    - 실행파일이 Program Files 같은 쓰기 불가 경로에 있으면 DB 생성/갱신이 실패할 수 있으므로,
      이 경우는 자동으로 AppData 경로로 폴백한다.
    - SQLite WAL 모드 사용 시 verby.sqlite3 외에 -wal/-shm 파일이 같은 폴더에 생성된다.
    """

    # (옵션) 배포/테스트 시 경로 강제 지정
    #   Windows 예) set VERBY_DB_DIR=C:\temp\verby
    env_dir = (os.environ.get("VERBY_DB_DIR") or "").strip()

    def _app_dir() -> Path:
        # frozen 실행(exe)에서는 현재 작업 디렉토리(Path.cwd())가 아니라
        # 실제 실행파일 위치를 기준으로 잡아야 안정적이다.
        if getattr(sys, "frozen", False):
            return Path(sys.executable).resolve().parent
        return Path(__file__).resolve().parent

    def _is_writable_dir(d: Path) -> bool:
        try:
            d.mkdir(parents=True, exist_ok=True)
            test = d / ".__verby_write_test__"
            test.write_text("ok", encoding="utf-8")
            test.unlink(missing_ok=True)
            return True
        except Exception:
            return False

    preferred_dir = Path(env_dir) if env_dir else _app_dir()
    if _is_writable_dir(preferred_dir):
        return str(preferred_dir / filename)

    # 폴백: OS 표준 AppData
    base = QStandardPaths.writableLocation(QStandardPaths.StandardLocation.AppDataLocation)
    print("SQL Data path (fallback): " + base)
    p = Path(base)
    p.mkdir(parents=True, exist_ok=True)
    return str(p / filename)



def open_db(connection_name: str = "main", db_path: str | None = None) -> QSqlDatabase:
    db = QSqlDatabase.addDatabase("QSQLITE", connection_name)
    resolved_db_path = db_path or _app_db_path()
    db.setDatabaseName(resolved_db_path)
    
    if not db.open():
        raise RuntimeError(f"DB open failed: {db.lastError().text()}")
    print(f"[DB] opened: {resolved_db_path}")
    
    
    # 연결 단위 PRAGMA (SQLite는 연결마다 설정)
    _exec(db, "PRAGMA foreign_keys = ON;")
    _exec(db, "PRAGMA journal_mode = WAL;")
    _exec(db, "PRAGMA synchronous = NORMAL;")
    _exec(db, "PRAGMA busy_timeout = 3000;")  # ms

    return db

def checkpoint_and_close_db(db: QSqlDatabase, *, remove_wal_files: bool = True) -> None:
    """앱 종료 시점에 WAL 내용을 메인 DB 파일로 checkpoint 하고 연결을 닫는다.

    SQLite WAL 모드에서는 DB 파일과 같은 폴더에 다음 파일이 생긴다.
      - verby.sqlite3-wal
      - verby.sqlite3-shm

    이 파일들은 *정상 동작*이며,
    - -shm 파일은 마지막 연결이 닫힐 때 제거된다.
    - -wal 파일은 checkpoint로 내용을 DB에 반영하고 TRUNCATE로 0 바이트까지 줄일 수 있다.
      remove_wal_files=True이면 journal_mode를 DELETE로 전환하여 파일 자체 제거를 시도한다.
    """
    try:
        if db is None or not db.isOpen():
            return
    except Exception:
        return

    # 가능한 한 WAL을 DB로 반영
    try:
        _exec(db, "PRAGMA wal_checkpoint(TRUNCATE);")
    except Exception:
        # 잠금/동시접속 상황에서는 TRUNCATE가 실패할 수 있으므로 FULL로 한 번 더 시도
        try:
            _exec(db, "PRAGMA wal_checkpoint(FULL);")
        except Exception:
            pass

    # -wal/-shm 파일까지 제거하고 싶다면 WAL 모드를 해제(DELETE) 시도
    if remove_wal_files:
        try:
            _exec(db, "PRAGMA journal_mode = DELETE;")
        except Exception:
            # 다른 연결이 남아 있으면 전환이 실패할 수 있음(그 경우 -wal 파일이 남을 수 있음)
            pass

    try:
        db.close()
    except Exception:
        pass



def init_schema(db: QSqlDatabase) -> None:
    """
    data.md의 스키마를 기반으로 IF NOT EXISTS 형태로 생성.
    """
    statements = [
        # 1) 매장
        """
        CREATE TABLE IF NOT EXISTS stores (
          store_id INTEGER PRIMARY KEY,
          name TEXT NOT NULL UNIQUE,
          franchise_start_date TEXT NOT NULL,     -- 'YYYY-MM-DD'
          last_playlist_generated_at TEXT,        -- 'YYYY-MM-DD HH:MM:SS'
          closed_weekdays_mask INTEGER DEFAULT 0,  -- 비트마스킹: 일=1 ... 토=64
          changed_song_count TEXT NOT NULL DEFAULT '0',  -- 바뀐 곡수
          weeks INT NOT NULL DEFAULT 0,              -- 주차
          week_start_end TEXT                             -- 계산 없음 MM.DD~MM.DD 처럼 입력
        );
        """,

        # 2) 특정 날짜 휴무 여부(특이사항)
        """
        CREATE TABLE IF NOT EXISTS store_closures (
          closure_id INTEGER PRIMARY KEY,
          store_id   INTEGER NOT NULL,
          start_date TEXT NOT NULL,     -- 'YYYY-MM-DD'
          end_date   TEXT NOT NULL,     -- 'YYYY-MM-DD'
          reason     TEXT,
          FOREIGN KEY (store_id) REFERENCES stores(store_id) ON DELETE CASCADE
        );
        """,

        # 3) 시간대 블록(매장별 정의)
        """
        CREATE TABLE IF NOT EXISTS time_blocks (
          block_id INTEGER PRIMARY KEY,
          store_id INTEGER NOT NULL,
          label TEXT NOT NULL,                    -- '21:30~23:00' 텍스트로 시간 나타내기
          start_min INTEGER NOT NULL,             -- 0..1439 정수값으로 시간 나타내기 (시작)
          end_min INTEGER NOT NULL,               -- 0..1439 정수값으로 시간 나타내기 (끝)
          duration_min INTEGER NOT NULL,          -- 1..1440 시간 간격 나타내기
          expected_song_count INTEGER NOT NULL,   -- duration_min*18/60 블록에 들어갈 곡 개수
          sort_key INTEGER NOT NULL,              -- 보통 start_min 
          mood TEXT,                              -- (a) 완 잔잔 팝, etc..
          UNIQUE (store_id, label),
          FOREIGN KEY (store_id) REFERENCES stores(store_id) ON DELETE CASCADE,
          CHECK (start_min BETWEEN 0 AND 1439),
          CHECK (end_min BETWEEN 0 AND 1439),
          CHECK (duration_min BETWEEN 1 AND 1440),
          CHECK (expected_song_count >= 1)
        );
        """,

        # 4) 곡 마스터(중복 제거용)
        """
        CREATE TABLE IF NOT EXISTS tracks (
          track_id INTEGER PRIMARY KEY,
          title TEXT NOT NULL,
          artist TEXT NOT NULL,
          length_text TEXT,                       -- '3:50'
          length_sec INTEGER,                     -- 초(옵션)
          vlink TEXT,                             -- 유튜브 vlink / video id (옵션)
          UNIQUE (title, artist, length_text)
        );
        """,

        # 5) 현재 플레이리스트(블록별 곡 슬롯)
        """
        CREATE TABLE IF NOT EXISTS current_playlist_items (
          block_id INTEGER NOT NULL,
          position INTEGER NOT NULL,              -- 1..expected_song_count
          track_id INTEGER NOT NULL,
          PRIMARY KEY (block_id, position),
          FOREIGN KEY (block_id) REFERENCES time_blocks(block_id) ON DELETE CASCADE,
          FOREIGN KEY (track_id) REFERENCES tracks(track_id),
          CHECK (position >= 1)
        );
        """,
        
        # 6) 음원 데이터(시트 기반 플레이리스트/곡 목록) - 매장별 플레이리스트와 분리
        """
        CREATE TABLE IF NOT EXISTS songdata_playlists (
          songdata_playlist_id INTEGER PRIMARY KEY,
          name TEXT NOT NULL UNIQUE,     -- 예: "a) 완 잔잔 인디 가요"
          note TEXT                      -- (옵션) 숫자/메모 등 원본 부가정보 저장용
        );
        """,

        """
        CREATE TABLE IF NOT EXISTS songdata_playlist_items (
          item_id INTEGER PRIMARY KEY,
          songdata_playlist_id INTEGER NOT NULL,
          position INTEGER NOT NULL,     -- 정렬/표시용 (1..n)
          idx_text TEXT,                 -- 시트의 인덱스 셀(전부 TEXT라고 했으므로 원문 보존)
          title TEXT NOT NULL,
          artist TEXT NOT NULL,
          length_text TEXT,              -- 예: "4:25" (원문)
          length_sec INTEGER,             -- 예: "4:25" -> 265
          vlink TEXT,                    -- 유튜브 vlink / video id (옵션)
          FOREIGN KEY (songdata_playlist_id)
            REFERENCES songdata_playlists(songdata_playlist_id)
            ON DELETE CASCADE,
          UNIQUE (songdata_playlist_id, position),
          CHECK (position >= 1)
        );
        """,     
        
        # 7) AI 플레이리스트(메타)
        """
        CREATE TABLE IF NOT EXISTS ai_playlists (
          ai_playlist_id INTEGER PRIMARY KEY,
          name TEXT NOT NULL UNIQUE,
          note TEXT,
          created_at TEXT DEFAULT (datetime('now','localtime'))
        );
        """,

        # 8) AI 플레이리스트 아이템(18곡 고정)
        """
        CREATE TABLE IF NOT EXISTS ai_playlist_items (
          item_id INTEGER PRIMARY KEY,
          ai_playlist_id INTEGER NOT NULL,
          position INTEGER NOT NULL,      -- 1..18 (고정)
          title TEXT NOT NULL,
          artist TEXT NOT NULL,
          length_text TEXT,               -- 예: "3:25" (원문)
          length_sec INTEGER,             -- 예: "3:25" -> 205
          vlink TEXT,
          FOREIGN KEY (ai_playlist_id)
            REFERENCES ai_playlists(ai_playlist_id)
            ON DELETE CASCADE,
          UNIQUE (ai_playlist_id, position),
          CHECK (position BETWEEN 1 AND 18)
        );
        """,

        # 9) AI 플리 배치(임시/드래프트) - AIPlaylistPutTable 내용 유지용
        """
        CREATE TABLE IF NOT EXISTS ai_playlist_put_drafts (
          draft_id INTEGER PRIMARY KEY,
          row_order INTEGER NOT NULL,
          store_name TEXT NOT NULL,
          time_label TEXT NOT NULL,
          ai_playlist_name TEXT NOT NULL,
          updated_at TEXT DEFAULT (datetime('now','localtime')),
          UNIQUE (row_order)
        );
        """,



        # 10) 홍보곡 캠페인(메타)
        """
        CREATE TABLE IF NOT EXISTS campaigns (
          campaign_id INTEGER PRIMARY KEY,
          track_id INTEGER,
          title TEXT NOT NULL,
          artist TEXT NOT NULL,
          length_text TEXT NOT NULL,
          vlink TEXT,                            -- 유튜브 vlink / video id (옵션)
          promo_period_text TEXT NOT NULL,
          promo_start_date TEXT,               -- 'YYYY-MM-DD'
          promo_end_date TEXT,                 -- 'YYYY-MM-DD'
          note TEXT,
          created_at TEXT DEFAULT (datetime('now','localtime')),
          UNIQUE (title, artist, promo_period_text),
          FOREIGN KEY (track_id) REFERENCES tracks(track_id) ON DELETE SET NULL
        );
        """,

        # 11) 홍보곡 슬롯(매장/시간대/순서)
        """
        CREATE TABLE IF NOT EXISTS campaign_slots (
          slot_id INTEGER PRIMARY KEY,
          campaign_id INTEGER NOT NULL,
          store_id INTEGER NOT NULL,
          time_label TEXT NOT NULL,               -- time_blocks.label 참조
          play_order INTEGER NOT NULL,            -- 시간대 내 삽입 순서
          spans_midnight INTEGER NOT NULL DEFAULT 0 CHECK (spans_midnight IN (0,1)),
          note TEXT,
          FOREIGN KEY (campaign_id) REFERENCES campaigns(campaign_id) ON DELETE CASCADE,
          FOREIGN KEY (store_id) REFERENCES stores(store_id) ON DELETE CASCADE,
          FOREIGN KEY (store_id, time_label) REFERENCES time_blocks(store_id, label) ON DELETE RESTRICT,
          UNIQUE (campaign_id, store_id, time_label, play_order),
          CHECK (play_order >= 1)
        );
        """,
        
        # 12) (임시) 곡 사용 매장 찾기 - 요청 리스트(findWhereSongUsedReqList) 마지막 입력 저장
        """
        CREATE TABLE IF NOT EXISTS find_where_song_used_req_draft (
          id INTEGER PRIMARY KEY CHECK (id = 1),
          tsv_text TEXT NOT NULL DEFAULT '',
          updated_at TEXT DEFAULT (datetime('now','localtime'))
        );
        """,
        
        # 13) (임시) 홍보곡 결과 - 요청 메타(promotedSongResultReqMetaList) 마지막 입력 저장
        """
        CREATE TABLE IF NOT EXISTS promoted_song_result_req_meta_draft (
          id INTEGER PRIMARY KEY CHECK (id = 1),
          title TEXT NOT NULL DEFAULT '',
          artist TEXT NOT NULL DEFAULT '',
          promo_period_text TEXT NOT NULL DEFAULT '',
          updated_at TEXT DEFAULT (datetime('now','localtime'))
        );
        """,
        
        # 14) (임시) 홍보곡 결과 - 요청 리스트(promotedSongResultReqList) 마지막 입력 저장
        """
        CREATE TABLE IF NOT EXISTS promoted_song_result_req_list_draft (
          id INTEGER PRIMARY KEY CHECK (id = 1),
          tsv_text TEXT NOT NULL DEFAULT '',
          updated_at TEXT DEFAULT (datetime('now','localtime'))
        );
        """,
        
        # 15) (임시) 유튜브 뮤직 - 요청 리스트(ytMusicPlaylistReqList) 마지막 입력 저장
        """
        CREATE TABLE IF NOT EXISTS ytmusic_playlist_req_draft (
          id INTEGER PRIMARY KEY CHECK (id = 1),
          tsv_text TEXT NOT NULL DEFAULT '',
          updated_at TEXT DEFAULT (datetime('now','localtime'))
        );
        """,
        
        # 인덱스
        "CREATE INDEX IF NOT EXISTS idx_ai_items_playlist_pos ON ai_playlist_items(ai_playlist_id, position);",
        "CREATE INDEX IF NOT EXISTS idx_ai_items_title_artist ON ai_playlist_items(title, artist);",
        "CREATE INDEX IF NOT EXISTS idx_ai_put_store_time ON ai_playlist_put_drafts(store_name, time_label);",


        "CREATE INDEX IF NOT EXISTS idx_campaigns_title_artist ON campaigns(title, artist);",
        "CREATE INDEX IF NOT EXISTS idx_campaign_slots_campaign ON campaign_slots(campaign_id);",
        "CREATE INDEX IF NOT EXISTS idx_campaign_slots_store_time ON campaign_slots(store_id, time_label);",
        
        "CREATE INDEX IF NOT EXISTS idx_tracks_title_artist ON tracks(title, artist);",
        "CREATE INDEX IF NOT EXISTS idx_blocks_store_sort ON time_blocks(store_id, sort_key);",
        "CREATE INDEX IF NOT EXISTS idx_songdata_items_playlist_pos ON songdata_playlist_items(songdata_playlist_id, position);",
        "CREATE INDEX IF NOT EXISTS idx_songdata_items_title_artist ON songdata_playlist_items(title, artist);",
      ]

    if not db.transaction():
        raise RuntimeError(f"DB transaction start failed: {db.lastError().text()}")

    try:
        for sql in statements:
            _exec(db, sql)
        _migrate_schema(db)
    except Exception:
        db.rollback()
        raise
    else:
        if not db.commit():
            raise RuntimeError(f"DB commit failed: {db.lastError().text()}")


def _table_has_column(db: QSqlDatabase, table: str, column: str) -> bool:
    q = QSqlQuery(db)
    if not q.exec(f"PRAGMA table_info({table});"):
        raise RuntimeError(f"PRAGMA table_info failed for {table}: {q.lastError().text()}")
    while q.next():
        # PRAGMA table_info: cid, name, type, notnull, dflt_value, pk
        if q.value(1) == column:
            return True
    return False


def _migrate_schema(db: QSqlDatabase) -> None:
    """기존 DB(이미 생성된 파일)에 대해 필요한 최소 마이그레이션을 수행."""
    # time_blocks.mood 컬럼은 과거 DB에 없을 수 있음 (CREATE TABLE IF NOT EXISTS는 컬럼 추가를 하지 않음)
    if not _table_has_column(db, "time_blocks", "mood"):
        _exec(db, "ALTER TABLE time_blocks ADD COLUMN mood TEXT;")

    # stores.changed_song_count 컬럼은 과거 DB에 없을 수 있음
    if not _table_has_column(db, "stores", "changed_song_count"):
        _exec(db, "ALTER TABLE stores ADD COLUMN changed_song_count TEXT NOT NULL DEFAULT '0';")
    
    # stores.changed_song_count 컬럼은 과거 DB에 없을 수 있음
    if not _table_has_column(db, "stores", "weeks"):
        _exec(db, "ALTER TABLE stores ADD COLUMN weeks INT NOT NULL DEFAULT 0;")
    
    # stores.week_start_end 컬럼은 과거 DB에 없을 수 있음
    if not _table_has_column(db, "stores", "week_start_end"):
        _exec(db, "ALTER TABLE stores ADD COLUMN week_start_end TEXT;")
        
    # songdata_playlist_items.length_sec 컬럼은 과거 DB에 없을 수 있음
    if not _table_has_column(db, "songdata_playlist_items", "length_sec"):
        _exec(db, "ALTER TABLE songdata_playlist_items ADD COLUMN length_sec INTEGER;")

    if not _table_has_column(db, "tracks", "vlink"):
        _exec(db, "ALTER TABLE tracks ADD COLUMN vlink TEXT;")

    # vlink 컬럼은 과거 DB에 없을 수 있음
    if not _table_has_column(db, "songdata_playlist_items", "vlink"):
        _exec(db, "ALTER TABLE songdata_playlist_items ADD COLUMN vlink TEXT;")

    if not _table_has_column(db, "ai_playlist_items", "vlink"):
        _exec(db, "ALTER TABLE ai_playlist_items ADD COLUMN vlink TEXT;")    

    # campaigns.promo_start_date / promo_end_date / vlink 컬럼은 과거 DB에 없을 수 있음
    if not _table_has_column(db, "campaigns", "promo_start_date"):
        _exec(db, "ALTER TABLE campaigns ADD COLUMN promo_start_date TEXT;")

    if not _table_has_column(db, "campaigns", "promo_end_date"):
        _exec(db, "ALTER TABLE campaigns ADD COLUMN promo_end_date TEXT;")

    if not _table_has_column(db, "campaigns", "vlink"):
        _exec(db, "ALTER TABLE campaigns ADD COLUMN vlink TEXT;")

    # 기존 campaign이 tracks.track_id를 이미 참조하고 있다면 campaigns.vlink를 한 번 백필
    _exec(
        db,
        """
        UPDATE campaigns
        SET vlink = (
            SELECT t.vlink
            FROM tracks t
            WHERE t.track_id = campaigns.track_id
        )
        WHERE (vlink IS NULL OR TRIM(vlink) = '')
          AND track_id IS NOT NULL;
        """,
    )


    # 만료 정리를 위한 인덱스(선택이지만 권장)
    _exec(db, "CREATE INDEX IF NOT EXISTS idx_campaigns_end_date ON campaigns(promo_end_date);")

    # mood 기반 조회를 위한 인덱스 (컬럼 존재 보장 후 생성)
    _exec(db, "CREATE INDEX IF NOT EXISTS idx_blocks_store_mood ON time_blocks(store_id, mood, sort_key);")

def parse_promo_period_text(promo_period_text: str) -> tuple[str | None, str | None]:
    """
    예: '25/01/01 ~ 25/02/01 (4주)' 또는 '2025-01-01 ~ 2025-02-01'
    -> ('YYYY-MM-DD','YYYY-MM-DD')
    2자리 연도는 2000년대로 해석(예: 25 -> 2025)
    """
    text = (promo_period_text or "").strip()
    m = _PROMO_RANGE_RE.search(text)
    if not m:
        return None, None

    def _to_iso(d: str) -> str | None:
        parts = re.split(r"[./-]", (d or "").strip())
        if len(parts) != 3:
            return None
        y_s, m_s, day_s = parts
        try:
            y = int(y_s)
            mm = int(m_s)
            dd = int(day_s)
        except ValueError:
            return None
        if y < 100:
            y = 2000 + y
        try:
            dt = date(y, mm, dd)
        except ValueError:
            return None
        return dt.strftime("%Y-%m-%d")

    start_iso = _to_iso(m.group("start"))
    end_iso = _to_iso(m.group("end"))
    if not start_iso or not end_iso:
        return None, None
    return start_iso, end_iso


def purge_expired_campaigns(db: QSqlDatabase, today: date | None = None) -> int:
    """
    - promo_end_date < 오늘 인 campaigns 삭제
    - promo_end_date가 비어있으면 promo_period_text 파싱해서 promo_start_date/promo_end_date 백필 후 판단
    - 반환: 삭제된 campaign 개수
    """
    today_str = (today or date.today()).strftime("%Y-%m-%d")

    # 안전장치: 혹시 init_schema를 안 거쳤을 때도 동작하도록 컬럼 보장
    if not _table_has_column(db, "campaigns", "promo_end_date"):
        _exec(db, "ALTER TABLE campaigns ADD COLUMN promo_start_date TEXT;")
        _exec(db, "ALTER TABLE campaigns ADD COLUMN promo_end_date TEXT;")
        _exec(db, "CREATE INDEX IF NOT EXISTS idx_campaigns_end_date ON campaigns(promo_end_date);")

    if not db.transaction():
        raise RuntimeError(f"DB transaction start failed: {db.lastError().text()}")

    try:
        # 1) 레거시 행 백필
        q = QSqlQuery(db)
        sql_sel = """
            SELECT campaign_id, promo_period_text
            FROM campaigns
            WHERE promo_end_date IS NULL OR TRIM(promo_end_date) = ''
        """
        if not q.prepare(sql_sel):
            raise RuntimeError(q.lastError().text())
        if not q.exec():
            raise RuntimeError(q.lastError().text())

        to_update: list[tuple[int, str, str]] = []
        while q.next():
            cid = int(q.value(0))
            promo_text = (q.value(1) or "").strip()
            start_iso, end_iso = parse_promo_period_text(promo_text)
            if start_iso and end_iso:
                to_update.append((cid, start_iso, end_iso))

        if to_update:
            qu = QSqlQuery(db)
            sql_upd = """
                UPDATE campaigns
                SET promo_start_date = ?, promo_end_date = ?
                WHERE campaign_id = ?
            """
            if not qu.prepare(sql_upd):
                raise RuntimeError(qu.lastError().text())

            for (cid, start_iso, end_iso) in to_update:
                qu.bindValue(0, start_iso)
                qu.bindValue(1, end_iso)
                qu.bindValue(2, cid)
                if not qu.exec():
                    raise RuntimeError(qu.lastError().text())

        # 2) 만료 삭제
        qd = QSqlQuery(db)
        sql_del = """
            DELETE FROM campaigns
            WHERE promo_end_date IS NOT NULL
              AND TRIM(promo_end_date) <> ''
              AND promo_end_date < ?
        """
        if not qd.prepare(sql_del):
            raise RuntimeError(qd.lastError().text())
        qd.bindValue(0, today_str)
        if not qd.exec():
            raise RuntimeError(qd.lastError().text())

        deleted = qd.numRowsAffected()

        if not db.commit():
            raise RuntimeError(f"DB commit failed: {db.lastError().text()}")
        return int(deleted) if deleted is not None and deleted > 0 else 0

    except Exception:
        db.rollback()
        raise


def _exec(db: QSqlDatabase, sql: str) -> None:
    q = QSqlQuery(db)
    if not q.exec(sql):
        raise RuntimeError(f"SQL failed: {q.lastError().text()}\nSQL:\n{sql.strip()}")

