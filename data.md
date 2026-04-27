## 1. 매장
개념적 설계 초기
- 휴무정보
- 가맹 시작일
- 시간대 블록
  - 플레이리스트 (시간대 블록 참조)
- 마지막 플레이리스트 생성 시각
- 결과보고서용 메타데이터
  - 주차 (from 가맹 시작일)
  - 노래 개수 (from 플레이리스트)
  - 곡 전체 길이 (from 플레이리스트)

물리적 설계
```sqlite
PRAGMA foreign_keys = ON;

-- 1) 매장
CREATE TABLE stores (
  store_id INTEGER PRIMARY KEY,
  name TEXT NOT NULL UNIQUE,
  franchise_start_date TEXT NOT NULL,     -- 'YYYY-MM-DD'
  last_playlist_generated_at TEXT,         -- 'YYYY-MM-DD HH:MM:SS'
  closed_weekdays_mask INTEGER DEFAULT 0  -- '비트마스킹 합산 : 일 - 1, 토 - 64'
);

-- 2) 특정 날짜 휴무 여부 (특이사항)
CREATE TABLE store_closures (
  closure_id INTEGER PRIMARY KEY,
  store_id   INTEGER NOT NULL,
  start_date TEXT NOT NULL,     -- 'YYYY-MM-DD'
  end_date   TEXT NOT NULL,     -- 'YYYY-MM-DD'
  reason     TEXT,
  FOREIGN KEY (store_id) REFERENCES stores(store_id) ON DELETE CASCADE
);

-- 3) 시간대 블록(매장별 정의)
CREATE TABLE time_blocks (
  block_id INTEGER PRIMARY KEY,
  store_id INTEGER NOT NULL,
  label TEXT NOT NULL,                    -- 원본 문자열: '21:30~23:00'
  start_min INTEGER NOT NULL,             -- 0..1439
  end_min INTEGER NOT NULL,               -- 0..1439
  duration_min INTEGER NOT NULL,          -- 1..1440 (보통 30/60/120 등)
  expected_song_count INTEGER NOT NULL,   -- duration_min*18/60 결과
  sort_key INTEGER NOT NULL,              -- 보통 start_min을 그대로 사용
  mood TEXT,                              -- (a) 완 잔잔 팝, etc..
  UNIQUE (store_id, label),
  FOREIGN KEY (store_id) REFERENCES stores(store_id) ON DELETE CASCADE,
  CHECK (start_min BETWEEN 0 AND 1439),
  CHECK (end_min BETWEEN 0 AND 1439),
  CHECK (duration_min BETWEEN 1 AND 1440),
  CHECK (expected_song_count >= 1)
);

-- 4) 곡 마스터(중복 제거용)
CREATE TABLE tracks (
  track_id INTEGER PRIMARY KEY,
  title TEXT NOT NULL,
  artist TEXT NOT NULL,
  length_text TEXT,                       -- '3:50' 같은 원본
  length_sec INTEGER,                     -- 파싱한 초(옵션이지만 메타데이터 계산에 유리)
  UNIQUE (title, artist, length_text)
);

-- 5) 현재 플레이리스트(블록별 곡 슬롯)
CREATE TABLE current_playlist_items (
  block_id INTEGER NOT NULL,
  position INTEGER NOT NULL,              -- 1..expected_song_count
  track_id INTEGER NOT NULL,
  PRIMARY KEY (block_id, position),
  FOREIGN KEY (block_id) REFERENCES time_blocks(block_id) ON DELETE CASCADE,
  FOREIGN KEY (track_id) REFERENCES tracks(track_id),
  CHECK (position >= 1)
);

-- 조회 성능용 인덱스(필수급)
CREATE INDEX idx_tracks_title_artist ON tracks(title, artist);
CREATE INDEX idx_blocks_store_sort ON time_blocks(store_id, sort_key);
CREATE INDEX idx_blocks_store_mood ON time_blocks(store_id, mood, sort_key);
```





메뉴 설계 : 

- 매장 : 매장 추가, 매장 수정, 매장 삭제

탭 설계 :

- 매장 탭 : 매장 테이블 수정, 구성
- 무드 & 시간대 구성 탭 : 드롭다운으로 매장 리스트 구성, 
- 매장 플레이리스트 탭 : 시간별로 플레이리스트 테이블로 보여주기
- 음원 데이터 탭 : 엑셀 파일로 데이터 불러오기 (정합성을 위해서 여기서 직접 변경은 아직은 허용하지 않음)
